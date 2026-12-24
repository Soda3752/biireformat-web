/**
 * 「現金店家統計」分頁：上傳每天的出貨單，列出當天每家現金店家要收多少。
 *
 *  0) 待確認：只列新店家，以及和新對帳單不同的店；回答過就記住，不再出現
 *  1) 現金店家名單：上傳對帳單自動抓（傳真電話那格含「現」）並記住，平常收合；可搜尋、手動增減、切換加稅；可匯出／匯入搬到另一台電腦
 *  2) 出貨單：可一次放多份，只留在畫面上，關掉就沒了
 *  3) 結果：一次看一天，依線別分組，可下載 Excel（只列每家要收金額）
 */

import './cash-stores.css';

import {saveAs} from 'file-saver';

import {buildCashListFile, CashListFileError, diffCashStores, parseCashListFile} from '@/domain/cash-list-file';
import {
    addDeliveryStores,
    answerCash,
    type CashStore,
    isPending,
    loadCashStores,
    manuallyRemoved,
    mergeBillStores,
    onlyCash,
    saveCashStores,
    searchStores,
    setCash,
    setNeedTax,
} from '@/domain/cash-store-list';
import {
    addDeliveryFile,
    buildCashDayReport,
    type CashAmount,
    type CashDayReport,
    datesOf,
    type DeliveryFile,
    type DeliveryRow,
    effectiveRows,
} from '@/domain/cash-stores';
import {parseBillStores, parseDeliveryFile} from '@/readers/delivery-reader';
import {openCashListImportDialog} from '@/ui/cash-list-import-dialog';
import {createDateCalendar} from '@/ui/date-picker-calendar';
import {createDropZone} from '@/ui/drop-zone';
import {icon} from '@/ui/icons';
import type {TabDefinition} from '@/ui/tabs';
import {showToast} from '@/ui/toast';
import {buildCashFilename, formatCashDate, writeCashReport} from '@/writers/cash-stores-writer';

/** 畫面表格的欄位，列出未稅與稅方便核對；下載的 Excel 只有要收金額，欄位在 writer。 */
const CASH_TABLE_HEADER = ['客戶代號', '客戶名稱', '加稅', '未稅', '稅', '應收'] as const;

const TAX_LABEL = '加 5%';

/** 待確認的分組。 */
const CASH_ASK_GROUPS = [
    {
        ask: 'new-delivery', title: '出貨單上有新店家，是收現金的嗎？', hint: '還沒算進來，選了「收現金」才會算',
        yes: '收現金', no: '不收現金', bulk: {isCash: false, label: '都不收現金'},
    },
    {
        ask: 'new-bill', title: '對帳單上有新的現金店家，對嗎？', hint: '對帳單寫「現」，已經先算進來',
        yes: '收現金', no: '不收現金', bulk: {isCash: true, label: '都收現金'},
    },
    {
        ask: 'cash-on', title: '這幾家以前不是現金，新對帳單寫了「現」，要改收現金嗎？', hint: '已經先算進來',
        yes: '收現金', no: '不收現金', bulk: {isCash: true, label: '都收現金'},
    },
    {
        ask: 'cash-off', title: '這幾家新對帳單沒寫「現」了，要留著嗎？', hint: '還留在名單上，照樣計算',
        yes: '保留', no: '移出', bulk: {isCash: true, label: '都保留'},
    },
] as const;

/** 搜尋時，不在現金名單的店最多列幾家。 */
const MAX_OTHER_MATCHES = 20;

export function renderCashStoresPanel(tab: TabDefinition): HTMLElement {
    const panel = document.createElement('section');
    panel.className = 'tab-panel';
    panel.dataset.tabId = tab.id;
    panel.setAttribute('role', 'tabpanel');

    panel.innerHTML = `
    <div class="card">
      <header class="card-header">
        <h1 class="card-title">現金店家統計</h1>
        <p class="card-subtitle">上傳每天的出貨單，列出當天每家現金店家要收多少錢</p>
      </header>

      <section class="cash-pending" data-role="pending" aria-label="待確認的店家" hidden></section>

      <section class="cash-list">
        <div class="card-section-label">現金店家名單</div>
        <div class="cash-list-summary" data-role="list-summary"></div>
        <div class="notice-banner" data-role="merge-notice" role="status" hidden></div>
        <div class="notice-banner cash-import-notice" data-role="import-notice" role="status" hidden></div>
        <details data-role="bill-box">
          <summary>上傳對帳單來更新名單</summary>
          <div class="cash-list-body" data-role="bill-zone"></div>
        </details>
        <details data-role="list">
          <summary>查看或修改名單</summary>
          <div class="cash-list-body">
            <input type="search" class="app-form-input cash-search" data-role="search" autocomplete="off"
              placeholder="輸入店名或代號來找" aria-label="用店名或代號找店家" />
            <div data-role="list-table"></div>
            <div data-role="removed"></div>
            <form class="cash-add" data-role="add-form">
              <div class="app-form-row">
                <label class="app-form-label" for="cash-add-code">客戶代號</label>
                <input class="app-form-input" id="cash-add-code" autocomplete="off" required />
              </div>
              <div class="app-form-row">
                <label class="app-form-label" for="cash-add-name">客戶名稱</label>
                <input class="app-form-input" id="cash-add-name" autocomplete="off" />
              </div>
              <button type="submit" class="btn btn-secondary">加入名單</button>
            </form>
          </div>
        </details>
        <details data-role="share-box">
          <summary>換電腦用：匯出名單、匯入名單</summary>
          <div class="cash-list-body">
            <div class="metric-date-hint">名單只記在這台電腦。改過之後，要再匯出、到另一台匯入一次，另一台才會更新。</div>
            <div class="cash-share-actions">
              <button type="button" class="btn btn-secondary" data-role="list-export"><span class="btn-icon">${icon('download', 16)}</span>匯出名單</button>
              <button type="button" class="btn btn-secondary" data-role="list-import"><span class="btn-icon">${icon('upload', 16)}</span>匯入名單</button>
            </div>
            <input type="file" accept=".json,application/json" data-role="list-file" aria-label="選擇名單檔" hidden />
          </div>
        </details>
      </section>

      <div class="card-section">
        <div class="card-section-label">出貨單</div>
        <div data-role="delivery-zone"></div>
      </div>
      <div class="notice-banner" data-role="file-errors" role="alert" hidden></div>
      <div class="card-section analytics-file-list cash-files" data-role="files" hidden></div>
      <div class="notice-banner" data-role="guide" role="status" hidden></div>

      <section data-role="result" hidden>
        <div class="notice-banner" data-role="day-pending" role="status" hidden></div>
        <div class="metric-grid">
          <div class="metric metric-date">
            <div class="metric-label">銷貨日期</div>
            <div data-role="calendar"></div>
            <div class="metric-date-hint" data-role="date-hint"></div>
          </div>
          <div class="metric">
            <div class="metric-label">現金店家</div>
            <div class="metric-value" data-role="m-count"></div>
          </div>
          <div class="metric">
            <div class="metric-label">這天要收</div>
            <div class="metric-value" data-role="m-total"></div>
          </div>
        </div>
        <div data-role="table"></div>
        <details class="cash-others" data-role="others" hidden></details>
      </section>

      <footer class="action-bar">
        <div class="action-bar-status" data-role="status"></div>
        <div class="action-bar-actions">
          <button type="button" class="btn btn-secondary" data-role="reset">清除出貨單</button>
          <button type="button" class="btn btn-primary btn-lg" data-role="export" disabled>下載 Excel</button>
        </div>
      </footer>
    </div>
  `;

    const el = <T extends HTMLElement = HTMLElement>(role: string): T => panel.querySelector<T>(`[data-role="${role}"]`)!;
    const billBox = el<HTMLDetailsElement>('bill-box');
    const shareBox = el<HTMLDetailsElement>('share-box');
    const listFileInput = el<HTMLInputElement>('list-file');
    const importNotice = el('import-notice');
    const searchInput = el<HTMLInputElement>('search');
    const pendingBox = el('pending');
    const mergeNotice = el('merge-notice');
    const errorsBox = el('file-errors');
    const guide = el('guide');
    const exportBtn = el<HTMLButtonElement>('export');
    const resetBtn = el<HTMLButtonElement>('reset');
    const codeInput = panel.querySelector<HTMLInputElement>('#cash-add-code')!;
    const nameInput = panel.querySelector<HTMLInputElement>('#cash-add-name')!;

    let stores: CashStore[] = loadCashStores();
    let files: DeliveryFile[] = [];
    let rows: DeliveryRow[] = [];
    let date: string | null = null;
    let report: CashDayReport | null = null;
    let nextFileId = 1;
    let errors: string[] = [];

    /** 上次上傳對帳單的結果 */
    let mergeInfo: {heading: string; items: string[]} | null = null;

    /** 匯入前的名單，留著給「復原」用 */
    let beforeImport: CashStore[] | null = null;

    billBox.open = shareBox.open = onlyCash(stores).length === 0;

    const calendar = createDateCalendar({
        emptyHint: '請先上傳出貨單',
        onSelect: (key) => {
            date = key;
            renderResult();
        },
    });
    el('calendar').appendChild(calendar.element);

    /* ------ 現金店家名單 ------ */

    const billZone = createDropZone({
        title: '上傳對帳單，自動記住現金店家',
        hint: '「帳單」頁用的那種 .xlsx；「傳真電話」那格有寫「現」的就是現金店家，有寫「稅」的會加 5%',
        accept: '.xlsx',
        onFile: async (file) => {
            const bill = await parseBillStores(file);
            const merged = mergeBillStores(loadCashStores(), bill);
            const cash = onlyCash(merged.stores);
            mergeInfo = {
                heading: `已讀取 ${file.name}：${bill.length} 家店，其中 ${bill.filter((b) => b.isCash).length} 家寫現金`,
                items: [
                    merged.firstBuild && cash.length > 0 && `已自動記住${cashCountText(cash)}，之後不用再勾`,
                    merged.kept.length > 0 && `和對帳單寫的不同，照你之前選的不變 ${merged.kept.length} 家：${nameList(merged.kept)}`,
                ].filter((x): x is string => Boolean(x)),
            };
            if (!updateStores(merged.stores)) {
                mergeInfo = null;
                renderMergeNotice();
                throw new Error('名單存不進這台電腦');
            }
            // 名單已經存起來，上傳框回到原樣（留著「清除」鈕會讓人以為是清名單）
            billZone.reset();
            billBox.open = shareBox.open = cash.length === 0;
        },
    });
    el('bill-zone').appendChild(billZone.element);

    /** 存名單並重畫；存不進去時維持原樣並提示。出貨單上沒記過的店會一起記成待確認。 */
    function updateStores(next: CashStore[]): boolean {
        let saved = true;
        try {
            const all = addDeliveryStores(next, rows);
            saveCashStores(all);
            stores = all;
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '名單沒有存起來',
                message: '這台電腦的瀏覽器不讓網站存資料，可能是空間滿了或開了無痕視窗',
            });
            saved = false;
            // 存不進去也要讓使用者看到有新店家沒算
            stores = addDeliveryStores(stores, rows);
        }
        renderPending();
        renderList();
        renderResult();
        return saved;
    }

    /** 把這幾家改回指定的舊紀錄（「復原」用）。 */
    function restoreStores(old: ReadonlyArray<CashStore>): void {
        const codes = new Set(old.map((s) => s.code));
        updateStores([...loadCashStores().filter((s) => !codes.has(s.code)), ...old].sort((a, b) => a.code.localeCompare(b.code)));
    }

    /** 回答待確認的店；選錯可以復原。 */
    function answer(codes: ReadonlyArray<string>, next: CashStore[], message: string): void {
        const old = stores.filter((s) => codes.includes(s.code));
        if (!updateStores(next)) return;
        showToast({
            variant: 'success',
            title: '已記住，之後不會再問',
            message: `${codes.length > 1 ? `${codes.length} 家` : storeLabel(old[0])}：${message}`,
            action: {label: '復原', onClick: () => restoreStores(old)},
        });
        pendingBox.querySelector<HTMLButtonElement>('button')?.focus();
    }

    function changeCash(target: {code: string; name: string}, isCash: boolean): void {
        const old = stores.filter((s) => s.code === target.code);
        if (!updateStores(setCash(loadCashStores(), target, isCash))) return;
        const store = stores.find((s) => s.code === target.code)!;
        const label = `${store.code} ${store.name}`.trim();
        showToast({
            variant: 'success',
            title: isCash ? '已加入現金店家' : '已移出現金店家',
            message: isCash
                ? `${label}（${store.needTax ? '要加稅' : '不加稅'}，可在名單上改）`
                : `${label}；之後上傳對帳單也不會自動加回`,
            action: isCash ? undefined : {label: '復原', onClick: () => restoreStores(old)},
        });
    }

    function renderMergeNotice(): void {
        mergeNotice.hidden = mergeInfo === null;
        if (mergeInfo === null) return;
        const pending = stores.filter(isPending).length;
        const items = [
            ...mergeInfo.items,
            onlyCash(stores).length === 0
                ? '名單還是空的：對帳單沒有店家寫「現」，可以在「查看或修改名單」手動加入'
                : pending > 0 ? `有 ${pending} 家需要確認，列在這頁最上面` : '沒有需要確認的店家',
        ];
        mergeNotice.innerHTML = `<strong>${escapeHtml(mergeInfo.heading)}</strong>
          <ul class="cash-notice-list">${items.map((x) => `<li>${escapeHtml(x)}</li>`).join('')}</ul>`;
    }

    function renderPending(): void {
        const pending = stores.filter(isPending);
        pendingBox.hidden = pending.length === 0;
        if (pending.length === 0) {
            pendingBox.innerHTML = '';
            return;
        }
        const groupHtml = (title: string, hint: string, list: CashStore[], row: (s: CashStore) => string, bulk = ''): string => `
          <div class="cash-pending-group">
            <div class="cash-pending-head"><div><strong>${title}</strong><div class="metric-date-hint">${list.length} 家，${hint}</div></div>${bulk}</div>
            <ul class="cash-pending-rows">${list.map((s) => `
              <li><span class="cash-pending-name">${escapeHtml(storeLabel(s))}</span>${row(s)}</li>`).join('')}
            </ul>
          </div>`;
        const button = (attrs: string, label: string, s: CashStore): string =>
            `<button type="button" class="btn btn-secondary btn-sm" ${attrs} data-code="${escapeHtml(s.code)}"
              aria-label="${escapeHtml(storeLabel(s))}：${label}">${label}</button>`;

        const cashGroups = CASH_ASK_GROUPS.map((g) => {
            const list = pending.filter((s) => s.ask === g.ask);
            if (list.length === 0) return '';
            return groupHtml(g.title, g.hint, list,
                (s) => (g.ask === 'cash-off' ? '' : taxToggleHtml(s))
                    + button('data-answer-cash="1"', g.yes, s) + button('data-answer-cash="0"', g.no, s),
                list.length < 2 ? '' : `<button type="button" class="btn btn-secondary btn-sm" data-bulk="${g.ask}">這 ${list.length} 家${g.bulk.label}</button>`);
        });
        const tax = pending.filter((s) => s.askTax);
        pendingBox.innerHTML = `
          <h2 class="cash-pending-title">有 ${pending.length} 家店要請你確認</h2>
          <div class="metric-date-hint">選過就會記住，之後不會再問。其他店都照之前記住的，不用動。</div>
          ${cashGroups.join('')}
          ${tax.length === 0 ? '' : groupHtml('這幾家的加稅和新對帳單寫的不一樣，要改嗎？', '還沒選之前照原本的算', tax, (s) =>
              `<span class="metric-date-hint">原本${taxText(s.needTax)}，對帳單${taxText(!s.needTax)}</span>`
              + button(`data-answer-tax="${s.needTax ? 1 : 0}"`, `維持${taxText(s.needTax)}`, s)
              + button(`data-answer-tax="${s.needTax ? 0 : 1}"`, `改成${taxText(!s.needTax)}`, s))}`;
    }

    pendingBox.addEventListener('click', (e) => {
        const data = (e.target as HTMLElement).closest<HTMLButtonElement>('button')?.dataset;
        if (!data) return;
        const group = CASH_ASK_GROUPS.find((g) => g.ask === data.bulk);
        if (group) {
            const codes = stores.filter((s) => s.ask === group.ask).map((s) => s.code);
            answer(codes, answerCash(loadCashStores(), codes, group.bulk.isCash), group.bulk.label);
        } else if (data.answerCash !== undefined) {
            const isCash = data.answerCash === '1';
            answer([data.code!], answerCash(loadCashStores(), [data.code!], isCash), isCash ? '收現金' : '不收現金');
        } else if (data.answerTax !== undefined) {
            const needTax = data.answerTax === '1';
            answer([data.code!], setNeedTax(loadCashStores(), data.code!, needTax), taxText(needTax));
        }
    });

    function renderList(): void {
        renderMergeNotice();
        const cash = onlyCash(stores);
        const pending = stores.filter(isPending).length;
        el('list-summary').textContent = cash.length === 0
            ? '還沒有店家'
            : `已記住${cashCountText(cash)}${pending > 0 ? `（另有 ${pending} 家待確認，在最上面）` : ''}`;
        renderListTable();
    }

    function renderListTable(): void {
        const query = searchInput.value.trim();
        const cash = searchStores(onlyCash(stores), query);
        el('list-table').innerHTML = cash.length === 0 ? '' : `
          <div class="settings-table-wrap"><div class="cash-list-scroll">
            <table class="settings-table cash-table">
              <thead><tr><th>客戶代號</th><th>客戶名稱</th><th>加稅</th><th></th></tr></thead>
              <tbody>${cash.map((s) => `
                <tr>
                  <td>${escapeHtml(s.code)}</td>
                  <td>${escapeHtml(s.name)}${isPending(s) ? ' <span class="settings-badge settings-badge-overridden">待確認</span>' : ''}</td>
                  <td>${taxToggleHtml(s)}</td>
                  <td class="is-num"><button type="button" class="btn btn-secondary btn-sm" data-remove-code="${escapeHtml(s.code)}"
                    aria-label="移除 ${escapeHtml(storeLabel(s))}">移除</button></td>
                </tr>`).join('')}
              </tbody>
            </table>
          </div></div>`;

        if (query === '') {
            const removed = manuallyRemoved(stores);
            el('removed').innerHTML = removed.length === 0 ? '' : `
              <details class="cash-others"><summary>你選過不收現金的店 ${removed.length} 家（點開可以加回）</summary>
              <div class="cash-stores-list">${removed.map(addButtonHtml).join('')}</div></details>`;
            return;
        }
        // 找得到但不是現金的店也列出來，漏掉的店可以直接加入
        const others = searchStores(stores.filter((s) => !s.isCash), query);
        const more = others.length > MAX_OTHER_MATCHES ? `，先列 ${MAX_OTHER_MATCHES} 家` : '';
        el('removed').innerHTML = (cash.length === 0 ? '<div class="metric-date-hint">現金店家裡找不到</div>' : '')
            + (others.length === 0 ? '' : `
              <div class="metric-date-hint">不在現金名單的店有 ${others.length} 家符合${more}（點一下可以加入）</div>
              <div class="cash-stores-list">${others.slice(0, MAX_OTHER_MATCHES).map(addButtonHtml).join('')}</div>`);
    }

    searchInput.addEventListener('input', renderListTable);

    panel.addEventListener('click', (e) => {
        const btn = (e.target as HTMLElement).closest<HTMLButtonElement>('button[data-add-code], button[data-remove-code]');
        if (!btn) return;
        const add = btn.dataset.addCode !== undefined;
        const code = (add ? btn.dataset.addCode : btn.dataset.removeCode)!;
        changeCash({code, name: btn.dataset.name ?? ''}, add);
    });

    // 名單與待確認區都有加稅勾選框
    panel.addEventListener('change', (e) => {
        const box = e.target as HTMLInputElement;
        const code = box.dataset.taxCode;
        if (code === undefined) return;
        const area = box.closest<HTMLElement>('[data-role]')!.dataset.role!;
        updateStores(setNeedTax(loadCashStores(), code, box.checked));
        // 重畫後把焦點放回同一家，用鍵盤操作才不用從頭 Tab
        el(area).querySelector<HTMLInputElement>(`input[data-tax-code="${CSS.escape(code)}"]`)?.focus();
    });

    el<HTMLFormElement>('add-form').addEventListener('submit', (e) => {
        e.preventDefault();
        const code = codeInput.value.trim();
        if (!code) return;
        if (onlyCash(stores).some((s) => s.code === code)) {
            showToast({variant: 'info', message: `${code} 已經在現金店家名單裡了`});
            return;
        }
        const name = nameInput.value.trim() || rows.find((r) => r.code === code)?.name || '';
        changeCash({code, name}, true);
        codeInput.value = '';
        nameInput.value = '';
        codeInput.focus();
    });

    /* ------ 匯出／匯入名單 ------ */

    el('list-export').addEventListener('click', () => {
        const current = loadCashStores();
        if (onlyCash(current).length === 0) {
            showToast({variant: 'info', title: '沒有東西可以匯出', message: '這台電腦的名單還是空的，要在已經有名單的那台電腦按「匯出名單」'});
            return;
        }
        const {filename, text} = buildCashListFile(current);
        saveAs(new Blob([text], {type: 'application/json;charset=utf-8'}), filename);
        showToast({variant: 'success', title: '名單已匯出', message: `${filename}，把這個檔案傳到另一台電腦，再按「匯入名單」`});
    });

    el('list-import').addEventListener('click', () => listFileInput.click());
    listFileInput.addEventListener('change', async () => {
        const file = listFileInput.files?.[0];
        if (!file) return;
        try {
            const {stores: incoming, exportedAt} = parseCashListFile(await file.text());
            const current = loadCashStores();
            if (current.length === 0) {
                applyImport(file.name, incoming);
                return;
            }
            const diff = diffCashStores(current, incoming);
            if (diff.added.length + diff.removed.length + diff.taxChanged.length + diff.records === 0) {
                showToast({variant: 'info', title: '不用匯入', message: '這台的名單已經和檔案一模一樣'});
                return;
            }
            openCashListImportDialog({
                fileName: file.name,
                exportedAt,
                currentCount: onlyCash(current).length,
                incomingCount: onlyCash(incoming).length,
                diff,
                onConfirm: () => applyImport(file.name, incoming),
            });
        } catch (err) {
            if (!(err instanceof CashListFileError)) console.error(err);
            showToast({
                variant: 'error',
                title: '沒有匯入，名單沒有變動',
                message: err instanceof CashListFileError ? err.message : '這個檔案讀不到，請再選一次',
                duration: 10000,
            });
        } finally {
            // 清掉才能再選同一個檔
            listFileInput.value = '';
        }
    });

    function applyImport(fileName: string, incoming: CashStore[]): void {
        const old = loadCashStores();
        // 上次對帳單的結果講的是舊名單，不留著
        mergeInfo = null;
        if (!updateStores(incoming)) return;
        beforeImport = old;
        billBox.open = shareBox.open = false;
        importNotice.innerHTML = `
          <div><strong>已匯入 ${escapeHtml(fileName)}：${escapeHtml(cashCountText(onlyCash(incoming)).trim())}</strong>
            <div>按「復原」會回到匯入前的名單，匯入後才改的也會一起取消；關掉或重新整理這頁後就不能復原。</div></div>
          <button type="button" class="btn btn-secondary btn-sm" data-role="undo-import">復原</button>`;
        importNotice.hidden = false;
        importNotice.querySelector('button')!.focus();
    }

    importNotice.addEventListener('click', (e) => {
        if (!(e.target as HTMLElement).closest('[data-role="undo-import"]') || beforeImport === null) return;
        mergeInfo = null;
        if (!updateStores(beforeImport)) return;
        beforeImport = null;
        importNotice.hidden = true;
        billBox.open = shareBox.open = onlyCash(stores).length === 0;
        showToast({variant: 'success', title: '已復原', message: '名單回到匯入前的樣子'});
    });

    /* ------ 出貨單 ------ */

    const deliveryZone = createDropZone({
        title: '選擇出貨單 Excel 檔案',
        hint: '拖曳或點擊上傳 .xlsx，可以一次放好幾份（每條線一份）',
        accept: '.xlsx',
        multiple: true,
        onFile: async (file) => {
            // 同一個檔修正後再傳，舊的錯誤訊息就不用留
            errors = errors.filter((x) => !x.startsWith(`${file.name}：`));
            try {
                const parsed = await parseDeliveryFile(file);
                const result = addDeliveryFile(files, {id: nextFileId++, fileName: file.name, rows: parsed});
                files = result.files;
                date = datesOf(parsed).at(-1)!;
                refreshFiles();
                if (result.replaced || result.repeatedOrders > 0) {
                    showToast({
                        variant: 'info',
                        title: '有重複的出貨單，只算一次',
                        message: result.repeatedOrders > 0
                            ? `${file.name} 有 ${result.repeatedOrders} 張銷貨單前面的檔案也有，以這份為準`
                            : `${file.name} 之前上傳過，已換成這一份`,
                    });
                }
            } catch (err) {
                errors.push(`${file.name}：${err instanceof Error ? err.message : '讀取失敗'}`);
                throw err;
            } finally {
                renderErrors();
            }
        },
    });
    el('delivery-zone').appendChild(deliveryZone.element);

    function refreshFiles(): void {
        rows = effectiveRows(files);
        const dates = datesOf(rows);
        if (date === null || !dates.includes(date)) date = dates.at(-1) ?? null;
        calendar.setAvailableDates(dates);
        calendar.setSelected(date);

        const host = el('files');
        host.hidden = files.length === 0;
        host.innerHTML = files.map((f) => {
            const days = datesOf(f.rows).map(shortDate);
            const dayText = days.length > 3 ? `${days[0]}～${days.at(-1)}` : days.join('、');
            const used = f.rows.some((r) => rows.includes(r));
            return `<div class="analytics-file-chip">
              <span class="analytics-file-chip-name">${escapeHtml(f.fileName)}</span>
              <span class="analytics-file-chip-meta">${used ? `${dayText}，${new Set(f.rows.map((r) => r.code)).size} 家` : '和別份重複，沒有重複計算'}</span>
              <button type="button" class="analytics-file-chip-remove" data-file-id="${f.id}" aria-label="移除 ${escapeHtml(f.fileName)}">${icon('close', 12)}</button>
            </div>`;
        }).join('');
        if (addDeliveryStores(stores, rows) === stores) renderResult();
        else updateStores(loadCashStores());
    }

    el('files').addEventListener('click', (e) => {
        const btn = (e.target as HTMLElement).closest<HTMLButtonElement>('button[data-file-id]');
        if (!btn) return;
        files = files.filter((f) => f.id !== Number(btn.dataset.fileId));
        refreshFiles();
    });

    function renderErrors(): void {
        errorsBox.hidden = errors.length === 0;
        errorsBox.innerHTML = errors.length === 0 ? '' : `
          <strong>有 ${errors.length} 份檔案沒有算進來</strong>
          <ul class="cash-notice-list">${errors.map((x) => `<li>${escapeHtml(x)}</li>`).join('')}</ul>`;
    }

    /* ------ 結果 ------ */

    function renderResult(): void {
        const cash = onlyCash(stores);
        report = date === null ? null : buildCashDayReport(rows, date, cash);
        el('result').hidden = report === null;
        resetBtn.disabled = files.length === 0 && errors.length === 0;
        exportBtn.disabled = report === null || report.storeCount === 0;

        const byCode = new Map(stores.map((s) => [s.code, s]));
        const waiting = report?.others.filter((s) => byCode.get(s.code)?.ask === 'new-delivery') ?? [];
        const others = report?.others.filter((s) => !waiting.includes(s)) ?? [];
        const assumed = (report?.lines ?? []).flatMap((l) => l.stores).filter((s) => isPending(byCode.get(s.code)!));

        const message = waiting.length > 0 ? '' : guideMessage(cash.length, report);
        guide.hidden = message === '';
        guide.textContent = message;
        const unanswered = waiting.length + assumed.length;
        el('status').textContent = statusText(cash.length, report) + (unanswered > 0 ? `（${unanswered} 家待確認）` : '');
        if (report === null) return;

        const dayPending = el('day-pending');
        dayPending.hidden = unanswered === 0;
        dayPending.innerHTML = [
            waiting.length > 0 && `<div><strong>這天有 ${waiting.length} 家新店家還沒確認，金額還沒算進來：</strong>${escapeHtml(nameList(waiting))}</div>`,
            assumed.length > 0 && `<div><strong>這天有 ${assumed.length} 家已經先算進來，還要你確認：</strong>${escapeHtml(nameList(assumed))}</div>`,
            '<button type="button" class="btn btn-secondary btn-sm" data-role="go-pending">去確認</button>',
        ].filter(Boolean).join('');

        const otherDates = datesOf(rows).filter((d) => d !== date);
        el('date-hint').textContent = otherDates.length === 0
            ? '檔案裡只有這一天'
            : `檔案裡另外還有 ${otherDates.length} 天：${otherDates.slice(0, 5).map(shortDate).join('、')}${otherDates.length > 5 ? '…' : ''}，點日期切換`;
        // 名單還是空的時候顯示 0 元會讓人以為真的不用收
        el('m-count').textContent = cash.length === 0 ? '—' : `${report.storeCount} 家`;
        el('m-total').textContent = cash.length === 0 ? '—' : `${money(report.total.total)} 元`;
        el('table').innerHTML = report.storeCount === 0 ? '' : tableHtml(report);

        const othersBox = el<HTMLDetailsElement>('others');
        othersBox.hidden = others.length === 0;
        othersBox.innerHTML = `
          <summary>這天另外有 ${others.length} 家店出貨，不在現金店家名單（點開可加入）</summary>
          <div class="cash-stores-list">${others.map(addButtonHtml).join('')}</div>`;
    }

    el('day-pending').addEventListener('click', (e) => {
        if (!(e.target as HTMLElement).closest('[data-role="go-pending"]')) return;
        pendingBox.scrollIntoView({block: 'start'});
        pendingBox.querySelector<HTMLButtonElement>('button')?.focus({preventScroll: true});
    });

    resetBtn.addEventListener('click', () => {
        files = [];
        errors = [];
        date = null;
        renderErrors();
        refreshFiles();
    });

    exportBtn.addEventListener('click', async () => {
        if (!report) return;
        exportBtn.disabled = true;
        exportBtn.textContent = '處理中…';
        try {
            const filename = buildCashFilename(report.date);
            saveAs(await writeCashReport(report), filename);
            showToast({variant: 'success', title: '下載完成', message: filename});
        } catch (err) {
            console.error(err);
            showToast({variant: 'error', title: '下載失敗', message: err instanceof Error ? err.message : String(err)});
        } finally {
            exportBtn.textContent = '下載 Excel';
            exportBtn.disabled = report === null || report.storeCount === 0;
        }
    });

    renderPending();
    renderList();
    renderResult();
    return panel;
}

function guideMessage(cashCount: number, report: CashDayReport | null): string {
    if (cashCount === 0) {
        return '還不知道哪些店是現金店家。請先在上面的「現金店家名單」上傳一次對帳單，會自動記住，之後不用每次傳；也可以自己手動加入。如果別台電腦已經有名單，按「匯入名單」就可以搬過來。';
    }
    if (report && report.storeCount === 0) {
        return `${formatCashDate(report.date)} 的出貨單有 ${report.others.length} 家店，但沒有一家在現金店家名單裡，所以這天沒有現金要收。如果有漏，可以在下面點店名加入。`;
    }
    return '';
}

function statusText(cashCount: number, report: CashDayReport | null): string {
    if (cashCount === 0) return '請先建立現金店家名單';
    if (report === null) return '請上傳出貨單';
    if (report.storeCount === 0) return `${formatCashDate(report.date)} 沒有現金店家`;
    return `${formatCashDate(report.date)}　${report.storeCount} 家，共 ${money(report.total.total)} 元`;
}

function tableHtml(report: CashDayReport): string {
    const amountCells = (a: CashAmount): string =>
        [a.untaxed, a.tax, a.total].map((n) => `<td class="is-num">${money(n)}</td>`).join('');
    const body = report.lines.map(({line, stores, subtotal}) => `
        <tr class="cash-line-row"><td colspan="${CASH_TABLE_HEADER.length}">${escapeHtml(line)}（${stores.length} 家）</td></tr>
        ${stores.map((s) => `<tr>
          <td>${escapeHtml(s.code)}</td><td>${escapeHtml(s.name)}</td>
          <td>${s.needTax ? `<span class="settings-badge settings-badge-overridden">${TAX_LABEL}</span>` : ''}</td>
          ${amountCells(s)}</tr>`).join('')}
        <tr class="cash-subtotal-row"><td colspan="3">${escapeHtml(line)}小計</td>${amountCells(subtotal)}</tr>`).join('');
    return `<div class="settings-table-wrap cash-table-wrap"><table class="settings-table cash-table">
        <thead><tr>${CASH_TABLE_HEADER.map((h, i) => `<th${i >= 3 ? ' class="is-num"' : ''}>${h}</th>`).join('')}</tr></thead>
        <tbody>${body}<tr class="cash-total-row"><td colspan="3">總金額</td>${amountCells(report.total)}</tr></tbody>
      </table></div>`;
}

const addButtonHtml = (s: {code: string; name: string}): string =>
    `<button type="button" class="btn btn-secondary btn-sm" data-add-code="${escapeHtml(s.code)}" data-name="${escapeHtml(s.name)}">＋ ${escapeHtml(storeLabel(s))}</button>`;

const taxToggleHtml = (s: CashStore): string => `<label class="cash-tax-toggle">
    <input type="checkbox" data-tax-code="${escapeHtml(s.code)}"${s.needTax ? ' checked' : ''}
      aria-label="${escapeHtml(storeLabel(s))} 加 5% 稅" />加 5%</label>`;

const taxText = (needTax: boolean): string => (needTax ? '加 5%' : '不加稅');

const cashCountText = (cash: ReadonlyArray<CashStore>): string => {
    const taxed = cash.filter((s) => s.needTax).length;
    return ` ${cash.length} 家現金店家${taxed > 0 ? `，其中 ${taxed} 家加稅` : ''}`;
};

const storeLabel = (s: {code: string; name: string}): string => `${s.code} ${s.name}`.trim();

const nameList = (list: ReadonlyArray<{code: string; name: string}>): string => list.map(storeLabel).join('、');

const money = (n: number): string => n.toLocaleString('en-US');

/** 2026-12-24 → 12/24 */
const shortDate = (key: string): string => key.slice(5).replace('-', '/');

function escapeHtml(value: string): string {
    return value
        .replaceAll('&', '&amp;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;')
        .replaceAll('"', '&quot;')
        .replaceAll("'", '&#39;');
}
