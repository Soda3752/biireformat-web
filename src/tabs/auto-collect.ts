/**
 * 「對帳催款」分頁的催款那一邊（對應獨立工具 auto-collect）。
 *
 * 在對帳放入或存檔後自動帶入（或自己拖入）「X月_已自動對帳.xlsx」，跨好幾期累計每位客人的欠款（含部分付款差額），
 * 每位客人一張字卡：欠款、各種操作與一段 LINE 催款訊息（可下載總表 Excel）。只產生訊息，不會傳給客人。
 * 各月明細記在這台電腦的瀏覽器裡，之後每月只要丟新的一份就會自動接上。
 */

import './auto-collect.css';

import {saveAs} from 'file-saver';

import {icon} from '@/ui/icons';
import {showToast} from '@/ui/toast';
import type {TabDefinition} from '@/ui/tabs';
import {type ImportOutcome, isCollectFile} from '@/domain/auto-collect/bank-handoff';
import {
    type Choices,
    type CollectResult,
    type Debtor,
    addManualDebt,
    clearMessageEdit,
    compute,
    customerKey,
    type ConflictOption,
    filterCustomers,
    type DebtGroup,
    type DebtItem,
    GROUPS,
    type History,
    type ImportFile,
    importFiles,
    type ImportReportRow,
    type Marks,
    localIso,
    type ManualDebt,
    type ManualDebtInput,
    type MonthConflict,
    money,
    sumMessageLines,
    monthLabel,
    type OverdueDebtor,
    overdueDebtors,
    removeManualDebt,
    removeMonth,
    setMessageEdit,
    setMonthly,
    linePicks,
    settleDebtor,
    unsettle,
    updateManualDebt,
    validateManualDebt,
} from '@/domain/auto-collect/ledger';
import {allCollapsed, allExpanded, type Collapsed, type SectionKey} from '@/domain/auto-collect/ui-prefs';
import {addReasonChip, defaultReasonChips, removeReasonChip} from '@/domain/auto-collect/reason-chips';
import {defaultTemplates, DEFAULT_TEMPLATES, type MessageTemplates, type TemplateKey} from '@/domain/auto-collect/templates';
import {clearHistory, clearMarks, loadHistory, loadMarks, loadReasonChips, loadTemplates, resetTemplates, saveHistory, saveMarks, saveReasonChips, saveTemplates} from '@/infra/auto-collect-store';
import {buildMessagesText, buildSummaryXlsx} from '@/writers/auto-collect-writer';
import {openRegisterDialog} from '@/tabs/auto-collect-register';

const esc = (v: unknown): string =>
    String(v ?? '').replace(/[&<>"']/g, (c) => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]!));
const when = (iso: string | undefined): string => esc(String(iso ?? '').replace('T', ' ').slice(0, 16));
const custId = (c: {code: string; name: string}): string => `${c.code}|${c.name}`;
/** 「復原」提示顯示幾秒；已結清過了這段時間就沒有入口可以改回來。 */
const UNDO_SECONDS = 9;
const GROUP_LABEL = Object.fromEntries(GROUPS.map((g) => [g.key, g.label])) as Record<DebtGroup, string>;

export interface AutoCollectPanel {
    panel: HTMLElement;
    /** 從對帳帶入（存檔後，或放入以前對過帳的檔）：跟手動放檔案同一個流程，只是不收合已展開的分組。 */
    importFromBank: (files: File[]) => Promise<ImportOutcome>;
}

export function renderAutoCollectPanel(tab: TabDefinition): AutoCollectPanel {
    const panel = document.createElement('section');
    panel.className = 'tab-panel auto-collect';
    panel.dataset.tabId = tab.id;
    panel.setAttribute('role', 'tabpanel');

    panel.innerHTML = `
    <div class="card">
      <header class="card-header">
        <h1 class="card-title">自動催款</h1>
        <p class="card-subtitle">在「對帳」放入或存出的 <b>X月_已自動對帳.xlsx</b> 都會自動帶進來，也可以自己放在這裡。這頁會算出每位客人跨好幾期累計的欠款（包含只付一部分的差額），產生可以貼到 LINE 的催款訊息。</p>
      </header>
      <div class="notice-banner">這裡<b>不會傳任何訊息給客人</b>，請自己按「複製」後貼到 LINE。</div>

      <div class="card-section">
        <div class="card-section-label">放入檔案</div>
        <div class="dropzone" role="button" tabindex="0" data-role="drop">
          <span class="dropzone-icon">${icon('upload', 28)}</span>
          <div class="dropzone-title">把 X月_已自動對帳.xlsx 拖到這裡，或點一下選擇檔案</div>
          <div class="dropzone-hint">在「對帳」放入或存出的已對帳檔會自動帶入，不用再放。其他月份可以一次放好幾個；同一個月有好幾份、或之前已經放過，會先請你選要用哪一份。</div>
          <input type="file" accept=".xlsx" multiple hidden data-role="file">
        </div>
        <div class="ac-report" data-role="report"></div>
      </div>

      <div class="card-section">
        <div class="ac-row-between">
          <div class="card-section-label">已記住的月份（存在這台電腦的瀏覽器裡）</div>
          <button type="button" class="btn btn-danger-outline btn-sm" data-role="clear-all" hidden>${icon('trash', 14)}<span>清除全部記錄</span></button>
        </div>
        <div data-role="months"></div>
      </div>
    </div>

    <div class="card" data-role="result-card">
      <header class="card-header ac-row-between">
        <h2 class="card-title">欠款客人</h2>
        <div class="ac-actions">
          <button type="button" class="btn btn-primary" data-role="register" title="客人付款了：勾選收到的期別，直接寫回各月的 Excel">${icon('check', 14)}<span>收款登記</span></button>
          <button type="button" class="btn btn-secondary" data-role="dl-xlsx">${icon('download', 14)}<span>下載總表 Excel</span></button>
          <button type="button" class="btn btn-secondary" data-role="dl-txt">${icon('download', 14)}<span>下載全部訊息（文字檔）</span></button>
        </div>
      </header>
      <div class="metric-grid" data-role="stats"></div>
      <div class="ac-filter-hint" data-role="filter-hint" hidden></div>
      <input class="app-form-input ac-search" type="search" placeholder="搜尋代號或店名…" autocomplete="off" data-role="search">
      <p class="ac-hint">按「複製」後到 LINE 貼上，複製過的會變灰（重新整理頁面就會清掉）。有<span class="ac-warn-tag">注意</span>的請先確認再傳。</p>
      <div class="ac-cards" data-role="cards"></div>
    </div>

    <div class="card">
      <details class="ac-tpl" data-role="tpl">
        <summary class="ac-tpl-summary">訊息範本（改催款訊息最後那一句的語氣）</summary>
        <p class="card-subtitle">每則催款訊息最後一句，會依客人欠幾期自動換語氣。改了之後，上面字卡裡自動產生的訊息會馬上更新；已經手動編輯過的訊息不受影響。這些設定只存在這台電腦的瀏覽器，「清除全部記錄」不會清掉它。</p>
        <p class="card-subtitle">小技巧：句子裡寫 <b>{期數}</b>（連大括號一起打），傳出去時會自動換成這位客人欠的期數，例如「目前已累積 <b>4</b> 期帳款未付」。三句都可以用。</p>
        <label class="ac-tpl-field"><span>欠 4 期以上</span><textarea class="app-form-input" rows="2" data-tpl="four_plus"></textarea></label>
        <label class="ac-tpl-field"><span>欠 2～3 期</span><textarea class="app-form-input" rows="2" data-tpl="two_three"></textarea></label>
        <label class="ac-tpl-field"><span>月結：本月該付</span><textarea class="app-form-input" rows="2" data-tpl="monthly_due"></textarea></label>
        <div class="ac-tpl-bar"><button type="button" class="btn btn-secondary btn-sm" data-role="tpl-reset">恢復預設</button></div>
      </details>
    </div>
  `;

    const $ = <T extends HTMLElement = HTMLElement>(role: string): T => panel.querySelector<T>(`[data-role="${role}"]`)!;
    const drop = $('drop');
    const fileInput = $<HTMLInputElement>('file');
    const reportHost = $('report');
    const search = $<HTMLInputElement>('search');
    const cards = $('cards');

    let history: History = loadHistory();
    let marks: Marks = loadMarks(history);
    let templates: MessageTemplates = loadTemplates();
    let result: CollectResult = compute(history, marks, {}, new Date(), templates);
    let overdue = new Map<string, OverdueDebtor>(); // 超過 2 個月未付款的客人（custId → 資料），每次 render 重算
    const copied = new Set<string>();
    const editing = new Map<string, string>(); // 正在編輯訊息的客人 → 文字框目前內容（重畫清單時保留）
    let folds: Collapsed = allCollapsed(); // 各組收合狀態：只在記憶體，每次載入一律全部收起（不記住）
    let onlyNotes = false; // 點「需要先確認」格子 → 只顯示有注意事項的客人
    let foldsBeforeFilter: Collapsed | null = null; // 篩選期間暫時全展開，取消時還原成這份

    const setOnlyNotes = (on: boolean) => {
        if (on === onlyNotes) return;
        onlyNotes = on;
        if (on) {
            foldsBeforeFilter = folds;
            folds = allExpanded();
        } else if (foldsBeforeFilter) {
            folds = foldsBeforeFilter;
            foldsBeforeFilter = null;
        }
    };

    /** 重新匯入後重畫：開合回到全部收起（篩選中則取消篩選時才回到收起）。 */
    const resetFolds = () => {
        if (onlyNotes) foldsBeforeFilter = allCollapsed();
        else folds = allCollapsed();
    };

    const persist = (h: History): boolean => {
        try {
            saveHistory(h);
            history = h;
            return true;
        } catch (err) {
            console.error('[auto-collect] save failed', err);
            showToast({variant: 'error', title: '存不進瀏覽器', message: '瀏覽器的儲存空間可能滿了，請先移除用不到的月份再試一次。'});
            return false;
        }
    };

    const persistMarks = (m: Marks): boolean => {
        try {
            saveMarks(m);
            marks = m;
            return true;
        } catch (err) {
            console.error('[auto-collect] save marks failed', err);
            showToast({variant: 'error', title: '存不進瀏覽器', message: '瀏覽器的儲存空間可能滿了，已結清標記或手動欠款沒有存下來。'});
            return false;
        }
    };

    // ---------- 復原提示（固定在畫面上方，UNDO_SECONDS 秒後消失）

    const undoHost = document.createElement('div');
    undoHost.className = 'ac-undo-host';
    undoHost.setAttribute('role', 'status');
    document.body.appendChild(undoHost);
    // 離開頁面（分頁面板被拿掉）後清掉提示
    new MutationObserver(() => {
        if (!panel.isConnected) undoHost.remove();
    }).observe(document.body, {childList: true, subtree: true});

    const showUndoBar = (text: string, onUndo: () => void) => {
        const bar = document.createElement('div');
        bar.className = 'ac-undo';
        bar.innerHTML = `<span>${esc(text)}</span><button type="button" class="ac-undo-btn">復原</button>`;
        const timer = setTimeout(() => bar.remove(), UNDO_SECONDS * 1000);
        bar.querySelector('button')!.addEventListener('click', () => {
            clearTimeout(timer);
            bar.remove();
            onUndo();
        });
        undoHost.appendChild(bar);
    };

    // ---------- 匯入

    const setReport = (html: string) => (reportHost.innerHTML = html);

    /** 一批一批處理：前一批還在讀或還在問要用哪一份時，下一批先排隊，免得互相蓋掉。 */
    let importQueue: Promise<unknown> = Promise.resolve();
    const handleFiles = (list: File[], fromBank = false): Promise<ImportOutcome> => {
        const job = importQueue.then(() => importBatch(list, fromBank));
        importQueue = job.catch(() => undefined);
        return job;
    };

    const importBatch = async (list: File[], fromBank: boolean): Promise<ImportOutcome> => {
        const picked = list.filter((f) => isCollectFile(f.name));
        if (!picked.length) {
            showToast({variant: 'warning', message: '請選對帳存出來的「X月_已自動對帳.xlsx」'});
            return {status: 'failed', reason: '沒有可以讀的 .xlsx 檔'};
        }
        setReport('<div class="muted">讀取中…</div>');
        try {
            const files: ImportFile[] = await Promise.all(picked.map(async (f) => ({
                name: f.name, mtime: f.lastModified, data: await f.arrayBuffer(),
            })));
            let choices: Choices = {};
            let asked = false;
            for (;;) {
                const base = history;
                const res = await importFiles(files, base, {choices});
                if (history !== base) continue; // 讀檔期間記錄有變（例如剛登記收款）：用最新的重算
                if (res.conflicts.length) {
                    setReport('<div class="muted">請在跳出的視窗選擇要用哪一份檔案…</div>');
                    const answer = await askPick(res.conflicts, fromBank);
                    if (!answer) {
                        setReport('<ul class="ac-report-list"><li class="is-skipped">已取消，這次放的檔案都沒有匯入。</li></ul>');
                        return {status: 'cancelled'};
                    }
                    asked = true;
                    choices = {...choices, ...answer};
                    continue;
                }
                if (res.history !== history && !persist(res.history)) {
                    const reason = '存不進瀏覽器，儲存空間可能滿了';
                    setReport(`<ul class="ac-report-list"><li class="is-error">匯入失敗：${reason}</li></ul>`);
                    return {status: 'failed', reason};
                }
                renderReport(res.report);
                if (!fromBank) resetFolds();
                render();
                return {status: 'done', report: res.report, asked};
            }
        } catch (err) {
            console.error(err);
            const reason = err instanceof Error ? err.message : String(err);
            setReport(`<ul class="ac-report-list"><li class="is-error">匯入失敗：${esc(reason)}</li></ul>`);
            return {status: 'failed', reason};
        }
    };

    const renderReport = (rows: ImportReportRow[]) => {
        const label = {used: '✓ 採用', skipped: '沒採用', error: '✗ 無法讀取'};
        setReport(`<ul class="ac-report-list">${rows.map((r) =>
            `<li class="is-${r.status}">${label[r.status]}：${esc(r.name)} — ${esc(r.reason)}</li>`).join('')}</ul>`);
    };

    drop.addEventListener('click', () => fileInput.click());
    drop.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            fileInput.click();
        }
    });
    fileInput.addEventListener('change', () => {
        const files = Array.from(fileInput.files ?? []);
        fileInput.value = '';
        if (files.length) void handleFiles(files);
    });
    drop.addEventListener('dragover', (e) => {
        e.preventDefault();
        drop.classList.add('is-dragover');
    });
    drop.addEventListener('dragleave', () => drop.classList.remove('is-dragover'));
    drop.addEventListener('drop', (e) => {
        e.preventDefault();
        drop.classList.remove('is-dragover');
        const files = Array.from(e.dataTransfer?.files ?? []);
        if (files.length) void handleFiles(files);
    });

    // ---------- 已記住的月份

    $('months').addEventListener('click', async (e) => {
        const btn = (e.target as HTMLElement).closest<HTMLButtonElement>('[data-rm]');
        if (!btn) return;
        const ok = await confirmDialog('移除月份', `確定要把「${btn.dataset.label}」從記錄中移除嗎？之後可以再把檔案放進來。`, '移除');
        if (ok && persist(removeMonth(history, btn.dataset.rm!))) render();
    });

    $('clear-all').addEventListener('click', async () => {
        const hasMarks = marks.settled.length > 0 || marks.manual_debts.length > 0 || Object.keys(marks.monthly).length > 0
            || Object.keys(marks.edits).length > 0;
        const ans = await clearDialog(hasMarks);
        if (!ans) return;
        clearHistory();
        history = loadHistory();
        if (ans.clearMarks) {
            clearMarks();
            marks = loadMarks(history);
        }
        copied.clear();
        editing.clear();
        setReport('');
        render();
        showToast({variant: 'success', message: hasMarks && !ans.clearMarks ? '已清除全部月份記錄（已結清標記、手動加的欠款、月結設定、手動修改過的訊息保留）' : '已清除全部記錄'});
    });

    // ---------- 下載

    const stamp = (): string => localIso(new Date()).slice(0, 16).replace('T', '_').replace(/[-:]/g, '');

    $('dl-xlsx').addEventListener('click', async () => {
        if (!result.months.length) return showToast({variant: 'warning', message: '還沒有資料，請先放入檔案'});
        saveAs(await buildSummaryXlsx(result), `催款總表_${stamp()}.xlsx`);
    });
    $('dl-txt').addEventListener('click', () => {
        if (!result.months.length) return showToast({variant: 'warning', message: '還沒有資料，請先放入檔案'});
        const text = buildMessagesText(result, localIso(new Date()).slice(0, 16).replace('T', ' '));
        saveAs(new Blob([text], {type: 'text/plain;charset=utf-8'}), `催款訊息_${stamp()}.txt`);
    });

    // ---------- 收款登記

    const openRegister = (preselect?: string) => {
        if (!result.months.length) return showToast({variant: 'warning', message: '還沒有資料，請先放入檔案'});
        openRegisterDialog({
            getHistory: () => history,
            getMarks: () => marks,
            persist,
            onChanged: () => render(),
            preselect,
        });
    };
    $('register').addEventListener('click', () => openRegister());

    // ---------- 複製

    const copyText = async (text: string) => {
        try {
            // 視窗沒取得焦點時 clipboard API 可能一直不回應，超過 1.5 秒改用舊方法
            await Promise.race([navigator.clipboard.writeText(text),
                new Promise((_, fail) => setTimeout(() => fail(new Error('timeout')), 1500))]);
        } catch {
            const ta = document.createElement('textarea');
            ta.value = text;
            ta.style.cssText = 'position:fixed;top:0;left:0;opacity:0'; // 固定在畫面內，免得選取時捲動頁面
            document.body.appendChild(ta);
            ta.select();
            document.execCommand('copy');
            ta.remove();
        }
    };

    panel.addEventListener('click', async (e) => {
        const t = e.target as HTMLElement;
        const item = t.closest<HTMLElement>('[data-sec]');
        acted = item && itemKey(item);
        const fold = t.closest<HTMLElement>('[data-fold]');
        if (fold) {
            const key = fold.dataset.fold as SectionKey;
            folds = {...folds, [key]: !folds[key]};
            renderList();
            return;
        }
        const monthlyBtn = t.closest<HTMLButtonElement>('[data-monthly]');
        if (monthlyBtn) {
            const c = result.customers.find((x) => custId(x) === monthlyBtn.dataset.monthly);
            if (c && persistMarks(setMonthly(marks, c, !c.monthly))) {
                render();
                showToast({variant: 'success', message: c.monthly ? `已取消 ${c.name} 的月結` : `已將 ${c.name} 設為月結（同月上下期算 1 期）`, duration: 2500});
            }
            return;
        }
        const settleBtn = t.closest<HTMLButtonElement>('[data-settle]');
        if (settleBtn) {
            const c = result.customers.find((x) => custId(x) === settleBtn.dataset.settle);
            const ans = c && await settleDialog(c);
            if (c && ans) {
                const next = settleDebtor(marks, c, ans.reason, new Date(), ans.picks);
                const id = next.settled[next.settled.length - 1]?.id;
                if (next !== marks && persistMarks(next)) {
                    render();
                    showUndoBar(ans.all ? `已將 ${c.name} 標為已結清` : `已將 ${c.name} 的 ${ans.periods.join('、')} 標為已結清`, () => {
                        if (persistMarks(unsettle(marks, id))) render();
                    });
                }
            }
            return;
        }
        const regBtn = t.closest<HTMLButtonElement>('[data-register]');
        if (regBtn) {
            openRegister(regBtn.dataset.register);
            return;
        }
        const addBtn = t.closest<HTMLButtonElement>('[data-adddebt]');
        if (addBtn) {
            const c = result.customers.find((x) => custId(x) === addBtn.dataset.adddebt);
            const ans = c && await debtDialog(c, history);
            if (c && ans && persistMarks(addManualDebt(marks, c, ans))) {
                render();
                showToast({variant: 'success', message: `已替 ${c.name} 加上 ${periodText(ans.month_key, ans.half)} ${money(ans.amount)} 元`});
            }
            return;
        }
        const editBtn = t.closest<HTMLButtonElement>('[data-editdebt]');
        if (editBtn) {
            const d = marks.manual_debts.find((x) => x.id === editBtn.dataset.editdebt);
            const c = d && result.customers.find((x) => custId(x) === editBtn.dataset.cust);
            const ans = d && c && await debtDialog(c, history, d);
            if (d && ans && persistMarks(updateManualDebt(marks, d.id, ans))) render();
            return;
        }
        const delBtn = t.closest<HTMLButtonElement>('[data-deldebt]');
        if (delBtn) {
            const d = marks.manual_debts.find((x) => x.id === delBtn.dataset.deldebt);
            if (d && await confirmDialog('移除手動欠款', `確定要移除 ${d.name} 的「${periodText(d.month_key, d.half)} ${money(d.amount)} 元${d.reason ? `（${d.reason}）` : ''}」嗎？`, '移除')
                && persistMarks(removeManualDebt(marks, d.id))) render();
            return;
        }
        const msgBtn = t.closest<HTMLButtonElement>('[data-msg]');
        if (msgBtn) {
            const who = msgBtn.dataset.cust!;
            const c = result.customers.find((x) => custId(x) === who);
            if (!c) return;
            const act = msgBtn.dataset.msg;
            if (act === 'edit') {
                editing.set(who, c.message);
            } else if (act === 'cancel') {
                editing.delete(who);
            } else if (act === 'save') {
                const text = editing.get(who) ?? c.message;
                if (!text.trim()) return showToast({variant: 'warning', message: '訊息不能是空白；想回到自動產生的請按「還原成自動產生」'});
                if (!persistMarks(setMessageEdit(marks, c, text))) return;
                editing.delete(who);
                render();
                showToast({variant: 'success', message: `已儲存 ${c.name} 的訊息`, duration: 2000});
                return;
            } else if (act === 'revert') {
                const prev = marks;
                if (persistMarks(clearMessageEdit(marks, c))) {
                    render();
                    showUndoBar(`已把 ${c.name} 的訊息還原成自動產生`, () => {
                        if (persistMarks(prev)) render();
                    });
                }
                return;
            }
            renderList();
            if (act === 'edit') findItem(acted)?.querySelector<HTMLTextAreaElement>('[data-msg-input]')?.focus({preventScroll: true});
            return;
        }
        const btn = t.closest<HTMLButtonElement>('[data-copy]');
        if (!btn) return;
        const c = result.chase.find((x) => custId(x) === btn.dataset.copy);
        if (!c) return;
        await copyText(c.message);
        copied.add(custId(c));
        showToast({variant: 'success', message: `已複製 ${c.name} 的訊息，請到 LINE 貼上`, duration: 2000});
        renderList();
    });

    search.addEventListener('input', () => renderList());

    cards.addEventListener('input', (e) => {
        const ta = e.target as HTMLTextAreaElement;
        const who = ta.dataset?.msgInput;
        if (!who) return;
        editing.set(who, ta.value);
        // 同一位客人可能有兩張字卡（「超過2個月」那組重複列出），另一張的文字框跟著更新
        for (const other of cards.querySelectorAll<HTMLTextAreaElement>('[data-msg-input]')) {
            if (other !== ta && other.dataset.msgInput === who) other.value = ta.value;
        }
    });

    $('stats').addEventListener('click', (e) => {
        const btn = (e.target as HTMLElement).closest<HTMLButtonElement>('[data-role="only-notes"]');
        if (!btn || btn.disabled) return;
        setOnlyNotes(!onlyNotes);
        render();
    });

    // ---------- 訊息範本（設定，存 localStorage，改了即時更新所有自動訊息）

    const tplInputs = Array.from(panel.querySelectorAll<HTMLTextAreaElement>('[data-tpl]'));
    const fillTemplates = () => {
        for (const ta of tplInputs) ta.value = templates[ta.dataset.tpl as TemplateKey];
    };
    fillTemplates();
    for (const ta of tplInputs) {
        ta.addEventListener('input', () => {
            const key = ta.dataset.tpl as TemplateKey;
            // 清空時暫用預設句（框裡先留空讓她繼續打字）
            templates = {...templates, [key]: ta.value.trim() ? ta.value : DEFAULT_TEMPLATES[key]};
            try {
                saveTemplates(templates);
            } catch (err) {
                console.error('[auto-collect] save templates failed', err);
                showToast({variant: 'error', title: '存不進瀏覽器', message: '訊息範本沒有存下來，重新整理後會回到上一次的版本。'});
            }
            render();
        });
    }
    $('tpl-reset').addEventListener('click', () => {
        templates = defaultTemplates();
        resetTemplates();
        fillTemplates();
        render();
        showToast({variant: 'success', message: '訊息範本已恢復預設', duration: 2500});
    });

    // ---------- 重畫時保持畫面位置

    /** 分組列與字卡的識別（同一位客人在不同組各有一張，所以要帶組別）。 */
    const itemKey = (el: HTMLElement): string => `${el.dataset.sec}:${el.dataset.card ?? ''}`;
    const listItems = (): HTMLElement[] => Array.from(cards.querySelectorAll<HTMLElement>('[data-sec]'));
    const findItem = (key: string | null): HTMLElement | undefined => listItems().find((el) => itemKey(el) === key);
    /** 最近一次點的分組列或字卡；重畫後讓它留在畫面上同一個位置。 */
    let acted: string | null = null;

    /**
     * 重畫字卡區（整段換掉）前後：
     * 剛才操作的字卡（不在畫面上就用畫面最上面那張）留在原位；游標、文字框大小與捲動、展開的說明也保留。
     */
    const keepPlace = (draw: () => void) => {
        const scroller = panel.closest<HTMLElement>('.main');
        if (!scroller) return draw();
        const view = scroller.getBoundingClientRect();
        const before = listItems().map((el) => {
            const {top, bottom} = el.getBoundingClientRect();
            const ta = el.querySelector<HTMLTextAreaElement>('[data-msg-input]');
            return {key: itemKey(el), top, visible: bottom > view.top && top < view.bottom,
                open: !!el.querySelector('details[open]'), ta: ta && {height: ta.style.height, top: ta.scrollTop}};
        });
        const focused = document.activeElement as HTMLElement | null;
        const focusItem = focused && cards.contains(focused) ? focused.closest<HTMLElement>('[data-sec]') : null;
        const focusKey = focusItem && itemKey(focusItem);
        const focusData = JSON.stringify(focused?.dataset);
        const caret = focused instanceof HTMLTextAreaElement ? [focused.selectionStart, focused.selectionEnd] as const : null;
        // 在字卡區以外打字（例如下面的訊息範本）時，以那個欄位為準
        const outside = focused && panel.contains(focused) && !cards.contains(focused) ? focused : null;
        const outsideTop = outside?.getBoundingClientRect().top ?? 0;
        let at = before.findIndex((x) => x.visible && x.key === acted);
        if (at < 0 && cards.getBoundingClientRect().top < view.top) at = before.findIndex((x) => x.visible);

        draw();

        const after = new Map(listItems().map((el) => [itemKey(el), el]));
        for (const b of before) {
            const el = after.get(b.key);
            if (b.open) el?.querySelector('details')?.setAttribute('open', '');
            const ta = b.ta && el?.querySelector<HTMLTextAreaElement>('[data-msg-input]');
            if (b.ta && ta) {
                ta.style.height = b.ta.height;
                ta.scrollTop = b.ta.top;
            }
        }
        if (focusKey) {
            const el = Array.from(after.get(focusKey)?.querySelectorAll<HTMLElement>('button, textarea') ?? [])
                .find((x) => JSON.stringify(x.dataset) === focusData);
            el?.focus({preventScroll: true});
            if (caret && el instanceof HTMLTextAreaElement) el.setSelectionRange(...caret);
        }
        if (outside?.isConnected && document.activeElement === outside) {
            scroller.scrollTop += outside.getBoundingClientRect().top - outsideTop;
        } else if (at >= 0) {
            // 那張字卡不見了（已結清、換組）就用前面最近的一張，再不行用後面的
            const anchor = [...before.slice(0, at + 1).reverse(), ...before.slice(at + 1)].find((x) => after.has(x.key));
            if (anchor) scroller.scrollTop += after.get(anchor.key)!.getBoundingClientRect().top - anchor.top;
        }
    };

    // ---------- 畫面

    const render = () => keepPlace(() => {
        const today = new Date();
        result = compute(history, marks, {}, today, templates);
        overdue = new Map(overdueDebtors(result.customers, today).map((o) => [custId(o.debtor), o]));
        const {months} = result;
        $('clear-all').hidden = !months.length;
        $('months').innerHTML = months.length
            ? `<div class="ac-table-wrap"><table class="ac-table">
                <thead><tr><th>月份</th><th>採用的檔案</th><th>檔案修改時間</th><th>匯入時間</th><th class="ac-num">筆數</th><th></th></tr></thead>
                <tbody>${months.map((m) => `<tr><td><b>${esc(m.label)}</b>${m.skipped.map((s) =>
                    `<div class="ac-skip" title="${s.reason === 'same_as_prev' ? `${esc(s.ref ? monthLabel(s.ref) : '')}下期幾乎一樣，判定還沒結帳` : '整期沒有任何人付款，判定還沒結帳'}">${s.half}期未結帳，未計入</div>`).join('')}</td><td>${esc(m.source)}</td>
                  <td>${when(m.file_mtime)}</td><td>${when(m.imported_at)}</td><td class="ac-num">${m.count}</td>
                  <td><button type="button" class="btn btn-secondary btn-xs" data-rm="${esc(m.key)}" data-label="${esc(m.label)}">移除</button></td></tr>`).join('')}
                </tbody></table></div>`
            : '<div class="ac-empty">還沒有資料。在「對帳」放入或存出「X月_已自動對帳.xlsx」會自動帶入，也可以直接放到上面。</div>';

        const warn = result.chase.filter((c) => c.notes.length).length;
        if (!warn) setOnlyNotes(false);
        const metric = (label: string, value: string): string =>
            `<div class="metric-label">${label}</div><div class="metric-value">${value}</div>`;
        $('stats').innerHTML = [
            `<div class="metric">${metric('要催款的客人（欠 2 期以上＋月結本月該付）', `${result.chase.length} 位`)}</div>`,
            `<div class="metric">${metric('欠款合計', `${money(result.chase_total)} 元`)}</div>`,
            `<button type="button" class="metric ac-metric-toggle${onlyNotes ? ' is-on' : ''}" data-role="only-notes"
               aria-pressed="${onlyNotes}" ${warn ? `title="${onlyNotes ? '再點一次顯示全部' : '點一下只顯示這幾位'}"` : 'disabled'}>
               ${metric('需要先確認（有注意事項）', `${warn} 位`)}${warn && !onlyNotes ? '<div class="ac-metric-cta">點一下只看這幾位</div>' : ''}</button>`,
        ].join('');
        const hint = $('filter-hint');
        hint.hidden = !onlyNotes;
        hint.innerHTML = onlyNotes ? `目前只顯示<b>需確認的 ${warn} 位</b>，再點一次「需要先確認」的格子顯示全部。` : '';
        drawList();
    });
    const renderList = () => keepPlace(() => drawList());

    const itemHtml = (c: Debtor, i: DebtItem): string => {
        if (i.manual) {
            const label = `${esc(i.period)} ${money(i.owed)}${i.manual.reason ? `（${esc(i.manual.reason)}）` : ''}`;
            return `<span class="ac-manual"><span class="ac-tag">手動</span>${label}
              <button type="button" class="ac-link" data-editdebt="${esc(i.manual.id)}" data-cust="${esc(custId(c))}">修改</button>
              <button type="button" class="ac-link" data-deldebt="${esc(i.manual.id)}">移除</button></span>`;
        }
        return i.partial
            ? `<span class="ac-partial">${esc(i.period)} ${money(i.owed)}（只付一部分：帳單 ${money(i.amt)}，已收 ${money(i.paid)}）</span>`
            : `${esc(i.period)} ${money(i.owed)}`;
    };

    const MONTHLY_WHY = {memo: '備註有「月」，自動認成月結', lower_only: '只有下期帳單，自動視為月結'} as const;
    const monthlyTag = (c: Debtor): string => (c.monthly
        ? `<span class="ac-tag-monthly" title="${c.monthly_auto_reason ? MONTHLY_WHY[c.monthly_auto_reason] : '手動設為月結'}；同月上下期算 1 期">月結</span>` : '');
    const pendingInfo = (c: Debtor): string => {
        const nowY = new Date().getFullYear();
        const byMonth = new Map<string, number>();
        for (const i of c.pending) byMonth.set(i.month_key, (byMonth.get(i.month_key) ?? 0) + i.owed);
        return [...byMonth].map(([k, amt]) => {
            const m = `${+k.slice(0, 4) === nowY ? '' : `${+k.slice(0, 4)}年`}${+k.slice(5)}月`;
            return `<span class="ac-pending" title="月結客人這個月還沒結完，不算欠款、不催款">${m}未到期 ${money(amt)}</span>`;
        }).join('');
    };
    const periodsInfo = (c: Debtor): string => (c.periods ? `欠 ${c.periods} 期` : '只有手動欠款');

    /** 分組標題列：整條可點來收合／展開，收起時仍看得到人數與金額。 */
    const groupHead = (key: SectionKey, list: Debtor[]): string => {
        const total = list.reduce((t, c) => t + c.total, 0);
        const label = key === 'overdue' ? '超過2個月未付款' : GROUP_LABEL[key];
        const note = key === 'one' ? '不算進上面的欠款合計' : key === 'overdue' ? '與下面各組重複列出，不另外加總' : '';
        const folded = folds[key];
        const cls = key === 'overdue' ? ' is-overdue' : key === 'one' ? ' is-light' : '';
        return `<div class="ac-group${cls}" data-sec="${key}"><button type="button" class="ac-fold-btn" data-fold="${key}" aria-expanded="${!folded}"
            title="${folded ? '點一下展開' : '點一下收起'}"><span class="ac-fold-icon" aria-hidden="true">${folded ? '▸' : '▾'}</span>
            <span class="ac-fold-title">${esc(label)}：${list.length} 位，合計 ${money(total)} 元</span>${note ? `<span class="ac-group-note">${note}</span>` : ''}</button></div>`;
    };

    const msgBody = (c: Debtor): string => {
        const who = esc(custId(c));
        if (editing.has(custId(c))) {
            return `<textarea class="app-form-input ac-msg-edit" rows="${Math.min(16, c.message.split('\n').length + 2)}" data-msg-input="${who}">\n${esc(editing.get(custId(c)))}</textarea>
              <div class="ac-msg-edit-bar"><span class="muted">只改訊息文字，不影響欠款金額；儲存時會自動重算訊息裡的「合計」。</span>
                <span class="ac-btns"><button type="button" class="btn btn-secondary btn-xs" data-msg="cancel" data-cust="${who}">取消</button>
                <button type="button" class="btn btn-primary btn-xs" data-msg="save" data-cust="${who}">儲存</button></span></div>`;
        }
        const stale = c.edit?.stale
            ? `<div class="ac-stale">⚠ 欠款已變動，請檢查
                <details><summary>看目前自動產生的版本</summary><pre class="ac-msg-text ac-msg-auto">${esc(c.auto_message)}</pre></details></div>` : '';
        const sum = c.edit ? sumMessageLines(c.message) : null;
        const mismatch = sum !== null && sum !== c.total
            ? `<div class="ac-stale">⚠ 訊息合計 ${money(sum)} 元，和欠款合計 ${money(c.total)} 元不同，請檢查</div>` : '';
        return `${stale}${mismatch}<pre class="ac-msg-text">${esc(c.message)}</pre>`;
    };
    /**
     * 訊息裡看不到的欠款明細：欠 1 期的（沒有訊息）、改過或正在改訊息的列出每一期；
     * 其餘訊息已經寫了各期金額，只列手動加的欠款（修改／移除的入口）。
     */
    const debtLines = (c: Debtor): string => {
        const all = c.group === 'one' || !!c.edit || editing.has(custId(c));
        const lines = all ? c.lines : c.lines.filter((i) => i.manual);
        return lines.length ? `<div class="ac-lines">${lines.map((i) => `<div>${itemHtml(c, i)}</div>`).join('')}</div>` : '';
    };
    const editedInfo = (c: Debtor): string => (c.edit
        ? `<div class="ac-edited"><span class="ac-tag-edited">已手動修改</span>
           <button type="button" class="ac-link" data-msg="revert" data-cust="${esc(custId(c))}">還原成自動產生</button></div>` : '');

    /** 一般說明（已付清期別的備註、多收）：灰色小字，不算需確認。 */
    const infoHtml = (c: Debtor): string => c.info.map((n) => `<div class="ac-info">${esc(n)}</div>`).join('');

    /** 超過 2 個月未付款才有：店名旁的紅字；在「超過2個月」那組另寫最早欠款月份。 */
    const overdueTag = (c: Debtor, withMonth: boolean): string => {
        const o = overdue.get(custId(c));
        if (!o) return '';
        const oldest = esc(monthLabel(o.oldest_key));
        return `<span class="ac-late" title="最早欠款：${oldest}">${withMonth ? `最早 ${oldest}，` : ''}欠 ${o.months} 個月</span>`;
    };

    const buttons = (c: Debtor): string => {
        const who = esc(custId(c));
        const btn = (data: string, label: string, primary = false): string =>
            `<button type="button" class="btn ${primary ? 'btn-primary' : 'btn-secondary'} btn-xs" ${data}>${label}</button>`;
        return `<div class="ac-btns">${[
            ...(c.group === 'one' ? [] : [
                btn(`data-copy="${who}"`, '複製', true),
                btn(`data-msg="edit" data-cust="${who}"${editing.has(custId(c)) ? ' disabled' : ''}`, '編輯'),
            ]),
            btn(`data-register="${esc(customerKey(c))}"`, '收款登記'),
            btn(`data-adddebt="${who}"`, '加一筆欠款'),
            btn(`data-monthly="${who}"`, c.monthly ? '取消月結' : '設為月結'),
            btn(`data-settle="${who}"`, '已結清'),
        ].join('')}</div>`;
    };

    /** 一位客人的字卡；欠 1 期的（不催款）是小張，沒有訊息、複製與編輯。 */
    const cardHtml = (c: Debtor, sec: SectionKey): string => {
        const small = c.group === 'one';
        const cls = [small ? 'is-small' : '', !small && copied.has(custId(c)) ? 'is-done' : '', overdue.has(custId(c)) ? 'is-overdue' : '']
            .filter(Boolean).join(' ');
        return `<div class="ac-card ${cls}" data-sec="${sec}" data-card="${esc(custId(c))}">
            <div class="ac-card-head"><b class="ac-card-name">${esc(c.code)} ${esc(c.name)}</b>${overdueTag(c, sec === 'overdue')}${monthlyTag(c)}${c.notes.length ? '<span class="ac-warn-tag">注意</span>' : ''}</div>
            <div class="ac-card-sum"><span>${periodsInfo(c)}</span><span>合計 <b>${money(c.total)}</b> 元</span>${pendingInfo(c)}</div>
            ${small ? debtLines(c) : ''}${buttons(c)}
            ${c.notes.map((n) => `<div class="ac-note">⚠ ${esc(n)}</div>`).join('')}${infoHtml(c)}
            ${small ? '' : `${editedInfo(c)}${debtLines(c)}${msgBody(c)}`}</div>`;
    };

    const drawList = () => {
        const list = filterCustomers(result.customers, search.value, onlyNotes);
        const shown = new Set(list);
        const sections: Array<[SectionKey, Debtor[]]> = [
            ['overdue', [...overdue.values()].map((o) => o.debtor).filter((c) => shown.has(c))], // 保留欠最久在前的順序
            ...GROUPS.map((g): [SectionKey, Debtor[]] => [g.key, list.filter((c) => c.group === g.key)]),
        ];
        cards.innerHTML = sections.filter(([, part]) => part.length)
            .map(([key, part]) => groupHead(key, part) + (folds[key] ? '' : part.map((c) => cardHtml(c, key)).join(''))).join('')
            || `<div class="ac-empty">${result.months.length
                ? (onlyNotes ? '需確認的客人裡沒有符合搜尋的' : '沒有符合的欠款客人') : '還沒有資料'}</div>`;
    };

    render();
    return {panel, importFromBank: (files) => handleFiles(files, true)};
}

// ---------- 對話框

function openModal(title: string, bodyHtml: string, footerHtml: string, extraClass = ''): {
    dialog: HTMLElement;
    close: () => void;
} {
    const backdrop = document.createElement('div');
    backdrop.className = 'app-modal-backdrop';
    backdrop.setAttribute('role', 'presentation');
    backdrop.innerHTML = `
      <div class="app-modal ${extraClass}" role="dialog" aria-modal="true">
        <header class="app-modal-header"><h2 class="app-modal-title">${esc(title)}</h2></header>
        <div class="app-modal-body">${bodyHtml}</div>
        <footer class="app-modal-footer">${footerHtml}</footer>
      </div>`;
    document.body.appendChild(backdrop);
    return {dialog: backdrop.querySelector<HTMLElement>('.app-modal')!, close: () => backdrop.remove()};
}

function confirmDialog(title: string, message: string, okLabel: string): Promise<boolean> {
    const {dialog, close} = openModal(title, `<p>${esc(message)}</p>`,
        `<button type="button" class="btn btn-secondary" data-act="cancel">取消</button>
         <button type="button" class="btn btn-primary" data-act="ok">${esc(okLabel)}</button>`);
    return new Promise((done) => {
        dialog.addEventListener('click', (e) => {
            const act = (e.target as HTMLElement).closest<HTMLElement>('[data-act]')?.dataset.act;
            if (!act) return;
            close();
            done(act === 'ok');
        });
    });
}

/** 清除全部記錄：有已結清標記時多問一個「要不要一起清」（預設保留）。 */
function clearDialog(hasMarks: boolean): Promise<{clearMarks: boolean} | null> {
    const body = `<p>確定要清除這台電腦記住的所有月份嗎？清除後要重新放入各月的檔案才能再算欠款。</p>`
        + (hasMarks ? `<label class="ac-check"><input type="checkbox" data-role="also-marks">
            <span>一起清掉已結清標記、手動加的欠款、月結設定、改過的催款訊息（清掉後不能復原；沒勾則全部保留，之後放回檔案仍然有效）</span></label>` : '');
    const {dialog, close} = openModal('清除全部記錄', body,
        `<button type="button" class="btn btn-secondary" data-act="cancel">取消</button>
         <button type="button" class="btn btn-primary" data-act="ok">全部清除</button>`);
    return new Promise((done) => {
        dialog.addEventListener('click', (e) => {
            const act = (e.target as HTMLElement).closest<HTMLElement>('[data-act]')?.dataset.act;
            if (!act) return;
            const also = dialog.querySelector<HTMLInputElement>('[data-role="also-marks"]')?.checked ?? false;
            close();
            done(act === 'ok' ? {clearMarks: also} : null);
        });
    });
}

/** 「已結清」視窗：勾選要結清的期別（預設全勾）、選填原因。 */
function settleDialog(c: Debtor): Promise<{reason: string; picks: string[]; periods: string[]; all: boolean} | null> {
    const lineLabel = (i: DebtItem): string => `${i.period}${i.manual?.reason ? `（${i.manual.reason}）` : ''}`;
    const periods = c.lines.map((i, n) => `<label class="ac-settle-pick"><input type="checkbox" data-pick="${n}" checked>
        <span>${esc(lineLabel(i))} ${money(i.owed)} 元${i.manual ? '<span class="ac-tag">手動</span>' : ''}</span></label>`).join('');
    const body = `<p><b>${esc(c.code)} ${esc(c.name)}</b>　目前欠款 ${money(c.total)} 元</p>
      <div class="ac-settle-hint">勾選已經結清的期別（沒勾的照常算欠款、照常催）：</div>
      <div class="ac-settle-periods">${periods}</div>
      <label class="ac-field"><span>原因（選填）</span>
        <input class="app-form-input" type="text" data-role="reason" placeholder="例如：已補款、回饋金自扣" autocomplete="off"></label>
      <div class="ac-chips" data-role="chips"></div>
      <div class="ac-settle-note" data-role="settle-note"></div>
      <div class="ac-settle-warn">⚠ 按錯的話，請在 ${UNDO_SECONDS} 秒內按畫面上方的「復原」；提示消失後就不能改回來了。</div>`;
    const {dialog, close} = openModal('標記已結清', body,
        `<button type="button" class="btn btn-secondary" data-act="cancel">取消</button>
         <button type="button" class="btn btn-primary" data-act="ok">確定</button>`);
    const reason = dialog.querySelector<HTMLInputElement>('[data-role="reason"]')!;
    const okBtn = dialog.querySelector<HTMLButtonElement>('[data-act="ok"]')!;
    const noteEl = dialog.querySelector<HTMLElement>('[data-role="settle-note"]')!;
    const checked = (): number[] => [...dialog.querySelectorAll<HTMLInputElement>('[data-pick]')].filter((x) => x.checked).map((x) => +x.dataset.pick!);
    const updatePicks = (): void => {
        const n = checked().length;
        okBtn.disabled = !n;
        noteEl.textContent = n
            ? `確定後，勾選的 ${n} 筆不再算欠款${n < c.lines.length ? `，其餘 ${c.lines.length - n} 筆照常催` : ''}。之後新的月份沒付仍會出現。`
            : '請至少勾選一期。';
    };
    dialog.addEventListener('change', (e) => {
        if ((e.target as HTMLElement).matches('[data-pick]')) updatePicks();
    });
    updatePicks();
    const chipBox = dialog.querySelector<HTMLElement>('[data-role="chips"]')!;
    let chips = loadReasonChips();
    let adding = false;
    const renderChips = (): void => {
        chipBox.innerHTML = chips.map((t) => `<span class="ac-chip">
            <button type="button" class="btn btn-secondary btn-xs ac-chip-main" data-chip="${esc(t)}">${esc(t)}</button><button type="button" class="ac-chip-x" data-chip-del="${esc(t)}" title="刪除這個按鈕" aria-label="刪除按鈕：${esc(t)}">×</button></span>`).join('')
            + (adding
                ? `<span class="ac-chip-add"><input class="app-form-input" type="text" data-role="chip-new" maxlength="20" placeholder="輸入新的原因" autocomplete="off">
                    <button type="button" class="btn btn-primary btn-xs" data-chip-ok>加入</button>
                    <button type="button" class="btn btn-secondary btn-xs" data-chip-cancel>取消</button></span>`
                : `<button type="button" class="btn btn-secondary btn-xs" data-chip-new>＋ 新增</button>`)
            + `<a href="#" class="ac-chip-reset" data-chip-reset>恢復預設</a>`;
        if (adding) chipBox.querySelector<HTMLInputElement>('[data-role="chip-new"]')!.focus();
    };
    const updateChips = (next: string[]): void => {
        chips = next;
        saveReasonChips(chips);
    };
    const commitNew = (): void => {
        const input = chipBox.querySelector<HTMLInputElement>('[data-role="chip-new"]');
        if (input) updateChips(addReasonChip(chips, input.value));
        adding = false;
        renderChips();
    };
    chipBox.addEventListener('keydown', (e) => {
        if (!(e.target as HTMLElement).matches('[data-role="chip-new"]')) return;
        if (e.key === 'Enter') {
            e.preventDefault();
            e.stopPropagation();
            commitNew();
        } else if (e.key === 'Escape') {
            e.preventDefault();
            e.stopPropagation();
            adding = false;
            renderChips();
        }
    });
    renderChips();
    return new Promise((done) => {
        dialog.addEventListener('click', (e) => {
            const t = e.target as HTMLElement;
            const del = t.closest<HTMLElement>('[data-chip-del]');
            if (del) {
                updateChips(removeReasonChip(chips, del.dataset.chipDel!));
                renderChips();
                return;
            }
            if (t.closest('[data-chip-new]')) {
                adding = true;
                renderChips();
                return;
            }
            if (t.closest('[data-chip-ok]')) {
                commitNew();
                return;
            }
            if (t.closest('[data-chip-cancel]')) {
                adding = false;
                renderChips();
                return;
            }
            if (t.closest('[data-chip-reset]')) {
                e.preventDefault();
                updateChips(defaultReasonChips());
                renderChips();
                return;
            }
            const chip = t.closest<HTMLElement>('[data-chip]');
            if (chip) {
                reason.value = chip.dataset.chip!;
                return;
            }
            const act = (e.target as HTMLElement).closest<HTMLElement>('[data-act]')?.dataset.act;
            if (!act) return;
            const sel = checked();
            if (act === 'ok' && !sel.length) return;
            const lines = sel.map((n) => c.lines[n]);
            const ans = {reason: reason.value.trim(), picks: lines.flatMap((i) => linePicks(c, i)),
                periods: lines.map(lineLabel), all: sel.length === c.lines.length};
            close();
            done(act === 'ok' ? ans : null);
        });
    });
}

const periodText = (key: string, half: '上' | '下'): string => `${monthLabel(key)}${half}期`;

/**
 * 「加一筆欠款」／修改視窗：期別（記住的月份＋上下期，或輸入更早的年月）、金額（正整數）、原因（選填）。
 * 月結客人只選月份（記成下期；修改時沿用原本的上下期）。
 */
function debtDialog(c: Debtor, history: History, editing?: ManualDebt): Promise<ManualDebtInput | null> {
    const OTHER = '__other';
    const monthKeys = [...new Set([...Object.keys(history.months), ...(editing ? [editing.month_key] : [])])].sort().reverse();
    const halfOf = (k: string): '上' | '下' => (editing?.month_key === k ? editing.half : '下');
    const opts = c.monthly
        ? monthKeys.map((k) => `<option value="${k}|${halfOf(k)}">${esc(monthLabel(k))}</option>`)
        : monthKeys.flatMap((k) => (['上', '下'] as const).map((h) =>
            `<option value="${k}|${h}">${esc(periodText(k, h))}</option>`));
    const cur = editing ? `${editing.month_key}|${editing.half}` : '';
    const body = `<p><b>${esc(c.code)} ${esc(c.name)}</b>　目前欠款 ${money(c.total)} 元</p>
      <label class="ac-field"><span>期別</span>
        <select class="app-form-input" data-role="period">
          <option value="">請選擇期別…</option>${opts}<option value="${OTHER}">其他月份（自己輸入年月）…</option></select></label>
      <div class="ac-field-row" data-role="other" hidden>
        <label class="ac-field"><span>年月</span><input class="app-form-input" type="month" data-role="month"></label>
        <label class="ac-field"${c.monthly ? ' hidden' : ''}><span>上／下期</span>
          <select class="app-form-input" data-role="half"><option value="上">上期</option><option value="下">下期</option></select></label>
      </div>
      <label class="ac-field"><span>金額（元，正整數）</span>
        <input class="app-form-input" type="number" min="1" step="1" inputmode="numeric" data-role="amount" placeholder="例如：64" autocomplete="off"></label>
      <label class="ac-field"><span>原因（選填）</span>
        <input class="app-form-input" type="text" data-role="reason" placeholder="例如：少付" autocomplete="off"></label>
      <div class="ac-settle-note">加入後會算進這位客人的欠款合計；有催款訊息的，訊息與下載的檔案也會多一行。</div>
      <div class="ac-error" data-role="error" hidden></div>`;
    const {dialog, close} = openModal(editing ? '修改手動欠款' : '加一筆欠款', body,
        `<button type="button" class="btn btn-secondary" data-act="cancel">取消</button>
         <button type="button" class="btn btn-primary" data-act="ok">${editing ? '儲存' : '加入'}</button>`);
    const q = <T extends HTMLElement>(r: string): T => dialog.querySelector<T>(`[data-role="${r}"]`)!;
    const period = q<HTMLSelectElement>('period');
    const other = q('other');
    const month = q<HTMLInputElement>('month');
    const half = q<HTMLSelectElement>('half');
    const amount = q<HTMLInputElement>('amount');
    const reason = q<HTMLInputElement>('reason');
    const error = q('error');
    if (editing) {
        if (cur && [...period.options].some((o) => o.value === cur)) period.value = cur;
        amount.value = String(editing.amount);
        reason.value = editing.reason;
    }
    period.addEventListener('change', () => {
        other.hidden = period.value !== OTHER;
    });
    return new Promise((done) => {
        dialog.addEventListener('click', (e) => {
            const act = (e.target as HTMLElement).closest<HTMLElement>('[data-act]')?.dataset.act;
            if (!act) return;
            if (act !== 'ok') {
                close();
                done(null);
                return;
            }
            const [mk, h] = period.value === OTHER ? [month.value, half.value] : period.value.split('|');
            const amt = amount.value.trim() === '' ? NaN : Number(amount.value);
            const err = validateManualDebt({month_key: mk ?? '', half: h ?? '', amount: amt});
            if (err) {
                error.textContent = err;
                error.hidden = false;
                return;
            }
            close();
            done({month_key: mk, half: h as '上' | '下', amount: amt, reason: reason.value.trim()});
        });
    });
}

/** 同月份有多份 → 讓使用者選；回傳 {月份: 選項} 或 null（取消）。 */
function askPick(conflicts: MonthConflict[], fromBank: boolean): Promise<Choices | null> {
    const optionHtml = (c: MonthConflict, ci: number, o: ConflictOption, oi: number, single: boolean): string => {
        const title = o.kind === 'old'
            ? `${single ? '保留原本的：' : ''}<span class="ac-fn">${esc(o.name)}</span><span class="ac-tag is-old">之前記住的</span>`
            : `${single ? '用新的取代：' : ''}<span class="ac-fn">${esc(o.name)}</span><span class="ac-tag">這次放的</span>`
            + (o.same_as_old ? '<span class="ac-tag is-old">內容和之前記住的一樣</span>' : '');
        const meta = `檔案修改時間 ${when(o.file_mtime)}${o.imported_at ? `　・　匯入時間 ${when(o.imported_at)}` : ''}`;
        return `<label class="ac-pick-opt"><input type="radio" name="ac-pick-${ci}" data-key="${esc(c.month_key)}" data-i="${oi}">
          <div><div>${title}</div><div class="ac-pick-meta">${meta}</div>
          <div class="ac-pick-sum">上期 ${o.upper} 位、下期 ${o.lower} 位客人，其中 ${o.paid} 筆有記到付款<br>
          只看這個月：<b>${o.debtors} 位</b>客人欠款，合計 <b>${money(o.owed_total)} 元</b></div></div></label>`;
    };
    const body = `<p class="ac-pick-intro">同一個月的不同份檔案，可能是用不同批的銀行資料對帳出來的，記到的付款不一樣。用錯份可能會催到已經付款的客人，所以請你自己選。<b>選好之前，這次放的檔案都還不會算進去。</b></p>`
        + conflicts.map((c, ci) => {
            const news = c.options.filter((o) => o.kind === 'new');
            const old = c.options.find((o) => o.kind === 'old');
            const single = news.length === 1;
            const intro = single
                ? `${esc(c.label)} 之前已經記住「${esc(old?.name)}」，這次又放了新的一份。要用新的取代，還是保留原本的？`
                : `這次放了 ${news.length} 份 ${esc(c.label)} 的檔案${old ? '，而且之前已經記住一份' : ''}，只能用其中一份。`;
            return `<section class="ac-pick-month"><h3>${esc(c.label)}</h3><p>${intro}</p>
              ${c.options.map((o, oi) => optionHtml(c, ci, o, oi, single)).join('')}</section>`;
        }).join('');
    const title = conflicts.some((c) => c.options.filter((o) => o.kind === 'new').length > 1)
        ? '同一個月有好幾份檔案，請選一份'
        : '這個月之前已經放過，要用哪一份？';
    const {dialog, close} = openModal(fromBank ? `帶進催款：${title}` : title, body,
        `<button type="button" class="btn btn-secondary" data-act="cancel">取消（這次都不匯入）</button>
         <button type="button" class="btn btn-primary" data-act="ok" disabled>用我選的開始計算</button>`, 'ac-pick-modal');
    const picked: Choices = {};
    const ok = dialog.querySelector<HTMLButtonElement>('[data-act="ok"]')!;
    dialog.addEventListener('change', (e) => {
        const r = e.target as HTMLInputElement;
        if (r.type !== 'radio') return;
        const c = conflicts.find((x) => x.month_key === r.dataset.key)!;
        picked[c.month_key] = c.options[+r.dataset.i!].value;
        dialog.querySelectorAll<HTMLInputElement>(`input[name="${r.name}"]`)
            .forEach((x) => x.closest('.ac-pick-opt')!.classList.toggle('is-on', x.checked));
        ok.disabled = Object.keys(picked).length < conflicts.length;
    });
    return new Promise((done) => {
        dialog.addEventListener('click', (e) => {
            const act = (e.target as HTMLElement).closest<HTMLElement>('[data-act]')?.dataset.act;
            if (!act) return;
            close();
            done(act === 'ok' ? picked : null);
        });
    });
}
