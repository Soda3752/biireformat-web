/**
 * 帳單分頁（P2.15）。
 *
 * 對應桌面版 `billReformat/BillReformatTab.kt`：
 *  1) DropZone：帳單 .xlsx
 *  2) 客戶排序：改由「設定 → 客戶排序」管理（不再每次上傳 .xlsx）
 *  3) 統計區：依線別、半月結、月結、現金各列計，點格子只下載那一份
 *  4) 開始處理按鈕：一次輸出全部，多檔包成 ZIP 後下載；單檔直接下載
 *     （整月檔＝下半月各線＋月結＋現金；半月檔＝各線＋現金）
 *  5) 代送費區塊：用同一份帳單，勾選線別後下載代送費 Excel
 */

import {saveAs} from 'file-saver';
import JSZip from 'jszip';

import {createDropZone, type DropZoneController} from '@/ui/drop-zone';
import {showToast} from '@/ui/toast';

import {processBillFile} from '@/domain/process-bill';
import {getCustomerOrderBill} from '@/domain/customer-order-loader';
import {createNewCustomerPicker} from '@/ui/new-customer-picker';
import {localSettings} from '@/infra/local-settings-store';
import {type BillTarget, buildBillFiles, getBillZipName} from '@/writers/bill-output';
import {getHalfDates, isWholeMonthBill, shiftDates, usesDateShift} from '@/domain/bill-range';
import {createDeliverySection} from '@/tabs/bill-delivery-section';
import {getCashCustomer, getHalfMonthlyCustomer, getMonthlyCustomer,} from '@/writers/sheet-extension';

import type {Bill} from '@/domain/models/bill';
import {type TabDefinition, settingsJumpButtonHtml} from '@/ui/tabs';

/** 第8線日期校正打開時往後推的天數：前一天的單列在今天那一格。 */
const LINE8_SHIFT_DAYS = 1;

interface State {
  bill: Bill | null;
  billFileName: string | null;
  isProcessing: boolean;
  /** 第8線日期往後一天；每次換檔回到預設打開。 */
  shiftLine8: boolean;
}

export function renderBillReformatPanel(tab: TabDefinition): HTMLElement {
  const panel = document.createElement('section');
  panel.className = 'tab-panel';
  panel.dataset.tabId = 'bill';
  panel.setAttribute('role', 'tabpanel');

  panel.innerHTML = `
    <div class="card">
      <header class="card-header">
        <h1 class="card-title">帳單產生工具</h1>
        <p class="card-subtitle">上傳帳單 .xlsx，依設定頁的「客戶排序」輸出</p>
        ${settingsJumpButtonHtml('cargo', '帳單排序')}
      </header>

      <div class="notice-banner" data-role="customer-order-banner" hidden></div>

      <div class="card-section">
        <div class="card-section-label">檔案上傳</div>
        <div id="bill-dropzones"></div>
        <div id="bill-new-customers" style="margin-top:var(--space-3)"></div>
      </div>

      <div class="card-section" id="bill-stats-section" hidden>
        <div class="card-section-label">統計</div>
        <p class="metric-grid-hint">點任一格，只下載那一份</p>
        <div class="metric-grid" id="bill-stats"></div>
      </div>

      <div class="action-bar">
        <div class="date-shift" id="bill-date-shift">
          <label class="date-shift-label">
            <input type="checkbox" id="bill-date-shift-toggle" checked aria-describedby="bill-date-shift-hint" />
            第8線日期往後一天
          </label>
          <span class="date-shift-hint" id="bill-date-shift-hint"></span>
        </div>
        <div class="action-bar-actions">
          <button type="button" class="btn btn-primary btn-lg" id="bill-process" disabled>
            開始處理
          </button>
        </div>
      </div>

      <div id="bill-delivery"></div>
    </div>
  `;

  const state: State = {
    bill: null,
    billFileName: null,
    isProcessing: false,
    shiftLine8: true,
  };

    const banner = panel.querySelector<HTMLElement>('[data-role="customer-order-banner"]')!;
  const dropzonesHost = panel.querySelector<HTMLElement>('#bill-dropzones')!;
  const statsSection = panel.querySelector<HTMLElement>('#bill-stats-section')!;
  const statsHost = panel.querySelector<HTMLElement>('#bill-stats')!;
  const processBtn = panel.querySelector<HTMLButtonElement>('#bill-process')!;
  const dateShiftHost = panel.querySelector<HTMLElement>('#bill-date-shift')!;
  const dateShiftToggle = panel.querySelector<HTMLInputElement>('#bill-date-shift-toggle')!;
  const dateShiftHint = panel.querySelector<HTMLElement>('#bill-date-shift-hint')!;

    /* ------ DropZone ------ */
  let billDz: DropZoneController;

  billDz = createDropZone({
    title: '選擇帳單 Excel 檔案',
    hint: '拖曳或點擊上傳 .xlsx',
    accept: '.xlsx',
    onFile: async (file) => {
      try {
        const bill = await processBillFile(file);
        state.bill = bill;
        state.billFileName = file.name;
        resetDateShift();
        billDz.setStatus('loaded', `${file.name}（${bill.customerModels.length} 位客戶）`);
        newCustomers.refresh();
        renderStats();
        delivery.refresh();
        refreshDateShiftHint();
        refreshButton();
      } catch (err) {
        state.bill = null;
        state.billFileName = null;
        resetDateShift();
        newCustomers.refresh();
        billDz.setStatus('error', err instanceof Error ? err.message : '解析失敗');
        renderStats();
        delivery.refresh();
        refreshDateShiftHint();
        refreshButton();
        throw err;
      }
    },
  });

  dropzonesHost.appendChild(billDz.element);

  /* ------ 新店家：勾選要加進帳單客戶排序的 ------ */
  const newCustomers = createNewCustomerPicker({
    variant: 'bill',
    getCustomers: () => state.bill?.customerModels ?? [],
  });
  panel.querySelector<HTMLElement>('#bill-new-customers')!.appendChild(newCustomers.element);

  /* ------ 代送費 ------ */
  const delivery = createDeliverySection({
    getBill: () => state.bill,
    isBusy: () => state.isProcessing,
    runExclusive,
  });
  panel.querySelector<HTMLElement>('#bill-delivery')!.appendChild(delivery.element);

  /* ------ Date shift ------ */
  dateShiftToggle.addEventListener('change', () => {
    state.shiftLine8 = dateShiftToggle.checked;
    refreshDateShiftHint();
  });

  /* ------ Process ------ */
  processBtn.addEventListener('click', () => void download({kind: 'all'}));

  async function download(target: BillTarget): Promise<void> {
    const bill = state.bill;
    if (!bill) return;
    await runExclusive(async () => {
      const orderList = getCustomerOrderBill().map((e) => e.code);
      const files = await buildBillFiles(bill, orderList, state.shiftLine8 ? LINE8_SHIFT_DAYS : 0, target);

      if (files.length === 0) {
        showToast({
          variant: 'warning',
          title: '沒有產出檔案',
          message: emptyMessage(bill, target),
        });
        return;
      }

      let blob = files[0].blob;
      let name = files[0].filename;
      if (files.length > 1) {
        const zip = new JSZip();
        for (const f of files) zip.file(f.filename, f.blob);
        blob = await zip.generateAsync({type: 'blob'});
        name = getBillZipName(bill, target);
      }
      saveAs(blob, name);
      showToast({
        variant: 'success',
        title: '處理完成',
        message: files.length > 1 ? `已輸出 ${name}（含 ${files.length} 份檔案）` : `已輸出 ${name}`,
      });
    });
  }

  /** 沒有檔案可下載時，用白話說明原因。 */
  function emptyMessage(bill: Bill, target: BillTarget): string {
    if (target.kind === 'line' && !isWholeMonthBill(bill)) {
      return `${target.line}沒有半月結或現金的客戶；月結要上傳整個月的檔案才會輸出`;
    }
    const what = {all: '帳單', half: '半月結', monthly: '月結', cash: '現金', line: ''}[target.kind];
    return `這段日期裡沒有${target.kind === 'line' ? target.line : what}的資料可以下載`;
  }

  /** 同一時間只處理一件事：處理中所有下載按鈕都停用，避免重複點。 */
  async function runExclusive(task: () => Promise<void>): Promise<void> {
    if (state.isProcessing) return;
    const trigger = document.activeElement as HTMLElement | null;
    state.isProcessing = true;
    refreshButton();
    try {
      await new Promise((resolve) => setTimeout(resolve)); // 先讓畫面顯示「處理中」
      await task();
    } catch (err) {
      console.error(err);
      showToast({
        variant: 'error',
        title: '處理失敗',
        message: err instanceof Error ? err.message : String(err),
      });
    } finally {
      state.isProcessing = false;
      refreshButton();
      // 按鈕停用時會失去焦點，用鍵盤操作的人才不用從頭 Tab
      if (document.activeElement === document.body) trigger?.focus();
    }
  }

  /* ------ Helpers ------ */

    function refreshBanner(): void {
        const has = localSettings.hasCustomerOrderBill();
        const count = getCustomerOrderBill().length;
        if (has && count > 0) {
            banner.hidden = true;
            banner.innerHTML = '';
            return;
        }
        banner.hidden = false;
        banner.innerHTML = has
            ? '帳單客戶排序為空。請到 <a href="#settings" class="notice-banner-link">設定 → 帳單客戶</a> 至少新增一筆，否則輸出將以「找不到排在最後」順序產生。'
            : '尚未建立帳單客戶排序。請到 <a href="#settings" class="notice-banner-link">設定 → 帳單客戶</a> 匯入或新增資料；目前仍可處理，但客戶順序會缺乏依據。';
    }

  function renderStats(): void {
    if (!state.bill) {
      statsSection.hidden = true;
      statsHost.innerHTML = '';
      return;
    }
    statsSection.hidden = false;

    const lines = state.bill.groupedCustomerByLine();
    const monthly = getMonthlyCustomer(state.bill.customerModels);
    const halfMonthly = getHalfMonthlyCustomer(state.bill.customerModels);
    const cash = getCashCustomer(state.bill.customerModels);

    const wholeMonth = isWholeMonthBill(state.bill);

    const items: Array<{label: string; count: number; target: BillTarget; blocked?: string}> = [];
    for (const [name, list] of [...lines].sort(([a], [b]) => a.localeCompare(b))) {
      items.push({label: name, count: list.length, target: {kind: 'line', line: name}});
    }
    if (halfMonthly.length > 0) items.push({label: '半月結', count: halfMonthly.length, target: {kind: 'half'}});
    if (monthly.length > 0) {
      items.push({
        label: '月結',
        count: monthly.length,
        target: {kind: 'monthly'},
        blocked: wholeMonth ? undefined : '要上傳整個月（1 號到月底）的檔案才能下載',
      });
    }
    if (cash.length > 0) items.push({label: '現金', count: cash.length, target: {kind: 'cash'}});

    statsHost.innerHTML = '';
    for (const it of items) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'metric metric-button';
      btn.dataset.blocked = it.blocked ? 'true' : 'false';
      btn.disabled = Boolean(it.blocked) || state.isProcessing;
      btn.innerHTML = `
        <span class="metric-label">${escapeHtml(it.label)}</span>
        <span class="metric-value">${it.count} 間</span>
        <span class="metric-action">${escapeHtml(it.blocked ?? '點我下載')}</span>
      `;
      btn.addEventListener('click', () => void download(it.target));
      statsHost.appendChild(btn);
    }
  }

  function refreshButton(): void {
    const ready = state.bill !== null && !state.isProcessing;
    processBtn.disabled = !ready;
    processBtn.textContent = state.isProcessing ? '處理中…' : '開始處理';
    statsHost.querySelectorAll<HTMLButtonElement>('.metric-button').forEach((btn) => {
      btn.disabled = state.isProcessing || btn.dataset.blocked === 'true';
    });
    delivery.refreshBusy();
  }

  function resetDateShift(): void {
    state.shiftLine8 = true;
    dateShiftToggle.checked = true;
  }

  function refreshDateShiftHint(): void {
    const {bill} = state;
    // 上傳的檔沒有第8線就用不到校正：停用並說明
    const unusable = bill !== null && !bill.customerModels.some(usesDateShift);
    dateShiftHost.classList.toggle('is-disabled', unusable);
    dateShiftToggle.disabled = unusable;
    if (unusable) {
      dateShiftHint.textContent = '這份檔案沒有第8線客戶，用不到';
      return;
    }
    const days = state.shiftLine8 ? LINE8_SHIFT_DAYS : 0;
    const dates = bill ? shiftDates(getHalfDates(bill), days) : [];
    const fmt = (d: Date) => `${d.getMonth() + 1}/${d.getDate()}`;
    const example = state.shiftLine8 ? '例：11/30 的單會列在 12/1。' : '不校正，照單子上的日期。';
    const range = dates.length > 0 ? `第8線取用 ${fmt(dates[0])}～${fmt(dates[dates.length - 1])} 的單。` : '';
    dateShiftHint.textContent = `${example}${range}其他線和月結不受影響`;
  }

    // 使用者從設定頁回來時 refresh banner
    window.addEventListener('hashchange', () => {
        if (window.location.hash === tab.hash) refreshBanner();
    });

    refreshBanner();
  refreshDateShiftHint();

  return panel;
}

function escapeHtml(value: string): string {
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#39;');
}
