/**
 * 帳單分頁的「代送費」區塊：用同一份已上傳的帳單，勾選線別後下載代送費 Excel。
 *
 * - 預設只勾第7線（檔案沒有第7線就都不勾）；沒勾任何線不能下載。
 * - 整月檔只算 16～月底；半月檔照檔案內容計算。不受日期校正影響。
 * - 列出勾選線別裡「找不到」或「代送費欄位空白」的商品，點擊即可補填。
 */

import {saveAs} from 'file-saver';

import {filterBillByLines, isWholeMonthBill, toHalfBill} from '@/domain/bill-range';
import {findDeliveryFeeStatus} from '@/domain/sorting-list';
import {openUnsetDeliveryFeeDialog} from '@/tabs/unset-delivery-fee-dialog';
import {showToast} from '@/ui/toast';
import {DeliveryFeeWriter, getDeliveryCustomers} from '@/writers/delivery-fee-writer';

import type {Bill} from '@/domain/models/bill';

const DEFAULT_LINE = '第7線';

export interface DeliverySectionOptions {
    getBill: () => Bill | null;
    isBusy: () => boolean;
    /** 與帳單頁其他下載共用的「一次只處理一件」。 */
    runExclusive: (task: () => Promise<void>) => Promise<void>;
}

export interface DeliverySectionController {
    element: HTMLElement;
    /** 帳單換了：重列線別並回到預設勾選。 */
    refresh(): void;
    /** 處理中狀態變了：更新按鈕。 */
    refreshBusy(): void;
}

export function createDeliverySection(options: DeliverySectionOptions): DeliverySectionController {
    const root = document.createElement('section');
    root.className = 'bill-delivery';
    root.hidden = true;
    root.innerHTML = `
      <div class="card-section-label">代送費</div>
      <p class="bill-delivery-hint" data-role="hint"></p>
      <div class="bill-delivery-lines" role="group" aria-label="要算代送費的線別" data-role="lines"></div>
      <details class="analytics-unmatched" data-role="unset-fee" hidden>
        <summary><span data-role="unset-fee-summary"></span></summary>
        <ul class="analytics-unmatched-list" data-role="unset-fee-list"></ul>
      </details>
      <div class="bill-delivery-actions">
        <button type="button" class="btn btn-primary" data-role="download" disabled>下載代送費</button>
      </div>
    `;

    const hint = root.querySelector<HTMLElement>('[data-role="hint"]')!;
    const linesHost = root.querySelector<HTMLElement>('[data-role="lines"]')!;
    const unsetFeeHost = root.querySelector<HTMLDetailsElement>('[data-role="unset-fee"]')!;
    const unsetFeeSummary = root.querySelector<HTMLElement>('[data-role="unset-fee-summary"]')!;
    const unsetFeeList = root.querySelector<HTMLElement>('[data-role="unset-fee-list"]')!;
    const downloadBtn = root.querySelector<HTMLButtonElement>('[data-role="download"]')!;

    const selected = new Set<string>();
    /** 整月檔已切成 16～月底；半月檔就是原帳單。 */
    let deliveryBill: Bill | null = null;

    downloadBtn.addEventListener('click', () => {
        const bill = deliveryBill;
        if (!bill || selected.size === 0) return;
        const lines = [...selected];
        void options.runExclusive(async () => {
            const target = filterBillByLines(bill, lines);
            if (getDeliveryCustomers(target).length === 0) {
                showToast({
                    variant: 'warning',
                    title: '沒有產出檔案',
                    message: '勾選的線別在這段日期裡沒有要算代送費的客戶',
                });
                return;
            }
            const file = await new DeliveryFeeWriter(target).write();
            saveAs(file.blob, file.filename);
            showToast({variant: 'success', title: '處理完成', message: `已輸出 ${file.filename}`});
        });
    });

    function refresh(): void {
        const bill = options.getBill();
        selected.clear();
        linesHost.innerHTML = '';
        root.hidden = bill === null;
        deliveryBill = bill ? toHalfBill(bill) : null;

        if (bill) {
            hint.textContent = isWholeMonthBill(bill)
                ? '勾選要算代送費的線別。這份是整月檔，只算 16 號到月底。'
                : '勾選要算代送費的線別。';
            const lines = [...bill.groupedCustomerByLine().keys()].sort((a, b) => a.localeCompare(b));
            if (lines.includes(DEFAULT_LINE)) selected.add(DEFAULT_LINE);
            for (const line of lines) linesHost.appendChild(createLineOption(line));
        }
        renderUnsetFee();
        refreshBusy();
    }

    function createLineOption(line: string): HTMLElement {
        const label = document.createElement('label');
        label.className = 'bill-delivery-line';
        const input = document.createElement('input');
        input.type = 'checkbox';
        input.value = line;
        input.checked = selected.has(line);
        input.addEventListener('change', () => {
            if (input.checked) selected.add(line);
            else selected.delete(line);
            renderUnsetFee();
            refreshBusy();
        });
        label.append(input, line);
        return label;
    }

    /** 勾選線別裡不重複的商品，代送費找不到或空白的列出來；順序依帳單中首次出現。 */
    function renderUnsetFee(): void {
        const names = new Set<string>();
        if (deliveryBill) {
            for (const customer of filterBillByLines(deliveryBill, selected).customerModels) {
                for (const product of customer.productList) if (product.name) names.add(product.name);
            }
        }

        unsetFeeList.innerHTML = '';
        for (const name of names) {
            const status = findDeliveryFeeStatus(name);
            if (status.kind === 'filled') continue;
            const btn = document.createElement('button');
            btn.type = 'button';
            btn.className = 'analytics-unmatched-chip';
            btn.title = status.kind === 'missing' ? '未列於排序表' : '排序表中代送費欄位為空白';
            btn.textContent = name;
            btn.addEventListener('click', () => {
                void openUnsetDeliveryFeeDialog({productName: name, onSaved: renderUnsetFee});
            });
            const item = document.createElement('li');
            item.appendChild(btn);
            unsetFeeList.appendChild(item);
        }

        const count = unsetFeeList.children.length;
        unsetFeeHost.hidden = count === 0;
        unsetFeeHost.open = count > 0;
        unsetFeeSummary.textContent = `未填代送費商品（${count}）— 點擊任一項即可填入代送費（未填者輸出時將以 0 計）`;
    }

    function refreshBusy(): void {
        const busy = options.isBusy();
        downloadBtn.disabled = busy || !deliveryBill || selected.size === 0;
        downloadBtn.textContent = busy ? '處理中…' : '下載代送費';
    }

    return {element: root, refresh, refreshBusy};
}
