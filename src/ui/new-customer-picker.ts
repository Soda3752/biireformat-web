/**
 * 讀到帳單時，列出客戶排序裡沒有的新店家讓使用者勾選（帳單分頁、明細分頁共用）。
 *
 *  - 每家一個勾選框（預設不勾），有「全選」「全不勾」「加進順序」
 *  - 按「加進順序」：勾選的加進該份排序（帳單、明細客戶都預設加該線最後，可選排在同線誰後面），
 *    沒勾的記進「不加入順序」名單，下次讀到不再列出（可到設定頁對應分頁「恢復」）
 *  - 帳單分頁勾選的會同時加進明細客戶排序；明細分頁勾選的只加明細
 *  - 排序或名單在別處被改了（設定頁編輯、恢復）就重列，已勾的、選好的位置保留
 */

import {
    applyNewCustomers,
    applyNewCustomersFromBill,
    CUSTOMER_ORDER_CHANGED_EVENT,
    type CustomerOrderEntry,
    type CustomerOrderVariant,
    describeAddedCustomers,
    findNewCustomers,
    getCustomerOrderBill,
    getCustomerOrderOverview,
    ORDER_SKIP_CHANGED_EVENT,
} from '@/domain/customer-order-loader';
import {lineOf} from '@/domain/customer-order-position';
import {showToast} from '@/ui/toast';

export interface NewCustomerPickerOptions {
    variant: CustomerOrderVariant;
    /** 目前讀到的帳單客戶（明細分頁是下期＋整月兩份合起來）。 */
    getCustomers: () => ReadonlyArray<{code: string; name: string}>;
    /** 按「加進順序」存完之後（例如明細分頁要重新比對）。 */
    onApplied?: () => void;
}

export interface NewCustomerPickerController {
    element: HTMLElement;
    /** 帳單換了就呼叫，重列一次。 */
    refresh(): void;
}

const LABEL: Record<CustomerOrderVariant, {order: string; pane: string; where: string}> = {
    bill: {order: '帳單客戶排序', pane: '設定 → 帳單客戶', where: '帳單和明細的客戶排序都會加，預設加在該線最後，也可以選排在哪家後面'},
    overview: {order: '明細客戶排序', pane: '設定 → 明細客戶', where: '預設加在該線最後，也可以選排在哪位客戶後面'},
};

export function createNewCustomerPicker(opts: NewCustomerPickerOptions): NewCustomerPickerController {
    const {variant} = opts;
    const label = LABEL[variant];
    const el = document.createElement('div');
    el.className = 'notice-banner';
    el.dataset.role = 'new-customers';
    el.style.marginBottom = 'var(--space-3)';
    el.hidden = true;

    let list: CustomerOrderEntry[] = [];

    /** 重列前記下目前的勾選與位置，重列後照舊。 */
    const snapshot = (): {checked: Set<string>; after: Map<string, string>} => {
        const checked = new Set<string>();
        const after = new Map<string, string>();
        for (const li of el.querySelectorAll<HTMLElement>('li[data-code]')) {
            const code = li.dataset.code ?? '';
            if (li.querySelector<HTMLInputElement>('input[type="checkbox"]')?.checked) checked.add(code);
            const sel = li.querySelector<HTMLSelectElement>('select');
            if (sel?.value) after.set(code, sel.value);
        }
        return {checked, after};
    };

    function render(): void {
        const prev = snapshot();
        list = findNewCustomers(variant, opts.getCustomers());
        el.hidden = list.length === 0;
        if (!list.length) {
            el.innerHTML = '';
            return;
        }
        const order = variant === 'overview' ? getCustomerOrderOverview() : getCustomerOrderBill();
        const rows = list.map((x) => {
            const name = `${x.code} ${x.name}`.trim();
            const select = positionSelectHtml(x, order, prev.after.get(x.code) ?? '');
            return `<li data-code="${escapeHtml(x.code)}" data-name="${escapeHtml(x.name)}"
                style="margin-bottom:var(--space-1);display:flex;flex-wrap:wrap;align-items:center;gap:var(--space-2)">
              <label style="display:inline-flex;align-items:center;gap:var(--space-1);cursor:pointer">
                <input type="checkbox" data-role="new-customer-pick"${prev.checked.has(x.code) ? ' checked' : ''} />
                ${escapeHtml(name)}
              </label>
              ${select}
            </li>`;
        }).join('');
        el.innerHTML = `
          <div style="font-weight:var(--font-weight-medium)">不在「${label.order}」裡的新店家（${list.length} 家）</div>
          <div style="margin:var(--space-1) 0 var(--space-2)">
            勾選要加進順序的店家，再按「加進順序」：勾選的${label.where}；<strong>沒勾的會記成「不加入順序」，以後讀到不再列出</strong>（要反悔可到「${label.pane}」恢復）。
            還沒按之前，這些店家輸出時排在最後。
          </div>
          <div style="display:flex;flex-wrap:wrap;gap:var(--space-2);margin-bottom:var(--space-2)">
            <button type="button" class="btn btn-secondary btn-sm" data-role="new-customer-all">全選</button>
            <button type="button" class="btn btn-secondary btn-sm" data-role="new-customer-none">全不勾</button>
            <span data-role="new-customer-count" style="align-self:center"></span>
          </div>
          <ul style="margin:0 0 var(--space-2);padding-left:0;list-style:none;max-height:18em;overflow:auto">${rows}</ul>
          <button type="button" class="btn btn-primary btn-sm" data-role="new-customer-apply">加進順序</button>`;
        refreshCount();
    }

    function checkboxes(): HTMLInputElement[] {
        return [...el.querySelectorAll<HTMLInputElement>('input[data-role="new-customer-pick"]')];
    }

    function refreshCount(): void {
        const n = checkboxes().filter((c) => c.checked).length;
        const countEl = el.querySelector<HTMLElement>('[data-role="new-customer-count"]');
        if (countEl) countEl.textContent = `已勾 ${n} 家，沒勾的 ${list.length - n} 家會記成不加入順序`;
    }

    function apply(): void {
        const picked: Array<{code: string; name: string; after: string}> = [];
        const rejected: CustomerOrderEntry[] = [];
        for (const li of el.querySelectorAll<HTMLElement>('li[data-code]')) {
            const item = {code: li.dataset.code ?? '', name: li.dataset.name ?? ''};
            if (li.querySelector<HTMLInputElement>('input[data-role="new-customer-pick"]')?.checked) {
                picked.push({...item, after: li.querySelector<HTMLSelectElement>('select')?.value ?? ''});
            } else {
                rejected.push(item);
            }
        }
        const result = variant === 'bill' ? applyNewCustomersFromBill(picked, rejected) : null;
        const added = result ? result.bill : applyNewCustomers(variant, picked, rejected);
        const parts: string[] = [];
        if (added.length) parts.push(`已加進${label.order}：${describeAddedCustomers(added)}，可到「${label.pane}」拖曳調整位置`);
        if (result && added.length) parts.push(describeOverviewResult(result.overview, added.length));
        if (rejected.length) parts.push(`${rejected.length} 家記成不加入順序，以後不再列出（可到「${label.pane}」恢復）`);
        showToast({
            variant: 'success',
            title: !added.length ? '已記成不加入順序'
                : result ? `帳單新增 ${added.length} 家、明細新增 ${result.overview?.length ?? 0} 家`
                : `${label.order}新增 ${added.length} 家`,
            message: parts.join('；'),
            duration: 10000,
        });
        render();
        opts.onApplied?.();
    }

    el.addEventListener('change', (e) => {
        if ((e.target as HTMLElement).matches('input[data-role="new-customer-pick"]')) refreshCount();
    });
    el.addEventListener('click', (e) => {
        const btn = (e.target as HTMLElement).closest<HTMLButtonElement>('button[data-role^="new-customer-"]');
        if (!btn) return;
        if (btn.dataset.role === 'new-customer-apply') {
            apply();
            return;
        }
        const on = btn.dataset.role === 'new-customer-all';
        for (const c of checkboxes()) c.checked = on;
        refreshCount();
    });

    const onChanged = (e: Event): void => {
        if ((e as CustomEvent<{variant?: CustomerOrderVariant}>).detail?.variant !== variant) return;
        render();
    };
    window.addEventListener(CUSTOMER_ORDER_CHANGED_EVENT, onChanged);
    window.addEventListener(ORDER_SKIP_CHANGED_EVENT, onChanged);

    return {element: el, refresh: render};
}

/** 帳單頁加完後，說明明細客戶排序實際加了幾家（null＝明細排序還沒建立）。 */
function describeOverviewResult(overview: ReadonlyArray<CustomerOrderEntry> | null, pickedCount: number): string {
    if (overview === null) return '明細客戶排序還沒建立，所以只加了帳單';
    const existing = pickedCount - overview.length;
    if (overview.length === 0) return '明細客戶排序本來就有這些店家，沒有再加';
    return `明細客戶排序也加了 ${overview.length} 家${existing > 0 ? `（另外 ${existing} 家明細本來就有）` : ''}`;
}

/** 新店家的位置選單（帳單、明細共用）：預設「放第 N 線最後」，或排在同一線某位客戶後面。 */
function positionSelectHtml(x: CustomerOrderEntry, order: ReadonlyArray<CustomerOrderEntry>, selected: string): string {
    const line = lineOf(x.code);
    const options = order.filter((e) => lineOf(e.code) === line)
        .map((e) => `<option value="${escapeHtml(e.code)}"${e.code === selected ? ' selected' : ''}>排在 ${escapeHtml(`${e.code} ${e.name}`)} 後面</option>`)
        .join('');
    return `<select data-role="new-customer-after" aria-label="${escapeHtml(`${x.code} ${x.name} 排在哪`)}">
        <option value="">放第 ${escapeHtml(String(line))} 線最後</option>${options}
      </select>`;
}

function escapeHtml(value: string): string {
    return value
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}
