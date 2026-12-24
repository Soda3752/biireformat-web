/** 匯入現金店家名單前的確認視窗：列出這台與檔案差在哪裡。只有按下確認才會呼叫 onConfirm。 */

import type {CashListDiff} from '@/domain/cash-list-file';
import type {CashStore} from '@/domain/cash-store-list';
import {icon} from '@/ui/icons';

interface CashListImportDialogOptions {
    fileName: string;
    exportedAt: string;
    currentCount: number;
    incomingCount: number;
    diff: CashListDiff;
    onConfirm: () => void;
}

export function openCashListImportDialog(options: CashListImportDialogOptions): void {
    const {diff} = options;
    const previouslyFocused = document.activeElement as HTMLElement | null;
    const backdrop = document.createElement('div');
    backdrop.className = 'app-modal-backdrop';
    backdrop.setAttribute('role', 'presentation');

    const group = (title: string, list: CashStore[], note: (s: CashStore) => string = () => ''): string => `
      <div class="cash-import-group">
        <strong>${title} ${list.length} 家</strong>
        ${list.length === 0 ? '' : `<ul>${list.map((s) =>
            `<li>${escapeHtml(`${s.code} ${s.name}`.trim())}${note(s)}</li>`).join('')}</ul>`}
      </div>`;

    backdrop.innerHTML = `
      <div class="app-modal" role="dialog" aria-modal="true" aria-labelledby="cash-import-title">
        <header class="app-modal-header">
          <h2 id="cash-import-title" class="app-modal-title">要用檔案的名單取代這台的嗎？</h2>
          <button type="button" class="app-modal-close" aria-label="關閉" data-role="cancel">${icon('close', 16)}</button>
        </header>
        <div class="app-modal-body">
          <div class="metric-date-hint">${escapeHtml(options.fileName)}${exportedText(options.exportedAt)}</div>
          <div class="cash-import-counts">
            <div>這台現在<strong>${options.currentCount} 家</strong></div>
            <div>檔案裡<strong>${options.incomingCount} 家</strong></div>
          </div>
          ${group('會新增', diff.added, (s) => (s.needTax ? '（加 5%）' : ''))}
          ${group('會移出', diff.removed)}
          ${group('會改加稅', diff.taxChanged, (s) => (s.needTax ? '：不加稅 → 加 5%' : '：加 5% → 不加稅'))}
          ${diff.records === 0 ? '' : `<div class="metric-date-hint">另外有 ${diff.records} 家的店名、選過的紀錄或待確認狀態不同，也會換成檔案裡的</div>`}
          <div class="metric-date-hint">只會換現金店家名單，其他設定不會動。換完可以復原。</div>
        </div>
        <footer class="app-modal-footer">
          <button type="button" class="btn btn-secondary" data-role="cancel">取消，不要動</button>
          <button type="button" class="btn btn-primary" data-role="confirm">用檔案的名單取代</button>
        </footer>
      </div>`;

    const close = (): void => {
        backdrop.remove();
        document.removeEventListener('keydown', onKey);
        previouslyFocused?.focus?.();
    };
    const onKey = (e: KeyboardEvent): void => {
        if (e.key !== 'Escape') return;
        e.preventDefault();
        close();
    };
    document.addEventListener('keydown', onKey);
    backdrop.addEventListener('click', (e) => {
        const target = e.target as HTMLElement;
        if (target === backdrop || target.closest('[data-role="cancel"]')) close();
        else if (target.closest('[data-role="confirm"]')) {
            close();
            options.onConfirm();
        }
    });

    document.body.appendChild(backdrop);
    backdrop.querySelector<HTMLButtonElement>('.app-modal-footer [data-role="cancel"]')!.focus();
}

function exportedText(iso: string): string {
    const time = new Date(iso);
    if (Number.isNaN(time.getTime())) return '';
    const two = (n: number): string => String(n).padStart(2, '0');
    return `（${time.getFullYear()}/${time.getMonth() + 1}/${time.getDate()} ${two(time.getHours())}:${two(time.getMinutes())} 匯出）`;
}

function escapeHtml(value: string): string {
    return value
        .replaceAll('&', '&amp;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;')
        .replaceAll('"', '&quot;')
        .replaceAll("'", '&#39;');
}
