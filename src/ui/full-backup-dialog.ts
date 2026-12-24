/**
 * 「完整備份」對話框：填電腦名稱、看各類資料筆數，按下後下載 JSON 檔。不寫入瀏覽器任何資料。
 */

import {saveAs} from 'file-saver';

import {buildFullBackup, collectBackupData, fullBackupFilename, summarizeBackup} from '@/infra/full-backup';
import {icon} from '@/ui/icons';
import {showToast} from '@/ui/toast';

const showError = (err: unknown): void => {
    console.error('[full-backup] failed', err);
    showToast({
        variant: 'error',
        title: '完整備份失敗',
        message: err instanceof Error ? err.message : String(err),
    });
};

export function openFullBackupDialog(): void {
    let rows: ReturnType<typeof summarizeBackup>;
    try {
        rows = summarizeBackup(collectBackupData());
    } catch (err) {
        showError(err);
        return;
    }

    const backdrop = document.createElement('div');
    backdrop.className = 'app-modal-backdrop';
    backdrop.setAttribute('role', 'presentation');

    const listHtml = rows
        .map((r) => `
          <li class="settings-import-row">
            <span class="settings-import-row-label">${r.label}</span>
            <span class="${r.count || r.unreadable ? 'settings-import-row-count' : 'settings-import-row-empty'}">${
                r.unreadable ? '有資料，算不出筆數（會原樣備份）' : `${r.count} ${r.unit}`
            }</span>
          </li>`)
        .join('');

    backdrop.innerHTML = `
      <div class="app-modal" role="dialog" aria-modal="true" aria-labelledby="full-backup-title">
        <header class="app-modal-header">
          <h2 id="full-backup-title" class="app-modal-title">完整備份</h2>
          <button type="button" class="app-modal-close" aria-label="關閉" data-role="close">${icon('close', 16)}</button>
        </header>
        <form class="app-modal-body" id="full-backup-form" novalidate>
          <p class="settings-import-warning full-backup-warning">
            檔案含<strong>客戶與帳務資料</strong>，請自己保管，不要傳到群組或公開的地方。
          </p>
          <label class="app-form-row">
            <span class="app-form-label">這台電腦的名稱</span>
            <input class="app-form-input" type="text" maxlength="40" autocomplete="off" placeholder="例如：辦公室桌機" data-role="name" />
          </label>
          <div class="app-form-label">這台電腦裡的資料</div>
          <ul class="settings-import-list full-backup-list">${listHtml}</ul>
        </form>
        <footer class="app-modal-footer">
          <button type="button" class="btn btn-secondary" data-role="cancel">取消</button>
          <button type="submit" form="full-backup-form" class="btn btn-primary" data-role="download" disabled>下載備份檔</button>
        </footer>
      </div>`;
    const previouslyFocused = document.activeElement as HTMLElement | null;
    document.body.appendChild(backdrop);

    const form = backdrop.querySelector<HTMLFormElement>('form')!;
    const nameInput = backdrop.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const downloadBtn = backdrop.querySelector<HTMLButtonElement>('[data-role="download"]')!;

    const close = () => {
        backdrop.remove();
        document.removeEventListener('keydown', onKey);
        previouslyFocused?.focus?.();
    };
    const onKey = (e: KeyboardEvent) => {
        if (e.key === 'Escape') {
            e.preventDefault();
            close();
        }
    };
    document.addEventListener('keydown', onKey);
    backdrop.addEventListener('click', (e) => {
        if (e.target === backdrop) close();
    });
    backdrop.querySelector('[data-role="close"]')!.addEventListener('click', close);
    backdrop.querySelector('[data-role="cancel"]')!.addEventListener('click', close);
    nameInput.addEventListener('input', () => {
        downloadBtn.disabled = !nameInput.value.trim();
    });

    form.addEventListener('submit', (e) => {
        e.preventDefault();
        const computerName = nameInput.value.trim();
        if (!computerName) return;
        try {
            const now = new Date();
            // 按下時重讀一次，另一個分頁剛存的資料也會包含
            const payload = buildFullBackup(collectBackupData(), {computerName, appVersion: __APP_VERSION__, now});
            const blob = new Blob([JSON.stringify(payload, null, 2)], {type: 'application/json;charset=utf-8'});
            saveAs(blob, fullBackupFilename(computerName, now));
            close();
        } catch (err) {
            showError(err);
        }
    });

    queueMicrotask(() => nameInput.focus());
}
