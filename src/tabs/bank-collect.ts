/**
 * 「對帳催款」分頁：上方切換「對帳」「催款」，一次只顯示一邊。
 * 兩邊的面板都只建立一次，切換只是顯示／隱藏，所以上傳的檔案、進度、搜尋、編輯中的內容都留著。
 * 對帳存檔成功、或在對帳放入以前對過帳的檔，都把同一份檔案交給催款原本的放檔案流程。
 */

import {filesToHandOff, type HandoffFrom, handoffMessage, type ImportOutcome, isQuiet, reconciledFiles, type StmtSavedHandler} from '@/domain/auto-collect/bank-handoff';
import {renderAutoCollectPanel} from '@/tabs/auto-collect';
import {renderBankNameFormatV2Panel} from '@/tabs/bank-name-format-v2';
import {BANK_COLLECT_VIEWS, type BankCollectView, hashOfView, viewOfHash} from '@/ui/tab-views';
import {rememberTabHash, type TabDefinition} from '@/ui/tabs';
import {showToast} from '@/ui/toast';

export function renderBankCollectPanel(tab: TabDefinition): HTMLElement {
    const panel = document.createElement('section');
    panel.className = 'tab-panel';
    panel.dataset.tabId = tab.id;
    panel.setAttribute('role', 'tabpanel');

    const nav = document.createElement('div');
    nav.className = 'settings-subnav bank-collect-switch';
    nav.setAttribute('role', 'tablist');
    nav.setAttribute('aria-label', '對帳與催款切換');
    panel.appendChild(nav);

    const goCollect = () => {
        if (panel.classList.contains('is-active')) select('collect');
        else window.location.hash = hashOfView('collect'); // 使用者已經切到別的分頁
    };

    const handOff = async (from: HandoffFrom, pick: () => File[]): Promise<void> => {
        let outcome: ImportOutcome;
        try {
            const list = pick();
            if (!list.length) return;
            outcome = await collect.importFromBank(list);
        } catch (err) {
            console.error('[bank-collect] hand off failed', err);
            outcome = {status: 'failed', reason: err instanceof Error ? err.message : String(err)};
        }
        if (isQuiet(outcome, from)) return;
        showToast({
            ...handoffMessage(outcome, from),
            duration: outcome.status === 'done' ? 12000 : 0,
            action: {label: '去看催款', onClick: goCollect},
        });
    };
    const onSaved: StmtSavedHandler = (files, written) => void handOff('saved', () => filesToHandOff(files, written));
    const onStmtsLoaded = (files: File[]) => void handOff('loaded', () => reconciledFiles(files));

    const collect = renderAutoCollectPanel({...tab, id: 'auto-collect', hash: hashOfView('collect')});
    const bodies: Record<BankCollectView, HTMLElement> = {
        bank: renderBankNameFormatV2Panel({...tab, hash: hashOfView('bank')}, onSaved, onStmtsLoaded),
        collect: collect.panel,
    };
    const buttons = {} as Record<BankCollectView, HTMLButtonElement>;

    for (const {view, label} of BANK_COLLECT_VIEWS) {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.id = `bank-collect-tab-${view}`;
        btn.className = 'settings-subnav-item';
        btn.textContent = label;
        btn.setAttribute('role', 'tab');
        btn.setAttribute('aria-controls', `bank-collect-view-${view}`);
        btn.addEventListener('click', () => select(view));
        buttons[view] = btn;
        nav.appendChild(btn);

        const body = bodies[view];
        // 顯示與否改由這裡管，不讓主選單的 .tab-panel 切換碰到裡面這兩塊
        body.classList.remove('tab-panel');
        delete body.dataset.tabId;
        body.id = `bank-collect-view-${view}`;
        body.setAttribute('aria-labelledby', btn.id);
        panel.appendChild(body);
    }

    let current: BankCollectView = viewOfHash(window.location.hash) ?? 'bank';
    const scrollTops: Record<BankCollectView, number> = {bank: 0, collect: 0};

    const paint = () => {
        for (const {view} of BANK_COLLECT_VIEWS) {
            const on = view === current;
            bodies[view].hidden = !on;
            buttons[view].classList.toggle('is-active', on);
            buttons[view].setAttribute('aria-selected', String(on));
            buttons[view].tabIndex = on ? 0 : -1;
        }
        rememberTabHash(tab.id, hashOfView(current));
    };

    /** 換邊並各自記住捲動位置。 */
    const show = (view: BankCollectView) => {
        if (view === current) return;
        const scroller = panel.closest<HTMLElement>('.main');
        const active = panel.classList.contains('is-active');
        if (scroller && active) scrollTops[current] = scroller.scrollTop;
        current = view;
        paint();
        if (!scroller) return;
        const restore = () => (scroller.scrollTop = scrollTops[view]);
        if (active) restore();
        else requestAnimationFrame(restore); // 從別的分頁用網址過來：等主選單把這個分頁顯示出來
    };

    /** 使用者切換：網址跟著變，並留下上一頁紀錄。 */
    const select = (view: BankCollectView) => {
        if (view === current) return;
        show(view);
        window.history.pushState(null, '', hashOfView(view));
    };

    nav.addEventListener('keydown', (e) => {
        const at = BANK_COLLECT_VIEWS.findIndex((v) => v.view === current);
        const last = BANK_COLLECT_VIEWS.length - 1;
        const to = {ArrowRight: at === last ? 0 : at + 1, ArrowLeft: at === 0 ? last : at - 1, Home: 0, End: last}[e.key];
        if (to === undefined) return;
        e.preventDefault();
        const {view} = BANK_COLLECT_VIEWS[to];
        select(view);
        buttons[view].focus({preventScroll: true});
    });

    // 上一頁／下一頁、直接改網址
    window.addEventListener('hashchange', () => {
        const view = viewOfHash(window.location.hash);
        if (view) show(view);
    });

    paint();
    return panel;
}
