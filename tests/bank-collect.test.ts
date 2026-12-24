/**
 * 「對帳催款」合併分頁：網址對應、隱藏紀錄相容、哪些檔要帶進催款。bun test tests/bank-collect.test.ts
 */
import {describe, expect, test} from 'bun:test';
import {filesToHandOff, handoffMessage, isQuiet, reconciledFiles} from '../src/domain/auto-collect/bank-handoff';
import {hashOfView, hiddenRecordIds, isHiddenByRecord, viewOfHash} from '../src/ui/tab-views';
import {TABS} from '../src/ui/tabs';

describe('網址與選單', () => {
    test('兩個舊網址各開一邊，其他網址不屬於這個分頁', () => {
        expect(viewOfHash('#bank-v2')).toBe('bank');
        expect(viewOfHash('#auto-collect')).toBe('collect');
        expect(viewOfHash('#bank')).toBeNull();
        expect(viewOfHash('')).toBeNull();
        expect([hashOfView('bank'), hashOfView('collect')]).toEqual(['#bank-v2', '#auto-collect']);
    });

    test('選單只剩一個「對帳催款」，接在舊的「對帳」後面', () => {
        const ids = TABS.map((t) => t.id);
        expect(ids).not.toContain('auto-collect');
        expect(TABS[ids.indexOf('bank') + 1]).toMatchObject({id: 'bank-v2', label: '對帳催款'});
        expect(TABS.find((t) => t.id === 'bank')!.label).toBe('對帳');
    });

    test('兩個舊項目都被隱藏，合併後才隱藏；其他分頁照舊', () => {
        const hidden = (...ids: string[]) => isHiddenByRecord('bank-v2', new Set(ids));
        expect(hidden()).toBe(false);
        expect(hidden('bank-v2')).toBe(false);
        expect(hidden('auto-collect')).toBe(false);
        expect(hidden('bank-v2', 'auto-collect')).toBe(true);
        expect(hiddenRecordIds('bank-v2')).toEqual(['bank-v2', 'auto-collect']);
        expect(isHiddenByRecord('bank', new Set(['bank']))).toBe(true);
        expect(isHiddenByRecord('bank', new Set(['bank-v2', 'auto-collect']))).toBe(false);
    });
});

describe('哪些檔要帶進催款', () => {
    const f = (filename: string, n = 1) => ({filename, data: new Uint8Array([n]).buffer as ArrayBuffer});

    test('存到資料夾：只帶寫成功的，內容與修改時間照寫好的檔', async () => {
        const out = filesToHandOff([f('9月_已自動對帳.xlsx', 9), f('8月_已自動對帳.xlsx', 8)],
            new Map([['9月_已自動對帳.xlsx', {lastModified: 1234}]]));
        expect(out.map((x) => [x.name, x.lastModified])).toEqual([['9月_已自動對帳.xlsx', 1234]]);
        expect([...new Uint8Array(await out[0].arrayBuffer())]).toEqual([9]);
    });

    test('全部寫失敗就都不帶；逐一下載全部帶；不是對帳檔的不帶', () => {
        expect(filesToHandOff([f('9月_已自動對帳.xlsx')], new Map())).toEqual([]);
        expect(filesToHandOff([f('10月_已自動對帳.xlsx'), f('9月_已自動對帳.xlsx'), f('末五碼資料.xlsx')], undefined, 77)
            .map((x) => [x.name, x.lastModified])).toEqual([['10月_已自動對帳.xlsx', 77], ['9月_已自動對帳.xlsx', 77]]);
    });
});

describe('在對帳放檔案：哪些要帶進催款', () => {
    const names = (...list: string[]) => reconciledFiles(list.map((n) => new File(['x'], n))).map((f) => f.name);

    test('只帶對過帳的檔，重複下載的檔名也算；原始月結明細不帶', () => {
        const ok = ['9月_已自動對帳.xlsx', '9月_已自動對帳 (1).xlsx', '10月_已自動對帳(2).XLSX', '10月_已自動對帳_最新.xlsx'];
        expect(names(...ok)).toEqual(ok);
        expect(names('9月.xlsx', '9月明細.xlsx', '2026年9月 月結明細.xlsx', '已自動對帳.xlsx', '13月_已自動對帳.xlsx',
            '~$9月_已自動對帳.xlsx', '9月_已自動對帳.csv')).toEqual([]);
    });

    test('交過去的就是原本的檔，修改時間不變', () => {
        const f = new File(['x'], '9月_已自動對帳.xlsx', {lastModified: 1234});
        const [out] = reconciledFiles([f]);
        expect(out).toBe(f);
        expect(out.lastModified).toBe(1234);
    });
});

describe('帶入結果的提示', () => {
    const row = (m: number, status: 'used' | 'skipped') =>
        ({name: `${m}月_已自動對帳.xlsx`, month_key: `2026-${String(m).padStart(2, '0')}`, status, reason: ''});

    test('成功、部分保留、全部不用更新', () => {
        expect(handoffMessage({status: 'done', report: [row(10, 'used'), row(9, 'used')]}))
            .toMatchObject({variant: 'success', title: '已帶進催款：9 月、10 月'});
        const part = handoffMessage({status: 'done', report: [row(10, 'used'), row(9, 'skipped')]});
        expect(part.title).toBe('已帶進催款：10 月');
        expect(part.message).toContain('9 月沒有更新');
        expect(handoffMessage({status: 'done', report: [row(9, 'skipped')]})).toMatchObject({variant: 'info', title: '催款不用更新'});
    });

    test('取消、失敗、讀不到都說明存檔不受影響', () => {
        for (const m of [handoffMessage({status: 'cancelled'}), handoffMessage({status: 'failed', reason: '空間滿了'}),
            handoffMessage({status: 'done', report: [{name: '9月_已自動對帳.xlsx', status: 'error', reason: '讀不到任何客人'}]})]) {
            expect(m.title).not.toContain('已帶進');
            expect(m.message).toContain('不受影響');
        }
    });

    test('放檔案：內容一樣不跳提示；有更新、問過、出錯、取消才跳；存檔照舊都跳', () => {
        const same = {status: 'done' as const, report: [row(9, 'skipped')]};
        expect(isQuiet(same, 'loaded')).toBe(true);
        expect(isQuiet(same, 'saved')).toBe(false);
        expect(isQuiet({...same, asked: true}, 'loaded')).toBe(false);
        expect(isQuiet({status: 'done', report: [row(9, 'skipped'), row(10, 'used')]}, 'loaded')).toBe(false);
        expect(isQuiet({status: 'done', report: [{name: 'x', status: 'error', reason: 'y'}]}, 'loaded')).toBe(false);
        expect(isQuiet({status: 'cancelled'}, 'loaded')).toBe(false);
    });

    test('放檔案的說法不提存檔；存檔的說法不變', () => {
        const bad = {status: 'done' as const, report: [{name: '9月_已自動對帳.xlsx', status: 'error' as const, reason: '讀不到任何客人'}]};
        for (const o of [{status: 'cancelled' as const}, {status: 'failed' as const, reason: '空間滿了'}, bad]) {
            expect(handoffMessage(o, 'loaded').message).not.toContain('存好');
            expect(handoffMessage(o, 'loaded').message).toContain('不受影響');
            expect(handoffMessage(o).message).toContain('對帳檔已經存好，不受影響');
        }
    });

    test('同一個月放兩份、採用一份：不再說那個月沒有更新', () => {
        expect(handoffMessage({status: 'done', report: [row(9, 'used'), row(9, 'skipped')]}, 'loaded'))
            .toEqual({variant: 'success', title: '已帶進催款：9 月', message: '欠款已經重新計算。'});
    });
});
