/**
 * 新店家勾選框：沒有新店家時要完全不出現（曾因元件寫死 display:block 蓋掉 hidden，留下空的黃框）。
 */
import {describe, expect, test} from 'bun:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';

const root = join(import.meta.dir, '..');

describe('新店家勾選框隱藏', () => {
    test('元件不寫死 inline display（否則 hidden 無效）', () => {
        const src = readFileSync(join(root, 'src/ui/new-customer-picker.ts'), 'utf8');
        expect(src).not.toMatch(/\bel\.style\.display\s*=/);
    });

    test('theme.css 讓有 hidden 的 notice-banner 不顯示', () => {
        const css = readFileSync(join(root, 'src/ui/theme.css'), 'utf8');
        expect(css).toMatch(/\.notice-banner\[hidden\]\s*\{[^}]*display:\s*none/);
    });
});
