import { readFile } from 'node:fs/promises';
import { getAccountTagSummary } from '../data.js';

const requiredFiles = ['index.html','styles.css','app.js','data.js','manifest.webmanifest','sw.js','capacitor.config.json'];
for (const file of requiredFiles) await readFile(new URL(`../${file}`, import.meta.url));

const manifest = JSON.parse(await readFile(new URL('../manifest.webmanifest', import.meta.url), 'utf8'));
const capacitor = JSON.parse(await readFile(new URL('../capacitor.config.json', import.meta.url), 'utf8'));
if (manifest.display !== 'standalone') throw new Error('PWA manifest must use standalone mode');
if (capacitor.appId !== 'com.qizhang.offline') throw new Error('Unexpected Android package id');
const tagSummary = getAccountTagSummary({
  accounts: [
    { id: 'cash', kind: 'asset', initialBalance: 1000, includeInAssets: true, assetTag: '活钱管理' },
    { id: 'investment', kind: 'asset', initialBalance: 300, includeInAssets: true, assetTag: '长期投资' },
    { id: 'card', kind: 'liability', initialDebt: 200, includeInAssets: true, assetTag: '活钱管理' },
    { id: 'loan', kind: 'liability', initialDebt: 100, includeInAssets: true, assetTag: '稳健理财' }
  ],
  transactions: []
});
const liveCash = tagSummary.find(item => item.name === '活钱管理');
const debtCategory = tagSummary.find(item => item.name === '稳健理财');
if (liveCash.amount !== 800 || Math.abs(liveCash.ratio - 80) > 0.001) throw new Error('Account tag summary must net liabilities against assets');
if (debtCategory.amount !== -100 || Math.abs(debtCategory.ratio + 10) > 0.001) throw new Error('Liability-only tags must have negative amounts and ratios');
console.log('静态检查通过：核心文件、PWA 配置和 Android 配置均有效。');
