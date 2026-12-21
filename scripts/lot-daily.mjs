// 소비기한(로트)별 재고를 날짜별로 쌓는다 — /inven 선입선출 확인 표용
// ------------------------------------------------------------------
// 무엇을 하나
//   재고 스냅샷(inventory-latest.json)은 매일 덮어써서, 어느 소비기한에서 얼마가 빠졌는지는 하루만 지나면 화면에서 볼 수 없다.
//   그래서 그날 아침의 소비기한별 재고를 lot-daily.json 에 최근 KEEP_DAYS 일만큼 쌓는다.
//     days[i] = { date, at, lots: { 상품코드: { 소비기한: {t: 재고 합, a: 불용이 아닌 행의 가용 합} } }, ooo: [...] }
//
// 순서 어긋남(ooo) 판정
//   전날 기록 → 그날 기록 사이에 늦은 소비기한의 재고가 줄었고,
//   더 이른 소비기한의 가용 합계만으로 그 수량을 다 보낼 수 있었던 건.
//   - 이른 로트의 가용은 전날 기록과 그날 기록 중 적은 쪽으로 본다. 평소엔 그날(출고 후) 값이고,
//     그 사이 반품 재입고·할당 해제로 늘어난 수량은 출고 시점에 있었는지 알 수 없어 세지 않는다.
//   - 이른 로트가 모자라 다음 로트에서 나간 큰 물량은 넣지 않는다.
//   - 입고실적은 쓰지 않는다. 입고 시각과 스냅샷 시각이 어긋나면 거짓 경고가 생긴다.
//   - 센터가 여럿이어도 상품코드로 합친다(지금은 평택3센터 하나).
//
// 그날을 대표하는 기록
//   오전(12시 전) 기록 중 가장 늦은 것. 평소엔 07:30 갱신분이다.
//   오후에 워크플로가 한 번 더 돌아도(푸시·수동 실행) 아침 기록을 덮지 않는다 — 덮으면 그날 낮 출고가 전날 칸에 섞인다.
//
// 실행
//   node scripts/lot-daily.mjs                 inventory-latest.json → lot-daily.json (update-inventory 워크플로가 재고 조회 직후 실행)
//   node scripts/lot-daily.mjs --backfill      git 기록의 스냅샷으로 다시 채운다(파일이 깨졌을 때 복구용, 전체 기록이 있는 클론에서만)

import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const SNAPSHOT = 'inventory-latest.json';
const OUT = path.join(ROOT, 'lot-daily.json');
export const KEEP_DAYS = 35; // sku-daily.json 과 같은 길이

const text = (v) => String(v ?? '').trim();
const toInt = (v) => Math.round(Number(String(v ?? '').replace(/,/g, '')) || 0);

// 재고 행 → { 상품코드: { 소비기한: {t, a} } }. 같은 소비기한은 로트번호·상태가 달라도 합친다.
export function lotsOf(items) {
  const out = {};
  for (const r of Array.isArray(items) ? items : []) {
    const pc = text(r.product_code) || text(r.company_code);
    if (!pc) continue;
    const exp = text(r.expiration_date).slice(0, 10) || '-';
    const lot = (out[pc] ||= {})[exp] ||= { t: 0, a: 0 };
    lot.t += toInt(r.total_stock);
    if (!/불용/.test(text(r.stock_status_name || r.stock_status))) lot.a += toInt(r.available_stock);
  }
  return out;
}

// 전날(prev) → 그날(cur) 사이의 순서 어긋남. older = 보낼 수 있었던 가장 이른 소비기한, olderN = 그런 소비기한 수, olderLeft = 그 가용 합계.
export function outOfOrder(prev, cur) {
  const ev = [];
  for (const pc of Object.keys(prev || {})) {
    const a = prev[pc] || {}, b = (cur || {})[pc] || {};
    const exps = [...new Set([...Object.keys(a), ...Object.keys(b)])].filter((e) => e !== '-').sort();
    const left = (x) => Math.min(a[x]?.a || 0, b[x]?.a || 0);
    for (const e of exps) {
      const qty = (a[e]?.t || 0) - (b[e]?.t || 0);
      if (qty <= 0) continue;
      const older = exps.filter((x) => x < e && left(x) > 0);
      const olderLeft = older.reduce((sum, x) => sum + left(x), 0);
      if (older.length && olderLeft >= qty) ev.push({ pc, exp: e, qty, older: older[0], olderN: older.length, olderLeft });
    }
  }
  return ev;
}

// 같은 날 기록이 이미 있을 때 새 기록으로 바꿀지: 오전 것이 오후 것보다 우선, 오전끼리는 늦은 것, 오후끼리는 이른 것.
export function prefer(oldAt, newAt) {
  const am = (s) => text(s).slice(11, 16) < '12:00';
  if (am(oldAt) !== am(newAt)) return am(newAt);
  return am(newAt) ? newAt >= oldAt : newAt < oldAt;
}

// 그날 기록을 넣고 최근 keep 일만 남긴 뒤, 날짜마다 바로 앞 기록과 비교해 ooo 를 다시 계산한다.
// 남긴 첫날은 비교할 앞 기록이 잘려 나갔으므로 이미 계산돼 있던 값을 그대로 둔다.
export function upsert(doc, date, at, lots, keep = KEEP_DAYS) {
  const days = [...(doc?.days || [])];
  const i = days.findIndex((d) => d.date === date);
  if (i < 0) days.push({ date, at, lots });
  else if (prefer(days[i].at, at)) days[i] = { date, at, lots };
  days.sort((x, y) => x.date.localeCompare(y.date));
  const kept = days.slice(-keep);
  return { version: 1, generated_at: at, days: kept.map((d, n) => ({ ...d, ooo: n ? outOfOrder(kept[n - 1].lots, d.lots) : (d.ooo || []) })) };
}

const dayOf = (snapshot) => text(snapshot.generated_at).slice(0, 10);
const parse = (s) => JSON.parse(String(s).replace(/^\uFEFF/, '')); // PowerShell 이 BOM 을 붙여 써도 읽는다

function main() {
  const args = process.argv.slice(2);
  let doc = null;
  if (existsSync(OUT)) {
    try { doc = parse(readFileSync(OUT, 'utf8')); }
    catch (err) { console.warn('lot-daily.json 을 읽지 못해 오늘부터 새로 쌓습니다:', err.message); }
  }
  if (args.includes('--backfill')) {
    const git = (a) => execFileSync('git', a, { cwd: ROOT, maxBuffer: 1 << 28, encoding: 'utf8' });
    const shas = git(['log', '--format=%H', `--since=${KEEP_DAYS + 10} days ago`, '--', SNAPSHOT]).trim().split('\n').filter(Boolean).reverse();
    doc = null;
    for (const sha of shas) {
      const j = parse(git(['show', `${sha}:${SNAPSHOT}`]));
      if (dayOf(j)) doc = upsert(doc, dayOf(j), text(j.generated_at), lotsOf(j.items));
    }
    if (!doc) throw new Error('git 기록에서 재고 스냅샷을 찾지 못했습니다(얕은 클론이면 git fetch --unshallow 후 다시).');
  } else {
    const j = parse(readFileSync(path.join(ROOT, SNAPSHOT), 'utf8'));
    if (!dayOf(j)) throw new Error(`${SNAPSHOT} 에 generated_at 이 없습니다.`);
    doc = upsert(doc, dayOf(j), text(j.generated_at), lotsOf(j.items));
  }
  writeFileSync(OUT, JSON.stringify(doc) + '\n');
  const last = doc.days[doc.days.length - 1];
  console.log(`lot-daily: ${doc.days.length}일 (${doc.days[0].date} ~ ${last.date}), 마지막 기록 ${last.at}, 순서 어긋남 ${doc.days.reduce((s, d) => s + d.ooo.length, 0)}건`);
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try { main(); } catch (err) { console.error('lot-daily 실패:', err.message); process.exit(1); }
}
