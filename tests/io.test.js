// Run: node tests/io.test.js
const fs = require('fs');
const CF = require('../js/engine.js');
const X = require('../js/xlsx.js');
const IO = require('../js/io.js');
let pass = 0, fail = 0;
const eq = (n, g, w) => { if (JSON.stringify(g) === JSON.stringify(w)) pass++; else { fail++; console.log('FAIL', n, '\n  got ', g, '\n  want', w); } };

(async () => {
  const tpl = fs.readFileSync(__dirname + '/../template.xlsx');

  // dates & numbers
  eq('date serial', IO.parseDate(46023), '2026-01-01');
  eq('date dd/mm/yyyy', IO.parseDate('25/01/2026'), '2026-01-25');
  eq('date BE', IO.parseDate('25/01/2569'), '2026-01-25');
  eq('date iso', IO.parseDate('2026-02-28'), '2026-02-28');
  eq('date invalid', IO.parseDate('31/02/2026'), null);
  eq('num with comma', IO.parseNum('30,000.50'), 30000.5);

  // import the example sheet of the template
  const st = CF.newState();
  CF.setOpening(st, '2026-01-01', { '1101': CF.toSatang(2000), '1102': CF.toSatang(18000) });
  const ex = await X.readSheet(tpl, 'ตัวอย่าง');
  const res = IO.rowsToTxns(st, ex.rows);
  eq('no errors in example', res.errors, []);
  eq('8 rows -> 7 vouchers (split grouped)', res.items.length, 7);
  eq('stats', [res.stats.exp, res.stats.inc, res.stats.tr], [4, 1, 2]);
  eq('expense sum', res.stats.expSum, CF.toSatang(6000 + 50 + 180 + 1000));
  const split = res.items.find((i) => i.form.splits);
  eq('split has 2 parts', split.form.splits.map((s) => [s.cat, s.amount]), [['5101', 60000], ['5105', 40000]]);
  const ap = IO.applyImport(st, res.items, { skipDups: true });
  eq('applied 7', ap.count, 7);
  const s2 = ap.state;
  eq('TB balanced', CF.trialBalance(s2, '2026-01-01', '2026-12-31').ok, true);
  eq('bank after import', CF.balance(s2, '1102', null, '2026-01-31'), CF.toSatang(18000 - 6000 - 3000 + 28960 - 1180));
  eq('card after paying', CF.balance(s2, '2101', null, '2026-01-31'), 0);
  eq('original state untouched', CF.live(st).length, 1);
  eq('vouchers numbered by month', s2.txns.filter((t) => t.kind === 'exp').map((t) => t.no), ['PV6901-0001', 'PV6901-0002', 'PV6901-0003', 'PV6901-0004']);

  // re-import same file -> all flagged duplicate
  const again = IO.rowsToTxns(s2, ex.rows);
  eq('reimport all dups', again.stats.dups, 7);
  eq('skip dups adds nothing', IO.applyImport(s2, again.items, { skipDups: true }).count, 0);

  // errors
  const bad = IO.rowsToTxns(s2, [IO.HEAD, ['xx', 'รายจ่าย', 'a', 'อาหาร', 'เงินสด', '', 10], ['01/02/2026', 'รายจ่าย', 'a', 'เงินเดือน', 'เงินสด', '', 10], ['01/02/2026', 'โอน', 'a', '', 'เงินสด', 'เงินสด', 10], ['01/02/2026', 'รายรับ', 'a', 'ดอกเบี้ย/เงินปันผล', 'ธนาคาร', '', 10, 1], ['01/02/2026', 'ซื้อ', 'a', 'อาหาร', 'เงินสด', '', 10], ['01/02/2026', 'รายจ่าย', 'a', 'อาหารแมว', 'เงินสด', '', 10], [], ['01/02/2026', 'รายจ่าย', 'ok', 'อาหาร', 'เงินสด', '', '1,200']]);
  eq('error rows', bad.errors.map((e) => e.row), [2, 3, 4, 5, 6, 7]);
  eq('valid row still parsed', bad.items.length, 1);
  eq('comma amount', bad.items[0].form.amount, 120000);

  // export -> xlsx -> import roundtrip
  const rows = IO.txnsToRows(s2, '2026-01-01', '2026-12-31');
  eq('export rows (split = 2 rows)', rows.length, 8);
  const blob = await X.fillTemplate(tpl, {
    'รายการ': { startRow: 2, cols: ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J'], rows: rows },
    'ผังบัญชี': { startRow: 5, cols: ['A', 'C', 'D', 'F'], rows: IO.coaRows(s2) }
  });
  const buf = Buffer.from(await blob.arrayBuffer());
  fs.writeFileSync('/tmp/cashfull-export-test.xlsx', buf);
  const back = await X.readSheet(buf, 'รายการ');
  const fresh = CF.newState();
  const r2 = IO.rowsToTxns(fresh, back.rows);
  eq('roundtrip no errors', r2.errors, []);
  const s3 = IO.applyImport(fresh, r2.items).state;
  const sum = (s) => ['1101', '1102', '2101', '1190', '4101', '5101', '5103', '5105', '5109'].map((c) => CF.rawBal(s, c, null, null));
  const s2NoOb = CF.clone(s2); s2NoOb.txns = s2NoOb.txns.filter((t) => t.kind !== 'ob');
  eq('roundtrip balances identical', sum(s3), sum(s2NoOb));
  const coa = await X.readSheet(buf, 'ผังบัญชี');
  eq('coa sheet exported', coa.rows[4].slice(0, 6), ['อาหาร', undefined, 'เงินเดือน', '40(1)', undefined, 'เงินสด']);

  // CSV
  const csv = '﻿วันที่,ประเภท,ชื่อรายการ,หมวด,บัญชี,โอนไปบัญชี,จำนวนเงิน\n05/03/2026,รายจ่าย,"ข้าว, ไข่",อาหาร,เงินสด,,45\n';
  const rc = IO.rowsToTxns(fresh, X.readCSV(csv));
  eq('csv parsed', [rc.errors.length, rc.items[0].form.name, rc.items[0].form.amount], [0, 'ข้าว, ไข่', 4500]);

  console.log(`\n${pass} passed, ${fail} failed`); process.exit(fail ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
