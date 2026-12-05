# Debt Dashboard (บริหารหนี้ฝ่าย ชบ.)

Single-file HTML dashboard (`index.html`) hosted on GitHub Pages
(`https://surathin3320500281957-cmd.github.io`, repo `Debt_Dashboard`).
No backend: the data is gzip+base64 embedded in the HTML. Vanilla JS +
Chart.js 4.4.1 + chartjs-plugin-datalabels 2.2.0 + xlsx (SheetJS) via CDN.

**Starting a new chat: upload `index.html`, this README and `build_data.py`.**

Latest state (พ.ย. 2569): 18,822 contracts, data built from the new
3-sheet export (§3). Language of UI and of the user: Thai.

---

## 1. What the dashboard does

One page only (บริหารหนี้ตามสัญญา) over 4 contract types: เช่า, เช่าซื้อ,
เช่าจัดประโยชน์, เช่าซื้อ-คบส. — KPIs, ranking charts, filters, filterable
detail table, Excel/PDF export.

View modes (`DV`): **เดือนนี้** (`curr`), **เดือนก่อน** (`prev`),
**เปรียบเทียบ** (`cmp`). Each month shows its own contracts (rows are the
*union* of both months, field 20 `ch` = `B` both / `N` new this month /
`X` closed = prev only; `applyF()` hides `X` in curr and `N` in prev).
Only in cmp: filter `f-ch` (การเปลี่ยนแปลงสัญญา), 3 clickable summary cards
(`#d-chg`, `setCh()`), and a table/export column.
Also only in cmp: **status-change zone** `#d-trz` (no dropdown any more) — chips `สถานะก่อน → สถานะนี้ (n)` for every observed transition (`TRL`, built in `initDF()`, sorted by count; multi-select in `TRS`, toggle `togTr(i)`, `allTr()`, `clrTr()`, collapse `TRX`/`expTr()`; counts follow the other filters via `DFs`), plus 2 cards (`#d-chs`, `setSc()` sets `SCM`='chg'|'same'). Applies to `B` rows only (new/closed contracts excluded). Badges: `clrF('scm')`/`clrF('trz')`. Also the column สถานะบริหารหนี้(ก่อน) before สถานะบริหารหนี้ (table + export). `applyF()` uses `pass(r,skip)` so each card set ignores its own filter. New = ทำสัญญาใหม่,
X = ปิดสัญญา (confirmed by the user).

**Removed on request (do not re-add unless asked):**
- DPD ธอส. tab (no `PB64`, no `PR`, no nav bar, no DPD sheet).
- "การติดตาม" (follow-up) filter, badge, table columns, export columns.
  The values still exist in the data array (fields 16/17) but are unused.

---

## 2. File map

| File | Purpose |
|---|---|
| `index.html` | Entire app + embedded data blob `DB64` |
| `build_data.py` | Turns the new Excel into `DR_new.json` (see §3) |
| `.nojekyll` | Empty file at repo root. **Required**: without it Pages runs Jekyll (8–9 min deploys). |

No build step; push `index.html` to `main`.

---

## 3. Updating data from a new Excel export (CURRENT format)

Source file name looks like `...Dashboard.xlsx`, sheets:

| Sheet | Content |
|---|---|
| `เดือนนี้` | one row per contract, current month (59 columns, English headers) |
| `เดือนก่อน` | same layout, previous month |
| `ฟ้องปีก่อน` | `CUST_CODE`, `DM_STATUS_NAME` — customers sued in the previous year |
| `โครงการ` | `PROJ_CODE`, `PROJ_NAME`, `BP_ABBR_NAME`, `ฝ่าย`, `กอง`, `สำนักงาน`, `ประเภทโครงการ` |

(An old format with 4 contract sheets + header-row totals + `DPDธอส` existed
until Nov 2569; it is obsolete.)

### 3.1 Field mapping → one row of `DR` (22 fields)

Rows = **union** of `เดือนนี้` and `เดือนก่อน`, joined by `CUST_CODE`
(unique in every sheet). Missing side gets 0 / '' and `ch` flag (field 20:
`B`/`N`/`X`). Current view = B+N, prev view = B+X, so each month's totals
match its own sheet.

| idx | key (`D.`) | source |
|---|---|---|
| 0 | `tp` | `CONTRACT_TYPE_CODE`: 20 เช่าซื้อ, 50 เช่า, 70 เช่าจัดประโยชน์, 80 `เช่าซื้อ-คบส.` (only these 4 are accepted; script asserts) |
| 1 | `dv` กอง | sheet `โครงการ`.`กอง` via `PROJ` = `PROJ_CODE` |
| 2 | `br` สาขา | sheet `โครงการ`.`สำนักงาน` via `PROJ` |
| 3 | `pj` | `PROJ_NAME` |
| 4 | `pl` | `HOUSE_NO_STD` with leading zeros stripped |
| 5 | `hs` | `HOUSE_NO_ACT` |
| 6 / 7 | `sc` / `sp` สถานะบริหารหนี้ | `DM_STATUS_NAME` this month / previous month |
| 8 / 9 | `rc` / `rp` | range label from `PERIOD` (0 ไม่ค้าง, 1-2 ค้าง 1-2 งวด, 3 ค้าง 3 งวด, >3 เกิน 3 งวด); `rp` '' if no prev row |
| 10 / 11 | `ic` / `ip` งวดค้าง | `PERIOD` (blank = 0) this / previous |
| 12 / 13 | `pc` / `pp` หนี้ค้างรวม | `ALL_PRICE` (rounded to whole baht) |
| 14 / 15 | `kc` / `kp` หนี้ตัวชี้วัด | **rule below** |
| 16–19 | unused | 'ยังไม่ติดตาม','ยังไม่ติดตาม','','' |
| 20 | `ch` | `B` both months, `N` only this month, `X` only previous month |
| 21 | `cc` | `CUST_CODE` (รหัสลูกหนี้), shown after บ้านเลขที่ in the table and exports |

**หนี้ตัวชี้วัด rule (confirmed by the user):**
`CUST_CODE` found in sheet `ฟ้องปีก่อน` → 0 (still counted in หนี้ค้างรวม);
not found → `M4_M6_PRICE + M7_M12_PRICE + M13_M24_PRICE + MORE24_PRICE`.
The same `ฟ้องปีก่อน` list is applied to both months. Customers sued
*this* year are not in that sheet, so they are still counted.
`ALL_PRICE` equals M1_M2+M3+M4_M6+M7_M12+M13_M24+MORE24 on every row.

`rngMap()` in the page merges 'ค้าง 3 งวด' and 'เกิน 3 งวด' into
**'เกิน 2 งวด'** for display/filter/export — the data keeps the old labels.

### 3.2 Recipe

```bash
python3 -I build_data.py "/path/to/new Dashboard.xlsx"   # writes DR_new.json
```
then embed (gzip → base64, one line replace of `DB64="..."`):
```python
import re,json,gzip,base64
c=open('index.html',encoding='utf-8').read()
new=json.load(open('DR_new.json'))
b=base64.b64encode(gzip.compress(json.dumps(new,ensure_ascii=False,separators=(',',':')).encode())).decode()
c=re.sub(r'DB64="[^"]*"',lambda m:'DB64="'+b+'"',c,count=1)
open('index.html','w',encoding='utf-8').write(c)
```
Then update the static labels: header badge `N รายการ` (`class="hbg"`) and
the month badge (`พ.ย. 2569`) — the month comes from the date stamp in the
file/CREATE_DATE. Decoder in the page: `dcmp()` using `DecompressionStream('gzip')`.

### 3.3 Validation checklist (do before shipping, report exact numbers)

1. Row count = rows in `เดือนนี้`; types ⊂ {20,50,70,80}; all `PROJ` found in `โครงการ`.
2. Σ`pc` = Σ`ALL_PRICE` of `เดือนนี้` (±rounding); prev total vs `เดือนก่อน`.
3. Σ`kc` recomputed independently from the rule above.
4. Diff against the previously embedded blob (decode `DB64` of the old
   `index.html`, match on `(pj,pl,hs)`): กอง/สาขา/ประเภท/สถานะ/งวด must match
   for continuing contracts; money may differ ≤ 0.5 baht (rounding) or by real changes.
5. Never assume "same date = same content" — always diff.
6. Playwright render test (below). Known harmless console error: Google Fonts blocked offline.

Reference result (Nov 2569 file): 18,931 rows = 18,780 B + 42 N + 109 X;
หนี้ค้างรวม 62,058,482 / ก่อน 60,064,204;
หนี้ตัวชี้วัด 2,556,493 / ก่อน 2,084,703; 871 sued-last-year rows zeroed;
626 rows with indicator debt.

### 3.4 Render test

Playwright (use pre-installed `/opt/pw-browsers/chromium`, `--no-sandbox`),
serve Chart.js / datalabels / xlsx from local `node_modules` via
`page.route`; wait ~6 s; call `setView('curr'|'prev'|'cmp')` and check
`DF.length`, KPI text (`.kc`), ranking rows, `exportXL('detail')`
download, no `pageerror`.

---

## 4. Ranking charts

The 3 rankings (`ch-rk1` โครงการ หนี้รวม, `ch-rk2` ตัวชี้วัด, `ch-rkp`
แปลง/โครงการ) are **HTML/CSS, not canvas** (`mkRank(id, labels, values)`):
rank number | capsule bar (hue by rank, width ∝ value) with a purple name
badge | dark value badge on the right. Fonts 16–17 px (executives with poor
eyesight — don't shrink). Cards are `auto-fit minmax(520px)` so names don't
truncate; long names wrap. Trade-off: bars are not click-to-drill any more.
The value badge also shows a count line `N ราย` (`mkRank(id,labels,vals,counts)`): rk1 = contracts in the project that exist in the viewed month (cmp = this month), rk2/rkp = contracts with indicator debt > 0. Other charts still use Chart.js (`mkC`). `index-baa.html` (separate
dashboard) was deliberately left unchanged.

---

## 5. Filter system

- **Dropdowns**: `f-type, f-div, f-br, f-pj, f-st, f-rng, f-inst, f-kpi`
  plus `f-trend` (debt amount `pc-pp`), `f-trendi` (installments
  `ic-ip`) and `f-ch` (contract change), the last three visible only in เปรียบเทียบ. Read in `applyF()`.
- **Click-drill** `DS` (`st, br, pj, rng, plan`) from charts; ANDed with dropdowns.
- `f-inst`: ไม่ค้าง(0), 1..24, `25+` (cap at 24 — long tail up to 254).
- **Badges**: `bdg()` renders a colored dismissible chip per active filter
  into `#d-bdg` (`.fchip` + `.fc-*` classes); `clrF(id)` / `clrF('ds:key')`
  clears one; `resetF()` clears all.

Detail table: เดือนนี้ 18 columns (incl. 5 "(ก่อน)" columns after สถานะ),
เดือนก่อน 13, เปรียบเทียบ 18 (incl. สถานะ(ก่อน); last = การเปลี่ยนแปลงสัญญา); the Excel export has the same columns.
"รายละเอียด" column exists but is empty (the new file has no such column).

---

## 6. GitHub Pages

- Source: GitHub Actions "pages build and deployment", branch `main`.
- `.nojekyll` at repo root is required.
- "Deployment failed, try again later" = transient GitHub issue; re-commit.
- Upload: repo → Add file → Upload files → replace `index.html` → commit to `main`.
- The user often works from a tablet: give browser-only steps.

---

## 7. Decisions / history worth knowing

- Larger fonts for executives (§4) — keep.
- Dynamic badge-offset experiment was reverted; user prefers simple.
- หนี้ตัวชี้วัด = หนี้อายุเกิน 3 เดือน excluding customers sued last year
  (§3.1). Earlier (pre-Nov 2569) the number came from a column in the old
  Excel; the new rule reproduces it to within ~3 baht.
- Always validate against the source before reporting totals; an earlier
  round showed a wrong หนี้ตัวชี้วัด because the wrong header cell was used.

- **Status zone in เดือนนี้/เดือนก่อน** (`#d-stz`): multi-select chips per `vST` status (`STS`, `STL`, `togSt/allSt/clrSt`, counts from `DFst`); the `f-st` dropdown and the status doughnut (`#pie-card`, grid class `.g4.nopie`) are hidden there and remain only in เปรียบเทียบ (which has its own transition zone `#d-trz`). `STS` is cleared on every `setView()`.
- **Update:** the status doughnut chart and the `f-st` dropdown were removed from **all** tabs (the dropdown element still exists but is hidden; `DS.st` drill is gone). Status selection is only via the chip zones: `#d-stz` (เดือนนี้/เดือนก่อน) and `#d-trz` (เปรียบเทียบ). The chart row `.g4` is now 3 cards.

- **Cause-of-change zone (เปรียบเทียบ)** `#d-cz` replaces the old `f-trend` (debt-amount trend) and `f-ch` filters and the 3 contract-change cards. 5 groups from `czOf(r,CZM)`: `N` สัญญาใหม่ (ch=N), `U` หนี้เพิ่ม (existing, Δ>0), `E` เท่าเดิม, `D` หนี้ลด (existing, Δ<0), `X` ปิดสัญญา (ch=X). Multi-select `CZ`; metric toggle `CZM` = `pc` (หนี้ค้างรวม) or `kc` (หนี้ตัวชี้วัด); counts follow other filters via `DFcz`. Table/export column "สาเหตุการเปลี่ยนแปลง" uses the same function. `f-trendi` (installment trend) is kept.
- **Rankings in cmp** (`mkNetRanks()`): ch-rk1 = top-15 projects by net increase, ch-rk2 = top-15 by net decrease (net = Σ(curr−prev) over the union rows, for the chosen metric), value badge = signed net + count of rows increasing (N+U) / decreasing (D+X), coloured sub-chips show the breakdown by cause. The plot ranking card (`#rkp-card`) is hidden in cmp. **Click-to-filter**: clicking a project bar in `ch-rk1`/`ch-rk2` (all tabs) sets `DS.pj` (`rkPick`); rankings are computed from `DFp` (= rows ignoring `DS.pj`) so the list stays visible and the selected row is outlined; chip ✕ clears.

## อัปเดตล่าสุด (due_price / ตารางสรุประดับโครงการ / แก้โหลดครั้งแรก)
- ข้อมูลแถวมี 24 ฟิลด์: เพิ่ม `due:22` (DUE_PRICE เดือนนี้) และ `dup:23` (DUE_PRICE เดือนก่อน) ว่าง = '' แสดง "—" (สร้างโดย build_data.py)
- ตารางรายละเอียดทุก tab: คอลัมน์ `due_price` ต่อจาก รหัสลูกหนี้ (curr ใช้ due, prev ใช้ dup, cmp ใช้ due และ dup สำหรับแถวที่หลุด) และอยู่ใน Excel export ทั้ง 3 แบบ
- ตารางสรุปทุก tab: กอง > สาขา > โครงการ (แถว `tr.spj`) เรียงตามหนี้ค้างรวม
- แก้บั๊กเปิดครั้งแรก: `init()` เรียก `setView('curr')` (ซึ่งเรียก applyF) แทน `renderDebt()` ตรง ๆ จึงมี DFst/DFp/DFcz ครบตั้งแต่โหลดแรก

## tab เปรียบเทียบ: สัญลักษณ์ + กล่องอธิบาย
- สัญลักษณ์/สี: ★ สัญญาใหม่ (แดงเข้ม) · ▲ หนี้เพิ่ม (แดง) · ＝ เท่าเดิม (เทา) · ▼ หนี้ลด (เขียว) · ✕ ปิดสัญญา (เขียวเข้ม) — `CZSYM`/`CZCOL` ใช้ร่วมกันในชิปโซนสาเหตุ, คอลัมน์สาเหตุในตาราง และป้ายย่อยใน ranking สุทธิ
- โซนสาเหตุแบ่ง 3 กลุ่ม (ฝั่งเพิ่ม / ไม่เปลี่ยน / ฝั่งลด) พร้อมยอดรวมต่อกลุ่ม และบรรทัดอธิบายสูตรสุทธิ
- กล่อง `#rk1n`/`#rk2n` เหนือ ranking เพิ่ม/ลดสุทธิ (เฉพาะ cmp): สูตร, ยอดรวมและจำนวนราย, ตัวกรองสาเหตุที่เลือก, บอกว่ากดกรองได้

## tab เปรียบเทียบ: โซนสถานะบริหารหนี้ รวมกลุ่มไม่เปลี่ยนสถานะ
- `TRL` มี 2 ชนิด: คู่ที่เปลี่ยน (`u:false`, ก่อน→นี้) และสถานะที่ไม่เปลี่ยน (`u:true`, ก่อน=นี้ ต่อ 1 สถานะ) ใช้ `TRS` กรองเหมือนกัน
- โซน `#d-trz` แบ่ง 2 กลุ่ม (⇄ เปลี่ยนสถานะ / ＝ ไม่เปลี่ยนสถานะ) พร้อมยอดรวมราย; ปุ่ม "เลือกกลุ่มเปลี่ยนสถานะ" `allTr()` และ "เลือกกลุ่มไม่เปลี่ยน" `allTrU()`
- การ์ดสรุปไฮไลต์ตามกลุ่มที่เลือก (ทั้งหมดไม่เปลี่ยน = การ์ดไม่เปลี่ยน, ทั้งหมดเปลี่ยน = การ์ดเปลี่ยน)

## tab เปรียบเทียบ: โซนช่วงงวดค้าง
- โซน `#d-rgz` (ต่อจากการ์ดเปลี่ยน/ไม่เปลี่ยนสถานะ) เลือกได้หลายช่วง: ✔ ไม่ค้าง (เขียว) / ⏳ ค้าง 1-2 งวด (เหลืองส้ม) / ⚠ เกิน 2 งวด (แดง) / ✕ ไม่มีเดือนนี้ = ปิดสัญญา (ม่วง) ใช้ช่วงของเดือนนี้ (`rngMap(r[D.rc])`)
- state `RGS`, filter key `'rg'` ใน `pass()` (ข้ามเองตอนนับ → `DFrg`), ปุ่ม `togRg/allRg/clrRg`, clear chip `'rgs'`
- dropdown "ช่วงงวดค้าง" (`f-rng`) ซ่อนใน tab เปรียบเทียบ (ยังอยู่ใน tab เดือนนี้/เดือนก่อน); doughnut คลิกกรองยังใช้ได้

## อัปเดตข้อมูลธันวาคม 2569 (ไฟล์ 611969fb)
- เดือนนี้ = ธ.ค. 2569, เดือนก่อน = พ.ย. 2569 (ยอดตรงกับที่ฝังไว้รอบก่อน: 62,058,482 / ตัวชี้วัด 2,556,493)
- พบ sheet เดือนนี้มี **แถวซ้ำทั้งแถว 707 แถว** (สัญญาเดียวกันถูกดึงมา 2 ครั้ง) → `build_data.py` ตอนนี้ `drop_duplicates()` ก่อน join และ assert ว่า CUST_CODE ไม่ซ้ำ (พิมพ์จำนวนแถวซ้ำที่ตัดออก)
- ผล: curr 18,866 ราย (B 18,676 + N 190), prev 18,822, ทั้งหมด 19,012 (X หลุด 146); ป้ายหัวเว็บแก้เป็น ธ.ค. 2569 ด้วยมือ (ใน HTML บรรทัด `hbgs`)

## กำหนดช่วงที่หัวคอลัมน์ตัวเลข (ตารางรายละเอียดทุก tab)
- กดหัวคอลัมน์ที่มี ▼ (due_price, งวด, หนี้ค้างรวม, หนี้ตัวชี้วัด, และ Δหนี้รวม/Δตัวชี้วัด ใน cmp) → กล่อง "กำหนดช่วง จาก…ถึง…" (`openRF/applyRF`)
- state `RF={key:{lo,hi}}` (key: due, ip, ic, pp, pc, dp, kp, kc, dk); กรองใน `pass()` ผ่าน `rfVal(r,k)` จึงมีผลกับการ์ด/กราฟ/ranking/ตารางสรุป/Export ทั้งหมด; due_price ว่างจะถูกซ่อนเมื่อมีช่วง
- ตั้งแล้วหัวคอลัมน์ขึ้นกรอบม่วง + ป้าย "กำหนดเอง …" และมีชิป `fc-rf` ในแถบตัวกรอง (ล้างได้ `clrF('rf:key')`); `setView` ล้างช่วงของคอลัมน์ที่ไม่มีใน tab นั้น; `resetF` ล้างทั้งหมด

## สีหัวตาราง
- หัวตารางสรุป/รายละเอียดใช้พาสเทลสลับ 6 สี (ฟ้า ม่วง เขียวมิ้นต์ ชมพู เหลือง พีช) ด้วย `th:nth-child(6n+k)` ตัวอักษรเข้ม; หัวที่ตั้งช่วง (`.rfon`) ยังมีกรอบม่วงเด่น
