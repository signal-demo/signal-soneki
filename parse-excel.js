// Node.js script: parse サンプル損益表.xlsx → data/all-data.json
const fs   = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const xlsxFiles = [
    'サンプル損益表2024年度.xlsx',
    'サンプル損益表2025年度.xlsx',
];
const outPath = path.join(__dirname, 'data/all-data.json');

// 全ファイルをパース＆マージ
let mergedMonthList = [];
let mergedMonths = {};

for (const fname of xlsxFiles) {
    const fpath = path.join(__dirname, fname);
    if (!fs.existsSync(fpath)) { console.warn('スキップ（存在しない）:', fname); continue; }
    const wb = XLSX.read(fs.readFileSync(fpath), { type: 'buffer' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
    const result = parsePLExcelAoa_(aoa);
    if (!result || !result.monthList || result.monthList.length === 0) {
        console.warn('パース失敗:', fname);
        continue;
    }
    result.monthList.forEach(mk => {
        mergedMonths[mk] = result.months[mk];
        if (!mergedMonthList.includes(mk)) mergedMonthList.push(mk);
    });
    console.log(fname, '→', result.monthList.join(', '));
}

mergedMonthList.sort();
if (mergedMonthList.length === 0) {
    console.error('パース失敗：全ファイルが読み込めませんでした');
    process.exit(1);
}

fs.mkdirSync(path.dirname(outPath), { recursive: true });
fs.writeFileSync(outPath, JSON.stringify({ monthList: mergedMonthList, months: mergedMonths }, null, 2), 'utf8');
console.log('\n生成完了:', outPath);
console.log('月リスト:', mergedMonthList.join(', '));

// ── 以下は index.html の parsePLExcelAoa_ をそのまま移植 ──────────────────

function parsePLExcelAoa_(aoa) {
    if (!Array.isArray(aoa) || aoa.length < 5) return null;

    const cell = (r, c) => (aoa[r] && aoa[r][c] !== undefined ? aoa[r][c] : null);
    const str = v => String(v === null || v === undefined ? '' : v).replace(/\r/g, '').trim();
    const toNum = v => {
        if (v === null || v === undefined || v === '') return 0;
        if (typeof v === 'number') return isNaN(v) ? 0 : v;
        let s = String(v).trim();
        if (!s) return 0;
        const isParenNeg = /^\(.*\)$/.test(s);
        if (isParenNeg) s = s.slice(1, -1);
        s = s
            .replace(/[−﹣－]/g, '-')
            .replace(/[,\s 　]/g, '')
            .replace(/^¥/, '')
            .replace(/%$/, '');
        const x = Number(s);
        if (isNaN(x)) return 0;
        return isParenNeg ? -x : x;
    };

    function scanRowsForHeader_() {
        for (let r = 0; r < Math.min(60, aoa.length); r++) {
            const row = aoa[r] || [];
            let hasSubject = false, monCount = 0, hasGoalCols = false;
            for (let c = 0; c < row.length; c++) {
                const t = str(row[c]);
                if (t && /科目|勘定|行/.test(t)) hasSubject = true;
                if (/^(\d{1,2})\s*月$/.test(t)) monCount++;
                const ns = t.replace(/\s/g, '');
                if (/年間.*目標|年.*目標/.test(ns) || /月次.*目標/.test(ns)) hasGoalCols = true;
            }
            if (monCount >= 6 && hasSubject && hasGoalCols) return r;
            if (monCount >= 6 && hasSubject) return r;
        }
        return 3;
    }

    function scanForPeriod_() {
        for (let r = 0; r < Math.min(12, aoa.length); r++) {
            for (let c = 0; c < Math.min(8, (aoa[r] || []).length); c++) {
                const t = str(cell(r, c));
                const m = t.match(/(\d{4})\s*年\s*4\s*月[\s 　]*[〜~―－\-~～][\s 　]*(\d{4})\s*年\s*3\s*月/);
                if (m) return { startYear: Number(m[1]), endYear: Number(m[2]) };
            }
        }
        return { startYear: null, endYear: null };
    }

    const period = scanForPeriod_();
    const startYear = period.startYear;
    const endYear   = period.endYear;
    const headerRowIdx = scanRowsForHeader_();
    const header = aoa[headerRowIdx] || [];

    function scanGoalColsNearHeader_() {
        let ann = -1, mon = -1;
        const r0 = Math.max(0, headerRowIdx - 3);
        const r1 = Math.min(aoa.length - 1, headerRowIdx + 3);
        for (let r = r0; r <= r1; r++) {
            const row = aoa[r] || [];
            for (let c = 0; c < row.length; c++) {
                const h = str(row[c]).replace(/\s/g, '');
                if (!h) continue;
                if (ann < 0 && /年間.*目標|年.*目標/.test(h)) ann = c;
                if (mon < 0 && /月次.*目標/.test(h)) mon = c;
            }
        }
        return { ann, mon };
    }

    let colTotal = -1, colAnnualGoal = -1, colMonthlyGoal = -1, colAch = -1;
    for (let c = 0; c < header.length; c++) {
        const h = str(header[c]).replace(/\s/g, '');
        if (!h) continue;
        if (colTotal < 0 && /合計/.test(h) && !/^\d{1,2}月$/.test(h) && !/\d{4}\D{0,3}\d{1,2}/.test(h)) colTotal = c;
        if (colAnnualGoal < 0 && /年間.*目標|年.*目標/.test(h)) colAnnualGoal = c;
        if (colMonthlyGoal < 0 && /月次.*目標/.test(h)) colMonthlyGoal = c;
        if (colAch < 0 && /達成率/.test(h)) colAch = c;
    }
    const nearGoals = scanGoalColsNearHeader_();
    if (colAnnualGoal < 0 && nearGoals.ann >= 0) colAnnualGoal = nearGoals.ann;
    if (colMonthlyGoal < 0 && nearGoals.mon >= 0) colMonthlyGoal = nearGoals.mon;
    if (colAnnualGoal < 0 && header.length > 14) colAnnualGoal = 14;
    if (colMonthlyGoal < 0 && header.length > 15) colMonthlyGoal = 15;

    const monthCols = [];
    for (let c = 1; c < header.length; c++) {
        const h = str(header[c]);
        const m1 = h.match(/(\d{4})\D{0,3}0*(\d{1,2})/);
        if (m1) {
            const y = Number(m1[1]), mon = Number(m1[2]);
            if (mon >= 1 && mon <= 12) monthCols.push({ c, mon, y });
            continue;
        }
        const m2 = h.match(/^([1-9]|1[0-2])\s*月$/);
        if (m2) monthCols.push({ c, mon: Number(m2[1]), y: null });
    }
    if (monthCols.length < 6) return null;

    const order = [4,5,6,7,8,9,10,11,12,1,2,3];
    const byMon = new Map();
    monthCols.forEach(m => { byMon.set(m.mon, m); });
    const monthColsSorted = order.map(mon => byMon.get(mon)).filter(Boolean);
    if (monthColsSorted.length < 6) return null;

    let yGuess = (startYear && endYear) ? { start: startYear, end: endYear } : null;
    const yFromHeader = (() => {
        const ys = monthColsSorted.map(x => x.y).filter(Boolean);
        return ys.length >= 1 ? ys[0] : null;
    })();
    const needGuess = !yGuess && !yFromHeader;
    if (needGuess) {
        const nowY = new Date().getFullYear();
        yGuess = { start: nowY, end: nowY + 1 };
    }

    function yForMonth_(mon) {
        if (yFromHeader) {
            const hit = monthColsSorted.find(m => m.mon === mon);
            if (hit && hit.y) return hit.y;
        }
        if (yGuess) return (mon >= 4 ? yGuess.start : yGuess.end);
        return (mon >= 4 ? startYear : endYear) || new Date().getFullYear();
    }

    const monthKeys = monthColsSorted.map(({ mon }) => `${yForMonth_(mon)}年${mon}月`);

    const labelToRow = {};
    function normLabelKey_(s) {
        return String(s || '')
            .replace(/\r/g, '')
            .replace(/[\s 　]+/g, '')
            .replace(/[\[\]【】]/g, '')
            .replace(/[（(].*?[）)]/g, '')
            .trim();
    }
    for (let r = headerRowIdx + 1; r < aoa.length; r++) {
        let label = '';
        for (let cc = 0; cc < 4; cc++) {
            const t = str(cell(r, cc));
            if (!t) continue;
            label = t;
            break;
        }
        if (!label) continue;
        labelToRow[label] = r;
        const nk = normLabelKey_(label);
        if (nk && labelToRow[nk] === undefined) labelToRow[nk] = r;
    }

    function pickLabel_(cands) {
        for (const key of cands) {
            if (labelToRow[key] !== undefined) return key;
            const nk = normLabelKey_(key);
            if (nk && labelToRow[nk] !== undefined) return key;
        }
        return '';
    }
    function pickLabelByIncludes_(needles) {
        for (const needle of needles) {
            const nn = normLabelKey_(needle);
            if (!nn) continue;
            for (const k of Object.keys(labelToRow)) {
                if (normLabelKey_(k).includes(nn)) return k;
            }
        }
        return '';
    }

    const L_SALES  = pickLabel_(['売上合計','売上高合計','純売上高','純売上高合計']) || pickLabelByIncludes_(['売上高合計','売上合計','純売上高']);
    const L_GOODS  = pickLabel_(['商品売上高','商品売上']);
    const L_SVC    = pickLabel_(['サービス売上高','サービス売上','造園売上','作庭売上']);
    const L_COSTT  = pickLabel_(['売上原価合計','原価合計']);
    const L_CGOODS = pickLabel_(['商品売上原価']);
    const L_CKIT   = pickLabel_(['カッティング','仕入','外注費']);
    const L_SGA    = pickLabel_(['販管費合計','販売費及び一般管理費合計']) || pickLabelByIncludes_(['販管費合計','販売費及び一般管理費']);
    const L_LAB    = pickLabel_(['人件費']);
    const L_UTIL   = pickLabel_(['水道光熱費','水道光熱','水道光熱等']);
    const L_OTHERO = pickLabel_(['その他の管理費','雑費','地代家賃','租税公課','減価償却費','その他販管費','その他経費']);
    const L_OP     = pickLabel_(['営業利益','事業損失']);
    const L_GROSS  = pickLabel_(['売上総利益','粗利益','粗利']);

    function labelExists_(label) {
        if (!label) return false;
        if (labelToRow[label] !== undefined) return true;
        const nk = normLabelKey_(label);
        return nk ? labelToRow[nk] !== undefined : false;
    }
    function labelExistsAny_(labels) { return labels.some(labelExists_); }
    function labelExistsByIncludes_(needles) {
        for (const needle of needles) {
            const nn = normLabelKey_(needle);
            if (!nn) continue;
            for (const k of Object.keys(labelToRow)) {
                if (normLabelKey_(k).includes(nn)) return true;
            }
        }
        return false;
    }

    const vAt = (label, idx) => {
        if (!label) return 0;
        const r = labelToRow[label] !== undefined ? labelToRow[label] : labelToRow[normLabelKey_(label)];
        if (r === undefined) return 0;
        return toNum(cell(r, monthColsSorted[idx].c));
    };
    const vRight_ = (label, c) => {
        if (!label || c === undefined || c < 0) return 0;
        const r = labelToRow[label] !== undefined ? labelToRow[label] : labelToRow[normLabelKey_(label)];
        if (r === undefined) return 0;
        return toNum(cell(r, c));
    };
    const vAtAny_ = (labels, idx) => { for (const l of labels) { const v = vAt(l, idx); if (v) return v; } return 0; };

    const salesMonthlyGoal = vRight_(L_SALES, colMonthlyGoal);
    const sgaMonthlyGoal   = vRight_(L_SGA, colMonthlyGoal);
    const opMonthlyGoal    = vRight_(L_OP, colMonthlyGoal);

    const months = {};
    const mkCount = monthColsSorted.length;
    monthKeys.forEach((mk, idx) => {
        const salesTotal = L_SALES ? vAt(L_SALES, idx) : (vAt(L_GOODS, idx) + vAt(L_SVC, idx));
        const costTotal  = L_COSTT ? vAt(L_COSTT, idx) : (vAt(L_CGOODS, idx) + vAtAny_([L_CKIT], idx));
        const labor      = vAt(L_LAB, idx);
        const util       = vAt(L_UTIL, idx);
        const otherOpex  = L_OTHERO ? vAt(L_OTHERO, idx) : 0;
        const sgaTotal   = L_SGA ? vAt(L_SGA, idx) : (labor + util + otherOpex);
        const opProfit   = L_OP ? vAt(L_OP, idx) : ((salesTotal - costTotal) - sgaTotal);

        const xlRows = {
            hasSales: !!(L_SALES || (L_GOODS && L_SVC)),
            hasSalesCost: labelExistsAny_([L_COSTT, L_CGOODS, L_CKIT]) || labelExistsByIncludes_(['売上原価','原価']),
            hasGross: !!L_GROSS || labelExistsByIncludes_(['粗利','売上総利益','粗利益']),
            hasLabor: !!L_LAB || labelExistsByIncludes_(['人件費']),
            hasUtility: false,
            hasOtherOpex: !!L_OTHERO || labelExistsByIncludes_(['その他販管費','その他経費','雑費','地代家賃','租税公課','減価償却費']),
            hasSgaTotal: !!L_SGA || labelExistsByIncludes_(['販管費','販売費及び一般管理費']),
            hasOp: !!L_OP || labelExistsByIncludes_(['営業利益']),
            hasMgmt: false,
            hasOwner: false,
        };

        months[mk] = {
            kpis: {},
            pl: {
                _excelRows: xlRows,
                salesCost:    { actual: costTotal * 1000, budget: 0, prevYear: 0 },
                labor:        { actual: labor * 1000,     budget: 0, prevYear: 0 },
                utility:      { actual: util * 1000,      budget: 0, prevYear: 0 },
                otherOpex:    { actual: (sgaTotal - labor - util) * 1000, budget: sgaMonthlyGoal ? sgaMonthlyGoal * 1000 : 0, prevYear: 0 },
                mgmtFee:      { actual: 0, budget: 0, prevYear: 0 },
                ownerPayment: { actual: 0, budget: 0, prevYear: 0 },
            },
            summaryHtml: '',
        };
        months[mk].kpis.gor = { actual: salesTotal * 1000, budget: salesMonthlyGoal ? salesMonthlyGoal * 1000 : 0, prevYear: 0 };
        months[mk].kpis.gop = { actual: opProfit * 1000,   budget: opMonthlyGoal   ? opMonthlyGoal * 1000   : 0, prevYear: 0 };
    });

    const monthList = monthKeys.slice(0, mkCount).sort();
    return { monthList, months, _meta: { needGuess, headerRowIdx, period } };
}
