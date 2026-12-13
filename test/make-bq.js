// Messy "BQ Details" style data for tests.
//   const { makeBQ, makeBQ2, makeRates } = require('./make-bq.js')
//   makeBQ(rows, seed)  -> 2D array: [ empty row, header row, ...rows data rows ]   (deterministic for a seed)
//   opts.messy (default true): title rows, subtotal rows, text numbers, errors, blanks ... ; false = clean numbers only
//   opts.extraCols: add N more plain number columns (to get 15+ columns)
'use strict'

function rng(seed) { // mulberry32
    let a = (seed >>> 0) || 1
    return function () {
        a |= 0; a = a + 0x6D2B79F5 | 0
        let t = Math.imul(a ^ a >>> 15, 1 | a)
        t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t
        return ((t ^ t >>> 14) >>> 0) / 4294967296
    }
}

const HEAD = ['Item', 'Section', 'BQ Description', 'Description', 'Unit', 'Rate', 'Contract Qty', 'Contract Amount',
    'PODIUM\n(Qty)', 'FACILITIES\n(Qty)', 'TOWER\n(Qty)', 'Unallocated', 'Date', 'Code', 'Remarks']

const SECTIONS = ['A) PRELIMINARIES', 'B) EXTERNAL WALLS', 'C) INTERNAL WALLS', 'D) FLOOR FINISHES', 'E) CEILING FINISHES',
    'F) DOORS & WINDOWS', 'G) KERJA-KERJA LUAR', 'H) 机电工程 (M&E)']
const BQDESC = ['Bomba approved bricks in cement mortar (1:3)', 'Reinforced concrete Grade 30', 'Ceramic tiles 300 x 300mm',
    'Plasterboard ceiling on metal frame', 'Kerja tanah dan pemotongan', '防水层 Waterproofing membrane', 'Aluminium framed glazing']
const DESC = ['230mm thick', '115mm thick', '110mm thick wall', '20mm thick screed', 'Ditto but 150mm', 'To walls', 'To floors',
    'Tebal 100mm', '厚度 50mm', 'Extra over for corners', 'Allow for all wastage, laps, cutting and fixing complete as per drawings and specification'.repeat(1)]
const UNITS = ['M2', 'm2', 'M3', 'No', 'NO', 'Nr', 'm', 'M', 'LS', 'kg', 'Item']
const LONG = 'All works shall be carried out strictly in accordance with the specification, drawings and the instructions of the S.O.; '.repeat(12)

function pick(r, a) { return a[Math.floor(r() * a.length)] }

function makeBQ(rows, seed, opts) {
    opts = opts || {}
    const messy = opts.messy !== false
    const extra = opts.extraCols || 0
    const r = rng(seed === undefined ? 1 : seed)
    const head = HEAD.slice()
    for (let k = 0; k < extra; k++) head.push('Extra ' + (k + 1))
    const W = head.length
    const out = [new Array(W).fill(null), head]
    let section = -1, item = 0, sinceSection = 999, secRows = 0
    const blankRow = () => new Array(W).fill(null)
    for (let n = 0; n < rows; n++) {
        // a new section about every 12 - 40 rows: section name on the first row only
        const newSection = sinceSection > 12 + Math.floor(r() * 28)
        if (newSection) {
            if (messy && section >= 0 && secRows > 0 && n < rows - 3) {
                // subtotal row for the old section
                const sub = blankRow()
                sub[3] = pick(r, ['Sub-total', 'SUBTOTAL', 'Sub Total c/f'])
                sub[7] = Math.round(r() * 1e6) / 100
                out.push(sub); n++
                if (r() < 0.5) { out.push(blankRow()); n++ }
                if (n >= rows) break
            }
            section = (section + 1) % SECTIONS.length
            sinceSection = 0; secRows = 0
            if (messy && r() < 0.6 && n < rows - 2) {
                // a title / heading row in the data
                const t = blankRow()
                t[2] = pick(r, ['BILL NO. ' + (section + 1), 'SECTION ' + SECTIONS[section], '(Continued)', 'Note: rates include wastage'])
                out.push(t); n++
                if (n >= rows) break
            }
        }
        const row = blankRow()
        item++
        const x = r()
        // Item: numbers, text numbers with leading zeros, letters
        row[0] = !messy ? item : (x < 0.6 ? item : x < 0.75 ? ('00' + item).slice(-3) : x < 0.85 ? item + 'a' : x < 0.92 ? String(item) : (r() < 0.5 ? 'A' : 'b') + item)
        row[1] = sinceSection === 0 ? (messy && r() < 0.2 ? SECTIONS[section] + '  ' : (messy && r() < 0.1 ? SECTIONS[section].toLowerCase() : SECTIONS[section])) : (messy ? null : SECTIONS[section])
        row[2] = sinceSection === 0 || r() < 0.2 ? pick(r, BQDESC) : (messy ? null : pick(r, BQDESC))
        row[3] = pick(r, DESC) + (messy && r() < 0.1 ? '  ' : '') + (messy && r() < 0.05 ? '\nsecond line' : '')
        row[4] = messy ? pick(r, UNITS) + (r() < 0.05 ? ' ' : '') : 'M2'
        const rate = Math.round((5 + r() * 500) * 100) / 100
        const q = [0, 0, 0, 0].map(() => (r() < 0.25 ? null : Math.round(r() * 2000 * 100) / 100))
        const qty = Math.round(q.reduce((a, b) => a + (b || 0), 0) * 100) / 100
        row[5] = rate; row[6] = qty; row[7] = Math.round(rate * qty * 100) / 100
        row[8] = q[0]; row[9] = q[1]; row[10] = q[2]; row[11] = q[3]
        row[12] = 45292 + Math.floor(r() * 700)   // date serial
        row[13] = ('000' + Math.floor(r() * 400)).slice(-3) // code with leading zeros (text)
        row[14] = null
        for (let k = 0; k < extra; k++) row[15 + k] = Math.round(r() * 10000) / 100
        if (messy) {
            const m = r()
            if (m < 0.04) row[5] = 'RM ' + rate
            else if (m < 0.08) row[5] = rate.toLocaleString('en-US', { minimumFractionDigits: 2 }) // "1,200.50"
            else if (m < 0.10) row[5] = '#N/A'
            else if (m < 0.12) row[5] = 'Rate only'
            const m2 = r()
            if (m2 < 0.03) { row[6] = '(' + Math.round(qty) + ')'; }
            else if (m2 < 0.06) row[6] = (qty).toLocaleString('en-US', { minimumFractionDigits: 2 })
            else if (m2 < 0.08) row[6] = '#DIV/0!'
            else if (m2 < 0.10) row[6] = 0
            else if (m2 < 0.12) row[6] = -qty
            const m3 = r()
            if (m3 < 0.03) row[7] = '#VALUE!'
            else if (m3 < 0.05) row[7] = 'RM ' + row[7]
            else if (m3 < 0.06) row[7] = '12%'
            const m4 = r()
            if (m4 < 0.05) row[8] = ' ' + (q[0] === null ? '' : q[0]) + ' '
            else if (m4 < 0.08) row[9] = '-'
            else if (m4 < 0.10) row[10] = 'incl.'
            else if (m4 < 0.11) row[11] = true
            const m5 = r()
            if (m5 < 0.1) row[12] = '31/12/2024'
            else if (m5 < 0.2) row[12] = '31-Dec-2024'
            else if (m5 < 0.25) row[12] = '2024-02-30'
            else if (m5 < 0.3) row[12] = null
            const m6 = r()
            if (m6 < 0.04) row[14] = '=A1'
            else if (m6 < 0.08) row[14] = '+60 12-345 6789'
            else if (m6 < 0.10) row[14] = LONG
            else if (m6 < 0.13) row[14] = 'Lihat lukisan / 见图纸'
            else if (m6 < 0.15) row[14] = false
            else if (m6 < 0.17) row[14] = '-5'
            else if (m6 < 0.19) row[14] = ' '
            // fully blank row now and then (merged-looking gaps)
            if (r() < 0.03 && n < rows - 2) { out.push(row); out.push(blankRow()); n++; sinceSection++; secRows++; continue }
        }
        out.push(row)
        sinceSection++; secRows++
    }
    // keep exactly rows data rows (+2), ending with a TOTAL row when messy
    while (out.length > rows + 2) out.pop()
    while (out.length < rows + 2) out.push(blankRow())
    if (messy && rows >= 3) {
        const tot = blankRow()
        tot[3] = 'TOTAL'
        tot[7] = 123456789.12
        out[out.length - 1] = tot
    }
    return out
}

// A second BQ table with other column names / order (for Append with Smart matching).
function makeBQ2(rows, seed) {
    const r = rng((seed === undefined ? 1 : seed) + 1000)
    const head = ['item no', 'SECTION ', 'Desc', 'UOM', 'Unit Rate', 'Quantity', 'Amt', 'Podium (Qty)', 'Facilities_Qty', 'TOWER QTY', 'Unalocated', 'Remark', 'Block']
    const out = [head]
    for (let n = 0; n < rows; n++) {
        const rate = Math.round((5 + r() * 500) * 100) / 100
        const q = [0, 0, 0, 0].map(() => Math.round(r() * 500))
        const qty = q.reduce((a, b) => a + b, 0)
        out.push([900 + n, pick(r, SECTIONS), pick(r, DESC), pick(r, UNITS), rate, qty, Math.round(rate * qty * 100) / 100, q[0], q[1], q[2], q[3], n % 7 === 0 ? 'VO' : null, 'B' + (1 + n % 3)])
    }
    return out
}

// A rate table for Merge: keys with other name / case / leading zeros / duplicates.
function makeRates() {
    return [
        ['UOM', 'unit rate', 'Trade', 'Code No'],
        ['m2', 10, 'Finishes', '007'],
        ['M3', 250, 'Concrete', '010'],
        ['No', 5, 'Sundries', 7],
        ['NO', 6, 'Sundries (dup)', '7'],
        ['m', 12.5, 'Linear', '0007'],
        ['kg', 4.2, 'Steel', null],
        ['Tonne', 4200, 'Steel', '123'],
        [null, 1, 'Blank key', null]
    ]
}

module.exports = { makeBQ, makeBQ2, makeRates, HEAD, SECTIONS, rng }
if (require.main === module) {
    const d = makeBQ(+process.argv[2] || 20, +process.argv[3] || 1)
    d.forEach(r => console.log(JSON.stringify(r.map(v => (typeof v === 'string' && v.length > 30 ? v.slice(0, 27) + '...' : v)))))
}
