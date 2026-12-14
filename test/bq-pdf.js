// A part of the user's real bill (P63C-03B-BQ.pdf, pages 1, 2 and 10), as the query gives it:
// one row for each item and area (after "Unpivot columns"), Total / Rate / Amount repeated on every row.
const SEC_A = 'A) STAIR FINISHES (Labour and Material)', SEC_B = 'B) EXTERNAL WALLS (Labour Only)', SEC_I = 'I) Sundries (Labour Only)'
const H_A = '"KG-MIX" or approved equivalent skimcoating; including PVC corner bend to all junctions and corners; all in accordance with the manufacturer\'s instruction, trowelled smooth:-'
const H_B1 = 'Bomba approved fire-rated cement and sand bricks in cement mortar (1:3) with an approved plasticiser as described; including 10mm diameter mild steel bonding ties and damp proof course:-'
const H_B2 = 'Cement and sand bricks in cement mortar (1:3) with an approved plasticiser as described; including 10mm diameter mild steel bonding ties and damp proof course:-'
// [section, heading, item, description, unit, podium, facilities, tower, unallocated, rate]
const ITEMS = [
    [SEC_A, H_A, 'A.1', '3mm Plaster to soffits of landing slabs.', 'M2', 369, 38, 892, null, 7.4],
    [SEC_A, H_A, 'A.2', '3mm Plaster to sloping soffits of staircases.', 'M2', 389, 60, 1590, null, 7.4],
    [SEC_A, H_A, 'A.3', '3mm Plaster in two coats to raking sides of open stringers, 390mm (extreme) wide.', 'M', 469, 58, 2434, null, 6.6],
    [SEC_B, H_B1, 'B.1', '230mm thick.', 'M2', 269, 0, 0, null, 34],
    [SEC_B, H_B1, 'B.2', '110mm Thick; reinforced with and including course reinforcement as described at every fourth course, well lapped.', 'M2', 1208, 532, 348, null, 17],
    [SEC_B, H_B2, 'B.3', '230mm thick.', 'M2', 44, 0, 0, null, 34],
    [SEC_B, H_B2, 'B.4', '110mm Thick; reinforced with and including course reinforcement as described at every fourth course, well lapped.', 'M2', 207, 1438, 170, null, 17],
    [SEC_B, H_B2, 'B.5', '75mm Thick; Ditto.', 'M2', 130, 82, 1873, null, 17],
    [SEC_I, '', 'I.1', 'To form lift door jamb includng rc lintol hood above\n12 nos x 55 flr, 6 nos x 14 flr', 'Nos', 120, 12, 630, null, 85],
    [SEC_I, '', 'I.2', 'Window sub-frame gap infill (measured 1 side only for each frame)', 'm', null, null, null, 31793, 6],
    [SEC_I, '', 'I.3', 'To supply labour to install Temporary sub-frame for main door', 'nos', null, null, 498, null, 32]
]
const AREAS = ['PODIUM', 'FACILITIES', 'TOWER', 'Unallocated']
// long: Sq, Section, BQ Description, Item, Description, Unit, Contract Rate (RM), Area, Qty, Contract Amount, Total Qty
function longTable() {
    const rows = []
    ITEMS.forEach((it, i) => {
        const tot = it.slice(5, 9).reduce((a, b) => a + (b || 0), 0)
        AREAS.forEach((a, k) => { rows.push([i + 1, it[0], it[1], it[2], it[3], it[4], it[9], a, it[5 + k], Math.round(tot * it[9] * 100) / 100, tot]) })
    })
    return { columns: ['Sq', 'Section', 'BQ Description', 'Item', 'Description', 'Unit', 'Contract Rate (RM)', 'Area', 'Qty', 'Contract Amount', 'Total Qty'], rows: rows, formats: [] }
}
// wide: as on the sheet "BQ Details" (one row for each item, header names with line breaks)
function wideTable() {
    const rows = ITEMS.map((it, i) => {
        const tot = it.slice(5, 9).reduce((a, b) => a + (b || 0), 0)
        return [i + 1, it[0], it[1], it[2], it[3], it[4], it[9], tot, Math.round(tot * it[9] * 100) / 100, it[5], it[6], it[7], it[8]]
    })
    return { columns: ['Sq', 'Section', 'BQ Description', 'Item', 'Description', 'Unit', 'Contract Rate (RM)', 'Contract Qty', 'Contract Amount', 'PODIUM\n(Qty)', 'FACILITIES\n(Qty)', 'TOWER\n(Qty)', 'Unallocated'], rows: rows, formats: [] }
}
module.exports = { longTable, wideTable, ITEMS, AREAS }
