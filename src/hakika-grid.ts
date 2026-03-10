/**
 * Hakika Grid Engine — OOXML manipulation for legislation tables
 * 
 * Grid: [1870, 624, 624, 624, 5896] = 9638 dxa
 * 
 * Row patterns:
 * - 3 cells (section/chapter): side(1870) + num(624) + content(7144, gridSpan=3)
 * - 4 cells (rama1): side(1870) + num(624) + num2(624) + content(6520, gridSpan=2)
 * - 5 cells (rama2): side(1870) + e(624) + e(624) + num(624) + content(5896)
 */

const GRID = [1870, 624, 624, 624, 5896] as const;
const GRID_TOTAL = 9638;

// Style names (must match the template styles)
const STYLES = {
  block: 'TableBlock',
  head: 'TableHead',
  side: 'TableSideHeading',
  side2: 'TableSideHeading2',
  innerSide: 'TableInnerSideHeading',
  outdent: 'TableBlockOutdent',
  text: 'TableText',
  hesber: 'Hesber',
  hesber1st: 'Hesber1st',
  hesberHead: 'HeadDivreiHesber',
  hesberWriters: 'HesberWriters',
} as const;

// Font specification
const FONT_CS = 'David';
const FONT_ASCII = 'Arial';
const FONT_SIZE_CS = 26; // 13pt in half-points
const FONT_SIZE = 20;    // 10pt in half-points

/**
 * Determines the current "level" of a row by counting its cells.
 * 3 cells = level 0 (section), 4 cells = level 1 (rama1), 5 cells = level 2 (rama2)
 */
function getLevelFromCellCount(cellCount: number): number {
  if (cellCount <= 3) return 0;
  if (cellCount === 4) return 1;
  return 2; // 5 cells = max level for this grid
}

/**
 * Generate OOXML for a table row at a given level.
 * 
 * @param level 0 = section (3 cells), 1 = rama1 (4 cells), 2 = rama2+ (5 cells)
 * @param sideText Side heading text
 * @param numText Number text (e.g., "1.", "(1)", "(א)")
 * @param contentText Main content text
 * @param style Paragraph style for content cell
 */
export function buildRowOoxml(
  level: number,
  sideText: string,
  numText: string,
  contentText: string,
  style: string = STYLES.block,
): string {
  const fontRpr = `<w:rFonts w:ascii="${FONT_ASCII}" w:hAnsi="${FONT_ASCII}" w:cs="${FONT_CS}"/>` +
    `<w:sz w:val="${FONT_SIZE}"/><w:szCs w:val="${FONT_SIZE_CS}"/><w:rtl/>`;

  function cell(width: number, text: string, pStyle: string, gridSpan?: number): string {
    const spanXml = gridSpan && gridSpan > 1 ? `<w:gridSpan w:val="${gridSpan}"/>` : '';
    return `<w:tc>` +
      `<w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${spanXml}</w:tcPr>` +
      `<w:p><w:pPr><w:pStyle w:val="${pStyle}"/><w:bidi/></w:pPr>` +
      (text ? `<w:r><w:rPr>${fontRpr}</w:rPr><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>` : '') +
      `</w:p></w:tc>`;
  }

  let cells: string;

  if (level === 0) {
    // 3 cells: side(1870) + num(624) + content(7144, gridSpan=3)
    cells = cell(1870, sideText, STYLES.side) +
            cell(624, numText, STYLES.block) +
            cell(7144, contentText, style, 3);
  } else if (level === 1) {
    // 4 cells: side(1870) + empty(624) + num(624) + content(6520, gridSpan=2)
    cells = cell(1870, sideText, STYLES.side) +
            cell(624, '', STYLES.block) +
            cell(624, numText, STYLES.block) +
            cell(6520, contentText, style, 2);
  } else {
    // 5 cells: side(1870) + empty(624) + empty(624) + num(624) + content(5896)
    cells = cell(1870, sideText, STYLES.side) +
            cell(624, '', STYLES.block) +
            cell(624, '', STYLES.block) +
            cell(624, numText, STYLES.block) +
            cell(5896, contentText, style);
  }

  return `<w:tr>${cells}</w:tr>`;
}

/**
 * Generate OOXML for "level in" — transform a row to one level deeper.
 * Takes a 3-cell row → 4-cell, or 4-cell → 5-cell.
 * Returns the new row OOXML.
 */
export function levelInOoxml(
  currentLevel: number,
  sideText: string,
  numText: string,
  contentText: string,
  style: string = STYLES.block,
): string {
  const newLevel = Math.min(currentLevel + 1, 2);
  return buildRowOoxml(newLevel, sideText, numText, contentText, style);
}

/**
 * Generate OOXML for "level out" — transform a row to one level shallower.
 * Takes a 5-cell row → 4-cell, or 4-cell → 3-cell.
 */
export function levelOutOoxml(
  currentLevel: number,
  sideText: string,
  numText: string,
  contentText: string,
  style: string = STYLES.block,
): string {
  const newLevel = Math.max(currentLevel - 1, 0);
  return buildRowOoxml(newLevel, sideText, numText, contentText, style);
}

/**
 * Generate OOXML for a complete empty legislation table (for "new document").
 */
export function emptyTableOoxml(): string {
  const grid = GRID.map(w => `<w:gridCol w:w="${w}"/>`).join('');
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map(side => `<w:${side} w:val="dashSmallGap" w:sz="4" w:space="0" w:color="BFBFBF"/>`)
    .join('');

  const firstRow = buildRowOoxml(0, '', '1.', '', STYLES.block);

  return `<w:tbl>` +
    `<w:tblPr>` +
    `<w:bidiVisual/>` +
    `<w:tblW w:w="${GRID_TOTAL}" w:type="dxa"/>` +
    `<w:tblBorders>${borders}</w:tblBorders>` +
    `<w:tblLayout w:type="fixed"/>` +
    `<w:tblCellMar><w:top w:w="57" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>` +
    `<w:bottom w:w="57" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>` +
    `</w:tblPr>` +
    `<w:tblGrid>${grid}</w:tblGrid>` +
    firstRow +
    `</w:tbl>`;
}

function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export { GRID, GRID_TOTAL, STYLES, getLevelFromCellCount };
