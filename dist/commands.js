"use strict";
(() => {
  // src/hakika-grid.ts
  var GRID = [1870, 624, 624, 624, 5896];
  var GRID_TOTAL = 9638;
  var STYLES = {
    block: "TableBlock",
    head: "TableHead",
    side: "TableSideHeading",
    side2: "TableSideHeading2",
    innerSide: "TableInnerSideHeading",
    outdent: "TableBlockOutdent",
    text: "TableText",
    hesber: "Hesber",
    hesber1st: "Hesber1st",
    hesberHead: "HeadDivreiHesber",
    hesberWriters: "HesberWriters"
  };
  var FONT_CS = "David";
  var FONT_ASCII = "Arial";
  var FONT_SIZE_CS = 26;
  var FONT_SIZE = 20;
  function getLevelFromCellCount(cellCount) {
    if (cellCount <= 3) return 0;
    if (cellCount === 4) return 1;
    return 2;
  }
  function buildRowOoxml(level, sideText, numText, contentText, style = STYLES.block) {
    const fontRpr = `<w:rFonts w:ascii="${FONT_ASCII}" w:hAnsi="${FONT_ASCII}" w:cs="${FONT_CS}"/><w:sz w:val="${FONT_SIZE}"/><w:szCs w:val="${FONT_SIZE_CS}"/><w:rtl/>`;
    function cell(width, text, pStyle, gridSpan) {
      const spanXml = gridSpan && gridSpan > 1 ? `<w:gridSpan w:val="${gridSpan}"/>` : "";
      return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${spanXml}</w:tcPr><w:p><w:pPr><w:pStyle w:val="${pStyle}"/><w:bidi/></w:pPr>` + (text ? `<w:r><w:rPr>${fontRpr}</w:rPr><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>` : "") + `</w:p></w:tc>`;
    }
    let cells;
    if (level === 0) {
      cells = cell(1870, sideText, STYLES.side) + cell(624, numText, STYLES.block) + cell(7144, contentText, style, 3);
    } else if (level === 1) {
      cells = cell(1870, sideText, STYLES.side) + cell(624, "", STYLES.block) + cell(624, numText, STYLES.block) + cell(6520, contentText, style, 2);
    } else {
      cells = cell(1870, sideText, STYLES.side) + cell(624, "", STYLES.block) + cell(624, "", STYLES.block) + cell(624, numText, STYLES.block) + cell(5896, contentText, style);
    }
    return `<w:tr>${cells}</w:tr>`;
  }
  function levelInOoxml(currentLevel, sideText, numText, contentText, style = STYLES.block) {
    const newLevel = Math.min(currentLevel + 1, 2);
    return buildRowOoxml(newLevel, sideText, numText, contentText, style);
  }
  function levelOutOoxml(currentLevel, sideText, numText, contentText, style = STYLES.block) {
    const newLevel = Math.max(currentLevel - 1, 0);
    return buildRowOoxml(newLevel, sideText, numText, contentText, style);
  }
  function emptyTableOoxml() {
    const grid = GRID.map((w) => `<w:gridCol w:w="${w}"/>`).join("");
    const borders = ["top", "left", "bottom", "right", "insideH", "insideV"].map((side) => `<w:${side} w:val="dashSmallGap" w:sz="4" w:space="0" w:color="BFBFBF"/>`).join("");
    const firstRow = buildRowOoxml(0, "", "1.", "", STYLES.block);
    return `<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="${GRID_TOTAL}" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="57" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="57" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid}</w:tblGrid>` + firstRow + `</w:tbl>`;
  }
  function escapeXml(text) {
    return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");
  }

  // src/commands.ts
  function wrapOoxml(bodyContent) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${bodyContent}</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>`;
  }
  async function newDocument(event) {
    try {
      await Word.run(async (context) => {
        const body = context.document.body;
        const titleOoxml = wrapOoxml(
          `<w:p><w:pPr><w:pStyle w:val="HeadHatzaotHok"/><w:bidi/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:cs="David"/><w:b/><w:bCs/><w:szCs w:val="26"/><w:rtl/></w:rPr><w:t>\u05D4\u05E6\u05E2\u05EA \u05D7\u05D5\u05E7</w:t></w:r></w:p>`
        );
        body.insertOoxml(titleOoxml, Word.InsertLocation.end);
        const tableOoxml = wrapOoxml(emptyTableOoxml());
        body.insertOoxml(tableOoxml, Word.InsertLocation.end);
        await context.sync();
      });
    } catch (error) {
      console.error("newDocument error:", error);
    }
    event.completed();
  }
  async function addRow(event) {
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("parentTableCell");
        await context.sync();
        if (!selection.parentTableCell) {
          console.warn("Cursor is not in a table");
          event.completed();
          return;
        }
        const cell = selection.parentTableCell;
        const row = cell.parentRow;
        row.load("cellCount");
        await context.sync();
        const level = getLevelFromCellCount(row.cellCount);
        const newRowOoxml = wrapOoxml(buildRowOoxml(level, "", "", ""));
        row.insertOoxml(newRowOoxml, Word.InsertLocation.after);
        await context.sync();
      });
    } catch (error) {
      console.error("addRow error:", error);
    }
    event.completed();
  }
  async function levelIn(event) {
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("parentTableCell");
        await context.sync();
        if (!selection.parentTableCell) {
          event.completed();
          return;
        }
        const row = selection.parentTableCell.parentRow;
        row.load("cellCount");
        const cells = row.cells;
        cells.load("items");
        await context.sync();
        const currentLevel = getLevelFromCellCount(row.cellCount);
        if (currentLevel >= 2) {
          event.completed();
          return;
        }
        const cellTexts = [];
        for (const c of cells.items) {
          c.load("body");
        }
        await context.sync();
        for (const c of cells.items) {
          c.body.load("text");
        }
        await context.sync();
        const texts = cells.items.map((c) => c.body.text.trim());
        let sideText = texts[0] || "";
        let numText = "";
        let contentText = "";
        if (currentLevel === 0) {
          numText = texts[1] || "";
          contentText = texts[2] || "";
        } else {
          numText = texts[2] || "";
          contentText = texts[3] || "";
        }
        const newOoxml = wrapOoxml(levelInOoxml(currentLevel, sideText, numText, contentText));
        const rowRange = row.getRange();
        rowRange.insertOoxml(newOoxml, Word.InsertLocation.replace);
        await context.sync();
      });
    } catch (error) {
      console.error("levelIn error:", error);
    }
    event.completed();
  }
  async function levelOut(event) {
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("parentTableCell");
        await context.sync();
        if (!selection.parentTableCell) {
          event.completed();
          return;
        }
        const row = selection.parentTableCell.parentRow;
        row.load("cellCount");
        const cells = row.cells;
        cells.load("items");
        await context.sync();
        const currentLevel = getLevelFromCellCount(row.cellCount);
        if (currentLevel <= 0) {
          event.completed();
          return;
        }
        for (const c of cells.items) {
          c.load("body");
        }
        await context.sync();
        for (const c of cells.items) {
          c.body.load("text");
        }
        await context.sync();
        const texts = cells.items.map((c) => c.body.text.trim());
        let sideText = texts[0] || "";
        let numText = "";
        let contentText = "";
        if (currentLevel === 1) {
          numText = texts[2] || "";
          contentText = texts[3] || "";
        } else {
          numText = texts[3] || "";
          contentText = texts[4] || "";
        }
        const newOoxml = wrapOoxml(levelOutOoxml(currentLevel, sideText, numText, contentText));
        const rowRange = row.getRange();
        rowRange.insertOoxml(newOoxml, Word.InsertLocation.replace);
        await context.sync();
      });
    } catch (error) {
      console.error("levelOut error:", error);
    }
    event.completed();
  }
  async function insertMainSection(event) {
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("parentTableCell");
        await context.sync();
        const newRow = wrapOoxml(buildRowOoxml(0, "", "", "", STYLES.block));
        if (selection.parentTableCell) {
          const row = selection.parentTableCell.parentRow;
          row.insertOoxml(newRow, Word.InsertLocation.after);
        } else {
          context.document.body.insertOoxml(newRow, Word.InsertLocation.end);
        }
        await context.sync();
      });
    } catch (error) {
      console.error("insertMainSection error:", error);
    }
    event.completed();
  }
  async function insertChapter(event) {
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("parentTableCell");
        await context.sync();
        const newRow = wrapOoxml(buildRowOoxml(0, "", "", "", STYLES.head));
        if (selection.parentTableCell) {
          const row = selection.parentTableCell.parentRow;
          row.insertOoxml(newRow, Word.InsertLocation.after);
        } else {
          context.document.body.insertOoxml(newRow, Word.InsertLocation.end);
        }
        await context.sync();
      });
    } catch (error) {
      console.error("insertChapter error:", error);
    }
    event.completed();
  }
  function makeStyleApplier(styleName) {
    return async function(event) {
      try {
        await Word.run(async (context) => {
          const selection = context.document.getSelection();
          const paragraphs = selection.paragraphs;
          paragraphs.load("items");
          await context.sync();
          for (const p of paragraphs.items) {
            p.style = styleName;
          }
          await context.sync();
        });
      } catch (error) {
        console.error(`applyStyle ${styleName} error:`, error);
      }
      event.completed();
    };
  }
  var applyStyleContent = makeStyleApplier(STYLES.block);
  var applyStyleHeading = makeStyleApplier(STYLES.head);
  var applyStyleSideHeading = makeStyleApplier(STYLES.side);
  var applyStyleDefinition = makeStyleApplier(STYLES.outdent);
  async function fixAll(event) {
    try {
      await Word.run(async (context) => {
        const tables = context.document.body.tables;
        tables.load("items");
        await context.sync();
        for (const table of tables.items) {
          table.alignment = Word.Alignment.right;
          const rows = table.rows;
          rows.load("items");
          await context.sync();
          for (const row of rows.items) {
            const cells = row.cells;
            cells.load("items");
            await context.sync();
            if (cells.items.length > 0) {
              const firstCell = cells.items[0];
              const paras = firstCell.body.paragraphs;
              paras.load("items");
              await context.sync();
              for (const p of paras.items) {
                p.style = STYLES.side;
              }
            }
          }
        }
        await context.sync();
      });
    } catch (error) {
      console.error("fixAll error:", error);
    }
    event.completed();
  }
  Office.actions.associate("newDocument", newDocument);
  Office.actions.associate("addRow", addRow);
  Office.actions.associate("levelIn", levelIn);
  Office.actions.associate("levelOut", levelOut);
  Office.actions.associate("insertMainSection", insertMainSection);
  Office.actions.associate("insertChapter", insertChapter);
  Office.actions.associate("applyStyleContent", applyStyleContent);
  Office.actions.associate("applyStyleHeading", applyStyleHeading);
  Office.actions.associate("applyStyleSideHeading", applyStyleSideHeading);
  Office.actions.associate("applyStyleDefinition", applyStyleDefinition);
  Office.actions.associate("fixAll", fixAll);
})();
