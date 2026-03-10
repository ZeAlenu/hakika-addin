/**
 * Hakika Add-in — Word ribbon command handlers
 * 
 * Each function is called by a ribbon button click.
 * Uses Office.js Word API + insertOoxml for grid manipulation.
 */

import { buildRowOoxml, levelInOoxml, levelOutOoxml, emptyTableOoxml, STYLES, getLevelFromCellCount } from './hakika-grid';

// Wrap OOXML in the required Word document envelope
function wrapOoxml(bodyContent: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">` +
    `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">` +
    `<pkg:xmlData>` +
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:body>${bodyContent}</w:body>` +
    `</w:document>` +
    `</pkg:xmlData>` +
    `</pkg:part>` +
    `</pkg:package>`;
}

/**
 * Create a new legislation document with an empty table.
 */
async function newDocument(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Word.run(async (context) => {
      const body = context.document.body;
      
      // Insert title
      const titleOoxml = wrapOoxml(
        `<w:p><w:pPr><w:pStyle w:val="HeadHatzaotHok"/><w:bidi/><w:jc w:val="center"/></w:pPr>` +
        `<w:r><w:rPr><w:rFonts w:cs="David"/><w:b/><w:bCs/><w:szCs w:val="26"/><w:rtl/></w:rPr>` +
        `<w:t>הצעת חוק</w:t></w:r></w:p>`
      );
      body.insertOoxml(titleOoxml, Word.InsertLocation.end);
      
      // Insert empty legislation table
      const tableOoxml = wrapOoxml(emptyTableOoxml());
      body.insertOoxml(tableOoxml, Word.InsertLocation.end);
      
      await context.sync();
    });
  } catch (error) {
    console.error('newDocument error:', error);
  }
  event.completed();
}

/**
 * Add a new row at the current level after the current row.
 */
async function addRow(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load('parentTableCell');
      await context.sync();
      
      if (!selection.parentTableCell) {
        console.warn('Cursor is not in a table');
        event.completed();
        return;
      }
      
      const cell = selection.parentTableCell;
      const row = cell.parentRow;
      row.load('cellCount');
      await context.sync();
      
      const level = getLevelFromCellCount(row.cellCount);
      const newRowOoxml = wrapOoxml(buildRowOoxml(level, '', '', ''));
      
      // Insert after current row
      row.insertOoxml(newRowOoxml, Word.InsertLocation.after);
      await context.sync();
    });
  } catch (error) {
    console.error('addRow error:', error);
  }
  event.completed();
}

/**
 * Move current row one level deeper (rma pnima).
 */
async function levelIn(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load('parentTableCell');
      await context.sync();
      
      if (!selection.parentTableCell) {
        event.completed();
        return;
      }
      
      const row = selection.parentTableCell.parentRow;
      row.load('cellCount');
      const cells = row.cells;
      cells.load('items');
      await context.sync();
      
      const currentLevel = getLevelFromCellCount(row.cellCount);
      if (currentLevel >= 2) {
        // Already at max depth
        event.completed();
        return;
      }
      
      // Read current cell contents
      const cellTexts: string[] = [];
      for (const c of cells.items) {
        c.load('body');
      }
      await context.sync();
      
      for (const c of cells.items) {
        c.body.load('text');
      }
      await context.sync();
      
      const texts = cells.items.map(c => c.body.text.trim());
      
      // Extract side, num, content based on current level
      let sideText = texts[0] || '';
      let numText = '';
      let contentText = '';
      
      if (currentLevel === 0) {
        // 3 cells: side + num + content → going to level 1 (4 cells)
        numText = texts[1] || '';
        contentText = texts[2] || '';
      } else {
        // 4 cells: side + e + num + content → going to level 2 (5 cells)
        numText = texts[2] || '';
        contentText = texts[3] || '';
      }
      
      // Build replacement row at new level
      const newOoxml = wrapOoxml(levelInOoxml(currentLevel, sideText, numText, contentText));
      
      // Replace current row
      const rowRange = row.getRange();
      rowRange.insertOoxml(newOoxml, Word.InsertLocation.replace);
      await context.sync();
    });
  } catch (error) {
    console.error('levelIn error:', error);
  }
  event.completed();
}

/**
 * Move current row one level shallower (rama ahora).
 */
async function levelOut(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load('parentTableCell');
      await context.sync();
      
      if (!selection.parentTableCell) {
        event.completed();
        return;
      }
      
      const row = selection.parentTableCell.parentRow;
      row.load('cellCount');
      const cells = row.cells;
      cells.load('items');
      await context.sync();
      
      const currentLevel = getLevelFromCellCount(row.cellCount);
      if (currentLevel <= 0) {
        event.completed();
        return;
      }
      
      for (const c of cells.items) {
        c.load('body');
      }
      await context.sync();
      
      for (const c of cells.items) {
        c.body.load('text');
      }
      await context.sync();
      
      const texts = cells.items.map(c => c.body.text.trim());
      
      let sideText = texts[0] || '';
      let numText = '';
      let contentText = '';
      
      if (currentLevel === 1) {
        // 4 cells → 3 cells
        numText = texts[2] || '';
        contentText = texts[3] || '';
      } else {
        // 5 cells → 4 cells
        numText = texts[3] || '';
        contentText = texts[4] || '';
      }
      
      const newOoxml = wrapOoxml(levelOutOoxml(currentLevel, sideText, numText, contentText));
      const rowRange = row.getRange();
      rowRange.insertOoxml(newOoxml, Word.InsertLocation.replace);
      await context.sync();
    });
  } catch (error) {
    console.error('levelOut error:', error);
  }
  event.completed();
}

/**
 * Insert a new main section row (SeifRashi).
 */
async function insertMainSection(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load('parentTableCell');
      await context.sync();
      
      const newRow = wrapOoxml(buildRowOoxml(0, '', '', '', STYLES.block));
      
      if (selection.parentTableCell) {
        const row = selection.parentTableCell.parentRow;
        row.insertOoxml(newRow, Word.InsertLocation.after);
      } else {
        context.document.body.insertOoxml(newRow, Word.InsertLocation.end);
      }
      await context.sync();
    });
  } catch (error) {
    console.error('insertMainSection error:', error);
  }
  event.completed();
}

/**
 * Insert a chapter heading row.
 */
async function insertChapter(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load('parentTableCell');
      await context.sync();
      
      const newRow = wrapOoxml(buildRowOoxml(0, '', '', '', STYLES.head));
      
      if (selection.parentTableCell) {
        const row = selection.parentTableCell.parentRow;
        row.insertOoxml(newRow, Word.InsertLocation.after);
      } else {
        context.document.body.insertOoxml(newRow, Word.InsertLocation.end);
      }
      await context.sync();
    });
  } catch (error) {
    console.error('insertChapter error:', error);
  }
  event.completed();
}

/**
 * Apply paragraph style to selection.
 */
function makeStyleApplier(styleName: string) {
  return async function(event: Office.AddinCommands.Event): Promise<void> {
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        const paragraphs = selection.paragraphs;
        paragraphs.load('items');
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

const applyStyleContent = makeStyleApplier(STYLES.block);
const applyStyleHeading = makeStyleApplier(STYLES.head);
const applyStyleSideHeading = makeStyleApplier(STYLES.side);
const applyStyleDefinition = makeStyleApplier(STYLES.outdent);

/**
 * Fix all — normalize styles, column widths, and formatting.
 */
async function fixAll(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Word.run(async (context) => {
      const tables = context.document.body.tables;
      tables.load('items');
      await context.sync();
      
      for (const table of tables.items) {
        // Set table properties
        table.alignment = Word.Alignment.right;
        
        const rows = table.rows;
        rows.load('items');
        await context.sync();
        
        for (const row of rows.items) {
          const cells = row.cells;
          cells.load('items');
          await context.sync();
          
          // First cell should always be TableSideHeading
          if (cells.items.length > 0) {
            const firstCell = cells.items[0];
            const paras = firstCell.body.paragraphs;
            paras.load('items');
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
    console.error('fixAll error:', error);
  }
  event.completed();
}

// Register functions for ribbon buttons
Office.actions.associate('newDocument', newDocument);
Office.actions.associate('addRow', addRow);
Office.actions.associate('levelIn', levelIn);
Office.actions.associate('levelOut', levelOut);
Office.actions.associate('insertMainSection', insertMainSection);
Office.actions.associate('insertChapter', insertChapter);
Office.actions.associate('applyStyleContent', applyStyleContent);
Office.actions.associate('applyStyleHeading', applyStyleHeading);
Office.actions.associate('applyStyleSideHeading', applyStyleSideHeading);
Office.actions.associate('applyStyleDefinition', applyStyleDefinition);
Office.actions.associate('fixAll', fixAll);
