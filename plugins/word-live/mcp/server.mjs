import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import readline from "node:readline";

const BRIDGE_HOST = "127.0.0.1";
const BRIDGE_PORT = 8766;
const DATA_DIRECTORY = process.env.WORD_LIVE_DATA_DIR || path.join(
  process.env.LOCALAPPDATA || path.join(os.homedir(), "AppData", "Local"),
  "WordLive",
);
const TOKEN_FILE = path.join(DATA_DIRECTORY, "bridge-token.txt");

const booleanSave = {
  type: "boolean",
  description: "Save the Word document after the edit. Defaults to true.",
  default: true,
};

const documentSelector = {
  type: "string",
  description: "Open Word document to target. Accepts an exact document name, full path, or unique filename without extension. Omit to use the active document.",
};

const tableNumber = {
  type: "integer",
  minimum: 1,
  description: "One-based table number returned by word_list_tables.",
};

const tableData = {
  type: "array",
  description: "Rows of cell values.",
  items: {
    type: "array",
    items: { type: ["string", "number", "boolean", "null"] },
  },
};

const formattingScope = {
  type: "string",
  enum: ["document", "selection", "paragraphs"],
  default: "document",
  description: "Format the whole document, the current Word selection, or a one-based paragraph range.",
};

const paragraphRangeProperties = {
  scope: formattingScope,
  startParagraph: {
    type: "integer",
    minimum: 1,
    description: "First one-based paragraph when scope is paragraphs. Defaults to 1.",
  },
  endParagraph: {
    type: "integer",
    minimum: 1,
    description: "Last one-based paragraph when scope is paragraphs. Defaults to startParagraph.",
  },
};

const tools = [
  {
    name: "word_live_status",
    description: "Check Word Live Bridge and return the selected open Word document name, path and saved state.",
    inputSchema: {
      type: "object",
      properties: { document: documentSelector },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_list_documents",
    description: "List every document currently open in Microsoft Word. Use this before a request that names one or more documents.",
    inputSchema: { type: "object", properties: {}, additionalProperties: false },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_get_text",
    description: "Read plain text from a selected open Word document or its current selection.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        scope: { type: "string", enum: ["document", "selection"], default: "document" },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_replace_document",
    description: "Replace all content in a selected open Word document. Use only when the user explicitly asked to clear or replace the whole document.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        text: { type: "string", description: "Complete replacement text." },
        preserveFormatting: {
          type: "boolean",
          default: false,
          description: "Keep the previous direct formatting. Defaults to false so code styling such as Consolas does not leak into replacement prose.",
        },
        save: booleanSave,
      },
      required: ["text"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_replace_selection",
    description: "Replace the current selection in a selected open Word document with plain text.",
    inputSchema: {
      type: "object",
      properties: { document: documentSelector, text: { type: "string" }, save: booleanSave },
      required: ["text"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_insert_text",
    description: "Insert plain text at the start or end of a selected open Word document.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        text: { type: "string" },
        location: { type: "string", enum: ["start", "end"], default: "end" },
        save: booleanSave,
      },
      required: ["text"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_replace_text",
    description: "Replace exact text in a selected open Word document, with optional all-occurrences and case matching.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        find: { type: "string", minLength: 1 },
        replace: { type: "string" },
        all: { type: "boolean", default: true },
        matchCase: { type: "boolean", default: true },
        save: booleanSave,
      },
      required: ["find", "replace"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_insert_python_code",
    description: "Insert complete Python code into Word and apply Word-native syntax colouring, Consolas font and code-block styling in one operation.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        code: { type: "string", description: "Complete Python source code to insert and colour." },
        target: { type: "string", enum: ["document", "selection", "end"], default: "end" },
        save: booleanSave,
      },
      required: ["code"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_get_formatting",
    description: "Read the current font, paragraph and page-layout formatting from a Word document, selection or paragraph range.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...paragraphRangeProperties,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_clear_formatting",
    description: "Remove direct text, paragraph, highlight and background formatting from a document, selection or paragraph range.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...paragraphRangeProperties,
        resetToNormal: {
          type: "boolean",
          default: true,
          description: "Also apply Word's built-in Normal style before clearing direct formatting.",
        },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_format_text",
    description: "Format text in a Word document, selection or paragraph range: font, size, colours, bold, italic, capitals, strike-through and underline.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...paragraphRangeProperties,
        fontName: { type: "string", minLength: 1 },
        fontSize: { type: "number", minimum: 1, maximum: 200 },
        fontColor: { type: "string", pattern: "^#[0-9A-Fa-f]{6}$" },
        backgroundColor: { type: "string", pattern: "^(none|#[0-9A-Fa-f]{6})$" },
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        allCaps: { type: "boolean" },
        smallCaps: { type: "boolean" },
        strikeThrough: { type: "boolean" },
        underline: { type: "string", enum: ["none", "single", "double"] },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_format_paragraphs",
    description: "Format Word paragraphs: alignment, line spacing, spacing before/after, indents, pagination and widow/orphan control.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...paragraphRangeProperties,
        alignment: { type: "string", enum: ["left", "center", "right", "justify"] },
        lineSpacing: { type: "string", enum: ["single", "1.5", "double"] },
        spaceBeforePt: { type: "number", minimum: 0, maximum: 1584 },
        spaceAfterPt: { type: "number", minimum: 0, maximum: 1584 },
        firstLineIndentCm: { type: "number", minimum: -20, maximum: 20 },
        leftIndentCm: { type: "number", minimum: -20, maximum: 20 },
        rightIndentCm: { type: "number", minimum: -20, maximum: 20 },
        keepWithNext: { type: "boolean" },
        keepTogether: { type: "boolean" },
        pageBreakBefore: { type: "boolean" },
        widowControl: { type: "boolean" },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_apply_style",
    description: "Apply a locale-independent built-in Word style to a document, selection or paragraph range.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...paragraphRangeProperties,
        style: {
          type: "string",
          enum: ["normal", "body-text", "heading1", "heading2", "heading3", "heading4", "heading5", "heading6", "heading7", "heading8", "heading9", "caption", "quote"],
        },
        clearDirectFormatting: {
          type: "boolean",
          default: true,
          description: "Clear manual font and paragraph overrides so the selected style is visually effective.",
        },
        save: booleanSave,
      },
      required: ["style"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_set_page_layout",
    description: "Set page size, orientation, margins, gutter and header/footer distances for every section of an open Word document.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        paperSize: { type: "string", enum: ["a4", "letter", "legal"] },
        orientation: { type: "string", enum: ["portrait", "landscape"] },
        topMarginCm: { type: "number", minimum: 0, maximum: 20 },
        bottomMarginCm: { type: "number", minimum: 0, maximum: 20 },
        leftMarginCm: { type: "number", minimum: 0, maximum: 20 },
        rightMarginCm: { type: "number", minimum: 0, maximum: 20 },
        gutterCm: { type: "number", minimum: 0, maximum: 10 },
        headerDistanceCm: { type: "number", minimum: 0, maximum: 10 },
        footerDistanceCm: { type: "number", minimum: 0, maximum: 10 },
        differentFirstPage: { type: "boolean" },
        mirrorMargins: { type: "boolean" },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_apply_academic_format",
    description: "Apply a complete Polish thesis-style layout in one operation: A4, academic margins, Times New Roman body text, justified 1.5-spaced paragraphs, first-line indents and automatically detected numbered headings.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        bodyFontName: { type: "string", minLength: 1, default: "Times New Roman" },
        bodyFontSize: { type: "number", minimum: 8, maximum: 24, default: 12 },
        chapterHeadingSize: { type: "number", minimum: 8, maximum: 36, default: 14 },
        sectionHeadingSize: { type: "number", minimum: 8, maximum: 36, default: 12 },
        lineSpacing: { type: "string", enum: ["single", "1.5", "double"], default: "1.5" },
        firstLineIndentCm: { type: "number", minimum: 0, maximum: 5, default: 1.25 },
        topMarginCm: { type: "number", minimum: 0, maximum: 10, default: 2.5 },
        bottomMarginCm: { type: "number", minimum: 0, maximum: 10, default: 2.5 },
        leftMarginCm: { type: "number", minimum: 0, maximum: 10, default: 3.5 },
        rightMarginCm: { type: "number", minimum: 0, maximum: 10, default: 2.5 },
        headingDetection: { type: "boolean", default: true },
        chapterPageBreak: { type: "boolean", default: true },
        chapterAlignment: { type: "string", enum: ["left", "center"], default: "left" },
        clearDirectFormatting: {
          type: "boolean",
          default: true,
          description: "Remove old direct formatting, including code fonts and shading, before applying the academic profile.",
        },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_get_pages",
    description: "Repaginate an open Word document and return what is on each physical page, including page/section numbers, character positions, text and document statistics.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        startPage: { type: "integer", minimum: 1, default: 1 },
        endPage: { type: "integer", minimum: 1, description: "Last page to return. Defaults to the final page." },
        includeText: { type: "boolean", default: true },
        includeFootnotes: { type: "boolean", default: true },
        maxCharsPerPage: { type: "integer", minimum: 100, maximum: 50000, default: 6000 },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_insert_break",
    description: "Insert a native Word page break or section break at the document start/end, current selection, character position, or before/after a one-based paragraph.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        type: {
          type: "string",
          enum: ["page", "section-next-page", "section-continuous", "section-even-page", "section-odd-page"],
        },
        location: {
          type: "string",
          enum: ["start", "end", "selection", "position", "before-paragraph", "after-paragraph"],
          default: "selection",
        },
        paragraph: { type: "integer", minimum: 1, description: "One-based paragraph for before-paragraph or after-paragraph." },
        characterPosition: { type: "integer", minimum: 0, description: "Word range position for location=position; word_get_pages returns page positions." },
        save: booleanSave,
      },
      required: ["type"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_list_tables_of_contents",
    description: "List native automatic tables of contents in an open Word document, including their page, range and heading-level settings.",
    inputSchema: {
      type: "object",
      properties: { document: documentSelector },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_insert_table_of_contents",
    description: "Insert a native automatic Word table of contents built from Heading styles, with an optional title and page break; update the existing TOC instead of duplicating it by default.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        location: {
          type: "string",
          enum: ["start", "end", "selection", "position", "before-paragraph", "after-paragraph"],
          default: "start",
        },
        paragraph: { type: "integer", minimum: 1 },
        characterPosition: { type: "integer", minimum: 0 },
        title: { type: "string", default: "Spis treści" },
        titleFontName: { type: "string", minLength: 1, default: "Times New Roman" },
        titleFontSize: { type: "number", minimum: 8, maximum: 36, default: 14 },
        titleAlignment: { type: "string", enum: ["left", "center", "right"], default: "left" },
        upperHeadingLevel: { type: "integer", minimum: 1, maximum: 9, default: 1 },
        lowerHeadingLevel: { type: "integer", minimum: 1, maximum: 9, default: 3 },
        includePageNumbers: { type: "boolean", default: true },
        rightAlignPageNumbers: { type: "boolean", default: true },
        useHyperlinks: { type: "boolean", default: true },
        updateIfExists: { type: "boolean", default: true },
        pageBreakAfter: { type: "boolean", default: true },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_update_tables_of_contents",
    description: "Update one or every native Word table of contents, either all entries or only page numbers.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        table: { type: "integer", minimum: 1, description: "One-based TOC number. Omit to update all." },
        mode: { type: "string", enum: ["full", "page-numbers"], default: "full" },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_set_page_numbers",
    description: "Add, replace or remove native page numbers in headers or footers, starting from a chosen section and number; earlier title-page sections can remain unnumbered.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        enabled: { type: "boolean", default: true },
        location: { type: "string", enum: ["header", "footer"], default: "footer" },
        alignment: { type: "string", enum: ["left", "center", "right", "inside", "outside"], default: "center" },
        startSection: { type: "integer", minimum: 1, default: 1 },
        startAt: { type: "integer", minimum: 1, maximum: 1000000, default: 1 },
        skipFirstPage: {
          type: "boolean",
          default: false,
          description: "Hide the number on the first page of startSection. For a title page, prefer a next-page section break and startSection=2.",
        },
        clearEarlierSections: {
          type: "boolean",
          default: true,
          description: "Remove page numbers from earlier sections, such as a title-page section.",
        },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_list_footnotes",
    description: "List native Word footnotes with their page, reference position, note text and nearby document context.",
    inputSchema: {
      type: "object",
      properties: { document: documentSelector },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_insert_footnote",
    description: "Insert an automatically numbered native Word footnote at the current selection, document end, character position, or before/after a specific occurrence of exact text.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        text: { type: "string", description: "Footnote body text." },
        reference: { type: "string", minLength: 1, description: "Optional custom reference mark; omit for automatic numbering." },
        location: {
          type: "string",
          enum: ["selection", "end", "position", "before-text", "after-text"],
          default: "after-text",
        },
        anchorText: { type: "string", minLength: 1, description: "Exact text used by before-text or after-text." },
        occurrence: { type: "integer", minimum: 1, maximum: 10000, default: 1 },
        matchCase: { type: "boolean", default: true },
        characterPosition: { type: "integer", minimum: 0, description: "Word range position returned by word_get_pages." },
        save: booleanSave,
      },
      required: ["text"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_audit_polish_line_end_orphans",
    description: "Inspect Word's actual paginated line layout and report only standalone Polish one-letter words (a, i, o, u, w, z) that really end a visual line. This is read-only and does not flag every matching word. Fields, automatic TOCs, links, equations, code-like content and technical strings remain protected.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        scope: { type: "string", enum: ["document", "selection"], default: "document" },
        includeFootnotesEndnotes: { type: "boolean", default: false },
        includeHeadersFooters: { type: "boolean", default: false },
        maxExamples: { type: "integer", minimum: 0, maximum: 500, default: 50 },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_fix_polish_line_end_orphans",
    description: "Fix only one-letter Polish words that Word's layout engine currently places at visual line ends. Keeps the ordinary justifiable U+0020 space, adds a zero-width Word-compatible line-break guard, repaginates, and verifies that the actual line break disappeared. The operation is atomic and rolls back if Word does not honor the guard.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        scope: { type: "string", enum: ["document", "selection"], default: "document" },
        includeFootnotesEndnotes: { type: "boolean", default: false },
        includeHeadersFooters: { type: "boolean", default: false },
        updateFields: {
          type: "boolean",
          default: true,
          description: "Update Word fields, cross-references and automatic TOCs after changing source text.",
        },
        maxExamples: { type: "integer", minimum: 0, maximum: 500, default: 50 },
        save: {
          type: "boolean",
          description: "Save only after the atomic edit and post-change audit. Defaults to false so the user can visually review and explicitly save afterward.",
          default: false,
        },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_undo",
    description: "Undo one or more recent actions in a selected open Word document without saving. Use only when the user explicitly asks to undo and keep the step count as small as possible.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        steps: { type: "integer", minimum: 1, maximum: 100, default: 1 },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_list_tables",
    description: "List tables in a selected open Word document, including one-based table numbers, dimensions and a small cell preview.",
    inputSchema: {
      type: "object",
      properties: { document: documentSelector },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_get_table",
    description: "Read cell data from a table in a selected open Word document. Call word_list_tables first when the table number is not already known.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        table: tableNumber,
        maxCells: { type: "integer", minimum: 1, maximum: 5000, default: 500 },
      },
      required: ["table"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_insert_table",
    description: "Create a Word-native table at the start, end or current selection, optionally populate it, and apply borders, header styling and autofit in one operation.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        rows: { type: "integer", minimum: 1, maximum: 500 },
        columns: { type: "integer", minimum: 1, maximum: 100 },
        location: { type: "string", enum: ["start", "end", "selection"], default: "end" },
        data: tableData,
        headerRow: { type: "boolean", default: false },
        autofit: { type: "string", enum: ["fixed", "content", "window"], default: "window" },
        save: booleanSave,
      },
      required: ["rows", "columns"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_set_table_cell",
    description: "Set one cell in an existing Word table. Row and column numbers are one-based.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        table: tableNumber,
        row: { type: "integer", minimum: 1, maximum: 500 },
        column: { type: "integer", minimum: 1, maximum: 100 },
        text: { type: "string" },
        save: booleanSave,
      },
      required: ["table", "row", "column", "text"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_set_table_data",
    description: "Write a rectangular block of data into an existing Word table and optionally expand it with rows or columns.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        table: tableNumber,
        data: tableData,
        startRow: { type: "integer", minimum: 1, maximum: 500, default: 1 },
        startColumn: { type: "integer", minimum: 1, maximum: 100, default: 1 },
        expand: { type: "boolean", default: true },
        headerRow: { type: "boolean", default: false },
        save: booleanSave,
      },
      required: ["table", "data"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_change_table_structure",
    description: "Add or delete rows/columns, merge a rectangular cell range, split a cell, or delete an existing Word table.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        table: tableNumber,
        operation: {
          type: "string",
          enum: ["add_row", "delete_row", "add_column", "delete_column", "merge_cells", "split_cell", "delete_table"],
        },
        row: { type: "integer", minimum: 1, maximum: 500 },
        column: { type: "integer", minimum: 1, maximum: 100 },
        endRow: { type: "integer", minimum: 1, maximum: 500 },
        endColumn: { type: "integer", minimum: 1, maximum: 100 },
        count: { type: "integer", minimum: 1, maximum: 100, default: 1 },
        splitRows: { type: "integer", minimum: 1, maximum: 50, default: 1 },
        splitColumns: { type: "integer", minimum: 1, maximum: 50, default: 1 },
        save: booleanSave,
      },
      required: ["table", "operation"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_format_table",
    description: "Format an existing Word table: header row, borders, autofit, table alignment, font and header colours.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        table: tableNumber,
        headerRow: { type: "boolean" },
        borders: { type: "boolean" },
        autofit: { type: "string", enum: ["fixed", "content", "window"] },
        alignment: { type: "string", enum: ["left", "center", "right"] },
        headerBackground: { type: "string", pattern: "^#[0-9A-Fa-f]{6}$" },
        headerTextColor: { type: "string", pattern: "^#[0-9A-Fa-f]{6}$" },
        fontName: { type: "string", minLength: 1 },
        fontSize: { type: "number", minimum: 1, maximum: 200 },
        save: booleanSave,
      },
      required: ["table"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_save",
    description: "Save a selected open Word document.",
    inputSchema: {
      type: "object",
      properties: { document: documentSelector },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
];

const toolActions = {
  word_live_status: "status",
  word_list_documents: "list_documents",
  word_get_text: "get_text",
  word_replace_document: "replace_document",
  word_replace_selection: "replace_selection",
  word_insert_text: "insert_text",
  word_replace_text: "replace_text",
  word_insert_python_code: "insert_python_code",
  word_get_formatting: "get_formatting",
  word_clear_formatting: "clear_formatting",
  word_format_text: "format_text",
  word_format_paragraphs: "format_paragraphs",
  word_apply_style: "apply_style",
  word_set_page_layout: "set_page_layout",
  word_apply_academic_format: "apply_academic_format",
  word_get_pages: "get_pages",
  word_insert_break: "insert_break",
  word_list_tables_of_contents: "list_tables_of_contents",
  word_insert_table_of_contents: "insert_table_of_contents",
  word_update_tables_of_contents: "update_tables_of_contents",
  word_set_page_numbers: "set_page_numbers",
  word_list_footnotes: "list_footnotes",
  word_insert_footnote: "insert_footnote",
  word_audit_polish_line_end_orphans: "audit_polish_flexible_joins",
  word_fix_polish_line_end_orphans: "apply_polish_flexible_joins",
  word_undo: "undo",
  word_list_tables: "list_tables",
  word_get_table: "get_table",
  word_insert_table: "insert_table",
  word_set_table_cell: "set_table_cell",
  word_set_table_data: "set_table_data",
  word_change_table_structure: "change_table_structure",
  word_format_table: "format_table",
  word_save: "save",
};

function readToken() {
  try {
    return fs.readFileSync(TOKEN_FILE, "utf8").trim();
  } catch {
    throw new Error(
      "Word Live Bridge nie jest uruchomiony. Uruchom „Word Live Bridge” z menu Start i spróbuj ponownie.",
    );
  }
}

function callBridge(action, args = {}) {
  const token = readToken();
  const body = Buffer.from(JSON.stringify({ action, args }), "utf8");

  return new Promise((resolve, reject) => {
    const request = http.request(
      {
        hostname: BRIDGE_HOST,
        port: BRIDGE_PORT,
        path: "/command",
        method: "POST",
        headers: {
          Authorization: `Bearer ${token}`,
          "Content-Type": "application/json; charset=utf-8",
          "Content-Length": body.length,
          Connection: "close",
        },
        timeout: 30_000,
      },
      (response) => {
        const chunks = [];
        response.on("data", (chunk) => chunks.push(chunk));
        response.on("end", () => {
          const raw = Buffer.concat(chunks).toString("utf8");
          let parsed;
          try {
            parsed = JSON.parse(raw);
          } catch {
            reject(new Error(`Nieprawidłowa odpowiedź Word Live Bridge (HTTP ${response.statusCode}).`));
            return;
          }
          if ((response.statusCode || 500) >= 400 || !parsed.ok) {
            reject(new Error(parsed.error || `Word Live Bridge zwrócił HTTP ${response.statusCode}.`));
            return;
          }
          resolve(parsed.result ?? {});
        });
      },
    );

    request.on("timeout", () => request.destroy(new Error("Word Live Bridge nie odpowiedział w ciągu 30 sekund.")));
    request.on("error", (error) => {
      if (error.code === "ECONNREFUSED") {
        reject(new Error("Word Live Bridge nie jest uruchomiony. Uruchom go z menu Start i spróbuj ponownie."));
      } else {
        reject(error);
      }
    });
    request.end(body);
  });
}

function send(message) {
  process.stdout.write(`${JSON.stringify(message)}\n`);
}

function resultText(value) {
  return {
    content: [{ type: "text", text: JSON.stringify(value, null, 2) }],
    structuredContent: value,
  };
}

async function handle(message) {
  if (!message || message.jsonrpc !== "2.0" || typeof message.method !== "string") return;
  const isRequest = Object.prototype.hasOwnProperty.call(message, "id");
  if (!isRequest) return;

  try {
    let result;
    switch (message.method) {
      case "initialize": {
        const requested = message.params?.protocolVersion;
        const supported = new Set(["2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05"]);
        result = {
          protocolVersion: supported.has(requested) ? requested : "2025-06-18",
          capabilities: { tools: { listChanged: false } },
          serverInfo: { name: "word-live", version: "0.1.0" },
          instructions: "Prefer Word Live over mouse automation for open Microsoft Word documents. List open documents and pass the document name when the user names a file or requests edits across multiple files. Use page-aware inspection after layout changes, update native tables of contents after headings or pagination change, and use the dedicated layout-aware audit/fix tools for Polish one-letter line-end orphans instead of raw text replacement. The fix touches only actual visual line ends reported by Word, keeps ordinary U+0020 spaces, excludes notes by default, and never creates U+00A0. Keep the first correction unsaved until visual review; if its post-layout safety check rolls back, report the exact error and stop.",
        };
        break;
      }
      case "ping":
        result = {};
        break;
      case "tools/list":
        result = { tools };
        break;
      case "tools/call": {
        const name = message.params?.name;
        const action = toolActions[name];
        if (!action) throw Object.assign(new Error(`Nieznane narzędzie: ${name}`), { code: -32602 });
        const args = message.params?.arguments ?? {};
        try {
          const bridgeResult = await callBridge(action, args);
          result = resultText(bridgeResult);
        } catch (error) {
          result = {
            content: [{ type: "text", text: error instanceof Error ? error.message : String(error) }],
            isError: true,
          };
        }
        break;
      }
      default:
        throw Object.assign(new Error(`Method not found: ${message.method}`), { code: -32601 });
    }
    send({ jsonrpc: "2.0", id: message.id, result });
  } catch (error) {
    send({
      jsonrpc: "2.0",
      id: message.id,
      error: {
        code: Number.isInteger(error?.code) ? error.code : -32603,
        message: error instanceof Error ? error.message : String(error),
      },
    });
  }
}

if (process.argv.includes("--self-test")) {
  process.stdout.write(`${JSON.stringify({ ok: true, tools: tools.map((tool) => tool.name), tokenFile: TOKEN_FILE }, null, 2)}\n`);
  process.exit(0);
}

const lines = readline.createInterface({ input: process.stdin, crlfDelay: Infinity });
lines.on("line", (line) => {
  if (!line.trim()) return;
  let message;
  try {
    message = JSON.parse(line);
  } catch {
    send({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "Parse error" } });
    return;
  }
  void handle(message);
});
