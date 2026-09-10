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

const sectionRangeProperties = {
  startSection: {
    type: "integer",
    minimum: 1,
    description: "First one-based section to inspect or change. Omit both section bounds to use every section.",
  },
  endSection: {
    type: "integer",
    minimum: 1,
    description: "Last one-based section to inspect or change. Defaults to startSection when only startSection is supplied.",
  },
};

const visualInsertionProperties = {
  location: {
    type: "string",
    enum: ["start", "end", "selection", "position", "before-paragraph", "after-paragraph", "before-text", "after-text"],
    default: "selection",
  },
  paragraph: { type: "integer", minimum: 1 },
  characterPosition: { type: "integer", minimum: 0 },
  anchorText: { type: "string", minLength: 1 },
  occurrence: { type: "integer", minimum: 1, maximum: 10000, default: 1 },
  matchCase: { type: "boolean", default: true },
};

const visualFormattingProperties = {
  widthCm: { type: "number", minimum: 0.1, maximum: 100 },
  heightCm: { type: "number", minimum: 0.1, maximum: 100 },
  lockAspectRatio: { type: "boolean", default: true },
  alignment: { type: "string", enum: ["left", "center", "right"] },
  wrap: {
    type: "string",
    enum: ["inline", "square", "tight", "through", "top-bottom", "behind", "in-front"],
  },
  alternativeText: { type: "string" },
  title: { type: "string" },
  rotationDegrees: { type: "number", minimum: -360, maximum: 360 },
  cropLeftCm: { type: "number", minimum: 0, maximum: 100 },
  cropRightCm: { type: "number", minimum: 0, maximum: 100 },
  cropTopCm: { type: "number", minimum: 0, maximum: 100 },
  cropBottomCm: { type: "number", minimum: 0, maximum: 100 },
};

const chartSeries = {
  type: "array",
  minItems: 1,
  items: {
    type: "object",
    properties: {
      name: { type: "string", minLength: 1 },
      values: { type: "array", minItems: 1, items: { type: "number" } },
      color: { type: "string", pattern: "^#[0-9A-Fa-f]{6}$" },
    },
    required: ["name", "values"],
    additionalProperties: false,
  },
};

const languageAuditIssue = {
  type: "object",
  properties: {
    original: { type: "string", minLength: 1, description: "Exact current Word text to review." },
    replacement: { type: "string", description: "Proposed replacement; may be empty when deleting an accidental repetition." },
    category: {
      type: "string",
      enum: ["spelling", "missing-letter", "repetition", "grammar", "punctuation", "style", "clarity", "other"],
    },
    reason: { type: "string", minLength: 1 },
    severity: { type: "string", enum: ["certain", "review"], default: "certain" },
    source: { type: "string", enum: ["word", "model"], default: "model" },
    start: { type: "integer", minimum: 0, description: "Fresh native Word range start. Supply with end, or omit both and use occurrence." },
    end: { type: "integer", minimum: 0, description: "Fresh native Word range end. Supply with start." },
    occurrence: { type: "integer", minimum: 1, maximum: 10000, default: 1, description: "Exact-text occurrence used when start/end are omitted." },
    matchCase: { type: "boolean", default: true },
  },
  required: ["original", "replacement", "category", "reason"],
  additionalProperties: false,
};

const equationSelectorProperties = {
  equation: {
    type: "integer",
    minimum: 1,
    description: "One-based native equation index returned by word_list_equations. Prefer this selector immediately after listing equations.",
  },
  page: {
    type: "integer",
    minimum: 1,
    description: "Physical page containing the equation. Combine with containsText or occurrence when the page has multiple equations.",
  },
  containsText: {
    type: "string",
    minLength: 1,
    description: "Text expected inside the native equation. Matching ignores whitespace and normalizes mathematical italic/bold Unicode characters.",
  },
  characterPosition: {
    type: "integer",
    minimum: 0,
    description: "Current Word character position inside the native equation range.",
  },
  occurrence: {
    type: "integer",
    minimum: 1,
    maximum: 10000,
    description: "One-based occurrence among equations matching page/containsText. Required when those selectors are ambiguous.",
  },
  matchCase: { type: "boolean", default: false },
  expectedStart: {
    type: "integer",
    minimum: 0,
    description: "Optional concurrency guard: require the selected equation to retain the start position returned by the latest list/get call.",
  },
};

const equationTargetScope = {
  type: "string",
  enum: ["auto", "equation", "paragraph", "numbered-block"],
  default: "auto",
  description: "auto removes an entire numbered 1x3 equation table but only the OMath object elsewhere. Use paragraph after word_get_equation confirms that a malformed standalone paragraph also contains stray plain text. numbered-block requires a containing table.",
};

export const tools = [
  {
    name: 'word_manage_bridge',
    description: 'Diagnose dependencies or install the bundled Windows bridge without its HTTP port. Before install, explain the per-user file installation and obtain explicit user consent, then set consent=true. Does not install Word or .NET, download files, add autorun or overwrite older installations. Also supports status/start/stop/restart. Stop/restart only on explicit user request; never closes Word.',
    inputSchema: { type: 'object', properties: { operation: { type: 'string', enum: ['diagnose', 'install', 'status', 'start', 'stop', 'restart'] }, consent: { type: 'boolean', description: 'True only after the user explicitly approves installing the bundled bridge in their local profile.' } }, required: ['operation'], additionalProperties: false },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_get_usage",
    description: "Return Word Live MCP payload statistics for the current server session: exact characters and UTF-8 bytes plus clearly labelled token estimates for tool names, arguments and visible results. This is not the official Codex or account token usage and excludes conversation context, reasoning and ordinary assistant messages.",
    inputSchema: { type: "object", properties: {}, additionalProperties: false },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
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
    description: "Read plain text from a document or selection. Use offset/maxCharacters for bounded native Word ranges; follow nextOffset with unchanged scope and no intervening edits. Paged text retains paragraph marks for lossless concatenation; offsets are Word positions, not JavaScript string indexes.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        scope: { type: "string", enum: ["document", "selection"], default: "document" },
        offset: { type: "integer", minimum: 0, default: 0, description: "Native Word character offset relative to the selected scope." },
        maxCharacters: { type: "integer", minimum: 1, maximum: 100000, description: "Maximum native Word range length; 1 may expand to 2 to preserve a Unicode pair. Omit both paging fields for the legacy full-text response." },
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
    name: "word_find_text",
    description: "Find exact text with Word's native range search and return each occurrence's page, exact Word start/end positions, context and protected-area status. Read-only; use immediately before a precise replacement.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        find: { type: "string", minLength: 1 },
        matchCase: { type: "boolean", default: true },
        wholeWord: { type: "boolean", default: false },
        maxMatches: { type: "integer", minimum: 1, maximum: 500, default: 100 },
        contextCharacters: { type: "integer", minimum: 0, maximum: 250, default: 45 },
      },
      required: ["find"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_replace_text",
    description: "Replace exact text once or supply up to 100 replacements from the same freshly inspected document state. Batch ranges must not overlap; all are validated before any edit, applied in one Undo record and saved once. Each batch item needs fresh expectedStart and expectedCount. Default compact response; request responseDetail=full for position details.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        find: { type: "string", minLength: 1 },
        replace: { type: "string" },
        responseDetail: { type: "string", enum: ["compact", "full"], default: "compact" },
        replacements: {
          type: "array", minItems: 1, maxItems: 100,
          items: {
            type: "object",
            properties: {
              find: { type: "string", minLength: 1 },
              replace: { type: "string" },
              expectedStart: { type: "integer", minimum: 0 },
              expectedCount: { type: "integer", minimum: 1, maximum: 10000 },
              occurrence: { type: "integer", minimum: 1, maximum: 10000, default: 1 },
              matchCase: { type: "boolean", default: true },
              wholeWord: { type: "boolean", default: false },
            },
            required: ["find", "replace", "expectedStart", "expectedCount"],
            additionalProperties: false,
          },
        },
        all: { type: "boolean", default: true },
        matchCase: { type: "boolean", default: true },
        wholeWord: { type: "boolean", default: false },
        occurrence: { type: "integer", minimum: 1, maximum: 10000, description: "One-based occurrence from the latest word_find_text result. When present, only that occurrence is changed." },
        expectedStart: { type: "integer", minimum: 0, description: "Exact native Word start position returned by word_find_text. Rejects stale or shifted targets before editing." },
        expectedCount: { type: "integer", minimum: 0, maximum: 10000, description: "Total match count expected from the latest word_find_text result. Rejects a changed document before editing." },
        save: booleanSave,
      },
      oneOf: [{ required: ["find", "replace"], not: { required: ["replacements"] } }, { required: ["replacements"], not: { anyOf: [{ required: ["find"] }, { required: ["replace"] }] } }],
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
    name: "word_insert_equation",
    description: "Insert an editable native Microsoft Word equation (Office Math/OMML) from common LaTeX or Word UnicodeMath linear notation. By default, create the academic numbered layout as a borderless 1x3 table: equal narrow side cells, a centred equation in the wide middle cell, and a right-aligned automatic (SEQ EQU) number. Inline math is available only when explicitly requested. LaTeX is converted to UnicodeMath before Word builds the professional equation; unsupported LaTeX commands fail safely instead of being inserted as misleading plain text.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        formula: {
          type: "string",
          minLength: 1,
          description: "Equation source, for example \\frac{-b\\pm\\sqrt{b^2-4ac}}{2a} for LaTeX or a/(b+c) for UnicodeMath.",
        },
        format: {
          type: "string",
          enum: ["latex", "unicode-math", "word-linear"],
          default: "latex",
          description: "Input notation. word-linear is an alias for Word's UnicodeMath linear notation.",
        },
        layout: {
          type: "string",
          enum: ["inline", "numbered", "display"],
          default: "numbered",
          description: "Use inline only for mathematics inside a sentence. numbered creates the default borderless 1x3 academic layout with a centred native equation and right-aligned automatic (SEQ EQU) number. display is a compatibility alias for numbered.",
        },
        location: {
          type: "string",
          enum: ["start", "end", "selection", "position", "before-paragraph", "after-paragraph", "before-text", "after-text"],
          default: "selection",
        },
        paragraph: { type: "integer", minimum: 1, description: "One-based paragraph for before-paragraph or after-paragraph." },
        characterPosition: { type: "integer", minimum: 0, description: "Word range position returned by word_get_pages for location=position." },
        anchorText: { type: "string", minLength: 1, description: "Exact anchor text for before-text or after-text." },
        occurrence: { type: "integer", minimum: 1, maximum: 10000, default: 1 },
        matchCase: { type: "boolean", default: true },
        professional: {
          type: "boolean",
          default: true,
          description: "Build the equation into Word's professional two-dimensional layout. Set false to keep a native linear math zone.",
        },
        save: booleanSave,
      },
      required: ["formula"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_list_equations",
    description: "List existing native Microsoft Word OMath equations in document order with one-based equation indexes, physical pages, exact Word ranges, normalized visible text, paragraph context, containing table details and automatic SEQ EQU numbering. Read-only; use immediately before inspecting, replacing or deleting an existing equation.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        page: { type: "integer", minimum: 1, description: "Return only equations on this physical page." },
        maxEquations: { type: "integer", minimum: 1, maximum: 2000, default: 200 },
        offset: { type: "integer", minimum: 0, default: 0, description: "Skip this many matching equations after the page filter. Follow nextOffset; original equation indexes are preserved. Restart after edits." },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_get_equation",
    description: "Inspect one existing native Word OMath equation, including its exact range, page, complete containing paragraph, text before and after the OMath object, and any containing numbered 1x3 table. Use this before choosing paragraph scope for malformed equations with stray plain text.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...equationSelectorProperties,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_replace_equation",
    description: "Atomically replace one existing native Word equation—or its confirmed malformed paragraph or numbered table—with a new editable Office Math equation. The default output is the academic borderless 1x3 layout with automatic (SEQ EQU) numbering. The whole operation, including removal, insertion, renumbering and verification, is one Word undo record and rolls back on failure.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...equationSelectorProperties,
        targetScope: equationTargetScope,
        formula: {
          type: "string",
          minLength: 1,
          description: "Replacement equation source, for example E=mc^2.",
        },
        format: {
          type: "string",
          enum: ["latex", "unicode-math", "word-linear"],
          default: "latex",
        },
        layout: {
          type: "string",
          enum: ["inline", "numbered", "display"],
          default: "numbered",
          description: "numbered is the default academic 1x3 table; display is its compatibility alias. Use inline only when explicitly requested.",
        },
        professional: { type: "boolean", default: true },
        save: booleanSave,
      },
      required: ["formula"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_delete_equation",
    description: "Atomically delete one existing native Word equation, its automatic numbered table, or—only when explicitly selected after inspection—its entire malformed standalone paragraph. Updates remaining SEQ EQU fields, verifies that at least one OMath object was removed and rolls back on failure.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...equationSelectorProperties,
        targetScope: equationTargetScope,
        save: booleanSave,
      },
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
    description: "Format text in a document, selection or paragraph range. Alternatively use operations for up to 100 guarded, non-overlapping native ranges in one Undo/save. Batch supports bold, italic, size, colour and underline; touched properties must be uniform within each range. Supply only document, operations and save in batch mode.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...paragraphRangeProperties,
        operations: {
          type: "array", minItems: 1, maxItems: 100,
          items: {
            type: "object",
            properties: {
              expectedStart: { type: "integer", minimum: 0 },
              expectedEnd: { type: "integer", minimum: 1 },
              expectedText: { type: "string", minLength: 1 },
              bold: { type: "boolean" }, italic: { type: "boolean" },
              fontSize: { type: "number", minimum: 1, maximum: 200, multipleOf: 0.5 },
              fontColor: { type: "string", pattern: "^#[0-9A-Fa-f]{6}$" },
              underline: { type: "string", enum: ["none", "single", "double"] },
            },
            required: ["expectedStart", "expectedEnd", "expectedText"],
            anyOf: ["bold", "italic", "fontSize", "fontColor", "underline"].map(name => ({ required: [name] })),
            additionalProperties: false,
          },
        },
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
    description: "Set page size, orientation, margins, gutter and header/footer distances for all or a selected range of Word sections.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...sectionRangeProperties,
        paperSize: { type: "string", enum: ["a3", "a4", "a5", "letter", "legal"] },
        orientation: { type: "string", enum: ["portrait", "landscape"] },
        pageWidthCm: {
          type: "number",
          minimum: 5,
          maximum: 100,
          description: "Optional custom physical page width. Setting it changes Word's paper size to custom.",
        },
        pageHeightCm: {
          type: "number",
          minimum: 5,
          maximum: 100,
          description: "Optional custom physical page height. Setting it changes Word's paper size to custom.",
        },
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
    name: "word_list_visuals",
    description: "List native pictures and editable Office charts in document order with stable one-based visual indexes, physical positions, dimensions, wrapping, alternative text and chart summary.",
    inputSchema: { type: "object", properties: { document: documentSelector }, additionalProperties: false },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_insert_image",
    description: "Atomically insert and embed a local or public HTTPS raster image. Remote downloads are limited to 25 MB, reject private/local hosts and allow only JPEG, PNG, GIF, BMP or TIFF. Supports academic block placement, sizing, crop, rotation, wrapping, alignment and alternative text.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        source: { type: "string", minLength: 1, description: "Absolute/local image path or public HTTPS URL." },
        ...visualInsertionProperties,
        ...visualFormattingProperties,
        academicBlock: { type: "boolean", default: true, description: "Place the image in its own centred paragraph block." },
        save: booleanSave,
      },
      required: ["source"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true },
  },
  {
    name: "word_update_visual",
    description: "Atomically resize, crop, rotate, align, re-wrap, label or replace an existing picture. Also supports size, wrapping, alignment and alternative-text changes for charts. List visuals immediately before use and pass expectedStart.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        visual: { type: "integer", minimum: 1 },
        expectedStart: { type: "integer", minimum: 0 },
        source: { type: "string", minLength: 1, description: "Replacement local path or public HTTPS URL; images only." },
        ...visualFormattingProperties,
        save: booleanSave,
      },
      required: ["visual"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: true },
  },
  {
    name: "word_delete_visual",
    description: "Delete one inspected picture or chart using its fresh visual index and optional expected Word range position.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        visual: { type: "integer", minimum: 1 },
        expectedStart: { type: "integer", minimum: 0 },
        save: booleanSave,
      },
      required: ["visual"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_insert_chart",
    description: "Create an editable native Office chart in Word from categories and numeric series. Supports chart type, series colours, title, legend, axis titles, size and academic centred placement.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...visualInsertionProperties,
        chartType: { type: "string", enum: ["column", "column-stacked", "bar", "bar-stacked", "line", "line-markers", "pie", "doughnut", "area", "scatter"], default: "column" },
        categories: { type: "array", minItems: 1, items: { type: "string", minLength: 1 } },
        series: chartSeries,
        title: { type: "string" },
        showLegend: { type: "boolean" },
        legendPosition: { type: "string", enum: ["bottom", "left", "right", "top"], default: "bottom" },
        xAxisTitle: { type: "string" },
        yAxisTitle: { type: "string" },
        widthCm: { type: "number", minimum: 1, maximum: 100, default: 15 },
        heightCm: { type: "number", minimum: 1, maximum: 100, default: 9 },
        save: booleanSave,
      },
      required: ["categories", "series"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_get_chart",
    description: "Inspect one native Word chart, including type, title, dimensions, categories and every data series. List visuals immediately before use.",
    inputSchema: {
      type: "object",
      properties: { document: documentSelector, visual: { type: "integer", minimum: 1 }, expectedStart: { type: "integer", minimum: 0 } },
      required: ["visual"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_update_chart",
    description: "Atomically update a native chart's data, series, colours, type, title, legend, axis titles or dimensions. Pass categories and series together when replacing chart data.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        visual: { type: "integer", minimum: 1 },
        expectedStart: { type: "integer", minimum: 0 },
        chartType: { type: "string", enum: ["column", "column-stacked", "bar", "bar-stacked", "line", "line-markers", "pie", "doughnut", "area", "scatter"] },
        categories: { type: "array", minItems: 1, items: { type: "string", minLength: 1 } },
        series: chartSeries,
        title: { type: "string" },
        showLegend: { type: "boolean" },
        legendPosition: { type: "string", enum: ["bottom", "left", "right", "top"] },
        xAxisTitle: { type: "string" },
        yAxisTitle: { type: "string" },
        widthCm: { type: "number", minimum: 1, maximum: 100 },
        heightCm: { type: "number", minimum: 1, maximum: 100 },
        save: booleanSave,
      },
      required: ["visual"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_list_captions",
    description: "List native automatically numbered Word captions for figures, charts and tables with their labels, numbers, text, Word ranges and physical pages.",
    inputSchema: { type: "object", properties: { document: documentSelector }, additionalProperties: false },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_insert_caption",
    description: "Atomically add and academically format a native automatically numbered caption above or below a picture, chart or table. Supports chapter numbering, configurable label, source line, font and alignment.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        targetType: { type: "string", enum: ["visual", "table"], default: "visual" },
        target: { type: "integer", minimum: 1 },
        title: { type: "string", minLength: 1 },
        label: { type: "string", minLength: 1, description: "Defaults to Rysunek for images, Wykres for charts and Tabela for tables." },
        position: { type: "string", enum: ["above", "below"] },
        includeChapterNumber: { type: "boolean", default: false },
        chapterHeadingLevel: { type: "integer", minimum: 1, maximum: 9, default: 1 },
        chapterSeparator: { type: "string", enum: ["hyphen", "period", "colon", "em-dash", "en-dash"], default: "period" },
        fontName: { type: "string", minLength: 1, default: "Times New Roman" },
        fontSize: { type: "number", minimum: 6, maximum: 24, default: 10 },
        alignment: { type: "string", enum: ["left", "center", "right"] },
        sourceText: { type: "string" },
        sourcePrefix: { type: "string", default: "Źródło: " },
        save: booleanSave,
      },
      required: ["target", "title"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_list_tables_of_figures",
    description: "List native automatic lists of figures, charts or tables with labels, ranges, text and physical pages.",
    inputSchema: { type: "object", properties: { document: documentSelector }, additionalProperties: false },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_insert_table_of_figures",
    description: "Insert and update a native automatic list of captions for one label such as Rysunek, Wykres or Tabela, with page numbers and hyperlinks.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        location: { type: "string", enum: ["start", "end", "selection", "position", "before-paragraph", "after-paragraph"], default: "selection" },
        paragraph: { type: "integer", minimum: 1 },
        characterPosition: { type: "integer", minimum: 0 },
        label: { type: "string", minLength: 1, default: "Rysunek" },
        includeLabel: { type: "boolean", default: true },
        includePageNumbers: { type: "boolean", default: true },
        useHyperlinks: { type: "boolean", default: true },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_update_tables_of_figures",
    description: "Update all or one native list of figures/charts/tables, including entries and page numbers.",
    inputSchema: {
      type: "object",
      properties: { document: documentSelector, table: { type: "integer", minimum: 1 }, save: booleanSave },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_insert_caption_cross_reference",
    description: "Insert a native updating cross-reference to a numbered caption, optionally as a hyperlink and with the entire caption, label and number, caption text or page number.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        location: { type: "string", enum: ["start", "end", "selection", "position", "before-paragraph", "after-paragraph"], default: "selection" },
        paragraph: { type: "integer", minimum: 1 },
        characterPosition: { type: "integer", minimum: 0 },
        label: { type: "string", minLength: 1, default: "Rysunek" },
        item: { type: "integer", minimum: 1 },
        kind: { type: "string", enum: ["entire-caption", "label-number", "caption-text", "page-number"], default: "label-number" },
        hyperlink: { type: "boolean", default: true },
        includePosition: { type: "boolean", default: false },
        save: booleanSave,
      },
      required: ["item"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_apply_academic_format",
    description: "Atomically apply a Polish thesis-style layout while excluding native equations and their 1x3 numbering tables from body formatting, verifying their math structure, fonts, cell layout, parentheses and SEQ EQU values afterward. Also formats native footnotes with independently configurable academic defaults.",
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
        formatFootnotes: {
          type: "boolean",
          default: true,
          description: "Format native footnote text as part of the academic profile while preserving equations and direct italic/bold emphasis inside notes.",
        },
        footnoteFontName: {
          type: "string",
          minLength: 1,
          description: "Footnote font family. Defaults to bodyFontName, normally Times New Roman.",
        },
        footnoteFontSize: {
          type: "number",
          minimum: 6,
          maximum: 18,
          default: 10,
        },
        footnoteLineSpacing: {
          type: "string",
          enum: ["single", "1.5", "double"],
          default: "single",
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
    name: "word_list_comments",
    description: "List native Word comment threads with authors, text, resolved state, replies, anchor ranges, physical pages and nearby context without changing the document.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        includeReplies: { type: "boolean", default: true },
        contextCharacters: { type: "integer", minimum: 0, maximum: 250, default: 45 },
        maxComments: { type: "integer", minimum: 1, maximum: 2000, default: 200 },
        offset: { type: "integer", minimum: 0, default: 0, description: "Skip main comment threads; follow nextOffset. Original comment indexes are preserved. Restart after edits." },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_get_comment",
    description: "Inspect one native Word comment or reply with its exact text, author, date, state, anchor range, page and surrounding context.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        comment: { type: "integer", minimum: 1, description: "One-based main comment index returned by word_list_comments." },
        reply: { type: "integer", minimum: 1, description: "Optional one-based reply index inside the selected thread." },
        contextCharacters: { type: "integer", minimum: 0, maximum: 500, default: 90 },
      },
      required: ["comment"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_insert_comment",
    description: "Atomically add a native Word comment to the current selection, an exact text occurrence, an explicit character range, a paragraph or an insertion position.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        text: { type: "string", minLength: 1, description: "Comment body." },
        location: { type: "string", enum: ["selection", "text", "range", "paragraph", "position"], default: "selection" },
        anchorText: { type: "string", minLength: 1, description: "Exact document text used when location=text." },
        occurrence: { type: "integer", minimum: 1, maximum: 10000, default: 1 },
        matchCase: { type: "boolean", default: true },
        wholeWord: { type: "boolean", default: false },
        expectedStart: { type: "integer", minimum: 0, description: "Fresh start guard returned by word_find_text." },
        expectedCount: { type: "integer", minimum: 0, maximum: 10000, description: "Fresh match-count guard returned by word_find_text." },
        start: { type: "integer", minimum: 0, description: "Start of the Word range when location=range." },
        end: { type: "integer", minimum: 0, description: "End of the Word range when location=range." },
        paragraph: { type: "integer", minimum: 1, description: "One-based paragraph when location=paragraph." },
        characterPosition: { type: "integer", minimum: 0, description: "Collapsed Word position when location=position." },
        save: booleanSave,
      },
      required: ["text"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_add_comment_reply",
    description: "Atomically add a native reply to an existing Word comment thread using fresh range, text and reply-count guards.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        comment: { type: "integer", minimum: 1 },
        text: { type: "string", minLength: 1 },
        expectedStart: { type: "integer", minimum: 0 },
        expectedText: { type: "string" },
        expectedReplyCount: { type: "integer", minimum: 0 },
        save: booleanSave,
      },
      required: ["comment", "text"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_update_comment",
    description: "Atomically replace the text of a native Word comment or reply, and resolve or reopen a main comment thread. Uses fresh scope and text guards.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        comment: { type: "integer", minimum: 1 },
        reply: { type: "integer", minimum: 1 },
        text: { type: "string", minLength: 1 },
        done: { type: "boolean", description: "Resolve or reopen the main comment thread; not valid for an individual reply." },
        expectedStart: { type: "integer", minimum: 0 },
        expectedText: { type: "string" },
        save: booleanSave,
      },
      required: ["comment"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_delete_comment",
    description: "Atomically delete one reply or an entire native Word comment thread. Deleting a main comment also deletes all of its replies.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        comment: { type: "integer", minimum: 1 },
        reply: { type: "integer", minimum: 1, description: "Omit to delete the entire thread recursively." },
        expectedStart: { type: "integer", minimum: 0 },
        expectedText: { type: "string" },
        save: booleanSave,
      },
      required: ["comment"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_get_language_review_guide",
    description: "Return the short interactive workflow for Word Live language-review mode, including the red-marker approval rule and comment strategy.",
    inputSchema: { type: "object", properties: { document: documentSelector }, additionalProperties: false },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_get_proofing_errors",
    description: "Read Word's native spelling and grammatical error ranges, pages, contexts and dictionary spelling suggestions without changing the document.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        scope: { type: "string", enum: ["document", "selection"], default: "document" },
        includeSpelling: { type: "boolean", default: true },
        includeGrammar: { type: "boolean", default: true },
        maxErrors: { type: "integer", minimum: 1, maximum: 2000, default: 500 },
        offset: { type: "integer", minimum: 0, default: 0, description: "Continue with nextOffset using unchanged scope/filters. Pagination visits spelling then grammar; each returned page is sorted by position. Restart after edits or proofing changes." },
        maxSuggestions: { type: "integer", minimum: 0, maximum: 20, default: 5 },
        contextCharacters: { type: "integer", minimum: 0, maximum: 250, default: 45 },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_create_language_audit",
    description: "Create a persistent numbered language audit without changing prose: mark every verified issue red, store hidden native anchors and optionally add one comment per issue or per page. Removing the red marker manually means rejection.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        scope: { type: "string", enum: ["document", "selection"], default: "document" },
        issues: { type: "array", minItems: 1, maxItems: 500, items: languageAuditIssue },
        markerStyle: { type: "string", enum: ["font-red", "highlight-red"], default: "font-red" },
        commentMode: {
          type: "string",
          enum: ["auto", "none", "per-issue", "per-page"],
          default: "auto",
          description: "auto uses one comment per issue up to 12 issues, otherwise one grouped comment per page.",
        },
        save: booleanSave,
      },
      required: ["issues"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_list_language_audits",
    description: "Read persistent language audits and classify every proposal as pending, declined because its red marker was removed, or stale because its anchored text changed.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector, auditId: { type: "string", minLength: 1 },
        issueOffset: { type: "integer", minimum: 0, default: 0, description: "Offset within each audit's issues. Continue a chosen audit with its nextIssueOffset and auditId; restart after edits." },
        maxIssues: { type: "integer", minimum: 1, maximum: 500, default: 500, description: "Limit returned issues per audit. Status totals still cover the full audit." },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_apply_language_fixes",
    description: "Apply selected or all still-red proposals from a persistent audit in one Word undo record. By default it records the textual corrections with Track Changes and finalizes manually unmarked proposals as rejected.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        auditId: { type: "string", minLength: 1, description: "Optional when the document has exactly one active audit." },
        issues: { type: "array", minItems: 1, maxItems: 500, uniqueItems: true, items: { type: "integer", minimum: 1, maximum: 500 } },
        trackChanges: { type: "boolean", default: true },
        leaveTrackChangesEnabled: { type: "boolean", default: false, description: "Leave Word's Track Changes enabled after the batch instead of restoring its prior state." },
        finalizeDeclined: { type: "boolean", default: true, description: "Remove audit metadata for proposals whose red marker the user manually removed." },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: "word_clear_language_audit",
    description: "Cancel a persistent language audit without changing prose: restore Word Live red markers to their original colour and remove audit comments, bookmarks and metadata.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        auditId: { type: "string", minLength: 1, description: "Optional when the document has exactly one active audit." },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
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
    name: "word_audit_polish_nonbreaking_spaces",
    description: "Audit an open Polish-language Word document for missing U+00A0 nonbreaking spaces in academic typography without changing it. Checks one-letter words, the configured short conjunctions, titles/references, dates, numbers with units, years, initials and personal ordinals while excluding fields, automatic TOCs, links, equations, code-like paragraphs and technical text.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        scope: { type: "string", enum: ["document", "selection"], default: "document" },
        includeExtendedConjunctions: {
          type: "boolean",
          default: true,
          description: "Also bind ale, albo, ani, bądź, czy, lecz, lub, oraz and więc to the following word.",
        },
        includeFootnotesEndnotes: { type: "boolean", default: true },
        includeHeadersFooters: { type: "boolean", default: true },
        maxExamples: { type: "integer", minimum: 0, maximum: 500, default: 50 },
        exampleOffset: { type: "integer", minimum: 0, default: 0, description: "Continue with nextExampleOffset; totals cover the entire scan. maxExamples=0 returns totals only and no continuation. Restart after edits." },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_audit_polish_line_end_orphans",
    description: "Audit only standalone Polish one-letter words that Word's paginated layout actually places at the end of a visual line. Returns the physical page and Word line number for each example without changing or saving the document.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        scope: { type: "string", enum: ["document", "selection"], default: "document" },
        includeFootnotesEndnotes: { type: "boolean", default: true },
        includeHeadersFooters: { type: "boolean", default: true },
        maxExamples: { type: "integer", minimum: 0, maximum: 500, default: 50 },
        exampleOffset: { type: "integer", minimum: 0, default: 0, description: "Continue with nextExampleOffset using unchanged scope/layout. Totals cover the full scan. maxExamples=0 is totals-only." },
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_get_page_layout",
    description: "Read page setup for each selected Word section, including physical page range, paper size, orientation, dimensions, margins, header/footer distances and text-column widths and spacing.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...sectionRangeProperties,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_fix_polish_line_end_orphans",
    description: "Repair standalone Polish one-letter words that Word's paginated layout actually places at visual line endings. Preserves the ordinary justifiable U+0020 space, adds an invisible U+FEFF line-break guard, repaginates after every pass, performs a final layout audit, and rolls back the whole operation if verification fails. Does not use U+00A0.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        includeFootnotesEndnotes: {
          type: "boolean",
          default: false,
          description: "Also repair actual one-letter line-end orphans in footnotes and endnotes. Disabled by default for conservative editing.",
        },
        includeHeadersFooters: {
          type: "boolean",
          default: false,
          description: "Also repair actual one-letter line-end orphans in headers and footers. Disabled by default for conservative editing.",
        },
        maxPasses: {
          type: "integer",
          minimum: 1,
          maximum: 12,
          default: 8,
          description: "Maximum layout-aware repair and repagination passes before automatic rollback.",
        },
        updateTablesOfContents: {
          type: "boolean",
          default: true,
          description: "Update all automatic tables of contents before the final layout audit.",
        },
        maxExamples: { type: "integer", minimum: 0, maximum: 500, default: 50 },
        save: booleanSave,
      },
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: "word_set_columns",
    description: "Atomically set and verify text columns in all or selected Word sections. Supports equal-width columns or explicit widths, spacing and an optional separator line. Use section breaks to limit columns to part of a document.",
    inputSchema: {
      type: "object",
      properties: {
        document: documentSelector,
        ...sectionRangeProperties,
        columnCount: { type: "integer", minimum: 1, maximum: 12 },
        spacingCm: {
          type: "number",
          minimum: 0,
          maximum: 10,
          default: 1.25,
          description: "Gap between adjacent columns. Defaults to 1.25 cm for multi-column layouts.",
        },
        equalWidth: {
          type: "boolean",
          default: true,
          description: "Use equally wide columns. Set false only together with widthsCm.",
        },
        widthsCm: {
          type: "array",
          minItems: 1,
          maxItems: 12,
          items: { type: "number", minimum: 0.1, maximum: 50 },
          description: "Optional width of every column in centimetres. Its length must equal columnCount and it implies unequal widths.",
        },
        lineBetween: { type: "boolean", default: false },
        save: booleanSave,
      },
      required: ["columnCount"],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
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

// Shared list paging keeps native indexes and preserves unbounded legacy reads
// when maxItems is omitted.
for (const name of ['word_list_documents', 'word_list_tables', 'word_list_visuals',
  'word_list_captions', 'word_list_tables_of_figures', 'word_list_tables_of_contents', 'word_list_footnotes']) {
  const tool = tools.find(item => item.name === name);
  Object.assign(tool.inputSchema.properties, {
    offset: { type: 'integer', minimum: 0, default: 0 },
    maxItems: { type: 'integer', minimum: 1, maximum: 2000 },
  });
  tool.description += ' Use offset/maxItems and follow nextOffset with unchanged document state. count remains the total; native object indexes are preserved. Restart after edits.';
}
for (const name of ['word_format_paragraphs', 'word_apply_style']) {
  const tool = tools.find(item => item.name === name);
  const properties = Object.fromEntries(Object.entries(tool.inputSchema.properties)
    .filter(([key]) => !['document', 'save', 'scope', 'startParagraph', 'endParagraph'].includes(key)));
  tool.inputSchema.properties.operations = {
    type: 'array', minItems: 1, maxItems: 100,
    items: {
      type: 'object', properties: {
        expectedStart: { type: 'integer', minimum: 0 },
        expectedEnd: { type: 'integer', minimum: 1 },
        expectedText: { type: 'string', minLength: 1 },
        ...properties,
      },
      required: ['expectedStart', 'expectedEnd', 'expectedText', ...(name === 'word_apply_style' ? ['style'] : [])],
      ...(name === 'word_format_paragraphs' ? { anyOf: Object.keys(properties).map(key => ({ required: [key] })) } : {}),
      additionalProperties: false,
    },
  };
  tool.inputSchema.allOf = [{
    if: { required: ['operations'] },
    then: { not: { anyOf: Object.keys(tool.inputSchema.properties)
      .filter(key => !['document', 'save', 'operations'].includes(key))
      .map(key => ({ required: [key] })) } },
  }];
  if (name === 'word_apply_style') {
    delete tool.inputSchema.required;
    tool.inputSchema.anyOf = [{ required: ['style'] }, { required: ['operations'] }];
  }
  tool.description += ' Alternatively operations batches up to 100 complete, non-overlapping paragraphs with fresh native expectedStart/expectedEnd/expectedText including the final paragraph mark. Supply only document, operations and save; one Undo/save, target-scoped verification. Protected objects are refused. Global layout is not verified.';
}

export const toolActions = Object.freeze(Object.assign(Object.create(null),
  Object.fromEntries(tools.map(tool => [
    tool.name, tool.name === 'word_live_status' ? 'status' : tool.name.slice(5),
  ]))));
if (new Set(tools.map(tool => tool.name)).size !== tools.length) {
  throw new Error('Duplicate MCP tool name');
}
