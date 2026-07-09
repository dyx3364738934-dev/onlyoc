/**
 * AI Bridge plugin for ONLYOFFICE
 * 常驻侧边栏，WebSocket 连本地桥，接收外部 AI agent 指令，用 sdkjs API 操作文档
 *
 * 工具集覆盖 word/cell/slide 三种编辑器：
 *   - 基础: ping, get_doc_info, get_full_text, get_structure
 *   - 文本: insert_text, insert_paragraph_at, search_text, replace_text,
 *           delete_paragraph, update_paragraph, get_paragraph_format, set_paragraph_format
 *   - 表格: get_tables, get_table_data, insert_table, update_cell,
 *           add_table_row, add_table_column, delete_table_row, delete_table_column
 *   - Excel: get_sheets, get_range, set_range, get_used_range
 *   - PPT: get_slides, get_slide_content, set_slide_text, add_slide
 *   - 图片: insert_image_from_url
 *
 * callCommand 限制：函数被字符串化后在文档引擎执行，不能闭包外部变量。
 * 解决：用 Asc.scope 传参（基本类型或 JSON 字符串），return 纯数据。
 */
(function () {
  const BRIDGE_URL = "ws://localhost:8765";
  let ws = null;

  const log = (msg) => {
    const el = document.getElementById("log");
    const ts = new Date().toLocaleTimeString();
    if (el) el.textContent = ts + " " + msg + "\n" + el.textContent;
    console.log("[AI Bridge]", msg);
  };

  const setStatus = (c) => {
    const el = document.getElementById("status");
    if (el) {
      el.textContent = c ? "已连接桥" : "未连接桥（重连中）";
      el.className = c ? "connected" : "disconnected";
    }
  };

  // ===== callCommand 队列（串行执行，每个命令携带自己的 scope）=====
  let _cmdQueue = [];
  let _cmdRunning = false;
  let _currentResolve = null;

  const runCommand = (scope, func) => {
    return new Promise((resolve) => {
      _cmdQueue.push({ scope: scope || {}, func, resolve });
      _drainQueue();
    });
  };

  const _drainQueue = () => {
    if (_cmdRunning || _cmdQueue.length === 0) return;
    _cmdRunning = true;
    const item = _cmdQueue.shift();
    // 在真正执行前才设置 scope，避免被后续命令覆盖
    const scope = item.scope;
    for (const k in scope) {
      if (Object.prototype.hasOwnProperty.call(scope, k)) {
        Asc.scope[k] = scope[k];
      }
    }
    _currentResolve = item.resolve;
    try {
      Asc.plugin.callCommand(item.func, false);
    } catch (e) {
      _cmdRunning = false;
      item.resolve({ error: "callCommand failed: " + e.message });
      _drainQueue();
    }
  };

  Asc.plugin.onCommandCallback = (result) => {
    _cmdRunning = false;
    if (_currentResolve) {
      const r = _currentResolve;
      _currentResolve = null;
      // result 可能是对象（正常 return）、字符串（错误）、null（异常）
      if (result === null || result === undefined || result === "") {
        r({ ok: true, note: "command executed (no return value)" });
      } else if (typeof result === "string") {
        try { r(JSON.parse(result)); }
        catch (e) { r({ error: result }); }
      } else {
        r(result);
      }
    }
    _drainQueue();
  };

  // helper: 在 callCommand 内查找第 N 个表格（0-based，按表格出现顺序）
  // 返回 { table, elementIndex } 或 null
  const _findTableScript = function () {
    const doc = Api.GetDocument();
    const count = doc.GetElementsCount();
    let tableFound = -1;
    for (let i = 0; i < count; i++) {
      const el = doc.GetElement(i);
      if (el && el.GetClassType && el.GetClassType() === "table") {
        tableFound++;
        if (tableFound === Asc.scope._tblIdx) {
          return { table: el, elementIndex: i };
        }
      }
    }
    return null;
  };

  // ===== 工具集 =====
  const tools = {

    // ========== 基础 ==========
    ping: async () => ({ ok: true, msg: "pong", time: Date.now() }),

    get_doc_info: async () => {
      return runCommand({}, function () {
        const editorType = Asc.scope.editorType;
        try {
          if (editorType === "word") {
            const doc = Api.GetDocument();
            const paras = doc.GetAllParagraphs();
            const count = doc.GetElementsCount();
            let tbls = 0;
            for (let i = 0; i < count; i++) {
              const el = doc.GetElement(i);
              if (el && el.GetClassType && el.GetClassType() === "table") tbls++;
            }
            return {
              editorType: editorType,
              paragraphCount: paras.length,
              tableCount: tbls,
              textLength: paras.reduce(function (s, p) { return s + (p.GetText ? p.GetText().length : 0); }, 0)
            };
          } else if (editorType === "cell") {
            const sheet = Api.GetActiveSheet();
            const used = sheet.GetUsedRange();
            return {
              editorType: editorType,
              sheetName: sheet.GetName(),
              usedRange: used ? used.GetAddress() : null,
              rowCount: used ? used.GetRowsCount() : 0,
              colCount: used ? used.GetColumnsCount() : 0
            };
          } else if (editorType === "slide") {
            const pres = Api.GetPresentation();
            return {
              editorType: editorType,
              slideCount: pres.GetSlidesCount()
            };
          }
          return { editorType: editorType };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    get_full_text: async () => {
      return runCommand({}, function () {
        const editorType = Asc.scope.editorType;
        try {
          if (editorType === "word") {
            const doc = Api.GetDocument();
            const paras = doc.GetAllParagraphs();
            const lines = [];
            for (let i = 0; i < paras.length; i++) {
              lines.push(paras[i].GetText ? paras[i].GetText() : "");
            }
            return { editorType: editorType, paragraphCount: paras.length, text: lines.join("\n") };
          } else if (editorType === "cell") {
            const sheet = Api.GetActiveSheet();
            const used = sheet.GetUsedRange();
            if (!used) return { editorType: editorType, text: "", range: null };
            const rows = used.GetRowsCount();
            const cols = used.GetColumnsCount();
            // usedRange 起点固定 A1(0,0)，不依赖 GetRow()/GetColumn()
            const lines = [];
            for (let r = 0; r < rows; r++) {
              const cells = [];
              for (let c = 0; c < cols; c++) {
                const cell = sheet.GetRangeByNumber(r, c);
                cells.push(cell ? (cell.GetValue() || "") : "");
              }
              lines.push(cells.join("\t"));
            }
            return { editorType: editorType, range: used.GetAddress(), text: lines.join("\n") };
          } else if (editorType === "slide") {
            const pres = Api.GetPresentation();
            const count = pres.GetSlidesCount();
            const lines = [];
            for (let i = 0; i < count; i++) {
              const slide = pres.GetSlideByIndex(i);
              lines.push("=== Slide " + (i + 1) + " ===");
              const shapes = slide.GetAllShapes();
              for (let j = 0; j < shapes.length; j++) {
                const docContent = shapes[j].GetDocContent();
                if (docContent) {
                  const paras = docContent.GetAllParagraphs();
                  for (let k = 0; k < paras.length; k++) {
                    lines.push(paras[k].GetText ? paras[k].GetText() : "");
                  }
                }
              }
            }
            return { editorType: editorType, slideCount: count, text: lines.join("\n") };
          }
          return { error: "unsupported editor type: " + editorType };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    get_structure: async () => {
      return runCommand({}, function () {
        const editorType = Asc.scope.editorType;
        try {
          if (editorType === "word") {
            const doc = Api.GetDocument();
            const paras = doc.GetAllParagraphs();
            const out = [];
            for (let i = 0; i < paras.length; i++) {
              const p = paras[i];
              let style = "Normal";
              try { style = p.GetStyle().GetName(); } catch (e) {}
              const t = p.GetText ? p.GetText() : "";
              out.push({ index: i, style: style, text: t.length > 150 ? t.substring(0, 150) + "..." : t });
            }
            return { editorType: editorType, paragraphCount: paras.length, paragraphs: out };
          } else if (editorType === "cell") {
            const sheet = Api.GetActiveSheet();
            const used = sheet.GetUsedRange();
            if (!used) return { editorType: editorType, cells: [] };
            const rows = used.GetRowsCount();
            const cols = used.GetColumnsCount();
            const cells = [];
            for (let r = 0; r < rows; r++) {
              for (let c = 0; c < cols; c++) {
                const cell = sheet.GetRangeByNumber(r, c);
                const addr = cell ? cell.GetAddress() : "";
                const val = cell ? (cell.GetValue() || "") : "";
                cells.push({ address: addr, value: val });
              }
            }
            return { editorType: editorType, range: used.GetAddress(), rowCount: rows, colCount: cols, cells: cells };
          } else if (editorType === "slide") {
            const pres = Api.GetPresentation();
            const count = pres.GetSlidesCount();
            const slides = [];
            for (let i = 0; i < count; i++) {
              const slide = pres.GetSlideByIndex(i);
              const shapes = slide.GetAllShapes();
              const shapeInfo = [];
              for (let j = 0; j < shapes.length; j++) {
                const docContent = shapes[j].GetDocContent();
                let preview = "";
                if (docContent) {
                  const paras = docContent.GetAllParagraphs();
                  for (let k = 0; k < paras.length; k++) {
                    preview += (paras[k].GetText ? paras[k].GetText() : "") + "\n";
                  }
                }
                shapeInfo.push({ shapeIndex: j, preview: preview.substring(0, 100) });
              }
              slides.push({ slideIndex: i, shapeCount: shapes.length, shapes: shapeInfo });
            }
            return { editorType: editorType, slideCount: count, slides: slides };
          }
          return { error: "unsupported editor type" };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    // ========== 文本操作（word）==========
    insert_text: async (params) => {
      if (!params || !params.text) return { error: "missing text" };
      return runCommand({ text: params.text }, function () {
        const doc = Api.GetDocument();
        const para = Api.CreateParagraph();
        para.AddText(Asc.scope.text);
        doc.InsertContent([para]);
        return { ok: true };
      });
    },

    insert_paragraph_at: async (params) => {
      if (!params || !params.text) return { error: "missing text" };
      return runCommand({ text: params.text, index: parseInt(params.index || 0, 10) }, function () {
        const doc = Api.GetDocument();
        const para = Api.CreateParagraph();
        para.AddText(Asc.scope.text);
        doc.InsertContent([para], false, Asc.scope.index);
        return { ok: true };
      });
    },

    search_text: async (params) => {
      if (!params || !params.text) return { error: "missing text" };
      return runCommand({ searchText: params.text }, function () {
        try {
          const doc = Api.GetDocument();
          const ranges = doc.Search(Asc.scope.searchText);
          const results = [];
          for (let i = 0; i < ranges.length; i++) {
            let preview = "";
            try { preview = ranges[i].GetText(); } catch (e) {}
            results.push({ index: i, preview: preview.substring(0, 100) });
          }
          return { count: results.length, matches: results };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    replace_text: async (params) => {
      if (!params || !params.find) return { error: "missing find" };
      const isReplaceAll = params.replace_all !== false;
      return runCommand({
        findText: params.find,
        replaceText: params.replace || "",
        isReplaceAll: isReplaceAll
      }, function () {
        try {
          const doc = Api.GetDocument();
          const result = doc.SearchAndReplace({
            searchString: Asc.scope.findText,
            replaceString: Asc.scope.replaceText,
            isReplaceAll: Asc.scope.isReplaceAll
          });
          return { ok: true, result: result };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    delete_paragraph: async (params) => {
      if (!params || params.index === undefined) return { error: "missing index" };
      return runCommand({ delIndex: parseInt(params.index, 10) }, function () {
        try {
          const doc = Api.GetDocument();
          const count = doc.GetElementsCount();
          if (Asc.scope.delIndex < 0 || Asc.scope.delIndex >= count) {
            return { error: "index out of range: " + Asc.scope.delIndex + " (total " + count + ")" };
          }
          doc.RemoveElement(Asc.scope.delIndex);
          return { ok: true };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    update_paragraph: async (params) => {
      if (!params || params.index === undefined || params.text === undefined) return { error: "missing index or text" };
      return runCommand({ upIndex: parseInt(params.index, 10), upText: params.text }, function () {
        try {
          const doc = Api.GetDocument();
          const para = doc.GetElement(Asc.scope.upIndex);
          if (!para) return { error: "paragraph not found at index " + Asc.scope.upIndex };
          para.RemoveAllElements();
          para.AddText(Asc.scope.upText);
          return { ok: true };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    get_paragraph_format: async (params) => {
      if (!params || params.index === undefined) return { error: "missing index" };
      return runCommand({ gpfIndex: parseInt(params.index, 10) }, function () {
        try {
          const doc = Api.GetDocument();
          const para = doc.GetElement(Asc.scope.gpfIndex);
          if (!para) return { error: "paragraph not found" };
          const fmt = {};
          try { fmt.bold = para.GetBoldPr(); } catch (e) {}
          try { fmt.italic = para.GetItalicPr(); } catch (e) {}
          try { fmt.fontSize = para.GetFontSize(); } catch (e) {}
          try { fmt.align = para.GetJc(); } catch (e) {}
          try {
            const color = para.GetColor();
            if (color) fmt.color = color;
          } catch (e) {}
          return { ok: true, format: fmt };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    set_paragraph_format: async (params) => {
      if (!params || params.index === undefined) return { error: "missing index" };
      const scope = {
        spfIndex: parseInt(params.index, 10),
        hasBold: params.bold !== undefined,
        spfBold: params.bold === true,
        hasItalic: params.italic !== undefined,
        spfItalic: params.italic === true,
        hasUnderline: params.underline !== undefined,
        spfUnderline: params.underline === true,
        hasFontSize: params.font_size !== undefined,
        spfFontSize: params.font_size ? parseInt(params.font_size, 10) : 0,
        hasAlign: params.align !== undefined,
        spfAlign: params.align || "left",
        hasColor: params.color !== undefined,
        spfColorR: params.color ? parseInt(params.color[0], 10) : 0,
        spfColorG: params.color ? parseInt(params.color[1], 10) : 0,
        spfColorB: params.color ? parseInt(params.color[2], 10) : 0
      };
      return runCommand(scope, function () {
        try {
          const doc = Api.GetDocument();
          const para = doc.GetElement(Asc.scope.spfIndex);
          if (!para) return { error: "paragraph not found" };
          if (Asc.scope.hasBold) para.SetBold(Asc.scope.spfBold);
          if (Asc.scope.hasItalic) para.SetItalic(Asc.scope.spfItalic);
          if (Asc.scope.hasUnderline) para.SetUnderline(Asc.scope.spfUnderline);
          if (Asc.scope.hasFontSize) para.SetFontSize(Asc.scope.spfFontSize);
          if (Asc.scope.hasAlign) para.SetJc(Asc.scope.spfAlign);
          if (Asc.scope.hasColor) {
            para.SetColor(Asc.scope.spfColorR, Asc.scope.spfColorG, Asc.scope.spfColorB);
          }
          return { ok: true };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    // ========== 表格（word）==========
    get_tables: async () => {
      return runCommand({}, function () {
        try {
          const doc = Api.GetDocument();
          const count = doc.GetElementsCount();
          const tables = [];
          for (let i = 0; i < count; i++) {
            const el = doc.GetElement(i);
            if (el && el.GetClassType && el.GetClassType() === "table") {
              const _rows = el.GetRowsCount();
              let _cols = 0;
              try { _cols = el.GetColumnsCount(); } catch (e) {
                try { _cols = el.GetRow(0).GetCellsCount(); } catch (e2) {}
              }
              tables.push({
                tableIndex: tables.length,
                elementIndex: i,
                rows: _rows,
                cols: _cols
              });
            }
          }
          return { count: tables.length, tables: tables };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    get_table_data: async (params) => {
      if (!params || params.table_index === undefined) return { error: "missing table_index" };
      return runCommand({ _tblIdx: parseInt(params.table_index, 10) }, function () {
        try {
          const doc = Api.GetDocument();
          const count = doc.GetElementsCount();
          let tableFound = -1;
          let table = null;
          for (let i = 0; i < count; i++) {
            const el = doc.GetElement(i);
            if (el && el.GetClassType && el.GetClassType() === "table") {
              tableFound++;
              if (tableFound === Asc.scope._tblIdx) { table = el; break; }
            }
          }
          if (!table) return { error: "table not found: index " + Asc.scope._tblIdx };
          const rows = table.GetRowsCount();
          let cols = 0;
          try { cols = table.GetColumnsCount(); } catch (e) {
            try { cols = table.GetRow(0).GetCellsCount(); } catch (e2) {}
          }
          const data = [];
          for (let r = 0; r < rows; r++) {
            const row = [];
            for (let c = 0; c < cols; c++) {
              let text = "";
              try {
                const cell = table.GetCell(r, c);
                if (cell) {
                  const content = cell.GetContent();
                  for (let p = 0; p < content.length; p++) {
                    text += (content[p].GetText ? content[p].GetText() : "") + (p < content.length - 1 ? "\n" : "");
                  }
                }
              } catch (e) { text = "[error: " + e + "]"; }
              row.push(text);
            }
            data.push(row);
          }
          return { tableIndex: Asc.scope._tblIdx, rows: rows, cols: cols, data: data };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    insert_table: async (params) => {
      if (!params || !params.rows) return { error: "missing rows (2D array)" };
      const position = params.position || "end";
      const rowsData = JSON.stringify(params.rows);
      return runCommand({
        tblRows: rowsData,
        tblPos: position,
        tblIdx: parseInt(params.index || 0, 10)
      }, function () {
        try {
          const data = JSON.parse(Asc.scope.tblRows);
          const numRows = data.length;
          const numCols = numRows > 0 ? data[0].length : 0;
          if (numRows === 0 || numCols === 0) return { error: "empty table data" };
          const table = Api.CreateTable(numCols, numRows);
          for (let r = 0; r < numRows; r++) {
            for (let c = 0; c < numCols; c++) {
              try {
                const cell = table.GetCell(r, c);
                const content = cell.GetContent();
                const para = content[0];
                para.RemoveAllElements();
                para.AddText(String(data[r][c] !== undefined ? data[r][c] : ""));
              } catch (e) {}
            }
          }
          const doc = Api.GetDocument();
          if (Asc.scope.tblPos === "index") {
            doc.InsertContent([table], false, Asc.scope.tblIdx);
          } else {
            doc.InsertContent([table]);
          }
          return { ok: true, rows: numRows, cols: numCols };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    update_cell: async (params) => {
      if (!params || params.table_index === undefined || params.row === undefined || params.col === undefined) {
        return { error: "missing table_index/row/col" };
      }
      return runCommand({
        _tblIdx: parseInt(params.table_index, 10),
        ucRow: parseInt(params.row, 10),
        ucCol: parseInt(params.col, 10),
        ucText: params.text !== undefined ? String(params.text) : ""
      }, function () {
        try {
          const doc = Api.GetDocument();
          const count = doc.GetElementsCount();
          let tableFound = -1;
          let table = null;
          for (let i = 0; i < count; i++) {
            const el = doc.GetElement(i);
            if (el && el.GetClassType && el.GetClassType() === "table") {
              tableFound++;
              if (tableFound === Asc.scope._tblIdx) { table = el; break; }
            }
          }
          if (!table) return { error: "table not found" };
          const cell = table.GetCell(Asc.scope.ucRow, Asc.scope.ucCol);
          if (!cell) return { error: "cell not found at (" + Asc.scope.ucRow + "," + Asc.scope.ucCol + ")" };
          const content = cell.GetContent();
          const para = content[0];
          para.RemoveAllElements();
          para.AddText(Asc.scope.ucText);
          return { ok: true };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    add_table_row: async (params) => {
      if (!params || params.table_index === undefined) return { error: "missing table_index" };
      return runCommand({
        _tblIdx: parseInt(params.table_index, 10),
        arVals: JSON.stringify(params.values || [])
      }, function () {
        try {
          const doc = Api.GetDocument();
          const count = doc.GetElementsCount();
          let tableFound = -1;
          let table = null;
          for (let i = 0; i < count; i++) {
            const el = doc.GetElement(i);
            if (el && el.GetClassType && el.GetClassType() === "table") {
              tableFound++;
              if (tableFound === Asc.scope._tblIdx) { table = el; break; }
            }
          }
          if (!table) return { error: "table not found" };
          const values = JSON.parse(Asc.scope.arVals);
          const oldRowCount = table.GetRowsCount();
          let colCount = 0;
          try { colCount = table.GetColumnsCount(); } catch (e) {
            try { colCount = table.GetRow(0).GetCellsCount(); } catch (e2) {}
          }
          // AddRow() 不传参数，加到末尾
          table.AddRow();
          const newRowCount = table.GetRowsCount();
          // 填充新行
          for (let c = 0; c < colCount && c < values.length; c++) {
            const cell = table.GetCell(newRowCount - 1, c);
            const content = cell.GetContent();
            content[0].RemoveAllElements();
            content[0].AddText(String(values[c] !== undefined ? values[c] : ""));
          }
          return { ok: true, rowCount: newRowCount };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    add_table_column: async (params) => {
      if (!params || params.table_index === undefined) return { error: "missing table_index" };
      return runCommand({
        _tblIdx: parseInt(params.table_index, 10),
        acVals: JSON.stringify(params.values || [])
      }, function () {
        try {
          const doc = Api.GetDocument();
          const count = doc.GetElementsCount();
          let tableFound = -1;
          let table = null;
          for (let i = 0; i < count; i++) {
            const el = doc.GetElement(i);
            if (el && el.GetClassType && el.GetClassType() === "table") {
              tableFound++;
              if (tableFound === Asc.scope._tblIdx) { table = el; break; }
            }
          }
          if (!table) return { error: "table not found" };
          const values = JSON.parse(Asc.scope.acVals);
          const rowCount = table.GetRowsCount();
          let oldColCount = 0;
          try { oldColCount = table.GetColumnsCount(); } catch (e) {
            try { oldColCount = table.GetRow(0).GetCellsCount(); } catch (e2) {}
          }
          // AddColumn() 不传参数，加到末尾
          table.AddColumn();
          let newColCount = oldColCount + 1;
          try { newColCount = table.GetColumnsCount(); } catch (e) {
            try { newColCount = table.GetRow(0).GetCellsCount(); } catch (e2) {}
          }
          // 填充新列
          for (let r = 0; r < rowCount && r < values.length; r++) {
            const cell = table.GetCell(r, newColCount - 1);
            const content = cell.GetContent();
            content[0].RemoveAllElements();
            content[0].AddText(String(values[r] !== undefined ? values[r] : ""));
          }
          return { ok: true, colCount: newColCount };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    delete_table_row: async (params) => {
      if (!params || params.table_index === undefined || params.row === undefined) return { error: "missing table_index/row" };
      return runCommand({
        _tblIdx: parseInt(params.table_index, 10),
        drRow: parseInt(params.row, 10)
      }, function () {
        try {
          const doc = Api.GetDocument();
          const count = doc.GetElementsCount();
          let tableFound = -1;
          let table = null;
          for (let i = 0; i < count; i++) {
            const el = doc.GetElement(i);
            if (el && el.GetClassType && el.GetClassType() === "table") {
              tableFound++;
              if (tableFound === Asc.scope._tblIdx) { table = el; break; }
            }
          }
          if (!table) return { error: "table not found" };
          // RemoveRow(oCell) - 参数是单元格，不是行号
          const _delRowCell = table.GetCell(Asc.scope.drRow, 0);
          table.RemoveRow(_delRowCell);
          return { ok: true, rowCount: table.GetRowsCount() };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    delete_table_column: async (params) => {
      if (!params || params.table_index === undefined || params.col === undefined) return { error: "missing table_index/col" };
      return runCommand({
        _tblIdx: parseInt(params.table_index, 10),
        dcCol: parseInt(params.col, 10)
      }, function () {
        try {
          const doc = Api.GetDocument();
          const count = doc.GetElementsCount();
          let tableFound = -1;
          let table = null;
          for (let i = 0; i < count; i++) {
            const el = doc.GetElement(i);
            if (el && el.GetClassType && el.GetClassType() === "table") {
              tableFound++;
              if (tableFound === Asc.scope._tblIdx) { table = el; break; }
            }
          }
          if (!table) return { error: "table not found" };
          // RemoveColumn(oCell) - 参数是单元格，不是列号
          const _delColCell = table.GetCell(0, Asc.scope.dcCol);
          table.RemoveColumn(_delColCell);
          let _retColCount = 0;
          try { _retColCount = table.GetColumnsCount(); } catch (e) {
            try { _retColCount = table.GetRow(0).GetCellsCount(); } catch (e2) {}
          }
          return { ok: true, colCount: _retColCount };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    // ========== Excel（cell 编辑器）==========
    get_sheets: async () => {
      return runCommand({}, function () {
        try {
          const sheets = Api.GetSheets();
          const activeSheet = Api.GetActiveSheet();
          const activeName = activeSheet ? activeSheet.GetName() : "";
          const result = [];
          for (let i = 0; i < sheets.length; i++) {
            const name = sheets[i].GetName();
            result.push({ name: name, index: i, active: name === activeName });
          }
          return { count: result.length, sheets: result };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    get_range: async (params) => {
      if (!params || !params.range) return { error: "missing range (e.g. 'A1:C3')" };
      return runCommand({ xlRange: params.range }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const rangeStr = Asc.scope.xlRange;
          // 解析范围 "A1:C3" 或 "A1" -> 0-based 起始/结束行列
          const parts = rangeStr.split(":");
          const parseAddr = function (addr) {
            const m = addr.match(/^([A-Z]+)(\d+)$/);
            if (!m) return null;
            let col = 0;
            for (let i = 0; i < m[1].length; i++) {
              col = col * 26 + (m[1].charCodeAt(i) - 64);
            }
            return { row: parseInt(m[2], 10) - 1, col: col - 1 };
          };
          const start = parseAddr(parts[0]);
          if (!start) return { error: "invalid range format: " + rangeStr };
          let end = start;
          if (parts.length > 1) {
            end = parseAddr(parts[1]);
            if (!end) return { error: "invalid range format: " + rangeStr };
          }
          const numRows = end.row - start.row + 1;
          const numCols = end.col - start.col + 1;
          const data = [];
          for (let r = 0; r < numRows; r++) {
            const row = [];
            for (let c = 0; c < numCols; c++) {
              const cell = sheet.GetRangeByNumber(start.row + r, start.col + c);
              row.push(cell ? (cell.GetValue() || "") : "");
            }
            data.push(row);
          }
          return { range: rangeStr, rows: numRows, cols: numCols, data: data };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    set_range: async (params) => {
      if (!params || !params.range || !params.data) return { error: "missing range or data" };
      return runCommand({
        srRange: params.range,
        srData: JSON.stringify(params.data)
      }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const data = JSON.parse(Asc.scope.srData);
          const rangeStr = Asc.scope.srRange;
          // 解析起始单元格（如 "B3" -> row=2, col=1，0-based）
          const m = rangeStr.match(/^([A-Z]+)(\d+)/);
          if (!m) return { error: "invalid range format" };
          let startCol = 0;
          for (let i = 0; i < m[1].length; i++) {
            startCol = startCol * 26 + (m[1].charCodeAt(i) - 64);
          }
          const startRow = parseInt(m[2], 10) - 1;
          const startColIdx = startCol - 1;
          for (let r = 0; r < data.length; r++) {
            for (let c = 0; c < data[r].length; c++) {
              const cell = sheet.GetRangeByNumber(startRow + r, startColIdx + c);
              if (cell) cell.SetValue(String(data[r][c] !== undefined ? data[r][c] : ""));
            }
          }
          return { ok: true, rows: data.length, cols: data[0] ? data[0].length : 0 };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    get_used_range: async () => {
      return runCommand({}, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const used = sheet.GetUsedRange();
          if (!used) return { range: null, data: [] };
          // 不依赖 used.GetRow()/GetColumn()/GetAddress()（callCommand 序列化下行为不稳定）
          // usedRange 的起点固定是 A1（0,0），rows/cols 从 GetRowsCount/GetColumnsCount 拿
          const _colLetter = function (n) {
            let s = "";
            while (n > 0) {
              s = String.fromCharCode(64 + (n % 26)) + s;
              n = Math.floor((n - 1) / 26);
            }
            return s;
          };
          const rows = used.GetRowsCount();
          const cols = used.GetColumnsCount();
          const data = [];
          for (let r = 0; r < rows; r++) {
            const row = [];
            for (let c = 0; c < cols; c++) {
              const cell = sheet.GetRangeByNumber(r, c);
              row.push(cell ? (cell.GetValue() || "") : "");
            }
            data.push(row);
          }
          let _addr = "";
          try { _addr = used.GetAddress(); } catch (e) {}
          return { range: _addr || (_colLetter(cols) + rows), rows: rows, cols: cols, data: data };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    // ========== PPT（slide 编辑器）==========
    get_slides: async () => {
      return runCommand({}, function () {
        try {
          const pres = Api.GetPresentation();
          const count = pres.GetSlidesCount();
          const slides = [];
          for (let i = 0; i < count; i++) {
            const slide = pres.GetSlideByIndex(i);
            const shapes = slide.GetAllShapes();
            const shapeInfo = [];
            for (let j = 0; j < shapes.length; j++) {
              let preview = "";
              try {
                const docContent = shapes[j].GetDocContent();
                if (docContent) {
                  const paras = docContent.GetAllParagraphs();
                  for (let k = 0; k < paras.length; k++) {
                    preview += (paras[k].GetText ? paras[k].GetText() : "") + " ";
                  }
                }
              } catch (e) {}
              shapeInfo.push({ shapeIndex: j, preview: preview.substring(0, 120).trim() });
            }
            slides.push({ slideIndex: i, shapeCount: shapes.length, shapes: shapeInfo });
          }
          return { count: count, slides: slides };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    get_slide_content: async (params) => {
      if (!params || params.slide_index === undefined) return { error: "missing slide_index" };
      return runCommand({ slideNum: parseInt(params.slide_index, 10) }, function () {
        try {
          const pres = Api.GetPresentation();
          const slide = pres.GetSlideByIndex(Asc.scope.slideNum);
          if (!slide) return { error: "slide not found: " + Asc.scope.slideNum };
          const shapes = slide.GetAllShapes();
          const content = [];
          for (let j = 0; j < shapes.length; j++) {
            const docContent = shapes[j].GetDocContent();
            if (docContent) {
              const paras = docContent.GetAllParagraphs();
              const texts = [];
              for (let k = 0; k < paras.length; k++) {
                texts.push(paras[k].GetText ? paras[k].GetText() : "");
              }
              content.push({ shapeIndex: j, text: texts.join("\n") });
            }
          }
          return { slideIndex: Asc.scope.slideNum, shapeCount: shapes.length, content: content };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    set_slide_text: async (params) => {
      if (!params || params.slide_index === undefined || params.shape_index === undefined || params.text === undefined) {
        return { error: "missing slide_index/shape_index/text" };
      }
      return runCommand({
        ssSlide: parseInt(params.slide_index, 10),
        ssShape: parseInt(params.shape_index, 10),
        ssText: params.text
      }, function () {
        try {
          const pres = Api.GetPresentation();
          const slide = pres.GetSlideByIndex(Asc.scope.ssSlide);
          if (!slide) return { error: "slide not found" };
          const shapes = slide.GetAllShapes();
          const shape = shapes[Asc.scope.ssShape];
          if (!shape) return { error: "shape not found" };
          const doc = shape.GetDocContent();
          if (!doc) return { error: "shape has no text content" };
          const paras = doc.GetAllParagraphs();
          if (paras.length > 0) {
            paras[0].RemoveAllElements();
            paras[0].AddText(Asc.scope.ssText);
            for (let i = 1; i < paras.length; i++) {
              paras[i].RemoveAllElements();
            }
          } else {
            const para = Api.CreateParagraph();
            para.AddText(Asc.scope.ssText);
            doc.InsertContent([para]);
          }
          return { ok: true };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    add_slide: async (params) => {
      const title = (params && params.title) || "";
      const text = (params && params.text) || "";
      return runCommand({ asTitle: title, asText: text }, function () {
        try {
          const pres = Api.GetPresentation();
          const slide = Api.CreateSlide();
          pres.AddSlide(slide);
          // 标题（用 shape 实现，ApiSlide 没有 AddTitle 方法）
          if (Asc.scope.asTitle) {
            try {
              const tFill = Api.CreateSolidFill(Api.CreateRGBColor(255, 255, 255));
              const tStroke = Api.CreateStroke(0, Api.CreateSolidFill(Api.CreateRGBColor(255, 255, 255)));
              const titleShape = Api.CreateShape("rect", 8000000, 1200000, tFill, tStroke);
              titleShape.SetPosition(500000, 500000);
              slide.AddObject(titleShape);
              const titleDoc = titleShape.GetDocContent();
              const titlePara = titleDoc.GetElement(0);
              titlePara.RemoveAllElements();
              titlePara.AddText(Asc.scope.asTitle);
            } catch (e) {}
          }
          // 正文文本框
          if (Asc.scope.asText) {
            try {
              const fill = Api.CreateSolidFill(Api.CreateRGBColor(255, 255, 255));
              const stroke = Api.CreateStroke(0, Api.CreateSolidFill(Api.CreateRGBColor(255, 255, 255)));
              const shape = Api.CreateShape("rect", 6096000, 3810000, fill, stroke);
              slide.AddObject(shape);
              const docContent = shape.GetDocContent();
              const para = docContent.GetElement(0);
              para.RemoveAllElements();
              para.AddText(Asc.scope.asText);
            } catch (e) {}
          }
          return { ok: true, slideIndex: pres.GetSlidesCount() - 1 };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    // ========== 图片 ==========
    insert_image_from_url: async (params) => {
      if (!params || !params.url) return { error: "missing url" };
      const width = parseInt(params.width || 200, 10);
      const height = parseInt(params.height || 150, 10);
      return runCommand({
        imgUrl: params.url,
        // OnlyOffice 用 EMU（English Metric Unit）：1 inch = 914400 EMU，96 px = 1 inch
        imgW: Math.round(width * 914400 / 96),
        imgH: Math.round(height * 914400 / 96)
      }, function () {
        try {
          const image = Api.CreateImage(Asc.scope.imgUrl, Asc.scope.imgW, Asc.scope.imgH);
          const doc = Api.GetDocument();
          doc.InsertContent([image]);
          return { ok: true };
        } catch (e) {
          return { error: String(e) };
        }
      });
    }
  };

  // ===== 指令处理 =====
  const handleCommand = (msg) => {
    const { id, tool, params } = msg;
    const send = (payload) => {
      if (ws && ws.readyState === WebSocket.OPEN) {
        ws.send(JSON.stringify(Object.assign({ id, tool }, payload)));
      }
    };
    // 特殊：watcher 的 _log 只在侧边栏显示，不回复
    if (tool === "_log") {
      if (params && params.msg) {
        log((params.level === "suggest" ? "【建议】" : "") + params.msg);
      }
      return;
    }
    if (tools[tool]) {
      Promise.resolve()
        .then(() => tools[tool](params || {}))
        .then((result) => send({ result: result }))
        .catch((err) => send({ error: String(err && err.message || err) }));
    } else {
      send({ error: "unknown tool: " + tool });
    }
  };

  // ===== 连桥 =====
  const connect = () => {
    try {
      ws = new WebSocket(BRIDGE_URL);
      ws.onopen = () => { setStatus(true); log("connected to " + BRIDGE_URL); };
      ws.onclose = () => { setStatus(false); log("disconnected, retry in 3s"); setTimeout(connect, 3000); };
      ws.onerror = () => { log("ws error"); };
      ws.onmessage = (e) => {
        try { handleCommand(JSON.parse(e.data)); }
        catch (err) { log("parse error: " + err); }
      };
    } catch (e) {
      log("connect failed: " + e);
      setTimeout(connect, 3000);
    }
  };

  // ===== 插件入口 =====
  Asc.plugin.init = function () {
    log("AI Bridge init");
    Asc.scope.editorType = Asc.plugin.info.editorType;
    connect();
  };

  Asc.plugin.button = function (id) {};
})();
