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
  const CMD_TIMEOUT = 30000; // 30 秒超时兜底
  let _cmdQueue = [];
  let _cmdRunning = false;
  let _currentResolve = null;
  let _cmdId = 0;           // 递增命令 id，防重复回调
  let _currentCmdId = 0;
  let _cmdTimer = null;     // 超时 timer

  const runCommand = (scope, func) => {
    return new Promise((resolve, reject) => {
      _cmdQueue.push({ scope: scope || {}, func, resolve, reject });
      _drainQueue();
    });
  };

  const _drainQueue = () => {
    if (_cmdRunning || _cmdQueue.length === 0) return;
    _cmdRunning = true;
    const item = _cmdQueue.shift();
    _currentCmdId = ++_cmdId;
    const thisCmdId = _currentCmdId;
    // 清理旧 scope key（保留 editorType）防止残留脏数据
    for (const k in Asc.scope) {
      if (k !== "editorType" && Object.prototype.hasOwnProperty.call(Asc.scope, k)) {
        try { delete Asc.scope[k]; } catch (e) {}
      }
    }
    const scope = item.scope;
    for (const k in scope) {
      if (Object.prototype.hasOwnProperty.call(scope, k)) {
        Asc.scope[k] = scope[k];
      }
    }
    _currentResolve = item.resolve;
    // 超时兜底：回调不触发时自动 reject，避免队列永久死锁
    _cmdTimer = setTimeout(() => {
      if (thisCmdId !== _currentCmdId) return;
      _cmdRunning = false;
      _currentResolve = null;
      _cmdTimer = null;
      item.reject({ error: "command timeout (" + (CMD_TIMEOUT / 1000) + "s)" });
      _drainQueue();
    }, CMD_TIMEOUT);
    try {
      Asc.plugin.callCommand(item.func, false);
    } catch (e) {
      if (_cmdTimer) { clearTimeout(_cmdTimer); _cmdTimer = null; }
      _cmdRunning = false;
      _currentResolve = null;
      item.resolve({ error: "callCommand failed: " + e.message });
      _drainQueue();
    }
  };

  Asc.plugin.onCommandCallback = (result) => {
    if (_cmdTimer) { clearTimeout(_cmdTimer); _cmdTimer = null; }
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

  const _flushQueue = (reason) => {
    if (_cmdTimer) { clearTimeout(_cmdTimer); _cmdTimer = null; }
    _cmdRunning = false;
    _currentResolve = null;
    const stuck = _cmdQueue;
    _cmdQueue = [];
    for (const item of stuck) {
      try { item.reject({ error: reason }); } catch (e) {}
    }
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
            // 不调 GetAddress()（callCommand 序列化下行为不稳定），手动构造
            const rows = used ? used.GetRowsCount() : 0;
            const cols = used ? used.GetColumnsCount() : 0;
            const _cl = function (n) {
              let s = "";
              while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
              return s;
            };
            return {
              editorType: editorType,
              sheetName: sheet.GetName(),
              usedRange: (rows > 0 && cols > 0) ? ("A1:" + _cl(cols) + rows) : null,
              rowCount: rows,
              colCount: cols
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
              const t = paras[i].GetText ? paras[i].GetText() : "";
              lines.push(t.replace(/[\r\n]+/g, ""));  // 去掉所有换行符（段落内不应有换行）
            }
            return { editorType: editorType, paragraphCount: paras.length, text: lines.join("\n") };
          } else if (editorType === "cell") {
            const sheet = Api.GetActiveSheet();
            const used = sheet.GetUsedRange();
            if (!used) return { editorType: editorType, text: "", range: null };
            const rows = used.GetRowsCount();
            const cols = used.GetColumnsCount();
            // 不调 GetAddress()（callCommand 序列化下行为不稳定），手动构造
            const lines = [];
            for (let r = 0; r < rows; r++) {
              const cells = [];
              for (let c = 0; c < cols; c++) {
                const cell = sheet.GetRangeByNumber(r, c);
                const v = cell ? cell.GetValue() : "";
                cells.push(v === null || v === undefined ? "" : v);
              }
              lines.push(cells.join("\t"));
            }
            const _cl = function (n) {
              let s = "";
              while (n > 0) { const rem = (n - 1) % 26; s = String.fromCharCode(65 + rem) + s; n = Math.floor((n - 1) / 26); }
              return s;
            };
            return { editorType: editorType, range: "A1:" + _cl(cols) + rows, text: lines.join("\n") };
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
            // 用文档元素遍历，index = 文档元素索引（和 delete/update/format 一致）
            const doc = Api.GetDocument();
            const count = doc.GetElementsCount();
            const out = [];
            for (let i = 0; i < count; i++) {
              const el = doc.GetElement(i);
              const ct = el.GetClassType ? el.GetClassType() : "";
              if (ct === "paragraph") {
                let style = "Normal";
                try { style = el.GetStyle().GetName(); } catch (e) {}
                const t = el.GetText ? el.GetText() : "";
                out.push({ index: i, style: style, text: t.length > 150 ? t.substring(0, 150) + "..." : t });
              }
            }
            return { editorType: editorType, paragraphCount: out.length, paragraphs: out };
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
                const v = cell ? cell.GetValue() : "";
                cells.push({ address: addr, value: v === null || v === undefined ? "" : v });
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
                  const docContent = cell.GetContent();
                  const paras = docContent.GetAllParagraphs();
                  for (let p = 0; p < paras.length; p++) {
                    text += (paras[p].GetText ? paras[p].GetText() : "") + (p < paras.length - 1 ? "\n" : "");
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
          // Api.CreateTable - 参数顺序在 9.4 改为 (rows,cols)，但实测桌面版 9.4.0 仍需 (cols,rows)
          // 用 try 兼容：先试 (numRows,numCols)，失败则 (numCols,numRows)
          let table = null;
          try {
            table = Api.CreateTable(numCols, numRows);
            // 验证创建的表格行列是否匹配
            if (table && (table.GetRowsCount() !== numRows || table.GetColumnsCount() !== numCols)) {
              table = Api.CreateTable(numRows, numCols);
            }
          } catch (e) {
            try { table = Api.CreateTable(numRows, numCols); } catch (e2) {}
          }
          if (!table) return { error: "CreateTable failed" };
          for (let r = 0; r < numRows; r++) {
            for (let c = 0; c < numCols; c++) {
              try {
                const cell = table.GetCell(r, c);
                const docContent = cell.GetContent();
                const paras = docContent.GetAllParagraphs();
                const para = paras[0];
                para.RemoveAllElements();
                para.AddText(String(data[r][c] !== undefined ? data[r][c] : ""));
              } catch (e) {}
            }
          }
          const doc = Api.GetDocument();
          // Push 追加到文档末尾（InsertContent 插光标位置，光标在表格内会插进表格）
          if (Asc.scope.tblPos === "index") {
            doc.InsertContent([table], false, Asc.scope.tblIdx);
          } else {
            doc.Push(table);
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
          const docContent = cell.GetContent();
          const paras = docContent.GetAllParagraphs();
          const para = paras[0];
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
          // AddRow(oCell, isBefore) - 传最后一行第一个 cell，加到末尾
          const lastRowCell = table.GetCell(oldRowCount - 1, 0);
          if (lastRowCell) table.AddRow(lastRowCell, false);
          const newRowCount = table.GetRowsCount();
          // 填充新行
          for (let c = 0; c < colCount && c < values.length; c++) {
            const cell = table.GetCell(newRowCount - 1, c);
            const docContent = cell.GetContent();
            const paras = docContent.GetAllParagraphs();
            paras[0].RemoveAllElements();
            paras[0].AddText(String(values[c] !== undefined ? values[c] : ""));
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
          // AddColumn(oCell, isBefore) - 传第一行最后一个 cell，加到末尾
          const lastColCell = table.GetCell(0, oldColCount - 1);
          if (lastColCell) table.AddColumn(lastColCell, false);
          let newColCount = oldColCount + 1;
          try { newColCount = table.GetColumnsCount(); } catch (e) {
            try { newColCount = table.GetRow(0).GetCellsCount(); } catch (e2) {}
          }
          // 填充新列
          for (let r = 0; r < rowCount && r < values.length; r++) {
            const cell = table.GetCell(r, newColCount - 1);
            const docContent = cell.GetContent();
            const paras = docContent.GetAllParagraphs();
            paras[0].RemoveAllElements();
            paras[0].AddText(String(values[r] !== undefined ? values[r] : ""));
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
          // RemoveRow(oCell) - 参数是单元格
          const _delRowCell = table.GetCell(Asc.scope.drRow, 0);
          if (!_delRowCell) return { error: "row not found: " + Asc.scope.drRow };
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
          // RemoveColumn(oCell) - 参数是单元格
          const _delColCell = table.GetCell(0, Asc.scope.dcCol);
          if (!_delColCell) return { error: "col not found: " + Asc.scope.dcCol };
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
            const m = addr.match(/^([A-Za-z]+)(\d+)$/);
            if (!m) return null;
            let col = 0;
            const letters = m[1].toUpperCase();
            for (let i = 0; i < letters.length; i++) {
              col = col * 26 + (letters.charCodeAt(i) - 64);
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
              const v = cell ? cell.GetValue() : "";
              row.push(v === null || v === undefined ? "" : v);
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
          const m = rangeStr.match(/^([A-Za-z]+)(\d+)/);
          if (!m) return { error: "invalid range format" };
          let startCol = 0;
          const letters = m[1].toUpperCase();
          for (let i = 0; i < letters.length; i++) {
            startCol = startCol * 26 + (letters.charCodeAt(i) - 64);
          }
          const startRow = parseInt(m[2], 10) - 1;
          const startColIdx = startCol - 1;
          for (let r = 0; r < data.length; r++) {
            for (let c = 0; c < data[r].length; c++) {
              const cell = sheet.GetRangeByNumber(startRow + r, startColIdx + c);
              if (cell) {
                const v = data[r][c];
                if (v === undefined || v === null) {
                  cell.SetValue("");
                } else if (typeof v === "number") {
                  cell.SetValue(v);  // 数字保持数字类型，不转字符串
                } else {
                  cell.SetValue(String(v));
                }
              }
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
              const rem = (n - 1) % 26;
              s = String.fromCharCode(65 + rem) + s;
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
              const v = cell ? cell.GetValue() : "";
              row.push(v === null || v === undefined ? "" : v);
            }
            data.push(row);
          }
          let _addr = "";
          try { _addr = used.GetAddress(); } catch (e) {}
          return { range: _addr || ("A1:" + _colLetter(cols) + rows), rows: rows, cols: cols, data: data };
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
      const textColor = params.text_color || "black";
      const fontSize = params.font_size ? parseInt(params.font_size, 10) : 0;
      const bold = params.bold === true;
      return runCommand({
        ssSlide: parseInt(params.slide_index, 10),
        ssShape: parseInt(params.shape_index, 10),
        ssText: params.text,
        ssTextColor: textColor,
        ssFontSize: fontSize,
        ssBold: bold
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
          const fontColor = Asc.scope.ssTextColor === "white"
            ? Api.CreateRGBColor(255, 255, 255)
            : Asc.scope.ssTextColor === "auto" ? Api.CreateRGBColor(0, 0, 0) : Api.CreateRGBColor(0, 0, 0);
          const lines = String(Asc.scope.ssText).split("\n");
          for (let li = 0; li < lines.length; li++) {
            let para = paras[li];
            if (!para) {
              para = Api.CreateParagraph();
              doc.Push(para);
            }
            para.RemoveAllElements();
            const run = Api.CreateRun();
            run.SetColor(fontColor);
            if (Asc.scope.ssFontSize > 0) run.SetFontSize(Asc.scope.ssFontSize);
            if (Asc.scope.ssBold) run.SetBold(true);
            run.AddText(lines[li]);
            para.AddElement(run);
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
      const textColor = (params && params.text_color) || "black";  // black/white
      const titleSize = (params && params.title_size) ? parseInt(params.title_size, 10) : 44;
      const textSize = (params && params.text_size) ? parseInt(params.text_size, 10) : 0;  // 0=自动
      return runCommand({
        asTitle: title, asText: text, asTextColor: textColor,
        asTitleSize: titleSize, asTextSize: textSize
      }, function () {
        try {
          const pres = Api.GetPresentation();
          const slide = Api.CreateSlide();
          pres.AddSlide(slide);
          const fontColor = Asc.scope.asTextColor === "white"
            ? Api.CreateRGBColor(255, 255, 255)
            : Api.CreateRGBColor(0, 0, 0);
          const noFill = Api.CreateNoFill();
          const stroke = Api.CreateStroke(0, Api.CreateNoFill());

          // 标题
          if (Asc.scope.asTitle) {
            try {
              const titleShape = Api.CreateShape("rect", 10000000, 1200000, noFill, stroke);
              titleShape.SetPosition(500000, 400000);
              slide.AddObject(titleShape);
              const titleDoc = titleShape.GetDocContent();
              const titlePara = titleDoc.GetElement(0);
              titlePara.RemoveAllElements();
              const run = Api.CreateRun();
              run.SetFontSize(Asc.scope.asTitleSize);
              run.SetColor(fontColor);
              run.SetBold(true);
              run.AddText(Asc.scope.asTitle);
              titlePara.AddElement(run);
            } catch (e) {}
          }
          // 正文（长文本自动缩字号：>8 行用 16，>5 行用 18，否则 22）
          if (Asc.scope.asText) {
            try {
              const lines = String(Asc.scope.asText).split("\n");
              let fs = Asc.scope.asTextSize;
              if (!fs) {
                fs = lines.length > 8 ? 16 : (lines.length > 5 ? 18 : 22);
              }
              const shape = Api.CreateShape("rect", 11000000, 5500000, noFill, stroke);
              shape.SetPosition(500000, 1800000);
              slide.AddObject(shape);
              const docContent = shape.GetDocContent();
              for (let li = 0; li < lines.length; li++) {
                const para = docContent.GetElement(li) || (function () {
                  const p = Api.CreateParagraph();
                  docContent.Push(p);
                  return p;
                })();
                para.RemoveAllElements();
                const run = Api.CreateRun();
                run.SetFontSize(fs);
                run.SetColor(fontColor);
                run.AddText(lines[li]);
                para.AddElement(run);
              }
            } catch (e) {}
          }
          return { ok: true, slideIndex: pres.GetSlidesCount() - 1 };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    set_slide_background: async (params) => {
      const slideIdx = parseInt(params && params.slide_index !== undefined ? params.slide_index : -1, 10);
      const type = (params && params.type) || "solid";  // solid/gradient
      const color = params && params.color;             // [r,g,b] for solid
      const color2 = params && params.color2;           // [r,g,b] for gradient end
      return runCommand({
        sbSlide: slideIdx,
        sbType: type,
        sbR: color ? parseInt(color[0], 10) : 0,
        sbG: color ? parseInt(color[1], 10) : 0,
        sbB: color ? parseInt(color[2], 10) : 0,
        sbR2: color2 ? parseInt(color2[0], 10) : 255,
        sbG2: color2 ? parseInt(color2[1], 10) : 255,
        sbB2: color2 ? parseInt(color2[2], 10) : 255
      }, function () {
        try {
          const pres = Api.GetPresentation();
          const count = pres.GetSlidesCount();
          const makeFill = function () {
            if (Asc.scope.sbType === "gradient") {
              const gs1 = Api.CreateGradientStop(Api.CreateRGBColor(Asc.scope.sbR, Asc.scope.sbG, Asc.scope.sbB), 0);
              const gs2 = Api.CreateGradientStop(Api.CreateRGBColor(Asc.scope.sbR2, Asc.scope.sbG2, Asc.scope.sbB2), 100000);
              return Api.CreateLinearGradientFill([gs1, gs2], 5400000);
            }
            return Api.CreateSolidFill(Api.CreateRGBColor(Asc.scope.sbR, Asc.scope.sbG, Asc.scope.sbB));
          };
          const applyOne = function (idx) {
            const slide = pres.GetSlideByIndex(idx);
            if (!slide) return false;
            slide.SetBackground(makeFill());
            return true;
          };
          if (Asc.scope.sbSlide === -1) {
            let applied = 0;
            for (let i = 0; i < count; i++) {
              if (applyOne(i)) applied++;
            }
            return { ok: true, applied: applied, type: Asc.scope.sbType };
          } else {
            if (applyOne(Asc.scope.sbSlide)) {
              return { ok: true, slideIndex: Asc.scope.sbSlide, type: Asc.scope.sbType };
            }
            return { error: "slide not found: " + Asc.scope.sbSlide };
          }
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    set_slide_transition: async (params) => {
      const slideIdx = parseInt(params && params.slide_index !== undefined ? params.slide_index : -1, 10);
      const effect = (params && params.effect) || "effectRandom";
      const speed = (params && params.speed) || "fast";
      return runCommand({
        stSlide: slideIdx,
        stEffect: effect,
        stSpeed: speed
      }, function () {
        try {
          const pres = Api.GetPresentation();
          const count = pres.GetSlidesCount();
          // slide_index = -1 表示所有幻灯片
          const applyOne = function (idx) {
            const slide = pres.GetSlideByIndex(idx);
            if (!slide) return false;
            const trans = Api.CreateSlideShowTransition();
            trans.SetEntryEffect(Asc.scope.stEffect);
            trans.SetSpeed(Asc.scope.stSpeed);
            trans.SetAdvanceOnClick(true);
            slide.SetSlideShowTransition(trans);
            return true;
          };
          if (Asc.scope.stSlide === -1) {
            let applied = 0;
            for (let i = 0; i < count; i++) {
              if (applyOne(i)) applied++;
            }
            return { ok: true, applied: applied, effect: Asc.scope.stEffect, speed: Asc.scope.stSpeed };
          } else {
            if (applyOne(Asc.scope.stSlide)) {
              return { ok: true, slideIndex: Asc.scope.stSlide, effect: Asc.scope.stEffect, speed: Asc.scope.stSpeed };
            }
            return { error: "slide not found: " + Asc.scope.stSlide };
          }
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    delete_slide: async (params) => {
      if (!params || params.slide_index === undefined) return { error: "missing slide_index" };
      return runCommand({ dsSlide: parseInt(params.slide_index, 10) }, function () {
        try {
          const pres = Api.GetPresentation();
          const count = pres.GetSlidesCount();
          if (Asc.scope.dsSlide < 0 || Asc.scope.dsSlide >= count) {
            return { error: "index out of range: " + Asc.scope.dsSlide + " (total " + count + ")" };
          }
          const slide = pres.GetSlideByIndex(Asc.scope.dsSlide);
          if (!slide) return { error: "slide not found" };
          slide.Delete();
          return { ok: true, deleted: Asc.scope.dsSlide, remaining: pres.GetSlidesCount() };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    reorder_slides: async (params) => {
      if (!params || params.from === undefined || params.to === undefined) {
        return { error: "missing from/to" };
      }
      return runCommand({
        rsFrom: parseInt(params.from, 10),
        rsTo: parseInt(params.to, 10)
      }, function () {
        try {
          const pres = Api.GetPresentation();
          const count = pres.GetSlidesCount();
          if (Asc.scope.rsFrom < 0 || Asc.scope.rsFrom >= count) return { error: "from out of range" };
          if (Asc.scope.rsTo < 0 || Asc.scope.rsTo >= count) return { error: "to out of range" };
          const slide = pres.GetSlideByIndex(Asc.scope.rsFrom);
          if (!slide) return { error: "slide not found" };
          slide.MoveTo(Asc.scope.rsTo);
          return { ok: true, from: Asc.scope.rsFrom, to: Asc.scope.rsTo, total: pres.GetSlidesCount() };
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
      const slideIdx = params.slide_index !== undefined ? parseInt(params.slide_index, 10) : -1;
      const posX = params.x !== undefined ? parseInt(params.x, 10) : -1;  // EMU，-1=默认
      const posY = params.y !== undefined ? parseInt(params.y, 10) : -1;
      return runCommand({
        imgUrl: params.url,
        imgW: Math.round(width * 914400 / 96),
        imgH: Math.round(height * 914400 / 96),
        imgSlide: slideIdx,
        imgX: posX,
        imgY: posY,
        editorType: Asc.scope.editorType
      }, function () {
        try {
          const image = Api.CreateImage(Asc.scope.imgUrl, Asc.scope.imgW, Asc.scope.imgH);
          if (Asc.scope.editorType === "slide") {
            const pres = Api.GetPresentation();
            const idx = Asc.scope.imgSlide >= 0 ? Asc.scope.imgSlide : (pres.GetSlidesCount() - 1);
            const slide = pres.GetSlideByIndex(idx);
            if (!slide) return { error: "slide not found: " + idx };
            if (Asc.scope.imgX >= 0 && Asc.scope.imgY >= 0) {
              image.SetPosition(Asc.scope.imgX, Asc.scope.imgY);
            }
            slide.AddObject(image);
            return { ok: true, slideIndex: idx, width: Asc.scope.imgW, height: Asc.scope.imgH };
          } else {
            const doc = Api.GetDocument();
            doc.InsertContent([image]);
            return { ok: true };
          }
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    add_shape: async (params) => {
      // 自由布局形状：矩形/圆角矩形等，可定位置/尺寸/填充色/边框/文字
      if (!params) return { error: "missing params" };
      const shapeType = params.shape_type || "rect";
      const slideIdx = params.slide_index !== undefined ? parseInt(params.slide_index, 10) : -1;
      const width = params.width || 3000000;   // EMU，默认约 8cm
      const height = params.height || 2000000;
      const x = params.x || 500000;
      const y = params.y || 500000;
      const fillColor = params.fill_color || null;     // [r,g,b] 或 null=透明
      const strokeColor = params.stroke_color || null;
      const strokeW = params.stroke_width || 0;
      const text = params.text || "";
      const textColor = params.text_color || "black";
      const fontSize = params.font_size ? parseInt(params.font_size, 10) : 18;
      const bold = params.bold === true;
      const align = params.align || "left";
      return runCommand({
        shType: shapeType, shSlide: slideIdx,
        shW: parseInt(width, 10), shH: parseInt(height, 10),
        shX: parseInt(x, 10), shY: parseInt(y, 10),
        shFR: fillColor ? parseInt(fillColor[0], 10) : -1,
        shFG: fillColor ? parseInt(fillColor[1], 10) : -1,
        shFB: fillColor ? parseInt(fillColor[2], 10) : -1,
        shSR: strokeColor ? parseInt(strokeColor[0], 10) : -1,
        shSG: strokeColor ? parseInt(strokeColor[1], 10) : -1,
        shSB: strokeColor ? parseInt(strokeColor[2], 10) : -1,
        shSW: parseInt(strokeW, 10),
        shText: text, shTextColor: textColor,
        shFontSize: fontSize, shBold: bold, shAlign: align,
        editorType: Asc.scope.editorType
      }, function () {
        try {
          if (Asc.scope.editorType !== "slide") {
            return { error: "add_shape only supported in slide editor" };
          }
          const pres = Api.GetPresentation();
          const idx = Asc.scope.shSlide >= 0 ? Asc.scope.shSlide : (pres.GetSlidesCount() - 1);
          const slide = pres.GetSlideByIndex(idx);
          if (!slide) return { error: "slide not found: " + idx };
          // 填充：有颜色用 SolidFill，无颜色用 NoFill
          let fill;
          if (Asc.scope.shFR >= 0) {
            fill = Api.CreateSolidFill(Api.CreateRGBColor(Asc.scope.shFR, Asc.scope.shFG, Asc.scope.shFB));
          } else {
            fill = Api.CreateNoFill();
          }
          // 边框
          let stroke;
          if (Asc.scope.shSR >= 0) {
            const strokeFill = Api.CreateSolidFill(Api.CreateRGBColor(Asc.scope.shSR, Asc.scope.shSG, Asc.scope.shSB));
            stroke = Api.CreateStroke(Asc.scope.shSW, strokeFill);
          } else {
            stroke = Api.CreateStroke(0, Api.CreateNoFill());
          }
          const shape = Api.CreateShape(Asc.scope.shType, Asc.scope.shW, Asc.scope.shH, fill, stroke);
          shape.SetPosition(Asc.scope.shX, Asc.scope.shY);
          slide.AddObject(shape);
          // 文字
          if (Asc.scope.shText) {
            const docContent = shape.GetDocContent();
            const para = docContent.GetElement(0);
            para.RemoveAllElements();
            para.SetJc(Asc.scope.shAlign);
            const run = Api.CreateRun();
            const fontColor = Asc.scope.shTextColor === "white"
              ? Api.CreateRGBColor(255, 255, 255)
              : Api.CreateRGBColor(0, 0, 0);
            run.SetColor(fontColor);
            run.SetFontSize(Asc.scope.shFontSize);
            if (Asc.scope.shBold) run.SetBold(true);
            run.AddText(Asc.scope.shText);
            para.AddElement(run);
          }
          return { ok: true, slideIndex: idx, shapeType: Asc.scope.shType };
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
      ws.onopen = () => {
        setStatus(true);
        log("connected to " + BRIDGE_URL);
        // 发 hello：告诉 bridge 本插件的 editorType
        ws.send(JSON.stringify({type: "hello", editorType: Asc.scope.editorType}));
      };
      ws.onclose = (e) => {
        setStatus(false);
        _flushQueue("connection lost");
        log("disconnected, retry in 3s");
        setTimeout(connect, 3000);
      };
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
