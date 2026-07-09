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

  // 自动收集所有写入过的 scope key，下次命令前统一置空防止残留。
  // 替代手动 _SCOPE_KEYS 清单（曾漏掉 _tblIdx 和 21 个 ip_ 前缀 key）。
  // editorType 是 init 时常驻的，不清理。
  const _usedScopeKeys = new Set();

  // 写入 scope：基本类型直写，复杂类型 JSON 序列化（数组/对象在 Asc.scope 写不进去）
  const _writeScope = (k, v) => {
    _usedScopeKeys.add(k);
    if (v === undefined) {
      // 显式置空（Asc.scope.delete 可能不生效）
      try { Asc.scope[k] = undefined; } catch (e) {}
      return;
    }
    if (v === null) {
      try { Asc.scope[k] = null; } catch (e) {}
      return;
    }
    if (typeof v === "object") {
      // 数组/对象转 JSON 字符串
      try {
        Asc.scope[k] = JSON.stringify(v);
      } catch (e) {
        try { Asc.scope[k] = String(v); } catch (e2) {}
      }
      return;
    }
    // 基本类型（string/number/boolean）
    try { Asc.scope[k] = v; } catch (e) {}
  };

  // recalc 参数已废弃 --callCommand 的 isCalc 用默认值，第三参不再传递。
  // 保留签名兼容旧调用（20 处 tool 仍传 true），但值被忽略。
  const runCommand = (scope, func, _recalc) => {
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
    // 显式置空所有历史写入过的 scope key（替代不可靠的 delete）
    // editorType 是 init 时常驻的，不清理
    _usedScopeKeys.forEach((k) => {
      if (k !== "editorType") {
        try { Asc.scope[k] = undefined; } catch (e) {}
      }
    });
    // 写入新 scope
    const scope = item.scope;
    for (const k in scope) {
      if (Object.prototype.hasOwnProperty.call(scope, k)) {
        _writeScope(k, scope[k]);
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
      // callCommand(func, isClose) --只传 2 参。
      // isClose=false：执行后不关闭插件窗口（常驻侧边栏需要）。
      // isCalc（第三参）不传，用默认值。注释里曾写"isRecalculate=true 会导致 PPT WS 断连"，
      // 但那是对 isCalc 的误判 -- 实际 callCommand 第二参是 isClose 不是 isRecalculate。
      // 界面不刷新的根因待排查，但不是这里能修的。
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

  // ===== 颜色参数归一化（修复 fill_color/text_color 强制白、NaN 引发崩溃）=====
  // 支持 [r,g,b] / [[r,g,b]] / [r,g,b,a] / "white" / "black" / "#RRGGBB" / null
  // 返回 {r,g,b,a} 或 null（null=无效，调用方据此报错，绝不传 NaN 进 OnlyOffice）
  const parseColor = (c, alpha) => {
    const a0 = (alpha === undefined || alpha === null) ? 255 : parseInt(alpha, 10);
    if (c === null || c === undefined) return null;
    if (typeof c === "string") {
      const s = c.toLowerCase();
      if (s === "white") return { r: 255, g: 255, b: 255, a: a0 };
      if (s === "black") return { r: 0, g: 0, b: 0, a: a0 };
      const m = c.match(/^#?([0-9a-fA-F]{6})$/);
      if (m) {
        const n = parseInt(m[1], 16);
        return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255, a: a0 };
      }
      return null;
    }
    let arr = c;
    if (Array.isArray(c[0])) arr = c[0];   // 兼容 [[r,g,b]]
    if (!Array.isArray(arr) || arr.length < 3) return null;
    const r = parseInt(arr[0], 10), g = parseInt(arr[1], 10), b = parseInt(arr[2], 10);
    if ([r, g, b].some(isNaN)) return null;
    const a = (arr.length >= 4 && arr[3] != null && arr[3] !== "") ? parseInt(arr[3], 10) : a0;
    return { r, g, b, a: (a == null ? 255 : a) };
  };

  // ===== 工具集 =====
  const tools = {

    // ========== 基础 ==========
    ping: async () => ({ ok: true, msg: "pong", time: Date.now() }),

    // ========== PDF 专属工具（PDF 编辑器用 ApiPage.AddObject，与 word 分支不同）==========
    // 单位：pt（磅），内部转 EMU（×12700）。A4 = 595×842 pt。
    // page_index: -1=最后一页（默认），>=0 指定页

    add_pdf_image: async (params) => {
      if (!params || !params.src) return { error: "missing src (本地路径或 URL 或 data URI)" };
      const pageIdx = params.page_index !== undefined ? parseInt(params.page_index, 10) : -1;
      const x = params.x !== undefined ? parseFloat(params.x) : 0;
      const y = params.y !== undefined ? parseFloat(params.y) : 0;
      const w = params.width !== undefined ? parseFloat(params.width) : 100;
      const h = params.height !== undefined ? parseFloat(params.height) : 100;
      return runCommand({
        pimgSrc: params.src,
        pimgPage: pageIdx,
        pimgX: Math.round(x * 12700),
        pimgY: Math.round(y * 12700),
        pimgW: Math.round(w * 12700),
        pimgH: Math.round(h * 12700)
      }, function () {
        try {
          var doc = Api.GetDocument();
          var count = doc.GetPagesCount();
          var idx = Asc.scope.pimgPage >= 0 ? Asc.scope.pimgPage : (count - 1);
          var page = doc.GetPage(idx);
          if (!page) return { error: "page not found: " + idx + " (total " + count + ")" };
          var img = Api.CreateImage(Asc.scope.pimgSrc, Asc.scope.pimgW, Asc.scope.pimgH);
          if (!img) return { error: "CreateImage 返回 null（src 可能无效）" };
          img.SetPosition(Asc.scope.pimgX, Asc.scope.pimgY);
          page.AddObject(img);
          return { ok: true, pageIndex: idx, x: Asc.scope.pimgX / 12700, y: Asc.scope.pimgY / 12700, w: Asc.scope.pimgW / 12700, h: Asc.scope.pimgH / 12700 };
        } catch (e) { return { error: String(e) }; }
      }, true);
    },

    add_pdf_shape: async (params) => {
      if (!params) return { error: "missing params" };
      const shapeType = params.shape_type || "rect";
      const pageIdx = params.page_index !== undefined ? parseInt(params.page_index, 10) : -1;
      const x = params.x !== undefined ? parseFloat(params.x) : 0;
      const y = params.y !== undefined ? parseFloat(params.y) : 0;
      const w = params.width !== undefined ? parseFloat(params.width) : 100;
      const h = params.height !== undefined ? parseFloat(params.height) : 100;
      const fc = parseColor(params.fill_color, params.alpha);
      const sc = parseColor(params.stroke_color, 255);
      const strokeW = params.stroke_width !== undefined ? parseFloat(params.stroke_width) : 0;
      if (params.fill_color !== undefined && !fc) return { error: "invalid fill_color" };
      if (params.stroke_color !== undefined && !sc) return { error: "invalid stroke_color" };
      const tc = parseColor(params.text_color, 255);
      if (params.text_color !== undefined && !tc) return { error: "invalid text_color" };
      const fontSize = params.font_size ? parseInt(params.font_size, 10) : 18;
      const bold = params.bold === true;
      const align = params.align || "left";
      const fontName = params.font_name || "";
      const text = params.text || "";
      return runCommand({
        pshType: shapeType, pshPage: pageIdx,
        pshX: Math.round(x * 12700), pshY: Math.round(y * 12700),
        pshW: Math.round(w * 12700), pshH: Math.round(h * 12700),
        pshFR: fc ? fc.r : -1, pshFG: fc ? fc.g : -1, pshFB: fc ? fc.b : -1, pshFA: fc ? fc.a : 255,
        pshSR: sc ? sc.r : -1, pshSG: sc ? sc.g : -1, pshSB: sc ? sc.b : -1, pshSA: sc ? sc.a : 255,
        pshSW: Math.round(strokeW * 12700),
        pshText: text,
        pshTR: tc ? tc.r : 0, pshTG: tc ? tc.g : 0, pshTB: tc ? tc.b : 0, pshTA: tc ? tc.a : 255,
        pshFontSize: fontSize, pshBold: bold, pshAlign: align, pshFontName: fontName
      }, function () {
        var buildColor = function (r, g, b, a) { return a < 255 ? Api.RGBA(r, g, b, a) : Api.CreateColorFromRGB(r, g, b); };
        try {
          var doc = Api.GetDocument();
          var count = doc.GetPagesCount();
          var idx = Asc.scope.pshPage >= 0 ? Asc.scope.pshPage : (count - 1);
          var page = doc.GetPage(idx);
          if (!page) return { error: "page not found: " + idx };
          var fill;
          if (Asc.scope.pshFR >= 0) {
            fill = Api.CreateSolidFill(buildColor(Asc.scope.pshFR, Asc.scope.pshFG, Asc.scope.pshFB, Asc.scope.pshFA));
          } else {
            fill = Api.CreateNoFill();
          }
          var stroke;
          if (Asc.scope.pshSR >= 0) {
            stroke = Api.CreateStroke(Asc.scope.pshSW, Api.CreateSolidFill(buildColor(Asc.scope.pshSR, Asc.scope.pshSG, Asc.scope.pshSB, Asc.scope.pshSA)));
          } else {
            stroke = Api.CreateStroke(0, Api.CreateNoFill());
          }
          var shape = Api.CreateShape(Asc.scope.pshType, Asc.scope.pshW, Asc.scope.pshH, fill, stroke);
          shape.SetPosition(Asc.scope.pshX, Asc.scope.pshY);
          page.AddObject(shape);
          // 文字（PDF 用 GetContent + RichParagraph + RichRun，不是 GetDocContent）
          if (Asc.scope.pshText) {
            try {
              var dc = shape.GetContent();
              var para = dc.GetElement(0);
              if (!para) { para = Api.CreateRichParagraph(); dc.Push(para); }
              para.RemoveAllElements();
              try { para.SetJc(Asc.scope.pshAlign); } catch (e) {}
              var run = Api.CreateRichRun();
              run.SetColor(buildColor(Asc.scope.pshTR, Asc.scope.pshTG, Asc.scope.pshTB, Asc.scope.pshTA));
              run.SetFontSize(Asc.scope.pshFontSize);
              if (Asc.scope.pshBold) run.SetBold(true);
              if (Asc.scope.pshFontName) run.SetFontFamily(Asc.scope.pshFontName);
              run.AddText(Asc.scope.pshText);
              para.AddElement(run);
            } catch (e) {}
          }
          return { ok: true, pageIndex: idx, shapeType: Asc.scope.pshType };
        } catch (e) { return { error: String(e) }; }
      }, true);
    },

    add_pdf_text: async (params) => {
      if (!params || params.text === undefined) return { error: "missing text" };
      const pageIdx = params.page_index !== undefined ? parseInt(params.page_index, 10) : -1;
      const x = params.x !== undefined ? parseFloat(params.x) : 50;
      const y = params.y !== undefined ? parseFloat(params.y) : 50;
      const w = params.width !== undefined ? parseFloat(params.width) : 400;
      const fontSize = params.font_size ? parseInt(params.font_size, 10) : 12;
      const bold = params.bold === true;
      const italic = params.italic === true;
      const align = params.align || "left";
      const fontName = params.font_name || "";
      const tc = parseColor(params.color, 255);
      if (params.color !== undefined && !tc) return { error: "invalid color" };
      return runCommand({
        ptPage: pageIdx,
        ptX: Math.round(x * 12700), ptY: Math.round(y * 12700),
        ptW: Math.round(w * 12700),
        ptText: params.text,
        ptFontSize: fontSize, ptBold: bold, ptItalic: italic,
        ptAlign: align, ptFontName: fontName,
        ptTR: tc ? tc.r : 0, ptTG: tc ? tc.g : 0, ptTB: tc ? tc.b : 0, ptTA: tc ? tc.a : 255
      }, function () {
        var buildColor = function (r, g, b, a) { return a < 255 ? Api.RGBA(r, g, b, a) : Api.CreateColorFromRGB(r, g, b); };
        try {
          var doc = Api.GetDocument();
          var count = doc.GetPagesCount();
          var idx = Asc.scope.ptPage >= 0 ? Asc.scope.ptPage : (count - 1);
          var page = doc.GetPage(idx);
          if (!page) return { error: "page not found: " + idx };
          // 用透明矩形承载文字（PDF 用 GetContent + RichParagraph + RichRun）
          var noFill = Api.CreateNoFill();
          var stroke = Api.CreateStroke(0, Api.CreateNoFill());
          var shape = Api.CreateShape("rect", Asc.scope.ptW, Asc.scope.ptFontSize * 12700 * 1.5, noFill, stroke);
          shape.SetPosition(Asc.scope.ptX, Asc.scope.ptY);
          page.AddObject(shape);
          var dc = shape.GetContent();
          var para = dc.GetElement(0);
          if (!para) { para = Api.CreateRichParagraph(); dc.Push(para); }
          para.RemoveAllElements();
          try { para.SetJc(Asc.scope.ptAlign); } catch (e) {}
          var run = Api.CreateRichRun();
          run.SetColor(buildColor(Asc.scope.ptTR, Asc.scope.ptTG, Asc.scope.ptTB, Asc.scope.ptTA));
          run.SetFontSize(Asc.scope.ptFontSize);
          if (Asc.scope.ptBold) run.SetBold(true);
          if (Asc.scope.ptItalic) run.SetItalic(true);
          if (Asc.scope.ptFontName) run.SetFontFamily(Asc.scope.ptFontName);
          run.AddText(Asc.scope.ptText);
          para.AddElement(run);
          return { ok: true, pageIndex: idx, x: Asc.scope.ptX / 12700, y: Asc.scope.ptY / 12700 };
        } catch (e) { return { error: String(e) }; }
      }, true);
    },

    get_doc_info: async () => {
      return runCommand({}, function () {
        // PDF 编辑器内部复用 word API，editorType 归一化：pdf 当 word 处理
        const editorType = Asc.scope.editorType === "pdf" ? "word" : Asc.scope.editorType;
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
        // PDF 编辑器内部复用 word API，editorType 归一化：pdf 当 word 处理
        const editorType = Asc.scope.editorType === "pdf" ? "word" : Asc.scope.editorType;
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
        // PDF 编辑器内部复用 word API，editorType 归一化：pdf 当 word 处理
        const editorType = Asc.scope.editorType === "pdf" ? "word" : Asc.scope.editorType;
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
        // Push 追加到文档末尾（InsertContent 插到光标位置，不是末尾）
        doc.Push(para);
        return { ok: true };
      }, true);
    },

    insert_paragraph_at: async (params) => {
      if (!params || !params.text) return { error: "missing text" };
      // 解析颜色
      const pc = parseColor(params.color, params.alpha);
      if (params.color !== undefined && !pc) return { error: "invalid color, 用 [r,g,b]/[[r,g,b]]/'white'/'black'/'#RRGGBB'" };
      // 解析粗体/斜体/下划线/删除线
      const ipc = parseColor(params.index_color, 255);
      if (params.index_color !== undefined && !ipc) return { error: "invalid index_color" };
      const fontName = params.index_font_name || params.font_name || "";
      const fontSize = params.index_font_size ? parseInt(params.index_font_size, 10) : (params.font_size ? parseInt(params.font_size, 10) : 0);
      // 上标/下标
      const superscript = params.index_superscript === true || params.superscript === true;
      const subscript = params.index_subscript === true || params.subscript === true;
      return runCommand({
        text: params.text,
        index: parseInt(params.index || 0, 10),
        // 用 ip_ 前缀避免和 set_paragraph_format 的 spf 冲突
        ipText: params.text,
        ipHasBold: params.index_bold === true || params.bold === true,
        ipBold: params.index_bold === true || params.bold === true,
        ipHasItalic: params.index_italic === true || params.italic === true,
        ipItalic: params.index_italic === true || params.italic === true,
        ipHasUnderline: params.index_underline === true || params.underline === true,
        ipUnderline: params.index_underline === true || params.underline === true,
        ipHasStrikeout: params.index_strikeout === true,
        ipStrikeout: params.index_strikeout === true,
        ipHasAlign: params.index_align !== undefined || params.align !== undefined,
        ipAlign: params.index_align || params.align || "left",
        ipHasFontSize: fontSize > 0,
        ipFontSize: fontSize,
        ipHasFontName: !!fontName,
        ipFontName: fontName,
        ipHasColor: !!ipc,
        ipColorR: ipc ? ipc.r : 0,
        ipColorG: ipc ? ipc.g : 0,
        ipColorB: ipc ? ipc.b : 0,
        ipSuperscript: superscript,
        ipSubscript: subscript
      }, function () {
        try {
          const doc = Api.GetDocument();
          const para = Api.CreateParagraph();
          // 应用段落级格式（对齐）
          if (Asc.scope.ipHasAlign) {
            try { para.SetJc(Asc.scope.ipAlign); } catch (e) {}
          }
          // 写一个 run 容纳所有文字 + 字符级格式
          const run = Api.CreateRun();
          run.AddText(Asc.scope.text);
          if (Asc.scope.ipHasBold) {
            try { run.SetBold(Asc.scope.ipBold); } catch (e) {}
          }
          if (Asc.scope.ipHasItalic) {
            try { run.SetItalic(Asc.scope.ipItalic); } catch (e) {}
          }
          if (Asc.scope.ipHasUnderline) {
            try { run.SetUnderline(Asc.scope.ipUnderline); } catch (e) {}
          }
          if (Asc.scope.ipHasStrikeout) {
            try { run.SetStrikeout(Asc.scope.ipStrikeout); } catch (e) {}
          }
          if (Asc.scope.ipHasFontSize) {
            try { run.SetFontSize(Asc.scope.ipFontSize); } catch (e) {}
          }
          if (Asc.scope.ipHasFontName) {
            try { run.SetFontFamily(Asc.scope.ipFontName); } catch (e) {}
          }
          if (Asc.scope.ipHasColor) {
            try { run.SetColor(Asc.scope.ipColorR, Asc.scope.ipColorG, Asc.scope.ipColorB); } catch (e) {}
          }
          if (Asc.scope.ipSuperscript) {
            try { run.SetSuperscript(true); } catch (e) {}
          }
          if (Asc.scope.ipSubscript) {
            try { run.SetSubscript(true); } catch (e) {}
          }
          para.AddElement(run);
          // InsertContent 第三参数是 oPr 对象（{KeepTextOnly:true}），不是 index。
          // 定位插入用 AddElement(nPos, oElement)。
          doc.AddElement(Asc.scope.index, para);
          return { ok: true };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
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
      }, true);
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
      }, true);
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
      }, true);
    },

    get_paragraph_format: async (params) => {
      if (!params || params.index === undefined) return { error: "missing index" };
      return runCommand({ gpfIndex: parseInt(params.index, 10) }, function () {
        try {
          // PPT 编辑器不支持；PDF 走 word 逻辑
          const _et = Asc.scope.editorType;
          if (_et !== "word" && _et !== "pdf") {
            return { error: "get_paragraph_format 仅支持 Word/PDF 文档，PPT/Excel 请用对应工具" };
          }
          const doc = Api.GetDocument();
          const para = doc.GetElement(Asc.scope.gpfIndex);
          if (!para) return { error: "paragraph not found" };
          const fmt = {};
          // 段落级格式（对齐）
          try { fmt.align = para.GetJc(); } catch (e) {}
          // 字符级格式（从首个 run 读，onlyoffice GetAllRuns 可能不存在）
          let run = null;
          try { run = para.GetElement(0); } catch (e) {}
          if (!run) {
            try {
              const count = para.GetElementsCount();
              if (count > 0) run = para.GetElement(0);
            } catch (e) {}
          }
          if (run) {
            try { fmt.bold = !!run.GetBold(); } catch (e) {}
            try { fmt.italic = !!run.GetItalic(); } catch (e) {}
            try { fmt.underline = !!run.GetUnderline(); } catch (e) {}
            try { fmt.strikeout = !!run.GetStrikeout(); } catch (e) {}
            try {
              const fs = run.GetFontSize();
              if (fs !== undefined && fs !== null) fmt.fontSize = fs;
            } catch (e) {}
            try {
              const fn = run.GetFontName();
              if (fn) fmt.fontName = fn;
            } catch (e) {}
            try {
              const c = run.GetColor();
              if (c) {
                if (typeof c.GetR === "function") {
                  fmt.color = { r: c.GetR(), g: c.GetG(), b: c.GetB() };
                } else if (typeof c.r === "number") {
                  fmt.color = { r: c.r, g: c.g, b: c.b };
                } else {
                  fmt.color = c;
                }
              }
            } catch (e) {}
          }
          return { ok: true, format: fmt };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    set_paragraph_format: async (params) => {
      // PPT/Excel 不支持（editorType 在 init 时常驻 Asc.scope）
      // PDF 走 word 逻辑，允许通过
      const et = Asc.scope.editorType;
      if (et && et !== "word" && et !== "pdf") {
        return { error: "set_paragraph_format 仅支持 Word/PDF 文档，PPT/Excel 请用对应工具" };
      }
      if (!params || params.index === undefined) return { error: "missing index" };
      const pc = parseColor(params.color, 255);
      if (params.color !== undefined && !pc) return { error: "invalid color, 用 [r,g,b]/[[r,g,b]]/'white'/'black'" };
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
        hasFontName: params.font_name !== undefined,
        spfFontName: params.font_name || "",
        hasColor: params.color !== undefined,
        spfColorR: pc ? pc.r : 0,
        spfColorG: pc ? pc.g : 0,
        spfColorB: pc ? pc.b : 0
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
          if (Asc.scope.hasFontName) {
            para.SetFontName(Asc.scope.spfFontName);
          }
          return { ok: true };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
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
          // position="end" 用 Push 追加到文档末尾；
          // position="index" 用 AddElement(nPos, oElement) 定位插入。
          // （旧代码用 InsertContent 第三参传 index 是错的 -- 第三参是 oPr 对象）
          if (Asc.scope.tblPos === "index") {
            doc.AddElement(Asc.scope.tblIdx, table);
          } else {
            doc.Push(table);
          }
          return { ok: true, rows: numRows, cols: numCols };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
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
      }, true);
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
      }, true);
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
      }, true);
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
      }, true);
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
      }, true);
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
      }, true);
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

    // ========== Excel 格式 ==========
    set_cell_format: async (params) => {
      if (!params || !params.address) return { error: "missing address (e.g. 'B3' or 'A1:C3')" };
      // 容错：params 在 MCP/bridge 链路上可能被某个环节 JSON.stringify 过，
      // 数组参数变成字符串 "[r,g,b]"，这里反序列化回来
      const _unstr = (v) => {
        if (typeof v === "string" && v.length > 0 && (v[0] === "[" || v[0] === "{")) {
          try { return JSON.parse(v); } catch (e) { return v; }
        }
        return v;
      };
      const fc = params.color !== undefined ? parseColor(_unstr(params.color), 255) : null;
      const fillC = params.fill_color !== undefined ? parseColor(_unstr(params.fill_color), 255) : null;
      const scope = {
        scfAddr: params.address,
        scfHasBold: params.bold !== undefined,
        scfBold: params.bold === true,
        scfHasItalic: params.italic !== undefined,
        scfItalic: params.italic === true,
        scfHasUnderline: params.underline !== undefined,
        scfUnderline: params.underline === true,
        scfHasStrike: params.strike !== undefined,
        scfStrike: params.strike === true,
        scfHasFontSize: params.font_size !== undefined,
        scfFontSize: params.font_size !== undefined ? parseFloat(params.font_size) : 0,
        scfHasFontName: params.font_name !== undefined,
        scfFontName: params.font_name || "",
        scfHasColor: fc !== null,
        scfColorR: fc ? fc.r : 0,
        scfColorG: fc ? fc.g : 0,
        scfColorB: fc ? fc.b : 0,
        scfHasFillColor: fillC !== null,
        scfFillR: fillC ? fillC.r : 0,
        scfFillG: fillC ? fillC.g : 0,
        scfFillB: fillC ? fillC.b : 0,
        scfHasAlignH: params.align_horizontal !== undefined,
        scfAlignH: params.align_horizontal || "left",
        scfHasAlignV: params.align_vertical !== undefined,
        scfAlignV: params.align_vertical || "center",
        scfHasWrap: params.wrap_text !== undefined,
        scfWrap: params.wrap_text === true,
        scfHasIndent: params.indent !== undefined,
        scfIndent: params.indent !== undefined ? parseInt(params.indent, 10) : 0,
        scfHasNumFmt: params.number_format !== undefined,
        scfNumFmt: params.number_format || "",
        scfHasBorderTop: params.border_top !== undefined,
        scfBorderTop: params.border_top || "none",
        scfHasBorderRight: params.border_right !== undefined,
        scfBorderRight: params.border_right || "none",
        scfHasBorderBottom: params.border_bottom !== undefined,
        scfBorderBottom: params.border_bottom || "none",
        scfHasBorderLeft: params.border_left !== undefined,
        scfBorderLeft: params.border_left || "none"
      };
      return runCommand(scope, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const range = sheet.GetRange(Asc.scope.scfAddr);
          if (!range) return { error: "invalid range: " + Asc.scope.scfAddr };
          if (Asc.scope.scfHasBold) range.SetBold(Asc.scope.scfBold);
          if (Asc.scope.scfHasItalic) range.SetItalic(Asc.scope.scfItalic);
          if (Asc.scope.scfHasUnderline) {
            // SetUnderline 只接受字符串枚举："single"/"singleAccounting"/"double"/"doubleAccounting"/"none"
            // boolean 转字符串：true → "single"，false → "none"，字符串直传
            const u = Asc.scope.scfUnderline;
            if (u === true) range.SetUnderline("single");
            else if (u === false) range.SetUnderline("none");
            else range.SetUnderline(String(u));
          }
          if (Asc.scope.scfHasStrike) range.SetStrikeout(Asc.scope.scfStrike);
          if (Asc.scope.scfHasFontSize) range.SetFontSize(Asc.scope.scfFontSize);
          if (Asc.scope.scfHasFontName) range.SetFontName(Asc.scope.scfFontName);
          // SetFontColor / SetFillColor 直接传 ApiColor 实例（不是 {color: ...} 包装）
          // sdkjs cell/sdk-all.js line 18454/18462：setFillColor("No Fill"===J?null:J.color)
          // J 是 ApiColor 实例，J.color 是 own property "color"。直接传 ApiColor 成功；
          // 包成 {color: ApiColor} 会让内部把 ApiColor 当成 Xf-like 对象调 .PZ() 失败。
          if (Asc.scope.scfHasColor) range.SetFontColor(Api.CreateColorFromRGB(Asc.scope.scfColorR, Asc.scope.scfColorG, Asc.scope.scfColorB));
          if (Asc.scope.scfHasFillColor) range.SetFillColor(Api.CreateColorFromRGB(Asc.scope.scfFillR, Asc.scope.scfFillG, Asc.scope.scfFillB));
          if (Asc.scope.scfHasAlignH) range.SetAlignHorizontal(Asc.scope.scfAlignH);
          if (Asc.scope.scfHasAlignV) range.SetAlignVertical(Asc.scope.scfAlignV);
          if (Asc.scope.scfHasWrap) range.SetWrapText(Asc.scope.scfWrap);
          if (Asc.scope.scfHasIndent) { try { range.SetIndent(Asc.scope.scfIndent); } catch(e) {} }
          if (Asc.scope.scfHasNumFmt) range.SetNumberFormat(Asc.scope.scfNumFmt);
          if (Asc.scope.scfHasBorderTop || Asc.scope.scfHasBorderRight || Asc.scope.scfHasBorderBottom || Asc.scope.scfHasBorderLeft) {
            // SetBorders(bordersIndex, lineStyle, oColor)：3 参都必填
            // - bordersIndex: "Top"/"Right"/"Bottom"/"Left"/"InsideHorizontal"/...（BordersIndex 枚举）
            // - lineStyle: "None"/"Thin"/"Medium"/"Thick"/"Dashed"/"Dotted"/"Double"/...（LineStyle 枚举，首字母大写）
            // - oColor: ApiColor 对象
            // 用户传小写（thin/medium/thick/none），内部映射到 LineStyle 大写
            const lsMap = { "none":"None","thin":"Thin","medium":"Medium","thick":"Thick","dashed":"Dashed","dotted":"Dotted","double":"Double","hair":"Hair" };
            const borderColor = Api.CreateColorFromRGB(0, 0, 0);
            const applyBorder = function (idxName, val) {
              if (val === undefined) return;
              const ls = lsMap[String(val).toLowerCase()] || "None";
              try { range.SetBorders(idxName, ls, borderColor); } catch(e) {}
            };
            if (Asc.scope.scfHasBorderTop) applyBorder("Top", Asc.scope.scfBorderTop);
            if (Asc.scope.scfHasBorderRight) applyBorder("Right", Asc.scope.scfBorderRight);
            if (Asc.scope.scfHasBorderBottom) applyBorder("Bottom", Asc.scope.scfBorderBottom);
            if (Asc.scope.scfHasBorderLeft) applyBorder("Left", Asc.scope.scfBorderLeft);
          }
          return { ok: true, address: Asc.scope.scfAddr };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    get_cell_format: async (params) => {
      if (!params || !params.address) return { error: "missing address" };
      return runCommand({ gcfAddr: params.address }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const range = sheet.GetRange(Asc.scope.gcfAddr);
          if (!range) return { error: "invalid range: " + Asc.scope.gcfAddr };
          const result = { address: Asc.scope.gcfAddr };
          // ApiRange 上只有 SetBold/SetItalic/SetFontName/SetFontSize 等 Set 方法，
          // 没有 GetBold/GetItalic 等对应 Get 方法。读字体属性必须通过：
          //   range.GetCharacters(1, 1000).GetFont() 拿 ApiFont (内部 T 类)，
          //   ApiFont 有 GetBold/GetItalic/GetSize/GetName/GetColor/GetStrikethrough/GetUnderline
          // (sdkjs cell/sdk-all.js line 18743-18744 定义)
          let font = null;
          try {
            font = range.GetCharacters(1, 1000).GetFont();
          } catch (e1) {}
          if (font) {
            try { result.bold = font.GetBold(); } catch(e) {}
            try { result.italic = font.GetItalic(); } catch(e) {}
            try { result.strikeout = font.GetStrikethrough(); } catch(e) {}
            try { result.underline = font.GetUnderline(); } catch(e) {}
            try { result.font_size = font.GetSize(); } catch(e) {}
            try { result.font_name = font.GetName(); } catch(e) {}
            // ApiColor 在 cell SDK 里只有 GetRGB() 返回 number ((r<<16)|(g<<8)|b)，没有 GetHex/GetRGBA
            // (sdkjs cell/sdk-all.js line 18291 实际只有 GetRGB/GetClassType 等少数 method)
            try {
              const fc = font.GetColor();
              if (fc && typeof fc !== "string") {
                try {
                  const rgb = fc.GetRGB();
                  if (typeof rgb === "number") {
                    result.color = [(rgb >> 16) & 255, (rgb >> 8) & 255, rgb & 255];
                  }
                } catch (e2) {}
              }
            } catch(e) {}
          }
          // ApiRange 直接有的 GetXxx（line 18724-18729 列表）
          // GetFillColor 返回 ApiColor 或字符串 "No Fill"
          try {
            const fillC = range.GetFillColor();
            if (fillC) {
              if (typeof fillC === "string") {
                result.fill_color = fillC;  // "No Fill" 或其他字符串
              } else {
                try {
                  const rgb = fillC.GetRGB();
                  if (typeof rgb === "number") {
                    result.fill_color = [(rgb >> 16) & 255, (rgb >> 8) & 255, rgb & 255];
                  }
                } catch (e2) {}
              }
            }
          } catch(e) {}
          try { result.wrap_text = range.GetWrapText(); } catch(e) {}
          try { result.number_format = range.GetNumberFormat(); } catch(e) {}
          // align_horizontal / align_vertical：OnlyOffice 9.x ApiRange/ApiCell/ApiFont
          // 均无公开 Get 方法（官方文档只有 SetAlignHorizontal/SetAlignVertical）。
          // 内部 CellXfs 有 asc_getHorAlign/asc_getVertAlign 但：
          //   1. 字段名随版本混淆（Ba/Sa/WE/$V 等），直接访问不可靠
          //   2. range.Ab.Ba 虽然构造器名是 Da(CellXfs)，但 prototype 上无此方法
          //      （callCommand 上下文里 Asc.asc_CellXfs 指向的 Da 可能不是同一个）
          // 结论：当前版本无法可靠读取对齐。set_cell_format 能写（SetAlignHorizontal/
          // SetAlignVertical 正常），get 读不回。AI 需要对齐信息时：
          //   - 用户先 Ctrl+S 保存，AI 用 openpyxl 读（load_workbook(path).active[addr].alignment）
          //   - 或 AI 自己记录之前 set_cell_format 设过什么
          return result;
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    copy_cell_format: async (params) => {
      if (!params || !params.src || !params.dst) return { error: "missing src or dst" };
      return runCommand({ ccfSrc: params.src, ccfDst: params.dst }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const src = sheet.GetRange(Asc.scope.ccfSrc);
          const dst = sheet.GetRange(Asc.scope.ccfDst);
          if (!src) return { error: "invalid src range" };
          if (!dst) return { error: "invalid dst range" };
          try { dst.SetBold(src.GetBold()); } catch(e) {}
          try { dst.SetItalic(src.GetItalic()); } catch(e) {}
          try { dst.SetUnderline(src.GetUnderline()); } catch(e) {}
          try { dst.SetStrikeout(src.GetStrikeout()); } catch(e) {}
          try { dst.SetFontSize(src.GetFontSize()); } catch(e) {}
          try { dst.SetFontName(src.GetFontName()); } catch(e) {}
          try { const fc = src.GetFontColor(); if (fc && typeof fc !== "string") dst.SetFontColor(fc); } catch(e) {}
          try { const fillC = src.GetFillColor(); if (fillC && typeof fillC !== "string") dst.SetFillColor(fillC); } catch(e) {}
          try { dst.SetAlignHorizontal(src.GetAlignHorizontal()); } catch(e) {}
          try { dst.SetAlignVertical(src.GetAlignVertical()); } catch(e) {}
          try { dst.SetWrapText(src.GetWrapText()); } catch(e) {}
          try { dst.SetNumberFormat(src.GetNumberFormat()); } catch(e) {}
          return { ok: true, src: Asc.scope.ccfSrc, dst: Asc.scope.ccfDst };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    clear_cell_format: async (params) => {
      if (!params || !params.address) return { error: "missing address" };
      return runCommand({ clcfAddr: params.address }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const range = sheet.GetRange(Asc.scope.clcfAddr);
          if (!range) return { error: "invalid range: " + Asc.scope.clcfAddr };
          try { range.SetBold(false); } catch(e) {}
          try { range.SetItalic(false); } catch(e) {}
          try { range.SetUnderline("none"); } catch(e) {}
          try { range.SetStrikeout(false); } catch(e) {}
          // SetFillColor 清掉填充：用 "No Fill" 字符串（SDK 接受）或 null（包装对象也支持）
          try { range.SetFillColor("No Fill"); } catch(e) {}
          try { range.SetAlignHorizontal("left"); } catch(e) {}
          try { range.SetAlignVertical("center"); } catch(e) {}
          try { range.SetWrapText(false); } catch(e) {}
          try { range.SetNumberFormat("General"); } catch(e) {}
          // SetBorders 3 参都用 LineStyle="None" 清边框（统一 API）
          const clearColor = Api.CreateColorFromRGB(0, 0, 0);
          try { range.SetBorders("Top", "None", clearColor); } catch(e) {}
          try { range.SetBorders("Right", "None", clearColor); } catch(e) {}
          try { range.SetBorders("Bottom", "None", clearColor); } catch(e) {}
          try { range.SetBorders("Left", "None", clearColor); } catch(e) {}
          return { ok: true, address: Asc.scope.clcfAddr };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    // ========== Excel 列宽行高 ==========
    set_column_width: async (params) => {
      if (!params || !params.col_letter) return { error: "missing col_letter" };
      if (params.width === undefined) return { error: "missing width" };
      let colIdx = 0;
      const cs = params.col_letter.toUpperCase();
      for (let i = 0; i < cs.length; i++) colIdx = colIdx * 26 + (cs.charCodeAt(i) - 64);
      colIdx -= 1;
      return runCommand({ scwCol: colIdx, scwWidth: parseFloat(params.width) }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const colRange = sheet.GetRangeByNumber(0, Asc.scope.scwCol);
          if (!colRange) return { error: "invalid column" };
          colRange.SetColumnWidth(Asc.scope.scwWidth);
          return { ok: true, col_index: Asc.scope.scwCol, width: Asc.scope.scwWidth };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    get_column_width: async (params) => {
      if (!params || !params.col_letter) return { error: "missing col_letter" };
      let colIdx = 0;
      const cs = params.col_letter.toUpperCase();
      for (let i = 0; i < cs.length; i++) colIdx = colIdx * 26 + (cs.charCodeAt(i) - 64);
      colIdx -= 1;
      return runCommand({ gcwCol: colIdx }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const colRange = sheet.GetRangeByNumber(0, Asc.scope.gcwCol);
          if (!colRange) return { error: "invalid column" };
          const w = colRange.GetColumnWidth();
          return { col_index: Asc.scope.gcwCol, width: w };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    set_row_height: async (params) => {
      if (params.row === undefined) return { error: "missing row (1-based)" };
      if (params.height === undefined) return { error: "missing height" };
      return runCommand({ srhRow: parseInt(params.row, 10) - 1, srhHeight: parseFloat(params.height) }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const rowRange = sheet.GetRangeByNumber(Asc.scope.srhRow, 0);
          if (!rowRange) return { error: "invalid row" };
          try { rowRange.SetRowHeight(Asc.scope.srhHeight); } catch(e2) { return { error: "SetRowHeight failed: " + String(e2) }; }
          return { ok: true, row_index: Asc.scope.srhRow, height: Asc.scope.srhHeight };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    get_row_height: async (params) => {
      if (params.row === undefined) return { error: "missing row" };
      return runCommand({ grhRow: parseInt(params.row, 10) - 1 }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const rowRange = sheet.GetRangeByNumber(Asc.scope.grhRow, 0);
          if (!rowRange) return { error: "invalid row" };
          const h = rowRange.GetRowHeight();
          return { row_index: Asc.scope.grhRow, height: h };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    auto_fit_column: async (params) => {
      if (!params || !params.col_letter) return { error: "missing col_letter" };
      let colIdx = 0;
      const cs = params.col_letter.toUpperCase();
      for (let i = 0; i < cs.length; i++) colIdx = colIdx * 26 + (cs.charCodeAt(i) - 64);
      colIdx -= 1;
      return runCommand({ afcCol: colIdx }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const usedRange = sheet.GetUsedRange();
          if (!usedRange) return { ok: false, note: "no data to fit" };
          const totalRows = usedRange.GetRowsCount();
          let maxLen = 0;
          for (let r = 0; r < totalRows; r++) {
            const cell = sheet.GetRangeByNumber(r, Asc.scope.afcCol);
            const v = cell ? cell.GetValue() : "";
            const s = String(v);
            if (s.length > maxLen) maxLen = s.length;
          }
          const width = Math.max(8, Math.min(60, maxLen * 1.5 + 2));
          const colRange = sheet.GetRangeByNumber(0, Asc.scope.afcCol);
          if (colRange) colRange.SetColumnWidth(width);
          return { ok: true, col_index: Asc.scope.afcCol, width: width, max_len: maxLen };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    auto_fit_all_columns: async () => {
      return runCommand({}, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const usedRange = sheet.GetUsedRange();
          if (!usedRange) return { ok: false, note: "no data" };
          const totalRows = usedRange.GetRowsCount();
          const totalCols = usedRange.GetColumnsCount();
          const widths = [];
          for (let c = 0; c < totalCols; c++) {
            let maxLen = 0;
            for (let r = 0; r < totalRows; r++) {
              const cell = sheet.GetRangeByNumber(r, c);
              const v = cell ? cell.GetValue() : "";
              const s = String(v);
              if (s.length > maxLen) maxLen = s.length;
            }
            const width = Math.max(8, Math.min(60, maxLen * 1.5 + 2));
            const colRange = sheet.GetRangeByNumber(0, c);
            if (colRange) colRange.SetColumnWidth(width);
            widths.push(width);
          }
          return { ok: true, cols: totalCols, widths: widths };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    // ========== Excel 合并单元格 ==========
    merge_cells: async (params) => {
      if (!params || !params.range) return { error: "missing range (e.g. 'A1:K1')" };
      return runCommand({ mcRange: params.range }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const range = sheet.GetRange(Asc.scope.mcRange);
          if (!range) return { error: "invalid range: " + Asc.scope.mcRange };
          range.Merge(false);
          return { ok: true, range: Asc.scope.mcRange };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    unmerge_cells: async (params) => {
      if (!params || !params.range) return { error: "missing range" };
      return runCommand({ umcRange: params.range }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const range = sheet.GetRange(Asc.scope.umcRange);
          if (!range) return { error: "invalid range: " + Asc.scope.umcRange };
          range.UnMerge();
          return { ok: true, range: Asc.scope.umcRange };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    get_merged_cells: async () => {
      return runCommand({}, function () {
        try {
          const sheet = Api.GetActiveSheet();
          const used = sheet.GetUsedRange();
          if (!used) return { count: 0, merged: [] };
          const rows = used.GetRowsCount();
          const cols = used.GetColumnsCount();
          const seen = {};
          const merged = [];
          // ApiRange.MergeArea 是 property：返回 cell 所属合并区域的 ApiRange。
          // - cell 在合并区域内（左上或非左上）：MergeArea 是整个合并区域（地址带 ":"）
          // - cell 不在合并区域：MergeArea 是 cell 自己（地址无 ":"）
          // 用 mergeAddr.includes(":") + seen 去重，得到所有合并区域
          for (let r = 0; r < rows; r++) {
            for (let c = 0; c < cols; c++) {
              const cell = sheet.GetRangeByNumber(r, c);
              if (!cell) continue;
              let mergeAddr = null;
              try {
                const m = cell.MergeArea;
                if (m && m.GetAddress) {
                  mergeAddr = m.GetAddress();
                }
              } catch (e) {}
              if (mergeAddr && mergeAddr.indexOf(":") >= 0 && !seen[mergeAddr]) {
                seen[mergeAddr] = true;
                merged.push(mergeAddr);
              }
            }
          }
          return { count: merged.length, merged: merged };
        } catch (e) {
          return { error: String(e) };
        }
      });
    },

    // ========== Excel 行列结构 ==========
    insert_rows: async (params) => {
      if (params.row === undefined) return { error: "missing row (1-based, insert before this row)" };
      const count = params.count !== undefined ? parseInt(params.count, 10) : 1;
      return runCommand({ irRow: parseInt(params.row, 10) - 1, irCount: count }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          var irStart = Asc.scope.irRow + 1;
          var irEnd = irStart + Asc.scope.irCount - 1;
          var irRange = sheet.GetRange(irStart + ":" + irEnd);
          irRange.Insert();
          return { ok: true, row: Asc.scope.irRow + 1, count: Asc.scope.irCount };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    delete_rows: async (params) => {
      if (params.row === undefined) return { error: "missing row (1-based)" };
      const count = params.count !== undefined ? parseInt(params.count, 10) : 1;
      return runCommand({ drRow: parseInt(params.row, 10) - 1, drCount: count }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          var drStart = Asc.scope.drRow + 1;
          var drEnd = drStart + Asc.scope.drCount - 1;
          var drRange = sheet.GetRange(drStart + ":" + drEnd);
          drRange.Delete();
          return { ok: true, row: Asc.scope.drRow + 1, count: Asc.scope.drCount };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    insert_columns: async (params) => {
      if (!params.col) return { error: "missing col (letter or 1-based index)" };
      let colIdx;
      if (typeof params.col === "string") {
        colIdx = 0;
        const cs = params.col.toUpperCase();
        for (let i = 0; i < cs.length; i++) colIdx = colIdx * 26 + (cs.charCodeAt(i) - 64);
        colIdx -= 1;
      } else {
        colIdx = parseInt(params.col, 10) - 1;
      }
      const count = params.count !== undefined ? parseInt(params.count, 10) : 1;
      return runCommand({ icCol: colIdx, icCount: count }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          var icColLetter = (function(n){var s="";while(n>0){var r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26);}return s;})(Asc.scope.icCol + 1);
          var icEndCol = (function(n){var s="";while(n>0){var r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26);}return s;})(Asc.scope.icCol + Asc.scope.icCount);
          var icRange = sheet.GetRange(icColLetter + ":" + icEndCol);
          icRange.Insert();
          return { ok: true, col: Asc.scope.icCol + 1, count: Asc.scope.icCount };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
    },

    delete_columns: async (params) => {
      if (!params.col) return { error: "missing col (letter or 1-based index)" };
      let colIdx;
      if (typeof params.col === "string") {
        colIdx = 0;
        const cs = params.col.toUpperCase();
        for (let i = 0; i < cs.length; i++) colIdx = colIdx * 26 + (cs.charCodeAt(i) - 64);
        colIdx -= 1;
      } else {
        colIdx = parseInt(params.col, 10) - 1;
      }
      const count = params.count !== undefined ? parseInt(params.count, 10) : 1;
      return runCommand({ dcCol: colIdx, dcCount: count }, function () {
        try {
          const sheet = Api.GetActiveSheet();
          var dcColLetter = (function(n){var s="";while(n>0){var r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26);}return s;})(Asc.scope.dcCol + 1);
          var dcEndCol = (function(n){var s="";while(n>0){var r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26);}return s;})(Asc.scope.dcCol + Asc.scope.dcCount);
          var dcRange = sheet.GetRange(dcColLetter + ":" + dcEndCol);
          dcRange.Delete();
          return { ok: true, col: Asc.scope.dcCol + 1, count: Asc.scope.dcCount };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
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
      const tc = parseColor(params.text_color, 255);
      if (params.text_color !== undefined && !tc) return { error: "invalid text_color, 用 [r,g,b]/[[r,g,b]]/'white'/'black'" };
      const fontSize = params.font_size ? parseInt(params.font_size, 10) : 0;
      const bold = params.bold === true;
      const fontName = params.font_name || "";
      return runCommand({
        ssSlide: parseInt(params.slide_index, 10),
        ssShape: parseInt(params.shape_index, 10),
        ssText: params.text,
        ssTR: tc ? tc.r : 0, ssTG: tc ? tc.g : 0, ssTB: tc ? tc.b : 0, ssTA: tc ? tc.a : 255,
        ssFontSize: fontSize,
        ssBold: bold,
        ssFontName: fontName
      }, function () {
        const buildColor = (r, g, b, a) => (a < 255 ? Api.RGBA(r, g, b, a) : Api.CreateColorFromRGB(r, g, b));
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
          const fontColor = buildColor(Asc.scope.ssTR, Asc.scope.ssTG, Asc.scope.ssTB, Asc.scope.ssTA);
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
            if (Asc.scope.ssFontName) run.SetFontFamily(Asc.scope.ssFontName);
            run.AddText(lines[li]);
            para.AddElement(run);
          }
          return { ok: true };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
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
            ? Api.CreateColorFromRGB(255, 255, 255)
            : Api.CreateColorFromRGB(0, 0, 0);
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
      }, true);
    },

    set_slide_background: async (params) => {
      const slideIdx = parseInt(params && params.slide_index !== undefined ? params.slide_index : -1, 10);
      const type = (params && params.type) || "solid";  // solid/gradient
      const fc = parseColor(params && params.color, params && params.alpha);
      const fc2 = parseColor(params && params.color2, params && params.alpha);
      if ((params && params.color !== undefined) && !fc) return { error: "invalid color" };
      if ((params && params.color2 !== undefined) && !fc2) return { error: "invalid color2" };
      return runCommand({
        sbSlide: slideIdx,
        sbType: type,
        sbR: fc ? fc.r : 0, sbG: fc ? fc.g : 0, sbB: fc ? fc.b : 0, sbA: fc ? fc.a : 255,
        sbR2: fc2 ? fc2.r : 255, sbG2: fc2 ? fc2.g : 255, sbB2: fc2 ? fc2.b : 255, sbA2: fc2 ? fc2.a : 255
      }, function () {
        const buildColor = (r, g, b, a) => (a < 255 ? Api.RGBA(r, g, b, a) : Api.CreateColorFromRGB(r, g, b));
        try {
          const pres = Api.GetPresentation();
          const count = pres.GetSlidesCount();
          const makeFill = function () {
            if (Asc.scope.sbType === "gradient") {
              const gs1 = Api.CreateGradientStop(buildColor(Asc.scope.sbR, Asc.scope.sbG, Asc.scope.sbB, Asc.scope.sbA), 0);
              const gs2 = Api.CreateGradientStop(buildColor(Asc.scope.sbR2, Asc.scope.sbG2, Asc.scope.sbB2, Asc.scope.sbA2), 100000);
              return Api.CreateLinearGradientFill([gs1, gs2], 5400000);
            }
            return Api.CreateSolidFill(buildColor(Asc.scope.sbR, Asc.scope.sbG, Asc.scope.sbB, Asc.scope.sbA));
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
      }, true);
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
      }, true);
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
      }, true);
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
      }, true);
    },

    // ========== 图片 ==========
    insert_image_from_url: async (params) => {
      if (!params || !params.url) return { error: "missing url" };
      const width = parseInt(params.width || 200, 10);
      const height = parseInt(params.height || 150, 10);
      const slideIdx = params.slide_index !== undefined ? parseInt(params.slide_index, 10) : -1;
      const posX = params.x !== undefined ? parseInt(params.x, 10) : -1;  // EMU，-1=默认
      const posY = params.y !== undefined ? parseInt(params.y, 10) : -1;
      const zOrder = params.z_order || "front";
      return runCommand({
        imgUrl: params.url,
        imgW: Math.round(width * 914400 / 96),
        imgH: Math.round(height * 914400 / 96),
        imgSlide: slideIdx,
        imgX: posX,
        imgY: posY,
        imgZOrder: zOrder
        // editorType 不用传 -- init 时已常驻 Asc.scope.editorType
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
            // z_order：OnlyOffice sdkjs 无 SetZOrder API（见 add_shape 同样注释）。
            // AddObject 默认放最顶层，z_order=back 无法实现。
            const zOrderNote = (Asc.scope.imgZOrder === "back")
              ? "z_order=back: OnlyOffice sdkjs 无 SetZOrder API，未生效（image 仍在最顶层）"
              : undefined;
            return { ok: true, slideIndex: idx, width: Asc.scope.imgW, height: Asc.scope.imgH, zOrderNote: zOrderNote };
          } else {
            const doc = Api.GetDocument();
            doc.InsertContent([image]);
            return { ok: true };
          }
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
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
      const fc = parseColor(params.fill_color, params.alpha);      // null=无填充
      const sc = parseColor(params.stroke_color, 255);
      const tc = parseColor(params.text_color, 255);
      const strokeW = params.stroke_width || 0;
      const text = params.text || "";
      const fontSize = params.font_size ? parseInt(params.font_size, 10) : 18;
      const bold = params.bold === true;
      const align = params.align || "left";
      const fontName = params.font_name || "";
      // 入参校验：给了颜色但解析失败 → 明确报错（避免 NaN 传进 OnlyOffice 引发崩溃）
      if (params.fill_color !== undefined && !fc) return { error: "invalid fill_color, 用 [r,g,b]/[[r,g,b]]/'white'/'black'/#RRGGBB" };
      if (params.stroke_color !== undefined && !sc) return { error: "invalid stroke_color" };
      if (params.text_color !== undefined && !tc) return { error: "invalid text_color" };
      return runCommand({
        shType: shapeType, shSlide: slideIdx,
        shW: parseInt(width, 10), shH: parseInt(height, 10),
        shX: parseInt(x, 10), shY: parseInt(y, 10),
        shFR: fc ? fc.r : -1, shFG: fc ? fc.g : -1, shFB: fc ? fc.b : -1, shFA: fc ? fc.a : 255,
        shSR: sc ? sc.r : -1, shSG: sc ? sc.g : -1, shSB: sc ? sc.b : -1, shSA: sc ? sc.a : 255,
        shSW: parseInt(strokeW, 10),
        shText: text,
        shTR: tc ? tc.r : 0, shTG: tc ? tc.g : 0, shTB: tc ? tc.b : 0, shTA: tc ? tc.a : 255,
        shFontSize: fontSize, shBold: bold, shAlign: align,
        shFontName: fontName, shZOrder: params.z_order || "front"
        // editorType 不用传 -- init 时已常驻 Asc.scope.editorType
      }, function () {
        const buildColor = (r, g, b, a) => (a < 255 ? Api.RGBA(r, g, b, a) : Api.CreateColorFromRGB(r, g, b));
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
            fill = Api.CreateSolidFill(buildColor(Asc.scope.shFR, Asc.scope.shFG, Asc.scope.shFB, Asc.scope.shFA));
          } else {
            fill = Api.CreateNoFill();
          }
          // 边框
          let stroke;
          if (Asc.scope.shSR >= 0) {
            stroke = Api.CreateStroke(Asc.scope.shSW, Api.CreateSolidFill(buildColor(Asc.scope.shSR, Asc.scope.shSG, Asc.scope.shSB, Asc.scope.shSA)));
          } else {
            stroke = Api.CreateStroke(0, Api.CreateNoFill());
          }
          const shape = Api.CreateShape(Asc.scope.shType, Asc.scope.shW, Asc.scope.shH, fill, stroke);
          shape.SetPosition(Asc.scope.shX, Asc.scope.shY);
          // z_order：OnlyOffice sdkjs 的 ApiDrawing/ApiShape 没有 SetZOrder/MoveToBack/MoveToFront 方法。
          // slide.AddObject 默认把新 shape 放在最顶层。
          // z_order="back" 无法实现（需要 RemoveAllObjects + 按新顺序重 AddObject，代价高风险大，暂不做）。
          // 保留参数兼容旧调用，在返回值里标注不支持。
          slide.AddObject(shape);
          const zOrderNote = (Asc.scope.shZOrder === "back")
            ? "z_order=back: OnlyOffice sdkjs 无 SetZOrder API，未生效（shape 仍在最顶层）"
            : undefined;
          // shape_mask 蒙版：onlyoffice 当前不支持真正的 mask，记录在结果里
          let maskNote = null;
          if (Asc.scope.shapeMask && Asc.scope.shapeMask !== "none" && Asc.scope.shapeMask !== "") {
            maskNote = "shape_mask=" + Asc.scope.shapeMask + " (OnlyOffice 暂不支持实际蒙版效果，建议改用 roundRect/ellipse shape_type 实现近似效果)";
          }
          // 文字
          if (Asc.scope.shText) {
            const docContent = shape.GetDocContent();
            const para = docContent.GetElement(0);
            para.RemoveAllElements();
            para.SetJc(Asc.scope.shAlign);
            const run = Api.CreateRun();
            run.SetColor(buildColor(Asc.scope.shTR, Asc.scope.shTG, Asc.scope.shTB, Asc.scope.shTA));
            run.SetFontSize(Asc.scope.shFontSize);
            if (Asc.scope.shBold) run.SetBold(true);
            if (Asc.scope.shFontName) run.SetFontFamily(Asc.scope.shFontName);
            run.AddText(Asc.scope.shText);
            para.AddElement(run);
          }
          return { ok: true, slideIndex: idx, shapeType: Asc.scope.shType, zOrderNote: zOrderNote, maskNote: maskNote || undefined };
        } catch (e) {
          return { error: String(e) };
        }
      }, true);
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
        // 文件名：Asc.plugin.info.documentTitle 是 OnlyOffice 传给插件的文档标题（文件名）
        // 注意：Asc.plugin.info 文档只记录了 editorType/guid 等，documentTitle 是未文档化但实际存在的字段
        let docName = "";
        try { docName = Asc.plugin.info.documentTitle || ""; } catch (e) {}
        // 发 hello：告诉 bridge 本插件的 editorType + 文件名
        ws.send(JSON.stringify({type: "hello", editorType: Asc.scope.editorType, docName: docName}));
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
