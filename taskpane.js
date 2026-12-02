/* ==========================================================================
 * Chuyển đổi LaTeX Word — Microsoft Word Web Add-in (Vanilla ES6+)
 * Host tĩnh trên GitHub Pages: https://tex-math.github.io/latex-word-converter/
 * Tính năng:
 *  1. 2 chế độ phạm vi: "Vùng đang bôi đen" (tự động chuyển sang Toàn bộ tài
 *     liệu nếu người dùng không bôi đen) và "Toàn bộ tài liệu".
 *  2. Nhận diện chính xác công thức cùng dòng ($...$, \(...\)) và công thức
 *     đứng riêng dòng ($$...$$, \[...\]), tự động bỏ qua ký hiệu tiền tệ.
 *  3. Dùng Temml (CDN) chuyển LaTeX -> MathML -> OMML, đóng gói Flat OPC
 *     OOXML (<pkg:package>) và chèn bằng insertOoxml(..., Word.InsertLocation.replace).
 *  4. Thanh tiến trình & bộ đếm thời gian thực ("Đang xử lý X/Y công thức...")
 *     có nhường luồng UI và nút Dừng để không treo Word khi xử lý đề dài.
 *  5. Xử lý ngoại lệ từng công thức: lỗi cú pháp LaTeX sẽ được bỏ qua, tô màu
 *     đỏ cảnh báo ngay tại chỗ trong Word và tiếp tục chạy các công thức sau.
 * ========================================================================== */

(() => {
  "use strict";

  const HISTORY_STORAGE_KEY = "latex_word_converter_history_v1";
  const MAX_HISTORY_ITEMS = 15;
  const WORD_SEARCH_MAX_LEN = 250;

  const MATH_TEMPLATES = [
    {
      title: "Nghiệm phương trình bậc hai",
      display: true,
      latex: "x_{1,2} = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}"
    },
    {
      title: "Hệ phương trình bậc nhất",
      display: true,
      latex: "\\begin{cases} 2x + y = 5 \\\\ x - y = 1 \\end{cases}"
    },
    {
      title: "Tích phân xác định",
      display: true,
      latex: "I = \\int_{0}^{\\frac{\\pi}{2}} \\sin x \\, dx = 1"
    },
    {
      title: "Giới hạn lượng giác",
      display: true,
      latex: "\\lim_{x \\to 0} \\frac{\\sin x}{x} = 1"
    },
    {
      title: "Tổng cấp số nhân",
      display: true,
      latex: "S_n = \\sum_{k=0}^{n-1} u_1 q^k = u_1 \\frac{1 - q^n}{1 - q}"
    },
    {
      title: "Tổ hợp & Nhị thức Newton",
      display: false,
      latex: "(a+b)^n = \\sum_{k=0}^{n} C_n^k a^{n-k} b^k"
    },
    {
      title: "Tích vô hướng hai vectơ",
      display: false,
      latex: "\\vec{a} \\cdot \\vec{b} = |\\vec{a}| \\cdot |\\vec{b}| \\cdot \\cos(\\vec{a}, \\vec{b})"
    },
    {
      title: "Ma trận vuông 2×2",
      display: true,
      latex: "A = \\begin{pmatrix} a_{11} & a_{12} \\\\ a_{21} & a_{22} \\end{pmatrix}"
    }
  ];

  // Toán tử N-ary lớn chuẩn Word OMML
  const NARY_CHARS = new Set(["∫", "∬", "∭", "∮", "∑", "∏", "⋃", "⋂", "⋁", "⋀", "∐"]);

  // Ánh xạ dấu phụ phía trên cho thẻ <m:acc>
  const ACCENT_MAP = {
    "→": "\u20D7",
    "⃗": "\u20D7",
    "←": "\u20D6",
    "^": "\u0302",
    "̂": "\u0302",
    "~": "\u0303",
    "̃": "\u0303",
    "˙": "\u0307",
    "¨": "\u0308",
    "ˇ": "\u030C",
    "˘": "\u0306"
  };

  // Ánh xạ ký tự Unicode trong OMML sang lệnh LaTeX khi chuyển ngược
  const UNICODE_TO_LATEX = {
    "×": "\\times ",
    "÷": "\\div ",
    "±": "\\pm ",
    "∓": "\\mp ",
    "·": "\\cdot ",
    "⋅": "\\cdot ",
    "≤": "\\le ",
    "≥": "\\ge ",
    "≠": "\\ne ",
    "≈": "\\approx ",
    "≡": "\\equiv ",
    "∞": "\\infty",
    "→": "\\to ",
    "⇒": "\\Rightarrow ",
    "⇔": "\\Leftrightarrow ",
    "∈": "\\in ",
    "∉": "\\notin ",
    "⊂": "\\subset ",
    "⊆": "\\subseteq ",
    "∪": "\\cup ",
    "∩": "\\cap ",
    "∀": "\\forall ",
    "∃": "\\exists ",
    "∂": "\\partial ",
    "∇": "\\nabla ",
    "∠": "\\angle ",
    "⊥": "\\perp ",
    "∥": "\\parallel ",
    "△": "\\triangle ",
    "°": "^\\circ",
    "−": "-",
    "ℝ": "\\mathbb{R}",
    "ℤ": "\\mathbb{Z}",
    "ℕ": "\\mathbb{N}",
    "ℚ": "\\mathbb{Q}",
    "ℂ": "\\mathbb{C}",
    "α": "\\alpha",
    "β": "\\beta",
    "γ": "\\gamma",
    "δ": "\\delta",
    "ε": "\\varepsilon",
    "θ": "\\theta",
    "λ": "\\lambda",
    "μ": "\\mu",
    "π": "\\pi",
    "ρ": "\\rho",
    "σ": "\\sigma",
    "φ": "\\varphi",
    "ω": "\\omega",
    "Δ": "\\Delta",
    "Ω": "\\Omega",
    "Σ": "\\Sigma",
    "Π": "\\Pi",
    "∫": "\\int",
    "∬": "\\iint",
    "∭": "\\iiint",
    "∮": "\\oint",
    "∑": "\\sum",
    "∏": "\\prod"
  };

  const state = {
    isWordHost: false,
    scanScope: "selection", // "selection" (tự động fallback sang "body" nếu rỗng) | "body"
    displayMode: false,
    isBusy: false,
    cancelRequested: false,
    lastMathML: "",
    lastScanItems: [],
    // Trạng thái cho tab Sửa trực tiếp (MathLive)
    autoCaptureWord: true,
    visualSourceKind: null, // "mathtype" | "omml" | "latex" | null
    visualDisplayMode: false,
    mathLiveReady: false,
    mathLiveFallbackMode: false,
    mathLiveMenuCustomized: false,
    selectionDebounceTimer: null,
    suppressSelectionCaptureUntil: 0,
    isSyncingVisual: false,
    // Trạng thái cho mục con Soạn công thức (MathLive + menu biểu tượng ☰)
    isSyncingEditor: false,
    editorSymbolMenuOpen: false
  };

  const DEFAULT_EDITOR_LATEX = "f(x)=\\frac{3x^2-4x+1}{6x-9}";

  const dom = {};

  /* ------------------------------------------------------------------------
   * 1. KHỞI TẠO OFFICE.JS & SỰ KIỆN GIAO DIỆN
   * ------------------------------------------------------------------------ */
  function initApp(isWord) {
    state.isWordHost = Boolean(isWord);
    cacheDom();
    renderEditorSymbolPalette();
    bindEvents();
    renderTemplates();
    renderHistory();
    updateHostIndicator();
    updateScopeHint();
    initEditorMathFieldState();
    initVisualEditorWithFallback();
    registerWordSelectionListener();
  }

  const PROJECT_HOME_URL = "https://tex-math.github.io/latex-word-converter/";

  function cacheDom() {
    dom.hostIndicator = document.getElementById("hostIndicator");
    dom.tabBtns = Array.from(document.querySelectorAll(".tab-btn"));
    dom.tabPanels = {
      convert: document.getElementById("panel-convert"),
      visual: document.getElementById("panel-visual"),
      about: document.getElementById("panel-about")
    };
    dom.subTabBtns = Array.from(document.querySelectorAll(".sub-tab-btn"));
    dom.subPanels = {
      batch: document.getElementById("subpanel-batch"),
      editor: document.getElementById("subpanel-editor"),
      library: document.getElementById("subpanel-library")
    };
    dom.btnOpenProjectHome = document.getElementById("btnOpenProjectHome");

    // Tab 1: Chuyển đổi hàng loạt
    dom.scopeBtns = Array.from(document.querySelectorAll("[data-scope]"));
    dom.scopeHint = document.getElementById("scopeHint");
    dom.optInlineDollar = document.getElementById("optInlineDollar");
    dom.optDisplayBlock = document.getElementById("optDisplayBlock");
    dom.optSkipCurrency = document.getElementById("optSkipCurrency");
    dom.optHighlightError = document.getElementById("optHighlightError");
    dom.btnBatchConvert = document.getElementById("btnBatchConvert");
    dom.btnScanPreview = document.getElementById("btnScanPreview");
    dom.btnBatchReverse = document.getElementById("btnBatchReverse");
    dom.optMathTypeFontSize = document.getElementById("optMathTypeFontSize");
    dom.optMathTypePng = document.getElementById("optMathTypePng");
    dom.btnLatexToMathType = document.getElementById("btnLatexToMathType");
    dom.btnConvertMathType = document.getElementById("btnConvertMathType");
    dom.mtPreviewCanvas = document.getElementById("mtPreviewCanvas");
    dom.btnCancelBatch = document.getElementById("btnCancelBatch");

    dom.batchProgressCard = document.getElementById("batchProgressCard");
    dom.batchProgressText = document.getElementById("batchProgressText");
    dom.batchProgressPct = document.getElementById("batchProgressPct");
    dom.batchProgressFill = document.getElementById("batchProgressFill");
    dom.statSuccessCount = document.getElementById("statSuccessCount");
    dom.statErrorCount = document.getElementById("statErrorCount");

    dom.errorReportCard = document.getElementById("errorReportCard");
    dom.errorCountLabel = document.getElementById("errorCountLabel");
    dom.errorReportList = document.getElementById("errorReportList");
    dom.scanCountLabel = document.getElementById("scanCountLabel");
    dom.scanResultsList = document.getElementById("scanResultsList");

    // Mục con: Soạn công thức (MathLive trực quan + menu biểu tượng ☰ + Mã LaTeX)
    dom.modeBtns = Array.from(document.querySelectorAll("[data-mode]"));
    dom.symbolToolbar = document.getElementById("symbolToolbar");
    dom.editorVisualBox = document.getElementById("editorVisualBox");
    dom.editorMathField = document.getElementById("editor-math-field");
    dom.btnEditorSymbolMenu = document.getElementById("btnEditorSymbolMenu");
    dom.editorSymbolPopup = document.getElementById("editorSymbolPopup");
    dom.editorFallbackPreview = document.getElementById("editorFallbackPreview");
    dom.latexInput = document.getElementById("latexInput");
    dom.btnClearInput = document.getElementById("btnClearInput");
    dom.btnEditorUpdateMathType = document.getElementById("btnEditorUpdateMathType");
    dom.btnEditorUpdateWordEq = document.getElementById("btnEditorUpdateWordEq");
    dom.btnEditorUpdateLatex = document.getElementById("btnEditorUpdateLatex");
    dom.btnCopyMathml = document.getElementById("btnCopyMathml");
    dom.mathPreview = document.getElementById("mathPreview");
    dom.btnInsertWord = document.getElementById("btnInsertWord");
    dom.btnReadFromWord = document.getElementById("btnReadFromWord");
    dom.btnWrapInsertLatex = document.getElementById("btnWrapInsertLatex");

    // Tab 2: Sửa trực tiếp (Trực quan — MathLive)
    dom.visualSourceBadge = document.getElementById("visualSourceBadge");
    dom.visualSourceText = document.getElementById("visualSourceText");
    dom.btnVisualReadNow = document.getElementById("btnVisualReadNow");
    dom.optAutoCaptureWord = document.getElementById("optAutoCaptureWord");
    dom.btnVisualClear = document.getElementById("btnVisualClear");
    dom.visualQuickToolbar = document.getElementById("visualQuickToolbar");
    dom.visualFallbackNotice = document.getElementById("visualFallbackNotice");
    dom.visualMathEditor = document.getElementById("visual-math-editor");
    dom.visualFallbackPreview = document.getElementById("visualFallbackPreview");
    dom.btnToggleVisualLatex = document.getElementById("btnToggleVisualLatex");
    dom.visualLatexWrap = document.getElementById("visualLatexWrap");
    dom.visualLatexInput = document.getElementById("visualLatexInput");
    dom.btnVisualUpdateMathType = document.getElementById("btnVisualUpdateMathType");
    dom.btnVisualUpdateWordEq = document.getElementById("btnVisualUpdateWordEq");

    // Mục con: Mẫu & Lịch sử
    dom.templateList = document.getElementById("templateList");
    dom.historyList = document.getElementById("historyList");
    dom.btnClearHistory = document.getElementById("btnClearHistory");
    dom.statusBar = document.getElementById("statusBar");
  }

  function updateHostIndicator() {
    if (!dom.hostIndicator) return;
    dom.hostIndicator.textContent = state.isWordHost
      ? "Đã kết nối Word"
      : "Chế độ xem thử";
  }

  function updateScopeHint() {
    if (!dom.scopeHint) return;
    dom.scopeHint.textContent =
      state.scanScope === "selection"
        ? "Tự động chuyển sang toàn bộ tài liệu nếu bạn không bôi đen đoạn văn nào."
        : "Sẽ quét và chuyển đổi toàn bộ công thức trong tài liệu hiện tại.";
  }

  function bindEvents() {
    dom.tabBtns.forEach((btn) => {
      btn.addEventListener("click", () => switchTab(btn.dataset.tab));
    });

    dom.subTabBtns.forEach((btn) => {
      btn.addEventListener("click", () => switchSubTab(btn.dataset.subtab));
    });

    if (dom.btnOpenProjectHome) {
      dom.btnOpenProjectHome.addEventListener("click", openProjectHomepage);
    }

    dom.scopeBtns.forEach((btn) => {
      btn.addEventListener("click", () => {
        state.scanScope = btn.dataset.scope === "body" ? "body" : "selection";
        dom.scopeBtns.forEach((b) => b.classList.toggle("active", b === btn));
        updateScopeHint();
      });
    });

    dom.modeBtns.forEach((btn) => {
      btn.addEventListener("click", () => {
        state.displayMode = btn.dataset.mode === "display";
        dom.modeBtns.forEach((b) => b.classList.toggle("active", b === btn));
        updateLivePreview();
      });
    });

    if (dom.symbolToolbar) {
      dom.symbolToolbar.addEventListener("click", (event) => {
        const target = event.target.closest(".sym-btn");
        if (!target) return;
        insertSnippetAtCursor(target.dataset.snippet || "");
      });
    }

    if (dom.editorMathField) {
      dom.editorMathField.addEventListener("input", () => {
        if (state.isSyncingEditor) return;
        const val = getEditorMathFieldValue();
        state.isSyncingEditor = true;
        try {
          if (dom.latexInput && dom.latexInput.value !== val) {
            dom.latexInput.value = val;
          }
          renderEditorFallbackPreview(val);
        } finally {
          state.isSyncingEditor = false;
        }
      });
    }

    if (dom.latexInput) {
      dom.latexInput.addEventListener("input", () => {
        if (state.isSyncingEditor) return;
        const val = dom.latexInput.value;
        state.isSyncingEditor = true;
        try {
          setEditorMathFieldValue(val);
          renderEditorFallbackPreview(val);
          updateLivePreview();
        } finally {
          state.isSyncingEditor = false;
        }
      });
    }

    if (dom.btnClearInput) {
      dom.btnClearInput.addEventListener("click", () => {
        closeEditorSymbolMenu();
        setEditorLatex("", { updateField: true, updateTextarea: true });
        if (state.mathLiveReady && !state.mathLiveFallbackMode && dom.editorMathField) {
          dom.editorMathField.focus();
        } else if (dom.latexInput) {
          dom.latexInput.focus();
        }
      });
    }

    if (dom.btnEditorSymbolMenu) {
      dom.btnEditorSymbolMenu.addEventListener("mousedown", (event) => {
        // Giữ nguyên vị trí con trỏ trong <math-field> khi bấm nút ☰
        event.preventDefault();
      });
      dom.btnEditorSymbolMenu.addEventListener("click", (event) => {
        event.stopPropagation();
        toggleEditorSymbolMenu();
      });
    }

    if (dom.editorSymbolPopup) {
      dom.editorSymbolPopup.addEventListener("mousedown", (event) => {
        // Giữ nguyên vị trí con trỏ đang chọn trong khung MathLive trước khi chèn ký hiệu
        event.preventDefault();
      });
    }

    document.addEventListener("mousedown", (event) => {
      if (!state.editorSymbolMenuOpen) return;
      if (dom.editorVisualBox && dom.editorVisualBox.contains(event.target)) return;
      closeEditorSymbolMenu();
    });

    document.addEventListener("keydown", (event) => {
      if (event.key === "Escape" && state.editorSymbolMenuOpen) {
        closeEditorSymbolMenu();
      }
    });

    if (dom.btnEditorUpdateMathType) {
      dom.btnEditorUpdateMathType.addEventListener("click", () => {
        closeEditorSymbolMenu();
        updateWordSelectionAsMathType({
          latex: getEditorLatex(),
          displayMode: false,
          source: "editor"
        });
      });
    }

    if (dom.btnEditorUpdateWordEq) {
      dom.btnEditorUpdateWordEq.addEventListener("click", () => {
        closeEditorSymbolMenu();
        updateWordSelectionAsWordEquation({
          latex: getEditorLatex(),
          displayMode: false,
          source: "editor"
        });
      });
    }

    if (dom.btnEditorUpdateLatex) {
      dom.btnEditorUpdateLatex.addEventListener("click", () => {
        closeEditorSymbolMenu();
        updateWordSelectionAsLatex({
          latex: getEditorLatex(),
          source: "editor"
        });
      });
    }

    if (dom.btnCopyMathml) dom.btnCopyMathml.addEventListener("click", handleCopyMathML);
    if (dom.btnInsertWord) dom.btnInsertWord.addEventListener("click", () => handleInsertEquation());
    if (dom.btnReadFromWord) dom.btnReadFromWord.addEventListener("click", handleReadEquationFromWord);
    if (dom.btnWrapInsertLatex) dom.btnWrapInsertLatex.addEventListener("click", handleInsertRawLatexText);

    dom.btnScanPreview.addEventListener("click", handleScanPreview);
    dom.btnBatchConvert.addEventListener("click", handleBatchConvert);
    dom.btnBatchReverse.addEventListener("click", handleBatchReverse);
    if (dom.btnLatexToMathType) {
      dom.btnLatexToMathType.addEventListener("click", () => convertLatexToMathType());
    }
    if (dom.btnConvertMathType) {
      dom.btnConvertMathType.addEventListener("click", () => convertMathTypeToLatex());
    }
    dom.btnCancelBatch.addEventListener("click", () => {
      state.cancelRequested = true;
      dom.btnCancelBatch.disabled = true;
      dom.btnCancelBatch.textContent = "Đang dừng...";
    });

    dom.btnClearHistory.addEventListener("click", () => {
      saveHistory([]);
      renderHistory();
      showStatus("Đã xóa toàn bộ lịch sử công thức.", "success");
    });

    // Sự kiện cho Tab Sửa trực tiếp (MathLive + đồng bộ 2 chiều)
    if (dom.optAutoCaptureWord) {
      state.autoCaptureWord = Boolean(dom.optAutoCaptureWord.checked);
      dom.optAutoCaptureWord.addEventListener("change", () => {
        state.autoCaptureWord = Boolean(dom.optAutoCaptureWord.checked);
        showStatus(
          state.autoCaptureWord
            ? "Đã bật tự động bắt công thức khi chọn trong Word."
            : "Đã tạm tắt tự động bắt công thức khi chọn trong Word.",
          "info"
        );
      });
    }

    if (dom.btnVisualReadNow) {
      dom.btnVisualReadNow.addEventListener("click", () => {
        captureFormulaFromWordSelection({ silent: false });
      });
    }

    if (dom.btnVisualClear) {
      dom.btnVisualClear.addEventListener("click", () => {
        setVisualEditorLatex("", { updateField: true, updateTextarea: true });
        if (dom.visualMathEditor && state.mathLiveReady && typeof dom.visualMathEditor.focus === "function") {
          dom.visualMathEditor.focus();
        } else if (dom.visualLatexInput) {
          dom.visualLatexInput.focus();
        }
      });
    }

    if (dom.visualQuickToolbar) {
      dom.visualQuickToolbar.addEventListener("click", (event) => {
        const btn = event.target.closest(".visual-tpl-btn");
        if (!btn) return;
        insertVisualTemplate(btn.dataset.ml || "", btn.dataset.fallback || "");
      });
    }

    if (dom.btnToggleVisualLatex && dom.visualLatexWrap) {
      dom.btnToggleVisualLatex.addEventListener("click", () => {
        const willHide = !dom.visualLatexWrap.classList.contains("hidden");
        dom.visualLatexWrap.classList.toggle("hidden", willHide);
        dom.btnToggleVisualLatex.textContent = willHide ? "Hiện mã LaTeX" : "Ẩn mã LaTeX";
      });
    }

    if (dom.visualMathEditor) {
      dom.visualMathEditor.addEventListener("input", () => {
        if (state.isSyncingVisual) return;
        state.isSyncingVisual = true;
        try {
          const val = getVisualMathFieldValue();
          if (dom.visualLatexInput && dom.visualLatexInput.value !== val) {
            dom.visualLatexInput.value = val;
          }
          renderVisualFallbackPreview(val);
        } finally {
          state.isSyncingVisual = false;
        }
      });

      dom.visualMathEditor.addEventListener("keydown", handleVisualEditorKeydown);
    }

    if (dom.visualLatexInput) {
      dom.visualLatexInput.addEventListener("input", () => {
        if (state.isSyncingVisual) return;
        state.isSyncingVisual = true;
        try {
          const val = dom.visualLatexInput.value || "";
          setVisualMathFieldValue(val);
          renderVisualFallbackPreview(val);
        } finally {
          state.isSyncingVisual = false;
        }
      });

      dom.visualLatexInput.addEventListener("keydown", handleVisualEditorKeydown);
    }

    if (dom.btnVisualUpdateMathType) {
      dom.btnVisualUpdateMathType.addEventListener("click", () => updateWordSelectionAsMathType());
    }

    if (dom.btnVisualUpdateWordEq) {
      dom.btnVisualUpdateWordEq.addEventListener("click", () => updateWordSelectionAsWordEquation());
    }
  }

  /**
   * Chuyển đổi mượt mà giữa 3 Tab chính ("Chuyển đổi", "Sửa trực tiếp", "Giới thiệu")
   * bằng cách ẩn/hiện DOM tại chỗ, không tải lại trang hay làm mất dữ liệu đang nhập.
   */
  function switchTab(tabId) {
    // Tương thích ngược khi các hàm nội bộ gọi switchTab("editor" | "batch" | "library")
    if (tabId === "batch" || tabId === "editor" || tabId === "library") {
      switchSubTab(tabId);
      tabId = "convert";
    }
    const targetMain = dom.tabPanels[tabId] ? tabId : "convert";
    dom.tabBtns.forEach((btn) => {
      const isActive = btn.dataset.tab === targetMain;
      btn.classList.toggle("active", isActive);
      btn.setAttribute("aria-selected", String(isActive));
    });
    Object.keys(dom.tabPanels).forEach((key) => {
      if (dom.tabPanels[key]) {
        dom.tabPanels[key].classList.toggle("active", key === targetMain);
      }
    });
  }

  function switchSubTab(subId) {
    const targetSub = dom.subPanels[subId] ? subId : "batch";
    dom.subTabBtns.forEach((btn) => {
      const isActive = btn.dataset.subtab === targetSub;
      btn.classList.toggle("active", isActive);
      btn.setAttribute("aria-selected", String(isActive));
    });
    Object.keys(dom.subPanels).forEach((key) => {
      if (dom.subPanels[key]) {
        dom.subPanels[key].classList.toggle("active", key === targetSub);
      }
    });
  }

  /**
   * Mở trang chủ / kho mã nguồn dự án bằng trình duyệt ngoài trong Microsoft Word
   * (qua Office.context.ui.openBrowserWindow), hoặc dùng thẻ <a target="_blank"> khi chạy web.
   */
  function openProjectHomepage(event) {
    try {
      if (
        typeof window.Office !== "undefined" &&
        window.Office.context &&
        window.Office.context.ui &&
        typeof window.Office.context.ui.openBrowserWindow === "function"
      ) {
        if (event && typeof event.preventDefault === "function") {
          event.preventDefault();
        }
        window.Office.context.ui.openBrowserWindow(PROJECT_HOME_URL);
      }
    } catch (_err) {
      // Dự phòng tự động bằng liên kết target="_blank" của thẻ <a>
    }
  }

  function insertSnippetAtCursor(snippet) {
    const input = dom.latexInput;
    const start = input.selectionStart ?? input.value.length;
    const end = input.selectionEnd ?? input.value.length;
    input.value = input.value.slice(0, start) + snippet + input.value.slice(end);
    const cursorPos = start + snippet.length;
    input.setSelectionRange(cursorPos, cursorPos);
    input.focus();
    updateLivePreview();
  }

  function showStatus(message, type = "info") {
    dom.statusBar.textContent = message;
    dom.statusBar.className = "status-bar visible" + (type !== "info" ? " " + type : "");
  }

  function setBusy(busy, showCancel = false) {
    state.isBusy = busy;
    [
      dom.btnInsertWord,
      dom.btnReadFromWord,
      dom.btnWrapInsertLatex,
      dom.btnEditorUpdateMathType,
      dom.btnEditorUpdateWordEq,
      dom.btnEditorUpdateLatex,
      dom.btnScanPreview,
      dom.btnBatchConvert,
      dom.btnBatchReverse,
      dom.btnLatexToMathType,
      dom.optMathTypeFontSize,
      dom.optMathTypePng,
      dom.btnConvertMathType,
      dom.btnVisualReadNow,
      dom.btnVisualUpdateMathType,
      dom.btnVisualUpdateWordEq
    ].forEach((btn) => {
      if (btn) btn.disabled = busy;
    });

    if (dom.btnCancelBatch) {
      dom.btnCancelBatch.classList.toggle("hidden", !(busy && showCancel));
      dom.btnCancelBatch.disabled = false;
      dom.btnCancelBatch.textContent = "Dừng chuyển đổi";
    }
  }

  function updateProgressUI(processed, total, successCount, errorCount, customLabel) {
    if (!total) {
      dom.batchProgressCard.classList.remove("visible");
      return;
    }
    dom.batchProgressCard.classList.add("visible");
    const pct = Math.min(100, Math.round((processed / total) * 100));
    dom.batchProgressFill.style.width = pct + "%";
    dom.batchProgressPct.textContent = pct + "%";
    dom.batchProgressText.textContent =
      customLabel || ("Đang xử lý " + processed + "/" + total + " công thức...");
    dom.statSuccessCount.textContent = String(successCount);
    dom.statErrorCount.textContent = String(errorCount);
  }

  // Nhường luồng sự kiện để trình duyệt vẽ lại progress bar, tránh treo UI
  function yieldToUi() {
    return new Promise((resolve) => {
      if (typeof window.requestAnimationFrame === "function") {
        window.requestAnimationFrame(() => setTimeout(resolve, 0));
      } else {
        setTimeout(resolve, 0);
      }
    });
  }

  /* ------------------------------------------------------------------------
   * 2. TEMML CỤC BỘ (temml.render / temml.renderToString) & CHUẨN HÓA MATHML
   * ------------------------------------------------------------------------ */
  const MATHML_XMLNS = "http://www.w3.org/1998/Math/MathML";
  const OMML_CTRL_PR =
    '<m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr></m:ctrlPr>';

  const HTML_ENTITY_TO_NUMERIC = {
    "&nbsp;": "&#160;",
    "&ThinSpace;": "&#8201;",
    "&MediumSpace;": "&#8287;",
    "&ThickSpace;": "&#8197;",
    "&ApplyFunction;": "&#8289;",
    "&InvisibleTimes;": "&#8290;",
    "&InvisibleComma;": "&#8291;",
    "&minus;": "&#8722;",
    "&times;": "&#215;",
    "&middot;": "&#183;",
    "&plusmn;": "&#177;",
    "&le;": "&#8804;",
    "&ge;": "&#8805;",
    "&ne;": "&#8800;",
    "&infin;": "&#8734;",
    "&pi;": "&#960;"
  };

  /**
   * Chuẩn hóa chuỗi MathML trước khi phân tích XML và đóng gói OOXML:
   * - Đảm bảo thẻ <math> luôn có thuộc tính xmlns="http://www.w3.org/1998/Math/MathML".
   * - Chuyển các HTML named entities (nếu có) sang numeric XML entities để DOMParser không lỗi.
   * - Giữ nguyên vẹn cấu trúc các thẻ <msup>, <msub>, <msubsup> để Word dịch sang <m:sSup>
   *   không bị rớt số mũ hoặc chỉ số.
   */
  function normalizeMathML(mathmlString) {
    let xml = String(mathmlString || "").replace(/^\uFEFF/, "").trim();
    if (!xml) {
      throw new Error("Chuỗi MathML trả về từ Temml bị trống.");
    }

    // Thay thế các HTML named entity không thuộc 5 thực thể chuẩn XML
    Object.keys(HTML_ENTITY_TO_NUMERIC).forEach((entity) => {
      if (xml.indexOf(entity) !== -1) {
        xml = xml.split(entity).join(HTML_ENTITY_TO_NUMERIC[entity]);
      }
    });

    // Đảm bảo thẻ <math ...> luôn khai báo đúng xmlns="http://www.w3.org/1998/Math/MathML"
    if (/<math\b/i.test(xml)) {
      xml = xml.replace(/<math\b([^>]*)>/i, (fullMatch, attrs) => {
        if (/\bxmlns\s*=\s*["'][^"']*["']/i.test(attrs)) {
          return "<math" + attrs.replace(/\bxmlns\s*=\s*["'][^"']*["']/i, 'xmlns="' + MATHML_XMLNS + '"') + ">";
        }
        return '<math xmlns="' + MATHML_XMLNS + '"' + attrs + ">";
      });
    } else {
      xml = '<math xmlns="' + MATHML_XMLNS + '">' + xml + "</math>";
    }

    return xml;
  }

  window.normalizeMathML = normalizeMathML;

  function padSingleSetBarForOmml(src) {
    // Tìm các khối \{ ... \} và chỉ đệm khi có đúng 1 dấu '|' đơn lẻ (nghĩa "sao cho", không phải cặp |x|)
    let out = "";
    let i = 0;
    while (i < src.length) {
      if (src[i] === "\\" && src[i + 1] === "{") {
        let depth = 1;
        let j = i + 2;
        while (j < src.length && depth > 0) {
          if (src[j] === "\\" && j + 1 < src.length) {
            if (src[j + 1] === "{") depth += 1;
            else if (src[j + 1] === "}") depth -= 1;
            if (depth === 0) break;
            j += 2;
            continue;
          }
          j += 1;
        }
        if (depth === 0) {
          const inner = src.slice(i + 2, j);
          const barIndices = [];
          for (let k = 0; k < inner.length; k++) {
            if (inner[k] === "\\" && k + 1 < inner.length) {
              k += 1;
              continue;
            }
            if (inner[k] === "|") {
              barIndices.push(k);
            }
          }
          if (barIndices.length === 1) {
            const idx = barIndices[0];
            out +=
              "\\{" +
              inner.slice(0, idx) +
              "\\,\\vert\\," +
              inner.slice(idx + 1) +
              "\\}";
          } else {
            out += src.slice(i, j + 2);
          }
          i = j + 2;
          continue;
        }
      }
      out += src[i];
      i += 1;
    }
    return out;
  }

  /**
   * Tiền xử lý chuẩn hóa mã LaTeX dùng chung trước khi chuyển sang cả MathType và Word Equation:
   *  - Quy đổi \middle{\vert}, \middle\vert, \middle|, \middle{|} -> \mid (loại bỏ lỗi "middlevert").
   *  - Chuẩn hóa \lbrace -> \{, \rbrace -> \}, \vert -> |.
   *  - Riêng nhánh Word Equation (forWordOmml: true): chuyển \mid (và dấu | đơn lẻ trong \{...\}) sang \,\vert\,.
   */
  function normalizeLatexForConversion(rawLatex, options) {
    let s = stripOuterDelimiters(rawLatex || "");
    if (!s) return "";

    // 1. Chuẩn hóa mọi biến thể \middle từ MathLive / LaTeX về \mid
    s = s.replace(/\\middle\s*\{\s*\\vert\s*\}/g, " \\mid ");
    s = s.replace(/\\middle\s*\{\s*\|\s*\}/g, " \\mid ");
    s = s.replace(/\\middle\s*\\vert(?![a-zA-Z])/g, " \\mid ");
    s = s.replace(/\\middle\s*\|/g, " \\mid ");

    // 2. Chuẩn hóa \lbrace -> \{, \rbrace -> \}, \vert -> |
    s = s.replace(/\\lbrace(?![a-zA-Z])/g, "\\{");
    s = s.replace(/\\rbrace(?![a-zA-Z])/g, "\\}");
    s = s.replace(/\\vert(?![a-zA-Z])/g, "|");

    // 3. Với Word Equation (Temml -> OMML): đảm bảo \mid hiển thị thoáng và không bao giờ in "middlevert"
    if (options && options.forWordOmml) {
      s = padSingleSetBarForOmml(s);
      s = s.replace(/\\mid(?![a-zA-Z])/g, "\\,\\vert\\,");
    }

    return s.trim();
  }

  window.normalizeLatexForConversion = normalizeLatexForConversion;

  function renderLatexToMathML(latex, displayMode) {
    const clean = normalizeLatexForConversion(latex, { forWordOmml: true });
    if (!clean) {
      throw new Error("Nội dung công thức LaTeX đang trống.");
    }
    const rawMathML = temml.renderToString(clean, {
      displayMode: Boolean(displayMode),
      xml: true,
      throwOnError: true,
      annotate: false
    });
    return normalizeMathML(rawMathML);
  }

  function stripOuterDelimiters(raw) {
    const s = (raw || "").trim();
    if (s.startsWith("$$") && s.endsWith("$$") && s.length > 4) {
      return s.slice(2, -2).trim();
    }
    if (s.startsWith("$") && s.endsWith("$") && s.length > 2) {
      return s.slice(1, -1).trim();
    }
    if (s.startsWith("\\[") && s.endsWith("\\]") && s.length > 4) {
      return s.slice(2, -2).trim();
    }
    if (s.startsWith("\\(") && s.endsWith("\\)") && s.length > 4) {
      return s.slice(2, -2).trim();
    }
    return s;
  }

  function updateLivePreview() {
    if (!dom.mathPreview || !dom.latexInput) return;
    const raw = dom.latexInput.value.trim();
    if (!raw) {
      state.lastMathML = "";
      dom.mathPreview.innerHTML =
        '<span class="preview-placeholder">Nhập mã LaTeX để xem trước công thức...</span>';
      return;
    }

    const clean = stripOuterDelimiters(raw);
    try {
      dom.mathPreview.innerHTML = "";
      temml.render(clean, dom.mathPreview, {
        displayMode: Boolean(state.displayMode),
        throwOnError: true
      });
      state.lastMathML = renderLatexToMathML(clean, state.displayMode);
    } catch (err) {
      state.lastMathML = "";
      dom.mathPreview.innerHTML = "";
      const errSpan = document.createElement("span");
      errSpan.className = "preview-error";
      errSpan.textContent =
        "Lỗi cú pháp LaTeX: " + (err && err.message ? err.message : String(err));
      dom.mathPreview.appendChild(errSpan);
    }
  }

  /* ------------------------------------------------------------------------
   * 3. CHUYỂN MATHML -> WORD OMML & ĐÓNG GÓI FLAT OPC OOXML (<pkg:package>)
   * ------------------------------------------------------------------------ */
  function escapeXml(text) {
    return String(text)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function createOmmlRun(text, styleMode = false) {
    if (!text) return "";
    let rPr = "";
    if (styleMode === "normal") {
      rPr = "<m:rPr><m:nor/></m:rPr>";
    } else if (styleMode === true || styleMode === "plain") {
      rPr = '<m:rPr><m:sty m:val="p"/></m:rPr>';
    }
    const wRPr =
      '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
    const needsPreserve = /^\s|\s$|\s{2,}/.test(text);
    const spaceAttr = needsPreserve ? ' xml:space="preserve"' : "";
    return "<m:r>" + rPr + wRPr + "<m:t" + spaceAttr + ">" + escapeXml(text) + "</m:t></m:r>";
  }

  function getDirectText(node) {
    return (node && node.textContent ? node.textContent : "").trim();
  }

  function isNaryOperatorNode(node) {
    if (!node || node.nodeType !== 1) return false;
    const tag = node.localName;
    if (tag === "mo") return NARY_CHARS.has(getDirectText(node));
    if (tag === "mrow" && node.children.length === 1) {
      return isNaryOperatorNode(node.children[0]);
    }
    return false;
  }

  function isBoundaryRelation(node) {
    if (!node || node.nodeType !== 1 || node.localName !== "mo") return false;
    const t = getDirectText(node);
    return ["=", "<", ">", "≤", "≥", "≠", "≈", "⇒", "⇔", ",", ";"].includes(t);
  }

  function convertChildrenList(children) {
    let out = "";
    let i = 0;

    while (i < children.length) {
      const node = children[i];
      const tag = node.localName;

      const isNaryWrapper =
        (tag === "msubsup" || tag === "munderover" || tag === "msub" || tag === "munder") &&
        node.children.length >= 2 &&
        isNaryOperatorNode(node.children[0]);

      if (isNaryWrapper) {
        const chr = getDirectText(node.children[0]);
        const isUndOvr = tag === "munderover" || tag === "munder";
        const hasSup = tag === "msubsup" || tag === "munderover";
        const subXml = convertMathNode(node.children[1]);
        const supXml = hasSup && node.children[2] ? convertMathNode(node.children[2]) : "";

        const exprNodes = [];
        let j = i + 1;
        while (j < children.length && !isBoundaryRelation(children[j])) {
          exprNodes.push(children[j]);
          j++;
        }
        const exprXml =
          exprNodes.length > 0 ? convertChildrenList(exprNodes) : createOmmlRun(" ", true);

        const limLoc = isUndOvr ? "undOvr" : "subSup";
        const supHide = hasSup ? "0" : "1";
        out +=
          "<m:nary>" +
            "<m:naryPr>" +
              '<m:chr m:val="' + escapeXml(chr) + '"/>' +
              '<m:limLoc m:val="' + limLoc + '"/>' +
              '<m:subHide m:val="0"/>' +
              '<m:supHide m:val="' + supHide + '"/>' +
            "</m:naryPr>" +
            "<m:sub>" + subXml + "</m:sub>" +
            "<m:sup>" + supXml + "</m:sup>" +
            "<m:e>" + exprXml + "</m:e>" +
          "</m:nary>";

        i = j;
        continue;
      }

      out += convertMathNode(node);
      i++;
    }

    return out;
  }

  function convertMathNode(node) {
    if (!node) return "";
    if (node.nodeType === 3) {
      const txt = node.nodeValue || "";
      return txt.trim() ? createOmmlRun(txt, true) : "";
    }
    if (node.nodeType !== 1) return "";

    const tag = (node.localName || node.nodeName || "").toLowerCase();
    const kids = Array.from(node.children);

    switch (tag) {
      case "math":
      case "mstyle":
      case "mpadded":
      case "mphantom":
      case "menclose":
        return convertChildrenList(kids);

      case "semantics":
        return kids.length > 0 ? convertMathNode(kids[0]) : "";

      case "mrow": {
        if (kids.length >= 2 && kids[0].localName === "mo" && kids[kids.length - 1].localName === "mo") {
          const firstOp = getDirectText(kids[0]);
          const lastOp = getDirectText(kids[kids.length - 1]);
          const openSet = new Set(["(", "[", "{", "|", "‖", "⟨", "⌊", "⌈"]);
          const closeSet = new Set([")", "]", "}", "|", "‖", "⟩", "⌋", "⌉", ""]);
          const isStretchy =
            kids[0].getAttribute("stretchy") === "true" ||
            kids[kids.length - 1].getAttribute("stretchy") === "true" ||
            kids.some((k) => k.localName === "mtable");

          if (isStretchy && openSet.has(firstOp) && closeSet.has(lastOp)) {
            const innerXml = convertChildrenList(kids.slice(1, -1));
            return (
              "<m:d>" +
                "<m:dPr>" +
                  '<m:begChr m:val="' + escapeXml(firstOp) + '"/>' +
                  '<m:endChr m:val="' + escapeXml(lastOp) + '"/>' +
                "</m:dPr>" +
                "<m:e>" + innerXml + "</m:e>" +
              "</m:d>"
            );
          }
        }
        return convertChildrenList(kids);
      }

      case "mi": {
        const text = node.textContent || "";
        const variant = node.getAttribute("mathvariant");
        const isPlain = variant === "normal" || text.length > 1;
        return createOmmlRun(text, isPlain ? "plain" : false);
      }

      case "mn":
        return createOmmlRun(node.textContent || "", "plain");

      case "mtext":
        return createOmmlRun(node.textContent || "", "normal");

      case "mo": {
        const text = node.textContent || "";
        return text ? createOmmlRun(text, "plain") : "";
      }

      case "mspace":
        return createOmmlRun(" ", "plain");

      case "mfrac": {
        if (kids.length < 2) return convertChildrenList(kids);
        const lineThickness = node.getAttribute("linethickness");
        const fPr =
          lineThickness === "0" || lineThickness === "0px"
            ? '<m:fPr><m:type m:val="noBar"/></m:fPr>'
            : "";
        return (
          "<m:f>" +
            fPr +
            "<m:num>" + convertMathNode(kids[0]) + "</m:num>" +
            "<m:den>" + convertMathNode(kids[1]) + "</m:den>" +
          "</m:f>"
        );
      }

      case "msqrt":
        return (
          "<m:rad>" +
            '<m:radPr><m:degHide m:val="1"/></m:radPr>' +
            "<m:deg/>" +
            "<m:e>" + convertChildrenList(kids) + "</m:e>" +
          "</m:rad>"
        );

      case "mroot": {
        if (kids.length < 2) return convertChildrenList(kids);
        return (
          "<m:rad>" +
            "<m:deg>" + convertMathNode(kids[1]) + "</m:deg>" +
            "<m:e>" + convertMathNode(kids[0]) + "</m:e>" +
          "</m:rad>"
        );
      }

      case "msup": {
        if (kids.length < 2) return convertChildrenList(kids);
        const baseXml = convertMathNode(kids[0]) || createOmmlRun(" ", "plain");
        const supXml = convertMathNode(kids[1]);
        return (
          "<m:sSup>" +
            "<m:sSupPr>" + OMML_CTRL_PR + "</m:sSupPr>" +
            "<m:e>" + baseXml + "</m:e>" +
            "<m:sup>" + supXml + "</m:sup>" +
          "</m:sSup>"
        );
      }

      case "msub": {
        if (kids.length < 2) return convertChildrenList(kids);
        if (getDirectText(kids[0]) === "lim") {
          return (
            "<m:limLow>" +
              "<m:e>" + convertMathNode(kids[0]) + "</m:e>" +
              "<m:lim>" + convertMathNode(kids[1]) + "</m:lim>" +
            "</m:limLow>"
          );
        }
        const baseXml = convertMathNode(kids[0]) || createOmmlRun(" ", "plain");
        const subXml = convertMathNode(kids[1]);
        return (
          "<m:sSub>" +
            "<m:sSubPr>" + OMML_CTRL_PR + "</m:sSubPr>" +
            "<m:e>" + baseXml + "</m:e>" +
            "<m:sub>" + subXml + "</m:sub>" +
          "</m:sSub>"
        );
      }

      case "msubsup": {
        if (kids.length < 3) return convertChildrenList(kids);
        const baseXml = convertMathNode(kids[0]) || createOmmlRun(" ", "plain");
        const subXml = convertMathNode(kids[1]);
        const supXml = convertMathNode(kids[2]);
        return (
          "<m:sSubSup>" +
            "<m:sSubSupPr>" + OMML_CTRL_PR + "</m:sSubSupPr>" +
            "<m:e>" + baseXml + "</m:e>" +
            "<m:sub>" + subXml + "</m:sub>" +
            "<m:sup>" + supXml + "</m:sup>" +
          "</m:sSubSup>"
        );
      }

      case "mmultiscripts": {
        if (kids.length === 0) return "";
        const baseXml = convertMathNode(kids[0]) || createOmmlRun(" ", "plain");
        const postSub = kids[1] && kids[1].localName !== "none" && kids[1].localName !== "mprescripts"
          ? convertMathNode(kids[1])
          : "";
        const postSup = kids[2] && kids[2].localName !== "none" && kids[2].localName !== "mprescripts"
          ? convertMathNode(kids[2])
          : "";
        if (postSub && postSup) {
          return (
            "<m:sSubSup>" +
              "<m:sSubSupPr>" + OMML_CTRL_PR + "</m:sSubSupPr>" +
              "<m:e>" + baseXml + "</m:e>" +
              "<m:sub>" + postSub + "</m:sub>" +
              "<m:sup>" + postSup + "</m:sup>" +
            "</m:sSubSup>"
          );
        }
        if (postSup) {
          return (
            "<m:sSup>" +
              "<m:sSupPr>" + OMML_CTRL_PR + "</m:sSupPr>" +
              "<m:e>" + baseXml + "</m:e>" +
              "<m:sup>" + postSup + "</m:sup>" +
            "</m:sSup>"
          );
        }
        if (postSub) {
          return (
            "<m:sSub>" +
              "<m:sSubPr>" + OMML_CTRL_PR + "</m:sSubPr>" +
              "<m:e>" + baseXml + "</m:e>" +
              "<m:sub>" + postSub + "</m:sub>" +
            "</m:sSub>"
          );
        }
        return baseXml;
      }

      case "munder": {
        if (kids.length < 2) return convertChildrenList(kids);
        const underText = getDirectText(kids[1]);
        if (underText === "_" || underText === "̲" || underText === "‾") {
          return (
            "<m:bar>" +
              '<m:barPr><m:pos m:val="bot"/></m:barPr>' +
              "<m:e>" + convertMathNode(kids[0]) + "</m:e>" +
            "</m:bar>"
          );
        }
        if (underText === "⏟") {
          return (
            "<m:groupChr>" +
              '<m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/></m:groupChrPr>' +
              "<m:e>" + convertMathNode(kids[0]) + "</m:e>" +
            "</m:groupChr>"
          );
        }
        return (
          "<m:limLow>" +
            "<m:e>" + convertMathNode(kids[0]) + "</m:e>" +
            "<m:lim>" + convertMathNode(kids[1]) + "</m:lim>" +
          "</m:limLow>"
        );
      }

      case "mover": {
        if (kids.length < 2) return convertChildrenList(kids);
        const overText = getDirectText(kids[1]);
        if (overText === "¯" || overText === "‾" || overText === "―") {
          return (
            "<m:bar>" +
              '<m:barPr><m:pos m:val="top"/></m:barPr>' +
              "<m:e>" + convertMathNode(kids[0]) + "</m:e>" +
            "</m:bar>"
          );
        }
        if (overText === "⏞") {
          return (
            "<m:groupChr>" +
              '<m:groupChrPr><m:chr m:val="⏞"/><m:pos m:val="top"/></m:groupChrPr>' +
              "<m:e>" + convertMathNode(kids[0]) + "</m:e>" +
            "</m:groupChr>"
          );
        }
        if (ACCENT_MAP[overText]) {
          return (
            "<m:acc>" +
              '<m:accPr><m:chr m:val="' + escapeXml(ACCENT_MAP[overText]) + '"/></m:accPr>' +
              "<m:e>" + convertMathNode(kids[0]) + "</m:e>" +
            "</m:acc>"
          );
        }
        return (
          "<m:limUpp>" +
            "<m:e>" + convertMathNode(kids[0]) + "</m:e>" +
            "<m:lim>" + convertMathNode(kids[1]) + "</m:lim>" +
          "</m:limUpp>"
        );
      }

      case "munderover": {
        if (kids.length < 3) return convertChildrenList(kids);
        const lowXml =
          "<m:limLow>" +
            "<m:e>" + convertMathNode(kids[0]) + "</m:e>" +
            "<m:lim>" + convertMathNode(kids[1]) + "</m:lim>" +
          "</m:limLow>";
        return (
          "<m:limUpp>" +
            "<m:e>" + lowXml + "</m:e>" +
            "<m:lim>" + convertMathNode(kids[2]) + "</m:lim>" +
          "</m:limUpp>"
        );
      }

      case "mtable": {
        const rows = kids.filter((k) => k.localName === "mtr");
        const maxCols = rows.reduce((max, row) => {
          const cells = Array.from(row.children).filter((c) => c.localName === "mtd");
          return Math.max(max, cells.length);
        }, 1);

        const mrXml = rows
          .map((row) => {
            const cells = Array.from(row.children).filter((c) => c.localName === "mtd");
            const cellsXml = cells
              .map((cell) => "<m:e>" + convertChildrenList(Array.from(cell.children)) + "</m:e>")
              .join("");
            return "<m:mr>" + cellsXml + "</m:mr>";
          })
          .join("");

        return (
          "<m:m>" +
            "<m:mPr>" +
              "<m:mcs><m:mc><m:mcPr>" +
                '<m:count m:val="' + maxCols + '"/>' +
                '<m:mcJc m:val="center"/>' +
              "</m:mcPr></m:mc></m:mcs>" +
            "</m:mPr>" +
            mrXml +
          "</m:m>"
        );
      }

      case "mfenced": {
        const open = node.getAttribute("open") ?? "(";
        const close = node.getAttribute("close") ?? ")";
        return (
          "<m:d>" +
            "<m:dPr>" +
              '<m:begChr m:val="' + escapeXml(open) + '"/>' +
              '<m:endChr m:val="' + escapeXml(close) + '"/>' +
            "</m:dPr>" +
            "<m:e>" + convertChildrenList(kids) + "</m:e>" +
          "</m:d>"
        );
      }

      default:
        return convertChildrenList(kids);
    }
  }

  function mathmlToOmml(mathmlString) {
    const normalized = normalizeMathML(mathmlString);
    const parser = new DOMParser();
    const doc = parser.parseFromString(normalized, "application/xml");
    if (doc.querySelector("parsererror")) {
      throw new Error("Không thể phân tích cú pháp MathML trả về từ Temml.");
    }
    return "<m:oMath>" + convertMathNode(doc.documentElement) + "</m:oMath>";
  }

  function buildWordOoxml(oMathXml, displayMode) {
    const mathBody = displayMode
      ? "<m:oMathPara>" + oMathXml + "</m:oMathPara>"
      : oMathXml;

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
        '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
          "<pkg:xmlData>" +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
              '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
            "</Relationships>" +
          "</pkg:xmlData>" +
        "</pkg:part>" +
        '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
          "<pkg:xmlData>" +
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' +
              "<w:body><w:p>" + mathBody + "</w:p></w:body>" +
            "</w:document>" +
          "</pkg:xmlData>" +
        "</pkg:part>" +
      "</pkg:package>"
    );
  }

  /**
   * Kiểm tra ngoặc nhọn cân bằng trước khi chạy bộ dịch dự phòng để vẫn
   * phát hiện chính xác công thức LaTeX sai cú pháp thật sự.
   */
  function hasBalancedLatexBraces(str) {
    let depth = 0;
    for (let i = 0; i < str.length; i++) {
      if (str[i] === "\\" && i + 1 < str.length) {
        i += 1;
        continue;
      }
      if (str[i] === "{") depth += 1;
      else if (str[i] === "}") {
        depth -= 1;
        if (depth < 0) return false;
      }
    }
    return depth === 0;
  }

  /**
   * Bộ dịch dự phòng (Fallback LaTeX-to-OMML) viết bằng JavaScript thuần.
   * Xử lý trơn tru \frac, \sqrt (căn bậc 2 & căn bậc n), chỉ số trên (^),
   * chỉ số dưới (_), ngoặc, tích phân, tổng, giới hạn, vectơ, ma trận và ký hiệu
   * khi gặp cú pháp đặc biệt mà Temml không hỗ trợ.
   */
  function astNodesToOmml(nodes) {
    if (!nodes || nodes.length === 0) return "";
    let out = "";

    function convertSingleNode(node) {
      if (!node) return "";
      switch (node.kind) {
        case "char": {
          if (node.isSetBar) {
            return createOmmlRun("\u2009" + (node.ch || "|") + "\u2009", true);
          }
          const isNormal =
            node.tf === MT_FN_NUMBER ||
            node.tf === MT_FN_TEXT ||
            node.tf === MT_FN_FUNCTION ||
            node.tf === MT_FN_UCGREEK ||
            node.tf === MT_FN_SYMBOL;
          return createOmmlRun(node.ch || "", isNormal);
        }

        case "space": {
          const sp =
            node.spaceCmd === "qquad" ? "\u2003\u2003" :
            node.spaceCmd === "quad" ? "\u2003" :
            node.spaceCmd === "," ? "\u2009" :
            node.spaceCmd === ":" ? "\u2005" :
            node.spaceCmd === ";" ? "\u2004" :
            "\u00A0";
          return createOmmlRun(sp, true);
        }

        case "text":
        case "func":
          return createOmmlRun(node.name || node.text || "", true);

        case "group":
          return astNodesToOmml(node.items || []);

        case "frac":
          return (
            "<m:f>" +
              "<m:num>" + astNodesToOmml(node.num || []) + "</m:num>" +
              "<m:den>" + astNodesToOmml(node.den || []) + "</m:den>" +
            "</m:f>"
          );

        case "root": {
          const bodyXml = astNodesToOmml(node.body || []);
          if (node.deg && node.deg.length > 0) {
            return (
              "<m:rad>" +
                "<m:deg>" + astNodesToOmml(node.deg) + "</m:deg>" +
                "<m:e>" + bodyXml + "</m:e>" +
              "</m:rad>"
            );
          }
          return (
            "<m:rad>" +
              '<m:radPr><m:degHide m:val="1"/></m:radPr>' +
              "<m:deg/>" +
              "<m:e>" + bodyXml + "</m:e>" +
            "</m:rad>"
          );
        }

        case "script": {
          const subXml = node.sub ? astNodesToOmml(node.sub) : "";
          const supXml = node.sup ? astNodesToOmml(node.sup) : "";
          if (subXml && supXml) {
            return (
              "<m:sSubSup>" +
                "<m:sSubSupPr>" + OMML_CTRL_PR + "</m:sSubSupPr>" +
                "<m:e>" + createOmmlRun(" ", "plain") + "</m:e>" +
                "<m:sub>" + subXml + "</m:sub>" +
                "<m:sup>" + supXml + "</m:sup>" +
              "</m:sSubSup>"
            );
          }
          if (supXml) {
            return (
              "<m:sSup>" +
                "<m:sSupPr>" + OMML_CTRL_PR + "</m:sSupPr>" +
                "<m:e>" + createOmmlRun(" ", "plain") + "</m:e>" +
                "<m:sup>" + supXml + "</m:sup>" +
              "</m:sSup>"
            );
          }
          if (subXml) {
            return (
              "<m:sSub>" +
                "<m:sSubPr>" + OMML_CTRL_PR + "</m:sSubPr>" +
                "<m:e>" + createOmmlRun(" ", "plain") + "</m:e>" +
                "<m:sub>" + subXml + "</m:sub>" +
              "</m:sSub>"
            );
          }
          return "";
        }

        case "fence": {
          const beg = node.left && node.left !== "." ? node.left : "";
          const end = node.right && node.right !== "." ? node.right : "";
          return (
            "<m:d>" +
              "<m:dPr>" +
                '<m:begChr m:val="' + escapeXml(beg) + '"/>' +
                '<m:endChr m:val="' + escapeXml(end) + '"/>' +
              "</m:dPr>" +
              "<m:e>" + astNodesToOmml(node.body || []) + "</m:e>" +
            "</m:d>"
          );
        }

        case "nary": {
          const opChars = {
            int: "∫", iint: "∬", iiint: "∭", oint: "∮",
            sum: "∑", prod: "∏", coprod: "∐", bigcup: "⋃", bigcap: "⋂"
          };
          const chr = opChars[node.op] || "∫";
          const limLoc = node.op && node.op.indexOf("int") !== -1 ? "subSup" : "undOvr";
          const subXml = node.sub ? astNodesToOmml(node.sub) : "";
          const supXml = node.sup ? astNodesToOmml(node.sup) : "";
          return (
            "<m:nary>" +
              "<m:naryPr>" +
                '<m:chr m:val="' + escapeXml(chr) + '"/>' +
                '<m:limLoc m:val="' + limLoc + '"/>' +
                (subXml ? "" : '<m:subHide m:val="1"/>') +
                (supXml ? "" : '<m:supHide m:val="1"/>') +
              "</m:naryPr>" +
              "<m:sub>" + subXml + "</m:sub>" +
              "<m:sup>" + supXml + "</m:sup>" +
              "<m:e/>" +
            "</m:nary>"
          );
        }

        case "lim": {
          const baseXml = createOmmlRun("lim", true);
          const subXml = node.sub ? astNodesToOmml(node.sub) : "";
          return subXml
            ? "<m:limLow><m:e>" + baseXml + "</m:e><m:lim>" + subXml + "</m:lim></m:limLow>"
            : baseXml;
        }

        case "accent": {
          const bodyXml = astNodesToOmml(node.body || []);
          if (node.cmd === "overline" || node.cmd === "bar") {
            return '<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>' + bodyXml + "</m:e></m:bar>";
          }
          if (node.cmd === "underline") {
            return '<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>' + bodyXml + "</m:e></m:bar>";
          }
          const accChr =
            node.cmd === "vec" || node.cmd === "overrightarrow"
              ? "\u20D7"
              : node.cmd === "tilde" || node.cmd === "widetilde"
                ? "\u0303"
                : node.cmd === "dot"
                  ? "\u0307"
                  : node.cmd === "ddot"
                    ? "\u0308"
                    : "\u0302";
          return (
            "<m:acc>" +
              '<m:accPr><m:chr m:val="' + escapeXml(accChr) + '"/></m:accPr>' +
              "<m:e>" + bodyXml + "</m:e>" +
            "</m:acc>"
          );
        }

        case "env": {
          const rowsXml = (node.rows || [])
            .map(
              (row) =>
                "<m:mr>" +
                  row.map((cell) => "<m:e>" + astNodesToOmml(cell) + "</m:e>").join("") +
                "</m:mr>"
            )
            .join("");
          const matXml = "<m:m>" + rowsXml + "</m:m>";
          if (node.env === "cases") {
            return '<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr><m:e>' + matXml + "</m:e></m:d>";
          }
          if (node.env === "pmatrix") {
            return '<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr><m:e>' + matXml + "</m:e></m:d>";
          }
          if (node.env === "bmatrix") {
            return '<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e>' + matXml + "</m:e></m:d>";
          }
          return matXml;
        }

        default:
          return "";
      }
    }

    for (let i = 0; i < nodes.length; i++) {
      const node = nodes[i];
      const next = nodes[i + 1];

      // Gắn chỉ số trên (^) và chỉ số dưới (_) liền sau phần tử cơ sở thành <m:sSup>/<m:sSub>/<m:sSubSup>
      if (next && next.kind === "script" && node.kind !== "nary" && node.kind !== "lim") {
        const baseXml = convertSingleNode(node) || createOmmlRun(" ", "plain");
        const subXml = next.sub ? astNodesToOmml(next.sub) : "";
        const supXml = next.sup ? astNodesToOmml(next.sup) : "";
        if (subXml && supXml) {
          out +=
            "<m:sSubSup>" +
              "<m:sSubSupPr>" + OMML_CTRL_PR + "</m:sSubSupPr>" +
              "<m:e>" + baseXml + "</m:e>" +
              "<m:sub>" + subXml + "</m:sub>" +
              "<m:sup>" + supXml + "</m:sup>" +
            "</m:sSubSup>";
        } else if (supXml) {
          out +=
            "<m:sSup>" +
              "<m:sSupPr>" + OMML_CTRL_PR + "</m:sSupPr>" +
              "<m:e>" + baseXml + "</m:e>" +
              "<m:sup>" + supXml + "</m:sup>" +
            "</m:sSup>";
        } else if (subXml) {
          out +=
            "<m:sSub>" +
              "<m:sSubPr>" + OMML_CTRL_PR + "</m:sSubPr>" +
              "<m:e>" + baseXml + "</m:e>" +
              "<m:sub>" + subXml + "</m:sub>" +
            "</m:sSub>";
        } else {
          out += baseXml;
        }
        i += 1;
        continue;
      }

      out += convertSingleNode(node);
    }

    return out;
  }

  function fallbackLatexToOmml(latex) {
    const clean = stripOuterDelimiters(latex);
    if (!clean) {
      throw new Error("Nội dung công thức LaTeX đang trống.");
    }
    const ast = parseLatexToAst(clean);
    const innerXml = astNodesToOmml(ast);
    if (!innerXml) {
      throw new Error("Bộ dịch dự phòng không tạo được nội dung OMML.");
    }
    return "<m:oMath>" + innerXml + "</m:oMath>";
  }

  window.fallbackLatexToOmml = fallbackLatexToOmml;

  function latexToOmmlElement(latex, displayMode) {
    const clean = stripOuterDelimiters(latex);
    if (!clean) {
      throw new Error("Nội dung công thức LaTeX đang trống.");
    }

    try {
      const mathml = renderLatexToMathML(clean, displayMode);
      return mathmlToOmml(mathml);
    } catch (temmlErr) {
      // Nếu công thức thiếu/thừa ngoặc nhọn thì giữ nguyên lỗi cú pháp để báo đỏ tại chỗ
      if (!hasBalancedLatexBraces(clean)) {
        throw temmlErr;
      }
      // Dự phòng bằng bộ dịch LaTeX -> OMML thuần JS khi gặp cú pháp đặc biệt mà Temml báo lỗi
      try {
        const fallbackOmath = fallbackLatexToOmml(clean);
        if (fallbackOmath) {
          return fallbackOmath;
        }
      } catch (_fallbackErr) {
        // Giữ lỗi gốc để hiển thị rõ cho người dùng
      }
      throw temmlErr;
    }
  }

  function latexToWordOoxml(latex, displayMode) {
    const oMath = latexToOmmlElement(latex, displayMode);
    return buildWordOoxml(oMath, displayMode);
  }

  /* ------------------------------------------------------------------------
   * 4. CHUYỂN NGƯỢC WORD OMML -> LATEX
   * ------------------------------------------------------------------------ */
  function mapUnicodeTextToLatex(text) {
    let result = "";
    for (const ch of text) {
      result += UNICODE_TO_LATEX[ch] !== undefined ? UNICODE_TO_LATEX[ch] : ch;
    }
    return result;
  }

  function getChildByLocalName(parent, localName) {
    return Array.from(parent.children).find((el) => el.localName === localName) || null;
  }

  function getChildrenByLocalName(parent, localName) {
    return Array.from(parent.children).filter((el) => el.localName === localName);
  }

  function ommlNodeToLatex(node) {
    if (!node || node.nodeType !== 1) return "";
    const tag = node.localName;

    switch (tag) {
      case "oMathPara":
      case "oMath":
      case "e":
      case "num":
      case "den":
      case "sub":
      case "sup":
      case "deg":
      case "lim":
        return Array.from(node.children).map(ommlNodeToLatex).join("");

      case "r": {
        const raw = getChildrenByLocalName(node, "t")
          .map((t) => t.textContent || "")
          .join("");
        const mapped = mapUnicodeTextToLatex(raw);
        const trimmed = mapped.trim();
        if (["sin", "cos", "tan", "cot", "log", "ln", "lim", "max", "min", "exp"].includes(trimmed)) {
          return "\\" + trimmed + " ";
        }
        return mapped;
      }

      case "f": {
        const fPr = getChildByLocalName(node, "fPr");
        const typeEl = fPr ? getChildByLocalName(fPr, "type") : null;
        const isNoBar =
          typeEl &&
          (typeEl.getAttribute("m:val") === "noBar" || typeEl.getAttribute("val") === "noBar");
        const num = ommlNodeToLatex(getChildByLocalName(node, "num")).trim();
        const den = ommlNodeToLatex(getChildByLocalName(node, "den")).trim();
        return (isNoBar ? "\\binom{" : "\\frac{") + num + "}{" + den + "}";
      }

      case "rad": {
        const deg = ommlNodeToLatex(getChildByLocalName(node, "deg")).trim();
        const e = ommlNodeToLatex(getChildByLocalName(node, "e")).trim();
        return deg ? "\\sqrt[" + deg + "]{" + e + "}" : "\\sqrt{" + e + "}";
      }

      case "sSup": {
        const base = ommlNodeToLatex(getChildByLocalName(node, "e")).trim();
        const sup = ommlNodeToLatex(getChildByLocalName(node, "sup")).trim();
        return base + "^" + formatLatexScriptArg(sup);
      }

      case "sSub": {
        const base = ommlNodeToLatex(getChildByLocalName(node, "e")).trim();
        const sub = ommlNodeToLatex(getChildByLocalName(node, "sub")).trim();
        return base + "_" + formatLatexScriptArg(sub);
      }

      case "sSubSup": {
        const base = ommlNodeToLatex(getChildByLocalName(node, "e")).trim();
        const sub = ommlNodeToLatex(getChildByLocalName(node, "sub")).trim();
        const sup = ommlNodeToLatex(getChildByLocalName(node, "sup")).trim();
        return base + "_" + formatLatexScriptArg(sub) + "^" + formatLatexScriptArg(sup);
      }

      case "nary": {
        const pr = getChildByLocalName(node, "naryPr");
        const chrEl = pr ? getChildByLocalName(pr, "chr") : null;
        const rawChr = (chrEl && (chrEl.getAttribute("m:val") || chrEl.getAttribute("val"))) || "∫";
        const cmd = UNICODE_TO_LATEX[rawChr] || rawChr;
        const sub = ommlNodeToLatex(getChildByLocalName(node, "sub")).trim();
        const sup = ommlNodeToLatex(getChildByLocalName(node, "sup")).trim();
        const e = ommlNodeToLatex(getChildByLocalName(node, "e")).trim();
        return cmd + (sub ? "_{" + sub + "}" : "") + (sup ? "^{" + sup + "}" : "") + (e ? " " + e : "");
      }

      case "limLow":
        return (
          ommlNodeToLatex(getChildByLocalName(node, "e")).trim() +
          "_{" +
          ommlNodeToLatex(getChildByLocalName(node, "lim")).trim() +
          "} "
        );

      case "limUpp":
        return (
          ommlNodeToLatex(getChildByLocalName(node, "e")).trim() +
          "^{" +
          ommlNodeToLatex(getChildByLocalName(node, "lim")).trim() +
          "} "
        );

      case "acc": {
        const pr = getChildByLocalName(node, "accPr");
        const chrEl = pr ? getChildByLocalName(pr, "chr") : null;
        const chr = (chrEl && (chrEl.getAttribute("m:val") || chrEl.getAttribute("val"))) || "\u0302";
        const e = ommlNodeToLatex(getChildByLocalName(node, "e")).trim();
        if (chr === "\u20D7" || chr === "→" || chr === "⃗") return "\\vec{" + e + "}";
        if (chr === "\u0303" || chr === "~") return "\\tilde{" + e + "}";
        if (chr === "\u0307" || chr === "˙") return "\\dot{" + e + "}";
        return "\\hat{" + e + "}";
      }

      case "bar": {
        const pr = getChildByLocalName(node, "barPr");
        const posEl = pr ? getChildByLocalName(pr, "pos") : null;
        const pos = (posEl && (posEl.getAttribute("m:val") || posEl.getAttribute("val"))) || "top";
        const e = ommlNodeToLatex(getChildByLocalName(node, "e")).trim();
        return (pos === "bot" ? "\\underline{" : "\\overline{") + e + "}";
      }

      case "d": {
        const pr = getChildByLocalName(node, "dPr");
        const begEl = pr ? getChildByLocalName(pr, "begChr") : null;
        const endEl = pr ? getChildByLocalName(pr, "endChr") : null;
        const beg = begEl ? (begEl.getAttribute("m:val") ?? begEl.getAttribute("val") ?? "(") : "(";
        const end = endEl ? (endEl.getAttribute("m:val") ?? endEl.getAttribute("val") ?? ")") : ")";
        const eEls = getChildrenByLocalName(node, "e");

        if (beg === "{" && end === "" && eEls.length === 1 && getChildByLocalName(eEls[0], "m")) {
          const matrix = getChildByLocalName(eEls[0], "m");
          const rows = getChildrenByLocalName(matrix, "mr").map((mr) =>
            getChildrenByLocalName(mr, "e").map((c) => ommlNodeToLatex(c).trim()).join(" & ")
          );
          return "\\begin{cases} " + rows.join(" \\\\ ") + " \\end{cases}";
        }

        const content = eEls.map((eEl) => ommlNodeToLatex(eEl).trim()).join(", ");
        const leftDelim = beg ? (beg === "{" ? "\\left\\{" : "\\left" + beg) : "\\left.";
        const rightDelim = end ? (end === "}" ? "\\right\\}" : "\\right" + end) : "\\right.";
        return leftDelim + " " + content + " " + rightDelim;
      }

      case "m": {
        const rows = getChildrenByLocalName(node, "mr").map((mr) =>
          getChildrenByLocalName(mr, "e").map((c) => ommlNodeToLatex(c).trim()).join(" & ")
        );
        return "\\begin{matrix} " + rows.join(" \\\\ ") + " \\end{matrix}";
      }

      default:
        return Array.from(node.children).map(ommlNodeToLatex).join("");
    }
  }

  function extractLatexFromOoxml(ooxmlString) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(ooxmlString, "application/xml");
    const mathNodes = Array.from(doc.getElementsByTagName("*")).filter(
      (el) => el.localName === "oMath"
    );
    if (mathNodes.length === 0) return null;

    const first = mathNodes[0];
    const isDisplay = Boolean(first.parentElement && first.parentElement.localName === "oMathPara");
    const latex = ommlNodeToLatex(first).replace(/\s+/g, " ").trim();
    return { latex, isDisplay, count: mathNodes.length };
  }

  function formatLatexScriptArg(str) {
    const s = (str || "").trim();
    if (!s) return "{}";
    return /^[a-zA-Z0-9]$/.test(s) ? s : "{" + s + "}";
  }

  /* ------------------------------------------------------------------------
   * 5. BỘ TÁCH CÔNG THỨC LATEX BẰNG REGEX CHUẨN JS ($...$, $$...$$, \(...\), \[...\])
   * ------------------------------------------------------------------------ */
  function extractLatexMatches(text, options) {
    const matches = [];
    if (!text) return matches;

    const opts = options || { useInline: true, useDisplay: true, skipCurrency: true };
    const useInline = opts.useInline !== false;
    const useDisplay = opts.useDisplay !== false;
    const skipCurrency = Boolean(opts.skipCurrency);

    function isEscapedAt(str, idx) {
      let backslashes = 0;
      for (let k = idx - 1; k >= 0 && str[k] === "\\"; k--) {
        backslashes += 1;
      }
      return backslashes % 2 === 1;
    }

    // 1. Dùng biểu thức chính quy chuẩn JS trích xuất chính xác $$...$$ và $...$ (bao gồm $2^x$, $a^{x+1}$, $x^{2n+1}$)
    const dollarRegex = /\$\$([\s\S]+?)\$\$|\$([^\$]+?)\$/g;
    let m;
    while ((m = dollarRegex.exec(text)) !== null) {
      const start = m.index;
      const raw = m[0];
      const end = start + raw.length;

      // Bỏ qua ký tự thoát \$
      if (isEscapedAt(text, start)) {
        dollarRegex.lastIndex = start + 1;
        continue;
      }

      if (m[1] !== undefined) {
        if (!useDisplay) continue;
        const inner = m[1].trim();
        if (!inner) continue;
        matches.push({ raw, latex: inner, displayMode: true, start, end });
      } else {
        if (!useInline) continue;
        if (isEscapedAt(text, end - 1)) continue;
        const rawInner = m[2] || "";
        const inner = rawInner.trim();
        if (!inner) continue;
        // Chỉ bỏ qua ký hiệu tiền tệ không đóng ngoặc (vd: "Giá $50 và $x=1$" hoặc "$50 đến $100"),
        // KHÔNG bao giờ lọc bỏ số đơn lẻ nằm gọn trong cặp $...$ như $1$, $0$, $2345$.
        if (skipCurrency && /^\d[\d.,]*\s+/.test(rawInner) && /\s$/.test(rawInner)) {
          dollarRegex.lastIndex = start + 1;
          continue;
        }
        matches.push({ raw, latex: inner, displayMode: false, start, end });
      }
    }

    // 2. Hỗ trợ thêm \[...\] và \(...\) không chồng lấn với các chuỗi $...$ đã tìm
    const bracketRegex = /\\\[([\s\S]+?)\\\]|\\\(([\s\S]+?)\\\)/g;
    while ((m = bracketRegex.exec(text)) !== null) {
      const start = m.index;
      const raw = m[0];
      const end = start + raw.length;

      const overlaps = matches.some((ex) => start < ex.end && end > ex.start);
      if (overlaps) continue;

      if (m[1] !== undefined) {
        if (!useDisplay) continue;
        const inner = m[1].trim();
        if (!inner) continue;
        matches.push({ raw, latex: inner, displayMode: true, start, end });
      } else {
        if (!useInline) continue;
        const inner = (m[2] || "").trim();
        if (!inner) continue;
        matches.push({ raw, latex: inner, displayMode: false, start, end });
      }
    }

    matches.sort((a, b) => a.start - b.start);
    return matches;
  }

  function getScanOptions() {
    return {
      scope: state.scanScope,
      useInline: dom.optInlineDollar.checked,
      useDisplay: dom.optDisplayBlock.checked,
      skipCurrency: dom.optSkipCurrency.checked,
      highlightError: dom.optHighlightError.checked
    };
  }

  /* ------------------------------------------------------------------------
   * 6. TƯƠNG TÁC MICROSOFT WORD (OFFICE.JS — Word.run)
   * ------------------------------------------------------------------------ */
  function ensureWordAvailable() {
    if (typeof window.Word === "undefined" || typeof window.Word.run !== "function") {
      showStatus(
        "Không tìm thấy môi trường Word (Word.run). Vui lòng mở Add-in trong Microsoft Word.",
        "warn"
      );
      return false;
    }
    return true;
  }

  /**
   * Tự động xác định vùng mục tiêu (Vùng đang bôi đen hoặc Toàn bộ tài liệu).
   * Nếu người dùng chọn "Vùng đang bôi đen" nhưng chưa bôi đen văn bản nào,
   * hệ thống tự động chuyển sang quét "Toàn bộ tài liệu".
   */
  async function resolveTargetContainer(context, requestedScope) {
    if (requestedScope === "body") {
      return {
        container: context.document.body,
        effectiveScope: "body",
        autoSwitchedToBody: false
      };
    }

    const selection = context.document.getSelection();
    selection.load("text");
    await context.sync();

    const hasSelectionText = (selection.text || "").trim().length > 0;
    if (!hasSelectionText) {
      return {
        container: context.document.body,
        effectiveScope: "body",
        autoSwitchedToBody: true
      };
    }

    return {
      container: selection,
      effectiveScope: "selection",
      autoSwitchedToBody: false
    };
  }

  /**
   * Tìm chính xác một chuỗi văn bản trong đoạn Word bằng paragraph.search(..., { matchWildcards: false }).
   * Đồng thời xử lý riêng đặc thù của Microsoft Word Desktop: khi chuỗi chứa dấu lũy thừa '^'
   * (ví dụ $2^x$, $x^2$, $a^{x+1}$), Word Desktop có thể hiểu '^' là mã ký tự đặc biệt nên
   * tự động thử lại bằng cách thoát '^' -> '^^' (vẫn tắt matchWildcards: false).
   */
  async function searchExactInParagraph(context, para, exactString) {
    if (!exactString || exactString.length > WORD_SEARCH_MAX_LEN) {
      return { items: [] };
    }

    // Lần 1: tìm chính xác nguyên văn với matchWildcards: false
    try {
      const results = para.search(exactString, {
        matchCase: true,
        matchWildcards: false
      });
      results.load("items");
      await context.sync();
      if (results.items && results.items.length > 0) {
        return results;
      }
    } catch (_firstErr) {
      // Một số phiên bản Word Desktop báo lỗi khi chuỗi chứa ^ (như ^x, ^2)
    }

    // Lần 2: nếu chuỗi chứa dấu lũy thừa '^', thoát '^' thành '^^' cho Word Desktop Find
    if (exactString.indexOf("^") !== -1) {
      const escapedCaret = exactString.replace(/\^/g, "^^");
      if (escapedCaret.length <= WORD_SEARCH_MAX_LEN) {
        try {
          const retryResults = para.search(escapedCaret, {
            matchCase: true,
            matchWildcards: false
          });
          retryResults.load("items");
          await context.sync();
          if (retryResults.items && retryResults.items.length > 0) {
            return retryResults;
          }
        } catch (_retryErr) {
          // Chuyển sang cơ chế thay thế trực tiếp qua OOXML của đoạn văn
        }
      }
    }

    return { items: [] };
  }

  /**
   * Dự phòng cấp 3: Thay thế trực tiếp chuỗi công thức trong OOXML của đoạn văn <w:p>
   * bằng nút <m:oMath> (hoặc <m:oMathPara>) khi paragraph.search không định vị được
   * (ví dụ công thức dài > 250 ký tự hoặc bị tách run đặc biệt trong Word).
   */
  async function replaceRawFormulaViaParaOoxml(context, para, rawText, oMathXml, displayMode) {
    if (typeof para.getOoxml !== "function" || typeof para.insertOoxml !== "function") {
      return 0;
    }

    const ooxmlRes = para.getOoxml();
    await context.sync();

    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(ooxmlRes.value || "", "application/xml");
    if (xmlDoc.querySelector("parsererror")) {
      return 0;
    }

    const mNs = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    const wDocEl = Array.from(xmlDoc.getElementsByTagName("*")).find(
      (el) => el.localName === "document"
    );
    if (wDocEl && !wDocEl.getAttribute("xmlns:m")) {
      wDocEl.setAttribute("xmlns:m", mNs);
    }

    // Tạo DOM node <m:oMath> hoặc <m:oMathPara> hợp lệ có khai báo đủ namespace
    const mathWrapperXml =
      '<root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="' +
      mNs +
      '">' +
      (displayMode ? "<m:oMathPara>" + oMathXml + "</m:oMathPara>" : oMathXml) +
      "</root>";
    const mathDoc = parser.parseFromString(mathWrapperXml, "application/xml");
    if (mathDoc.querySelector("parsererror") || !mathDoc.documentElement.firstElementChild) {
      return 0;
    }
    const mathTemplateNode = mathDoc.documentElement.firstElementChild;

    const pNodes = Array.from(xmlDoc.getElementsByTagName("*")).filter(
      (el) => el.localName === "p"
    );
    let replacedTotal = 0;

    pNodes.forEach((pEl) => {
      const { spans, fullText } = collectParagraphTextSpans(pEl);
      if (!fullText || fullText.indexOf(rawText) === -1) return;

      const occurrences = [];
      let searchPos = 0;
      while (searchPos <= fullText.length - rawText.length) {
        const idx = fullText.indexOf(rawText, searchPos);
        if (idx === -1) break;
        occurrences.push({ start: idx, end: idx + rawText.length });
        searchPos = idx + rawText.length;
      }

      // Thay thế từ phải sang trái để giữ nguyên chỉ mục và định dạng <w:rPr> xung quanh
      for (let i = occurrences.length - 1; i >= 0; i--) {
        const { start, end } = occurrences[i];
        const affected = spans.filter((sp) => sp.end > start && sp.start < end);
        if (affected.length === 0) continue;

        const firstSpan = affected[0];
        const lastSpan = affected[affected.length - 1];
        const anchorParent = firstSpan.runEl.parentNode;
        if (!anchorParent) continue;

        const beforeText = firstSpan.text.slice(0, Math.max(0, start - firstSpan.start));
        const afterText = lastSpan.text.slice(Math.max(0, end - lastSpan.start));

        const frag = xmlDoc.createDocumentFragment();
        if (beforeText) {
          frag.appendChild(createPreservedTextRun(xmlDoc, beforeText, firstSpan.rPr, false));
        }
        frag.appendChild(xmlDoc.importNode(mathTemplateNode, true));
        if (afterText) {
          frag.appendChild(createPreservedTextRun(xmlDoc, afterText, lastSpan.rPr, false));
        }

        anchorParent.insertBefore(frag, firstSpan.runEl);
        affected.forEach((sp) => {
          if (sp.runEl.parentNode) sp.runEl.parentNode.removeChild(sp.runEl);
        });

        const rebuilt = collectParagraphTextSpans(pEl).spans;
        spans.length = 0;
        rebuilt.forEach((s) => spans.push(s));
        replacedTotal += 1;
      }
    });

    if (replacedTotal > 0) {
      const serializer = new XMLSerializer();
      para.insertOoxml(serializer.serializeToString(xmlDoc), Word.InsertLocation.replace);
      await context.sync();
    }

    return replacedTotal;
  }

  /**
   * Tô màu đỏ cảnh báo tại chỗ cho công thức LaTeX bị lỗi cú pháp trong Word.
   */
  async function markSyntaxErrorInPlace(context, para, rawText) {
    if (!rawText || rawText.length > WORD_SEARCH_MAX_LEN) return;
    try {
      const errRanges = await searchExactInParagraph(context, para, rawText);
      if (!errRanges.items || errRanges.items.length === 0) return;

      for (let i = 0; i < errRanges.items.length; i++) {
        const r = errRanges.items[i];
        r.font.color = "#DC2626";
        r.font.bold = true;
        try {
          r.font.highlightColor = "Yellow";
        } catch {
          // Một số phiên bản Word không hỗ trợ highlightColor
        }
      }
      await context.sync();
    } catch {
      // Không làm gián đoạn tiến trình nếu không thể tô màu
    }
  }

  async function handleScanPreview() {
    if (!ensureWordAvailable() || state.isBusy) return;
    const opts = getScanOptions();
    if (!opts.useInline && !opts.useDisplay) {
      showStatus("Hãy chọn ít nhất một kiểu cú pháp công thức (cùng dòng hoặc riêng dòng).", "warn");
      return;
    }

    setBusy(true);
    try {
      const found = [];
      let autoSwitched = false;

      await Word.run(async (context) => {
        const target = await resolveTargetContainer(context, opts.scope);
        autoSwitched = target.autoSwitchedToBody;

        const paragraphs = target.container.paragraphs;
        paragraphs.load("items/text");
        await context.sync();

        paragraphs.items.forEach((para, idx) => {
          const matches = extractLatexMatches(para.text || "", opts);
          matches.forEach((m) => {
            let syntaxError = "";
            try {
              latexToOmmlElement(m.latex, m.displayMode);
            } catch (e) {
              syntaxError = e && e.message ? e.message : String(e);
            }

            found.push({
              paragraphIndex: idx + 1,
              raw: m.raw,
              latex: m.latex,
              displayMode: m.displayMode,
              syntaxError
            });
          });
        });
      });

      state.lastScanItems = found;
      renderScanResults(found);

      const errTotal = found.filter((f) => f.syntaxError).length;
      const scopeNotice = autoSwitched
        ? "Không có vùng bôi đen — tự động quét Toàn bộ tài liệu. "
        : "";

      if (found.length === 0) {
        showStatus(scopeNotice + "Không tìm thấy công thức LaTeX nào.", "warn");
      } else if (errTotal > 0) {
        showStatus(
          scopeNotice +
            "Phát hiện " +
            found.length +
            " công thức (gồm " +
            errTotal +
            " công thức lỗi cú pháp sẽ bị bỏ qua & tô đỏ).",
          "warn"
        );
      } else {
        showStatus(
          scopeNotice + "Tìm thấy " + found.length + " công thức hợp lệ sẵn sàng chuyển đổi.",
          "success"
        );
      }
    } catch (err) {
      showStatus("Lỗi khi quét tài liệu: " + (err && err.message ? err.message : String(err)), "error");
    } finally {
      setBusy(false);
    }
  }

  async function handleBatchConvert() {
    if (!ensureWordAvailable() || state.isBusy) return;
    const opts = getScanOptions();
    if (!opts.useInline && !opts.useDisplay) {
      showStatus("Hãy chọn ít nhất một kiểu cú pháp nhận diện LaTeX.", "warn");
      return;
    }

    state.cancelRequested = false;
    setBusy(true, true);
    renderErrorReport([]);

    let totalInstances = 0;
    let processedInstances = 0;
    let successCount = 0;
    let errorCount = 0;
    let autoSwitched = false;
    const errorItems = [];

    try {
      await Word.run(async (context) => {
        const target = await resolveTargetContainer(context, opts.scope);
        autoSwitched = target.autoSwitchedToBody;

        const paragraphs = target.container.paragraphs;
        paragraphs.load("items/text");
        await context.sync();

        // Duyệt từng đoạn văn, dùng Regex chuẩn JS trích xuất chính xác danh sách chuỗi LaTeX
        const tasks = [];
        paragraphs.items.forEach((para, paraIdx) => {
          const matches = extractLatexMatches(para.text || "", opts);
          if (matches.length === 0) return;

          // Gom theo chuỗi raw duy nhất trong cùng 1 đoạn để search không bị lặp lại
          const grouped = new Map();
          matches.forEach((m) => {
            if (!grouped.has(m.raw)) {
              grouped.set(m.raw, { match: m, count: 1 });
            } else {
              grouped.get(m.raw).count += 1;
            }
          });

          grouped.forEach((entry) => {
            totalInstances += entry.count;
            tasks.push({
              para,
              paragraphIndex: paraIdx + 1,
              match: entry.match,
              count: entry.count
            });
          });
        });

        if (totalInstances === 0) {
          updateProgressUI(0, 0, 0, 0);
          return;
        }

        updateProgressUI(
          0,
          totalInstances,
          0,
          0,
          "Đang xử lý 0/" + totalInstances + " công thức..."
        );
        await yieldToUi();

        for (let t = 0; t < tasks.length; t++) {
          if (state.cancelRequested) break;

          const { para, paragraphIndex, match, count } = tasks[t];

          // Bước 1: Dùng Temml (chuẩn hóa MathML xmlns + <msup>/<msub>/<msubsup>) -> OMML -> OOXML (<pkg:package>)
          let oMathXml = "";
          let ooxml = "";
          try {
            oMathXml = latexToOmmlElement(match.latex, match.displayMode);
            ooxml = buildWordOoxml(oMathXml, match.displayMode);
          } catch (syntaxErr) {
            // Bỏ qua công thức lỗi, tô màu đỏ cảnh báo tại chỗ và tiếp tục
            if (opts.highlightError) {
              await markSyntaxErrorInPlace(context, para, match.raw);
            }
            errorCount += count;
            processedInstances += count;
            errorItems.push({
              paragraphIndex,
              raw: match.raw,
              latex: match.latex,
              displayMode: match.displayMode,
              message: syntaxErr && syntaxErr.message ? syntaxErr.message : String(syntaxErr)
            });
            updateProgressUI(processedInstances, totalInstances, successCount, errorCount);
            await yieldToUi();
            continue;
          }

          // Bước 2: Định vị bằng paragraph.search(exactString, { matchWildcards: false }) (có xử lý '^' -> '^^' cho Word Desktop)
          // rồi thay thế bằng insertOoxml(..., Word.InsertLocation.replace)
          try {
            const results = await searchExactInParagraph(context, para, match.raw);
            let replacedHere = 0;

            if (results.items && results.items.length > 0) {
              for (let k = 0; k < results.items.length; k++) {
                if (state.cancelRequested) break;
                results.items[k].insertOoxml(ooxml, Word.InsertLocation.replace);
                replacedHere += 1;
              }
              await context.sync();
            } else {
              // Dự phòng khi Word API không định vị được bằng search (vd > 250 ký tự hoặc tách run)
              replacedHere = await replaceRawFormulaViaParaOoxml(
                context,
                para,
                match.raw,
                oMathXml,
                match.displayMode
              );
            }

            if (replacedHere > 0) {
              successCount += replacedHere;
              processedInstances += Math.max(replacedHere, count);
            } else {
              if (opts.highlightError) {
                await markSyntaxErrorInPlace(context, para, match.raw);
              }
              errorCount += count;
              processedInstances += count;
              errorItems.push({
                paragraphIndex,
                raw: match.raw,
                latex: match.latex,
                displayMode: match.displayMode,
                message: "Không định vị được chuỗi công thức trong đoạn văn để chèn Word Equation."
              });
            }
          } catch (insertErr) {
            // Lỗi khi chèn OOXML: tô đỏ cảnh báo tại chỗ và tiếp tục công thức tiếp theo
            if (opts.highlightError) {
              await markSyntaxErrorInPlace(context, para, match.raw);
            }
            errorCount += count;
            processedInstances += count;
            errorItems.push({
              paragraphIndex,
              raw: match.raw,
              latex: match.latex,
              displayMode: match.displayMode,
              message:
                "Không thể chèn OOXML: " +
                (insertErr && insertErr.message ? insertErr.message : String(insertErr))
            });
          }

          updateProgressUI(processedInstances, totalInstances, successCount, errorCount);
          await yieldToUi();
        }
      });

      renderErrorReport(errorItems);
      renderScanResults([]);

      const scopePrefix = autoSwitched
        ? "Không có vùng bôi đen (tự động quét toàn tài liệu). "
        : "";

      if (totalInstances === 0) {
        showStatus(scopePrefix + "Không tìm thấy công thức LaTeX nào để chuyển đổi.", "warn");
      } else if (state.cancelRequested) {
        updateProgressUI(
          processedInstances,
          totalInstances,
          successCount,
          errorCount,
          "Đã dừng ở " + processedInstances + "/" + totalInstances + " công thức"
        );
        showStatus(
          scopePrefix +
            "Đã dừng theo yêu cầu: thành công " +
            successCount +
            ", lỗi " +
            errorCount +
            " công thức.",
          "warn"
        );
      } else {
        updateProgressUI(
          totalInstances,
          totalInstances,
          successCount,
          errorCount,
          "Hoàn tất " + totalInstances + "/" + totalInstances + " công thức"
        );
        if (errorCount > 0) {
          showStatus(
            scopePrefix +
              "Đã chuyển " +
              successCount +
              " công thức. Bỏ qua & tô đỏ " +
              errorCount +
              " công thức bị lỗi cú pháp.",
            "warn"
          );
        } else {
          showStatus(
            scopePrefix +
              "Chuyển đổi hoàn tất " +
              successCount +
              " công thức sang Word Equation.",
            "success"
          );
        }
      }
    } catch (err) {
      updateProgressUI(0, 0, 0, 0);
      showStatus(
        "Lỗi không mong muốn khi chuyển đổi: " + (err && err.message ? err.message : String(err)),
        "error"
      );
    } finally {
      setBusy(false, false);
      state.cancelRequested = false;
    }
  }

  async function handleBatchReverse() {
    if (!ensureWordAvailable() || state.isBusy) return;
    const opts = getScanOptions();

    setBusy(true);
    try {
      let replacedCount = 0;
      let autoSwitched = false;

      await Word.run(async (context) => {
        const target = await resolveTargetContainer(context, opts.scope);
        autoSwitched = target.autoSwitchedToBody;

        const ooxmlRes = target.container.getOoxml();
        await context.sync();

        const parser = new DOMParser();
        const xmlDoc = parser.parseFromString(ooxmlRes.value, "application/xml");
        const wNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        const allNodes = Array.from(xmlDoc.getElementsByTagName("*"));
        const mathTargets = allNodes.filter(
          (el) =>
            el.localName === "oMathPara" ||
            (el.localName === "oMath" &&
              (!el.parentElement || el.parentElement.localName !== "oMathPara"))
        );

        mathTargets.forEach((node) => {
          const isDisplay = node.localName === "oMathPara";
          const latex = ommlNodeToLatex(node).replace(/\s+/g, " ").trim();
          if (!latex || !node.parentNode) return;

          const run = xmlDoc.createElementNS(wNs, "w:r");
          const textEl = xmlDoc.createElementNS(wNs, "w:t");
          textEl.setAttribute("xml:space", "preserve");
          textEl.textContent = isDisplay ? "$$" + latex + "$$" : "$" + latex + "$";
          run.appendChild(textEl);
          node.parentNode.replaceChild(run, node);
          replacedCount += 1;
        });

        if (replacedCount > 0) {
          const serializer = new XMLSerializer();
          const updatedOoxml = serializer.serializeToString(xmlDoc);
          target.container.insertOoxml(updatedOoxml, Word.InsertLocation.replace);
          await context.sync();
        }
      });

      const prefix = autoSwitched ? "Tự động áp dụng cho toàn tài liệu. " : "";
      if (replacedCount === 0) {
        showStatus(prefix + "Không tìm thấy Word Equation nào để chuyển ngược.", "warn");
      } else {
        showStatus(
          prefix + "Đã chuyển ngược " + replacedCount + " Word Equation về mã LaTeX.",
          "success"
        );
      }
    } catch (err) {
      showStatus(
        "Lỗi chuyển ngược Equation: " + (err && err.message ? err.message : String(err)),
        "error"
      );
    } finally {
      setBusy(false);
    }
  }

  async function handleInsertEquation(overrideLatex, overrideDisplay) {
    if (!ensureWordAvailable() || state.isBusy) return;

    const rawLatex = typeof overrideLatex === "string" ? overrideLatex : dom.latexInput.value;
    const latex = stripOuterDelimiters(rawLatex);
    const displayMode =
      typeof overrideDisplay === "boolean" ? overrideDisplay : state.displayMode;

    if (!latex) {
      showStatus("Vui lòng nhập công thức LaTeX trước khi chèn.", "warn");
      return;
    }

    setBusy(true);
    try {
      const ooxml = latexToWordOoxml(latex, displayMode);

      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.insertOoxml(ooxml, Word.InsertLocation.replace);
        await context.sync();
      });

      addToHistory(latex, displayMode);
      showStatus("Đã chèn công thức Equation vào Word thành công.", "success");
    } catch (err) {
      showStatus(
        "Không thể chèn công thức: " + (err && err.message ? err.message : String(err)),
        "error"
      );
    } finally {
      setBusy(false);
    }
  }

  async function handleInsertRawLatexText() {
    if (!ensureWordAvailable() || state.isBusy) return;
    const latex = stripOuterDelimiters(dom.latexInput.value);
    if (!latex) {
      showStatus("Vui lòng nhập mã LaTeX trước khi chèn.", "warn");
      return;
    }

    const wrapped = state.displayMode ? "$$" + latex + "$$" : "$" + latex + "$";
    setBusy(true);
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.insertText(wrapped, Word.InsertLocation.replace);
        await context.sync();
      });
      showStatus("Đã chèn văn bản mã nguồn LaTeX vào Word.", "success");
    } catch (err) {
      showStatus(
        "Lỗi khi chèn văn bản: " + (err && err.message ? err.message : String(err)),
        "error"
      );
    } finally {
      setBusy(false);
    }
  }

  async function handleReadEquationFromWord() {
    if (!ensureWordAvailable() || state.isBusy) return;

    setBusy(true);
    try {
      let ooxmlValue = "";
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        const ooxml = selection.getOoxml();
        await context.sync();
        ooxmlValue = ooxml.value || "";
      });

      const extracted = extractLatexFromOoxml(ooxmlValue);
      if (!extracted || !extracted.latex) {
        showStatus("Vùng đang chọn chưa có công thức Word Equation (OMML).", "warn");
        return;
      }

      dom.latexInput.value = extracted.latex;
      state.displayMode = extracted.isDisplay;
      dom.modeBtns.forEach((b) =>
        b.classList.toggle("active", (b.dataset.mode === "display") === state.displayMode)
      );
      updateLivePreview();
      showStatus("Đã đọc công thức từ Word sang LaTeX.", "success");
    } catch (err) {
      showStatus(
        "Không thể đọc công thức từ Word: " + (err && err.message ? err.message : String(err)),
        "error"
      );
    } finally {
      setBusy(false);
    }
  }

  async function handleCopyMathML() {
    if (!state.lastMathML) {
      showStatus("Chưa có MathML hợp lệ để sao chép.", "warn");
      return;
    }
    try {
      await navigator.clipboard.writeText(state.lastMathML);
      showStatus("Đã sao chép mã MathML vào khay nhớ tạm.", "success");
    } catch {
      showStatus("Trình duyệt không cho phép truy cập clipboard tự động.", "warn");
    }
  }

  /* ------------------------------------------------------------------------
   * 7. HIỂN THỊ BÁO CÁO LỖI, KẾT QUẢ QUÉT, MẪU & LỊCH SỬ
   * ------------------------------------------------------------------------ */
  function openFormulaInEditor(latex, displayMode) {
    state.displayMode = Boolean(displayMode);
    dom.modeBtns.forEach((b) =>
      b.classList.toggle("active", (b.dataset.mode === "display") === state.displayMode)
    );
    setEditorLatex(latex, { updateField: true, updateTextarea: true });
    updateLivePreview();
    switchTab("editor");
  }

  function renderErrorReport(items) {
    if (!items || items.length === 0) {
      dom.errorReportCard.classList.add("hidden");
      dom.errorReportList.innerHTML = "";
      return;
    }

    dom.errorReportCard.classList.remove("hidden");
    dom.errorCountLabel.textContent = items.length + " lỗi";
    dom.errorReportList.innerHTML = "";

    items.forEach((item, index) => {
      const card = document.createElement("div");
      card.className = "list-item is-error";

      const head = document.createElement("div");
      head.className = "list-item-head";

      const title = document.createElement("span");
      title.className = "list-item-title";
      title.textContent = "Lỗi #" + (index + 1) + " · Đoạn " + item.paragraphIndex;

      const meta = document.createElement("span");
      meta.className = "list-item-meta";
      meta.textContent = "Đã tô đỏ";

      head.appendChild(title);
      head.appendChild(meta);

      const code = document.createElement("div");
      code.className = "list-item-code";
      code.textContent = item.raw;
      code.title = item.raw;

      const reason = document.createElement("div");
      reason.className = "list-item-err-msg";
      reason.textContent = item.message;

      const actions = document.createElement("div");
      actions.className = "list-item-actions";
      const btnFix = document.createElement("button");
      btnFix.type = "button";
      btnFix.className = "mini-btn";
      btnFix.textContent = "Mở sửa trong Soạn thảo";
      btnFix.addEventListener("click", () => openFormulaInEditor(item.latex, item.displayMode));
      actions.appendChild(btnFix);

      card.appendChild(head);
      card.appendChild(code);
      card.appendChild(reason);
      card.appendChild(actions);
      dom.errorReportList.appendChild(card);
    });
  }

  function renderScanResults(items) {
    dom.scanCountLabel.textContent = items.length > 0 ? items.length + " công thức" : "0 công thức";
    dom.scanResultsList.innerHTML = "";

    if (items.length === 0) {
      dom.scanResultsList.innerHTML =
        '<div class="empty-note">Không có công thức LaTeX chờ chuyển đổi.</div>';
      return;
    }

    items.forEach((item, index) => {
      const card = document.createElement("div");
      card.className = "list-item" + (item.syntaxError ? " is-error" : "");

      const head = document.createElement("div");
      head.className = "list-item-head";

      const title = document.createElement("span");
      title.className = "list-item-title";
      title.textContent = "#" + (index + 1) + " · Đoạn " + item.paragraphIndex;

      const meta = document.createElement("span");
      meta.className = "list-item-meta";
      meta.textContent = item.syntaxError
        ? "Lỗi cú pháp"
        : item.displayMode
          ? "Riêng dòng"
          : "Cùng dòng";

      head.appendChild(title);
      head.appendChild(meta);

      const code = document.createElement("div");
      code.className = "list-item-code";
      code.textContent = item.raw;
      code.title = item.raw;

      card.appendChild(head);
      card.appendChild(code);

      if (item.syntaxError) {
        const errMsg = document.createElement("div");
        errMsg.className = "list-item-err-msg";
        errMsg.textContent = item.syntaxError;
        card.appendChild(errMsg);
      }

      const actions = document.createElement("div");
      actions.className = "list-item-actions";
      const btnEdit = document.createElement("button");
      btnEdit.type = "button";
      btnEdit.className = "mini-btn";
      btnEdit.textContent = "Mở trong Soạn thảo";
      btnEdit.addEventListener("click", () => openFormulaInEditor(item.latex, item.displayMode));
      actions.appendChild(btnEdit);

      card.appendChild(actions);
      dom.scanResultsList.appendChild(card);
    });
  }

  function renderTemplates() {
    dom.templateList.innerHTML = "";
    MATH_TEMPLATES.forEach((tpl) => {
      const card = document.createElement("div");
      card.className = "list-item";

      const head = document.createElement("div");
      head.className = "list-item-head";

      const title = document.createElement("span");
      title.className = "list-item-title";
      title.textContent = tpl.title;

      const meta = document.createElement("span");
      meta.className = "list-item-meta";
      meta.textContent = tpl.display ? "Riêng dòng" : "Cùng dòng";

      head.appendChild(title);
      head.appendChild(meta);

      const code = document.createElement("div");
      code.className = "list-item-code";
      code.textContent = tpl.latex;
      code.title = tpl.latex;

      const actions = document.createElement("div");
      actions.className = "list-item-actions";

      const btnLoad = document.createElement("button");
      btnLoad.type = "button";
      btnLoad.className = "mini-btn";
      btnLoad.textContent = "Nạp vào ô sửa";
      btnLoad.addEventListener("click", () => openFormulaInEditor(tpl.latex, tpl.display));

      const btnQuickInsert = document.createElement("button");
      btnQuickInsert.type = "button";
      btnQuickInsert.className = "mini-btn accent";
      btnQuickInsert.textContent = "Chèn ngay";
      btnQuickInsert.addEventListener("click", () => handleInsertEquation(tpl.latex, tpl.display));

      actions.appendChild(btnLoad);
      actions.appendChild(btnQuickInsert);

      card.appendChild(head);
      card.appendChild(code);
      card.appendChild(actions);
      dom.templateList.appendChild(card);
    });
  }

  function loadHistory() {
    try {
      const raw = localStorage.getItem(HISTORY_STORAGE_KEY);
      const parsed = raw ? JSON.parse(raw) : [];
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  }

  function saveHistory(items) {
    try {
      localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(items.slice(0, MAX_HISTORY_ITEMS)));
    } catch {
      // Bỏ qua nếu WebView hạn chế localStorage
    }
  }

  function addToHistory(latex, displayMode) {
    const items = loadHistory().filter((it) => it.latex !== latex);
    items.unshift({ latex, displayMode, savedAt: Date.now() });
    saveHistory(items);
    renderHistory();
  }

  function renderHistory() {
    const items = loadHistory();
    dom.historyList.innerHTML = "";
    if (items.length === 0) {
      dom.historyList.innerHTML =
        '<div class="empty-note">Chưa có công thức nào được chèn gần đây.</div>';
      return;
    }

    items.forEach((item) => {
      const card = document.createElement("div");
      card.className = "list-item";

      const code = document.createElement("div");
      code.className = "list-item-code";
      code.textContent = item.latex;
      code.title = item.latex;

      const actions = document.createElement("div");
      actions.className = "list-item-actions";

      const btnLoad = document.createElement("button");
      btnLoad.type = "button";
      btnLoad.className = "mini-btn";
      btnLoad.textContent = "Sửa lại";
      btnLoad.addEventListener("click", () =>
        openFormulaInEditor(item.latex, Boolean(item.displayMode))
      );

      const btnInsert = document.createElement("button");
      btnInsert.type = "button";
      btnInsert.className = "mini-btn accent";
      btnInsert.textContent = "Chèn lại";
      btnInsert.addEventListener("click", () =>
        handleInsertEquation(item.latex, Boolean(item.displayMode))
      );

      actions.appendChild(btnLoad);
      actions.appendChild(btnInsert);
      card.appendChild(code);
      card.appendChild(actions);
      dom.historyList.appendChild(card);
    });
  }

  /* ------------------------------------------------------------------------
   * 8. MODULE ĐỘC LẬP: CHUYỂN ĐỔI MATHTYPE CŨ (OLE2 CFB / MTEF) -> LATEX
   *    Giải mã trực tiếp nhị phân oleObject*.bin bằng Uint8Array & DataView
   *    không cần cài đặt phần mềm MathType trên máy tính.
   * ------------------------------------------------------------------------ */
  const MATHTYPE_PROGID_RE = /^(Equation\.DSMT\d*|Equation\.\d+|Equation\.KSE|MathType)/i;

  // Ánh xạ mã ký tự phông Symbol (dùng cho MTEF 3 / Equation 3.0 cũ)
  const SYMBOL_FONT_TO_UNICODE = {
    0x22: "∀", 0x24: "∃", 0x27: "∋", 0x2a: "∗", 0x2d: "−",
    0x40: "≅", 0x41: "Α", 0x42: "Β", 0x43: "Χ", 0x44: "Δ",
    0x45: "Ε", 0x46: "Φ", 0x47: "Γ", 0x48: "Η", 0x49: "Ι",
    0x4b: "Κ", 0x4c: "Λ", 0x4d: "Μ", 0x4e: "Ν", 0x4f: "Ο",
    0x50: "Π", 0x51: "Θ", 0x52: "Ρ", 0x53: "Σ", 0x54: "Τ",
    0x55: "Υ", 0x57: "Ω", 0x58: "Ξ", 0x59: "Ψ", 0x5a: "Ζ",
    0x5c: "∴", 0x5e: "⊥", 0x61: "α", 0x62: "β", 0x63: "χ",
    0x64: "δ", 0x65: "ε", 0x66: "φ", 0x67: "γ", 0x68: "η",
    0x69: "ι", 0x6b: "κ", 0x6c: "λ", 0x6d: "μ", 0x6e: "ν",
    0x6f: "ο", 0x70: "π", 0x71: "θ", 0x72: "ρ", 0x73: "σ",
    0x74: "τ", 0x75: "υ", 0x77: "ω", 0x78: "ξ", 0x79: "ψ",
    0x7a: "ζ", 0x7e: "∼", 0xa3: "≤", 0xa5: "∞", 0xab: "↔",
    0xac: "←", 0xad: "↑", 0xae: "→", 0xaf: "↓", 0xb0: "°",
    0xb1: "±", 0xb3: "≥", 0xb4: "×", 0xb5: "∝", 0xb6: "∂",
    0xb7: "·", 0xb8: "÷", 0xb9: "≠", 0xba: "≡", 0xbb: "≈",
    0xc4: "⊗", 0xc5: "⊕", 0xc6: "∅", 0xc7: "∩", 0xc8: "∪",
    0xc9: "⊃", 0xca: "⊇", 0xcc: "⊂", 0xcd: "⊆", 0xce: "∈",
    0xcf: "∉", 0xd0: "∠", 0xd1: "∇", 0xd5: "∏", 0xd6: "√",
    0xd7: "⋅", 0xd8: "¬", 0xd9: "∧", 0xda: "∨", 0xdb: "⇔",
    0xdc: "⇐", 0xde: "⇒", 0xe5: "∑", 0xf2: "∫"
  };

  // Ánh xạ ký tự phông MT Extra (khoảng trắng toán học, dấu ba chấm, ký hiệu mở rộng)
  const MT_EXTRA_FONT_TO_LATEX = {
    0x21: "",           // Alignment mark
    0x22: "",           // Zero-width space
    0x23: "\\,",        // 1-point space
    0x24: "\\,",        // Thin space
    0x25: "\\;",        // Thick space
    0x26: "\\quad ",    // Em space
    0x27: "\\qquad ",   // 2-em space
    0x2a: "\\otimes",
    0x2b: "\\oplus",
    0x3a: "\\dots",
    0x3b: "\\cdots",
    0x3c: "\\vdots",
    0x3d: "\\ddots",
    0x43: "\\circ",
    0x49: "\\cap",
    0x4c: "\\angle",
    0x4d: "\\measuredangle",
    0x4e: "\\sphericalangle",
    0x55: "\\cup",
    0x68: "\\hbar",
    0x6c: "\\ell",
    0x70: "\\prec",
    0x71: "\\succ",
    0x74: "\\triangle"
  };

  // Ánh xạ bảng mã MTCode Private Use Area (0xE000 - 0xF8FF) của MathType Windows
  // Tránh triệt để hiện tượng xuất ký tự ô vuông '□' khi gặp khoảng trắng/ký hiệu nội bộ MathType
  const MTCODE_PUA_TO_LATEX = {
    0xef00: "",         // Alignment mark
    0xef01: "",         // Zero-width space
    0xef02: "\\,",      // 1-point space
    0xef03: "\\,",      // Thin space (Ctrl+Space trong MathType Windows)
    0xef04: "\\;",      // Thick space
    0xef05: "\\quad ",  // Em space
    0xef06: "\\qquad ", // 2-em space
    0xef07: "\\!",      // Negative thin space
    0xef08: "",         // Alignment mark (alternate)
    0xee0c: "\\mathbb{R}",
    0xee00: "\\mathbb{C}",
    0xee08: "\\mathbb{N}",
    0xee0b: "\\mathbb{Q}",
    0xee14: "\\mathbb{Z}",
    0xeb00: "\\iint",
    0xeb01: "\\iiint",
    0xeb02: "\\oint",
    0xeb03: "\\oiint",
    0xeb04: "\\oiiint",
    0xe90b: "\\mapsto",
    0xe90c: "\\longmapsto",
    0xe922: "\\Longleftrightarrow",
    0xe92d: "\\Longrightarrow",
    0xe92e: "\\Longleftarrow",
    0xe98f: "\\widehat{}"
  };

  function base64ToUint8Array(base64Str) {
    const clean = (base64Str || "").replace(/\s+/g, "");
    const binary = window.atob(clean);
    const len = binary.length;
    const out = new Uint8Array(len);
    for (let i = 0; i < len; i++) {
      out[i] = binary.charCodeAt(i);
    }
    return out;
  }

  /**
   * Bộ giải mã OLE2 Compound File Binary Format (MS-CFB) bằng Uint8Array & DataView.
   * Trích xuất chính xác luồng "Equation Native" (hỗ trợ cả FAT lẫn MiniFAT/MiniStream).
   */
  function extractEquationNativeFromCfb(bytes) {
    if (!bytes || bytes.length < 512) {
      throw new Error("Tệp nhị phân OLE quá ngắn (< 512 byte).");
    }
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

    // Kiểm tra chữ ký OLE2 CFB: D0 CF 11 E0 A1 B1 1A E1
    const sigLo = view.getUint32(0, true);
    const sigHi = view.getUint32(4, true);
    if (sigLo !== 0xe011cfd0 || sigHi !== 0xe11ab1a1) {
      throw new Error("Không phải định dạng OLE2 Compound File hợp lệ.");
    }

    const sectorShift = view.getUint16(30, true);
    const miniSectorShift = view.getUint16(32, true);
    const sectorSize = 1 << sectorShift;
    const miniSectorSize = 1 << miniSectorShift;

    const firstDirSector = view.getUint32(48, true);
    const miniStreamCutoff = view.getUint32(56, true);
    const firstMiniFatSector = view.getUint32(60, true);
    const firstDifatSector = view.getUint32(68, true);
    const numDifatSectors = view.getUint32(72, true);

    const ENDOFCHAIN = 0xfffffffe;
    const FREESECT = 0xffffffff;
    const MAXREGSECT = 0xfffffffa;

    // 1. Đọc danh sách các sector FAT từ DIFAT (109 mục trong header + chuỗi DIFAT mở rộng)
    const fatSectorIds = [];
    for (let i = 0; i < 109; i++) {
      const sid = view.getUint32(76 + i * 4, true);
      if (sid <= MAXREGSECT) fatSectorIds.push(sid);
    }

    let difatSid = firstDifatSector;
    let difatVisited = 0;
    const difatEntriesPerSector = sectorSize / 4 - 1;
    while (difatSid <= MAXREGSECT && difatVisited < numDifatSectors && difatVisited < 1024) {
      const off = (difatSid + 1) * sectorSize;
      if (off + sectorSize > bytes.length) break;
      for (let i = 0; i < difatEntriesPerSector; i++) {
        const sid = view.getUint32(off + i * 4, true);
        if (sid <= MAXREGSECT) fatSectorIds.push(sid);
      }
      difatSid = view.getUint32(off + difatEntriesPerSector * 4, true);
      difatVisited++;
    }

    // 2. Xây dựng bảng FAT đầy đủ
    const entriesPerSector = sectorSize / 4;
    const fat = new Uint32Array(fatSectorIds.length * entriesPerSector);
    for (let s = 0; s < fatSectorIds.length; s++) {
      const off = (fatSectorIds[s] + 1) * sectorSize;
      if (off + sectorSize > bytes.length) continue;
      for (let i = 0; i < entriesPerSector; i++) {
        fat[s * entriesPerSector + i] = view.getUint32(off + i * 4, true);
      }
    }

    function readFatChain(startSid, maxBytes) {
      const chunks = [];
      let total = 0;
      let sid = startSid;
      const visited = new Set();

      while (sid <= MAXREGSECT && !visited.has(sid)) {
        visited.add(sid);
        const off = (sid + 1) * sectorSize;
        if (off >= bytes.length) break;
        const end = Math.min(bytes.length, off + sectorSize);
        chunks.push(bytes.subarray(off, end));
        total += end - off;
        if (maxBytes !== undefined && total >= maxBytes) break;
        sid = sid < fat.length ? fat[sid] : ENDOFCHAIN;
      }

      const finalLen = maxBytes !== undefined ? Math.min(total, maxBytes) : total;
      const out = new Uint8Array(finalLen);
      let cursor = 0;
      for (let i = 0; i < chunks.length && cursor < finalLen; i++) {
        const take = Math.min(chunks[i].length, finalLen - cursor);
        out.set(chunks[i].subarray(0, take), cursor);
        cursor += take;
      }
      return out;
    }

    // 3. Đọc bảng thư mục (Directory Entries, mỗi mục 128 byte)
    const dirBytes = readFatChain(firstDirSector);
    const dirView = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
    const entryCount = Math.floor(dirBytes.length / 128);

    let rootEntry = null;
    let eqNativeEntry = null;

    for (let idx = 0; idx < entryCount; idx++) {
      const base = idx * 128;
      const nameLen = dirView.getUint16(base + 64, true);
      const entryType = dirView.getUint8(base + 66);
      if (entryType === 0) continue;

      const charCount = Math.max(0, Math.min(32, Math.floor((nameLen - 2) / 2)));
      let name = "";
      for (let c = 0; c < charCount; c++) {
        const ch = dirView.getUint16(base + c * 2, true);
        if (ch === 0) break;
        name += String.fromCharCode(ch);
      }

      const startSector = dirView.getUint32(base + 116, true);
      const streamSize = dirView.getUint32(base + 120, true);
      const info = { name, entryType, startSector, streamSize };

      if (entryType === 5 && !rootEntry) {
        rootEntry = info;
      }
      if (entryType === 2 && name.trim().toLowerCase() === "equation native") {
        eqNativeEntry = info;
      }
    }

    if (!eqNativeEntry) {
      throw new Error('Không tìm thấy luồng "Equation Native" trong tệp OLE MathType.');
    }

    // 4. Đọc dữ liệu từ MiniStream (nếu kích thước < miniStreamCutoff) hoặc trực tiếp từ FAT
    if (
      eqNativeEntry.streamSize < miniStreamCutoff &&
      rootEntry &&
      rootEntry.startSector <= MAXREGSECT &&
      firstMiniFatSector <= MAXREGSECT
    ) {
      const miniStream = readFatChain(rootEntry.startSector, rootEntry.streamSize);
      const miniFatBytes = readFatChain(firstMiniFatSector);
      const miniFatView = new DataView(
        miniFatBytes.buffer,
        miniFatBytes.byteOffset,
        miniFatBytes.byteLength
      );
      const miniFatLen = Math.floor(miniFatBytes.length / 4);
      const miniFat = new Uint32Array(miniFatLen);
      for (let i = 0; i < miniFatLen; i++) {
        miniFat[i] = miniFatView.getUint32(i * 4, true);
      }

      const out = new Uint8Array(eqNativeEntry.streamSize);
      let cursor = 0;
      let msid = eqNativeEntry.startSector;
      const visited = new Set();

      while (
        msid <= MAXREGSECT &&
        msid !== ENDOFCHAIN &&
        msid !== FREESECT &&
        !visited.has(msid) &&
        cursor < out.length
      ) {
        visited.add(msid);
        const off = msid * miniSectorSize;
        if (off >= miniStream.length) break;
        const take = Math.min(miniSectorSize, miniStream.length - off, out.length - cursor);
        out.set(miniStream.subarray(off, off + take), cursor);
        cursor += take;
        msid = msid < miniFat.length ? miniFat[msid] : ENDOFCHAIN;
      }

      return out;
    }

    return readFatChain(eqNativeEntry.startSector, eqNativeEntry.streamSize);
  }

  /**
   * Bộ giải mã nhị phân MTEF (MathType Equation Format v3 & v5) sang chuỗi LaTeX.
   */
  function parseMtefToLatex(nativeBytes) {
    if (!nativeBytes || nativeBytes.length < 6) {
      throw new Error("Luồng Equation Native trống hoặc không hợp lệ.");
    }

    const view = new DataView(
      nativeBytes.buffer,
      nativeBytes.byteOffset,
      nativeBytes.byteLength
    );

    let pos = 0;
    let limit = nativeBytes.length;

    // Bỏ qua header EQNOLEFILEHDR (28 byte chuẩn MathType OLE)
    if (nativeBytes.length >= 28 && view.getUint16(0, true) === 28) {
      const cbObject = view.getUint32(8, true);
      pos = 28;
      if (cbObject > 0 && 28 + cbObject <= nativeBytes.length) {
        limit = 28 + cbObject;
      }
    }

    function eof() {
      return pos >= limit;
    }

    function peekU8() {
      if (pos >= limit) return -1;
      return nativeBytes[pos];
    }

    function readU8() {
      if (pos >= limit) return 0;
      return nativeBytes[pos++];
    }

    function readU16() {
      if (pos + 2 > limit) {
        pos = limit;
        return 0;
      }
      const val = view.getUint16(pos, true);
      pos += 2;
      return val;
    }

    function readI16() {
      if (pos + 2 > limit) {
        pos = limit;
        return 0;
      }
      const val = view.getInt16(pos, true);
      pos += 2;
      return val;
    }

    function readMtefUInt() {
      if (pos >= limit) return 0;
      const b = readU8();
      return b === 255 ? readU16() : b;
    }

    function readCString() {
      let str = "";
      while (pos < limit) {
        const b = readU8();
        if (b === 0) break;
        str += String.fromCharCode(b);
      }
      return str;
    }

    function readNudge() {
      if (pos + 2 > limit) {
        pos = limit;
        return;
      }
      const dx = readU8();
      const dy = readU8();
      if (dx === 128 && dy === 128) {
        if (pos + 4 <= limit) {
          readI16();
          readI16();
        } else {
          pos = limit;
        }
      }
    }

    function skipDimensionArray(count) {
      if (!count || count <= 0) return;
      let done = 0;
      while (done < count && pos < limit) {
        const b = readU8();
        const hi = (b >> 4) & 0x0f;
        const lo = b & 0x0f;
        if (hi === 0x0f) {
          done++;
          if (done >= count) break;
        }
        if (lo === 0x0f) {
          done++;
        }
      }
    }

    function skipRuler() {
      if (pos >= limit) return;
      const nStops = readU8();
      for (let i = 0; i < nStops && pos < limit; i++) {
        readU8();  // tab type
        readU16(); // tab offset
      }
    }

    // Trong MTEF v5, khi cờ mtefOPT_LINE_RULER (0x02) được bật trong LINE hoặc PILE,
    // bản ghi RULER đi kèm có thể bắt đầu bằng byte tag 7 trước nStops.
    function skipEmbeddedRuler() {
      if (pos >= limit) return;
      if (peekU8() === 7) readU8();
      skipRuler();
    }

    // Đọc MTEF Header
    const mtefVersion = readU8();
    if (mtefVersion < 1 || mtefVersion > 6) {
      throw new Error("Phiên bản MTEF không được hỗ trợ (" + mtefVersion + ").");
    }
    readU8(); // platform
    readU8(); // product
    readU8(); // productVersion
    readU8(); // productSubversion

    let isInline = true;
    if (mtefVersion >= 5) {
      readCString(); // application key (ví dụ: "DSMT4")
      const eqnOpts = readU8();
      isInline = eqnOpts !== 0;
    }

    // Bảng lưu FONT_DEF (1-based) & ENCODING_DEF để ánh xạ chính xác typeface âm (explicit font)
    const encodingDefs = [null, "MTCode", "Unknown", "Symbol", "MTExtra"];
    const fontDefs = [null]; // 1-based

    function getFontKind(typeface) {
      if (typeface === 4 || typeface === 5 || typeface === 6) return "symbol";
      if (typeface === 11) return "mextra";
      if (typeface < 0) {
        const fd = fontDefs[-typeface];
        if (fd) {
          const nameLower = (fd.name || "").toLowerCase();
          const encName = (encodingDefs[fd.encDefIndex] || "").toLowerCase();
          if (nameLower.includes("extra") || encName.includes("mextra") || fd.encDefIndex === 4) {
            return "mextra";
          }
          if (nameLower.includes("symbol") || encName.includes("symbol") || fd.encDefIndex === 3) {
            return "symbol";
          }
        }
      }
      return "text";
    }

    function mtCodeToLatex(code, typeface, fontPos) {
      const fontKind = getFontKind(typeface);

      // 1. Ưu tiên kiểm tra bảng MTCode PUA của MathType (khoảng trắng 0xEF02..0xEF05, toán tử PUA...)
      if (code && MTCODE_PUA_TO_LATEX[code] !== undefined) {
        return MTCODE_PUA_TO_LATEX[code];
      }

      // 2. Bảng mã Windows Symbol PUA (0xF020 - 0xF0FF)
      if (code >= 0xf020 && code <= 0xf0ff) {
        const symCode = code - 0xf000;
        const symCh = SYMBOL_FONT_TO_UNICODE[symCode];
        if (symCh) {
          return UNICODE_TO_LATEX[symCh] !== undefined ? UNICODE_TO_LATEX[symCh] : symCh;
        }
        return "";
      }

      // 3. Các toán tử & tập hợp số chuẩn Unicode (đảm bảo luôn ra lệnh LaTeX chính xác)
      if (code && code > 0) {
        switch (code) {
          case 0x222b: return "\\int";
          case 0x222c: return "\\iint";
          case 0x222d: return "\\iiint";
          case 0x222e: return "\\oint";
          case 0x222f: return "\\oiint";
          case 0x2230: return "\\oiiint";
          case 0x2211: return "\\sum";
          case 0x220f: return "\\prod";
          case 0x2210: return "\\coprod";
          case 0x22c3: return "\\bigcup";
          case 0x22c2: return "\\bigcap";
          case 0x211d: return "\\mathbb{R}";
          case 0x2124: return "\\mathbb{Z}";
          case 0x2115: return "\\mathbb{N}";
          case 0x211a: return "\\mathbb{Q}";
          case 0x2102: return "\\mathbb{C}";
          case 0x2009: return "\\,"; // Unicode thin space
          case 0x2005: return "\\;"; // Unicode four-per-em space
          case 0x2003: return "\\quad ";
          case 0x00a0: return " ";
          default: break;
        }
      }

      // 4. Nếu có mã MTCode chuẩn (ngoài vùng PUA và ngoài ký tự điều khiển)
      let ch = "";
      if (code && code >= 0x20 && !(code >= 0xe000 && code <= 0xf8ff) && code !== 0xfffd) {
        ch = String.fromCharCode(code);
      } else if (fontPos > 0) {
        // Giải mã theo fontPos (phông MT Extra / Symbol / văn bản thường)
        if (fontKind === "mextra") {
          if (MT_EXTRA_FONT_TO_LATEX[fontPos] !== undefined) {
            return MT_EXTRA_FONT_TO_LATEX[fontPos];
          }
          // Các mảnh ghép kéo giãn (extensible pieces) của MT Extra: bỏ qua để tránh ô vuông
          return "";
        }
        if (fontKind === "symbol") {
          ch = SYMBOL_FONT_TO_UNICODE[fontPos] || (fontPos >= 0x20 && fontPos < 0x7f ? String.fromCharCode(fontPos) : "");
        } else if (fontPos >= 0x20 && fontPos !== 0xfffd && !(fontPos >= 0xe000 && fontPos <= 0xf8ff)) {
          ch = String.fromCharCode(fontPos);
        }
      }

      if (!ch) return "";
      const c0 = ch.charCodeAt(0);
      if (c0 < 0x20 || (c0 >= 0xe000 && c0 <= 0xf8ff) || c0 === 0xfffd) {
        return "";
      }
      if (UNICODE_TO_LATEX[ch] !== undefined) return UNICODE_TO_LATEX[ch];
      if (ch === "{") return "\\{";
      if (ch === "}") return "\\}";
      if (ch === "%") return "\\%";
      return ch;
    }

    function applyEmbellishments(base, embells) {
      let out = base;
      for (let i = 0; i < embells.length; i++) {
        switch (embells[i]) {
          case 2: out = "\\dot{" + out + "}"; break;
          case 3: out = "\\ddot{" + out + "}"; break;
          case 4: out = "\\dddot{" + out + "}"; break;
          case 5: out = out + "'"; break;
          case 6: out = out + "''"; break;
          case 7: out = out + "'''"; break;
          case 8: out = "\\tilde{" + out + "}"; break;
          case 9: out = "\\hat{" + out + "}"; break;
          case 10: out = "\\not " + out; break;
          case 11: out = "\\vec{" + out + "}"; break;
          case 12: out = "\\overleftarrow{" + out + "}"; break;
          case 13: out = "\\bar{" + out + "}"; break;
          case 14: out = "\\overline{" + out + "}"; break;
          case 17: out = "\\underline{" + out + "}"; break;
          default: break;
        }
      }
      return out;
    }

    const MTEF_LATEX_FUNCTIONS = new Set([
      "sin", "cos", "tan", "cot", "sec", "csc",
      "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
      "log", "ln", "lim", "max", "min", "exp", "det", "deg",
      "gcd", "sup", "inf", "arg", "dim", "hom", "ker", "Pr"
    ]);

    function formatFunctionNames(latexStr) {
      return latexStr.replace(
        /(^|[^\\a-zA-Z])(sin|cos|tan|cot|log|ln|lim|max|min|exp)(?![a-zA-Z])/g,
        "$1\\$2 "
      );
    }

    function appendLatexToken(acc, token) {
      if (!token) return acc;
      if (/\\[a-zA-Z]+$/.test(acc) && /^[a-zA-Z]/.test(token)) {
        return acc + " " + token;
      }
      return acc + token;
    }

    function joinLineChildren(children) {
      let out = "";
      let fnBuffer = "";

      function flushFnBuffer() {
        if (!fnBuffer) return;
        if (MTEF_LATEX_FUNCTIONS.has(fnBuffer)) {
          out = appendLatexToken(out, "\\" + fnBuffer + " ");
        } else {
          out = appendLatexToken(out, fnBuffer);
        }
        fnBuffer = "";
      }

      for (let i = 0; i < children.length; i++) {
        const ch = children[i];
        if (ch && ch.kind === "char" && ch.isFn) {
          fnBuffer += ch.text;
          continue;
        }
        flushFnBuffer();
        const piece = ch && ch.kind === "char" ? (ch.text || "") : slotToText(ch);
        out = appendLatexToken(out, piece);
      }
      flushFnBuffer();
      return formatFunctionNames(out).replace(/\s{2,}/g, " ").trim();
    }

    function slotToText(slot) {
      if (!slot) return "";
      if (typeof slot === "string") return slot.trim();
      if (slot.kind === "pile") return slot.rows.join(" \\\\ ");
      if (slot.kind === "matrix") {
        const matrixRows = [];
        for (let r = 0; r < slot.rows; r++) {
          const rowCells = [];
          for (let c = 0; c < slot.cols; c++) {
            rowCells.push(slotToText(slot.cells[r * slot.cols + c]));
          }
          matrixRows.push(rowCells.join(" & "));
        }
        return "\\begin{matrix} " + matrixRows.join(" \\\\ ") + " \\end{matrix}";
      }
      if (slot.kind === "char") return String(slot.text || "");
      return String(slot.text || "").trim();
    }

    /**
     * Tách riêng các slot LINE và các ký tự toán tử CHAR bên trong một bản ghi TMPL.
     * Trong MTEF v5 chuẩn của MathType Windows, BigOpBoxClass (tmINTEG=15, tmSUM=16, tmPROD=17...)
     * và ParBoxClass (tmPAREN=1, tmBAR=4...) chứa cả các ô LINE lẫn ký tự toán tử/ngoặc CHAR
     * trước bản ghi END (0x00). Tách riêng giúp cận dưới/cận trên không bao giờ bị lẫn với ký tự ∫, ∑, ∏.
     */
    function splitTemplateSlots(slots) {
      const lineSlots = [];
      const charSlots = [];
      for (let i = 0; i < slots.length; i++) {
        const sl = slots[i];
        if (!sl) continue;
        if (sl.kind === "char") charSlots.push(sl);
        else lineSlots.push(sl);
      }
      return { lineSlots, charSlots };
    }

    function renderBigOpTemplate(cmd, variation, lineSlots) {
      const main = slotToText(lineSlots[0]);
      let lower = "";
      let upper = "";
      if (lineSlots.length >= 3) {
        lower = slotToText(lineSlots[1]);
        upper = slotToText(lineSlots[2]);
      } else if (lineSlots.length === 2) {
        const hasLowerFlag = (variation & 0x10) !== 0;
        const hasUpperFlag = (variation & 0x20) !== 0;
        if (hasUpperFlag && !hasLowerFlag) {
          upper = slotToText(lineSlots[1]);
        } else {
          lower = slotToText(lineSlots[1]);
        }
      }
      return (
        cmd +
        (lower ? "_" + formatLatexScriptArg(lower) : "") +
        (upper ? "^" + formatLatexScriptArg(upper) : "") +
        (main ? " " + main : "")
      );
    }

    /**
     * Chuyển đổi bản ghi TMPL sang LaTeX theo đúng bảng mã selector chính thức của MTEF v5
     * (Design Science / Wiris MathType 5/6/7 Specification):
     *   0=tmANGLE, 1=tmPAREN, 2=tmBRACE, 3=tmBRACK, 4=tmBAR, 5=tmDBAR, 6=tmFLOOR, 7=tmCEILING,
     *   10=tmROOT, 11=tmFRACT, 12=tmUBAR, 13=tmOBAR, 14=tmARROW,
     *   15=tmINTEG, 16=tmSUM, 17=tmPROD, 18=tmCOPROD, 19=tmUNION, 20=tmINTER,
     *   21=tmINTOP, 22=tmSUMOP, 23=tmLIM, 24=tmHBRACE, 25=tmHBRACK, 26=tmLDIV,
     *   27=tmSUB, 28=tmSUP, 29=tmSUBSUP, 30=tmDIRAC, 31=tmVEC, 32=tmTILDE, 33=tmHAT, 34=tmARC, 36=tmSTRIKE, 37=tmBOX
     */
    function renderTemplate(selector, variation, slots) {
      const { lineSlots, charSlots } = splitTemplateSlots(slots);
      const effectiveSlots = lineSlots.length > 0 ? lineSlots : slots;
      const s0 = slotToText(effectiveSlots[0]);
      const s1 = slotToText(effectiveSlots[1]);
      const s2 = slotToText(effectiveSlots[2]);

      switch (selector) {
        case 0: { // tmANGLE
          const hasLeft = variation === 0 || (variation & 0x01) !== 0;
          const hasRight = variation === 0 || (variation & 0x02) !== 0;
          return (hasLeft ? "\\left\\langle " : "\\left. ") + s0 + (hasRight ? " \\right\\rangle" : " \\right.");
        }
        case 1: { // tmPAREN
          if (effectiveSlots[0] && effectiveSlots[0].kind === "matrix") {
            return slotToText(effectiveSlots[0]).replace(/\{matrix\}/g, "{pmatrix}");
          }
          const hasLeft = variation === 0 || (variation & 0x01) !== 0;
          const hasRight = variation === 0 || (variation & 0x02) !== 0;
          return (hasLeft ? "\\left( " : "\\left. ") + s0 + (hasRight ? " \\right)" : " \\right.");
        }
        case 2:
        case 3: { // tmBRACE (2) / tmBRACK (3) — ưu tiên nhận diện chính xác từ ký tự CHAR ngoặc đi kèm
          const charTxt = charSlots.map((c) => c.text || "").join("");
          const isBraceByChar = charTxt.includes("{") || charTxt.includes("}") || charTxt.includes("\\{") || charTxt.includes("\\}");
          const isBrackByChar = charTxt.includes("[") || charTxt.includes("]");
          const isBrace = isBraceByChar ? true : isBrackByChar ? false : selector === 2;
          const hasLeft = variation === 0 || (variation & 0x01) !== 0;
          const hasRight = (variation & 0x02) !== 0;

          if (isBrace) {
            if (hasLeft && !hasRight && effectiveSlots[0] && (effectiveSlots[0].kind === "pile" || effectiveSlots[0].kind === "matrix")) {
              const body =
                effectiveSlots[0].kind === "pile"
                  ? effectiveSlots[0].rows.join(" \\\\ ")
                  : slotToText(effectiveSlots[0])
                      .replace(/^\\begin\{matrix\}\s*/, "")
                      .replace(/\s*\\end\{matrix\}$/, "");
              return "\\begin{cases} " + body + " \\end{cases}";
            }
            const leftB = hasLeft ? "\\left\\{" : "\\left.";
            const rightB = hasRight ? "\\right\\}" : "\\right.";
            return leftB + " " + s0 + " " + rightB;
          }

          if (effectiveSlots[0] && effectiveSlots[0].kind === "matrix") {
            return slotToText(effectiveSlots[0]).replace(/\{matrix\}/g, "{bmatrix}");
          }
          if (hasLeft && !hasRight && effectiveSlots[0] && effectiveSlots[0].kind === "pile") {
            return "\\left[ \\begin{array}{l} " + effectiveSlots[0].rows.join(" \\\\ ") + " \\end{array} \\right.";
          }
          const hasRightBrack = variation === 0 || (variation & 0x02) !== 0;
          return (hasLeft ? "\\left[ " : "\\left. ") + s0 + (hasRightBrack ? " \\right]" : " \\right.");
        }
        case 4: { // tmBAR (giá trị tuyệt đối |...| hoặc gạch thế cận F(x)|_a^b)
          const hasLeft = variation === 0 || (variation & 0x01) !== 0;
          const hasRight = variation === 0 || (variation & 0x02) !== 0;
          return (hasLeft ? "\\left| " : "\\left. ") + s0 + (hasRight ? " \\right|" : " \\right.");
        }
        case 5: { // tmDBAR
          const hasLeft = variation === 0 || (variation & 0x01) !== 0;
          const hasRight = variation === 0 || (variation & 0x02) !== 0;
          return (hasLeft ? "\\left\\| " : "\\left. ") + s0 + (hasRight ? " \\right\\|" : " \\right.");
        }
        case 6: // tmFLOOR
          return "\\left\\lfloor " + s0 + " \\right\\rfloor";
        case 7: // tmCEILING
          return "\\left\\lceil " + s0 + " \\right\\rceil";
        case 8: // tmLBLB
          return "\\left[ " + s0 + " \\right[";
        case 9: // tmRBRB
          return "\\left] " + s0 + " \\right]";
        case 10: // tmROOT (căn bậc hai: variation=0; căn bậc n: variation=1)
          return (variation & 0x01) && s1
            ? "\\sqrt[" + s1 + "]{" + s0 + "}"
            : "\\sqrt{" + s0 + "}";
        case 11: // tmFRACT (phân số chuẩn MTEF v5)
          return "\\frac{" + s0 + "}{" + s1 + "}";
        case 12: // tmUBAR (gạch chân)
          return "\\underline{" + s0 + "}";
        case 13: // tmOBAR (gạch ngang trên đầu)
          return "\\overline{" + s0 + "}";
        case 14: { // tmARROW (mũi tên có chữ trên/dưới hoặc mũi tên trên biểu thức)
          const isLeft = (variation & 0x01) !== 0;
          const isRight = (variation & 0x02) !== 0;
          if (s1) {
            if (isLeft && isRight) return "\\xleftrightarrow[" + s1 + "]{" + s0 + "}";
            if (isLeft) return "\\xleftarrow[" + s1 + "]{" + s0 + "}";
            return "\\xrightarrow[" + s1 + "]{" + s0 + "}";
          }
          if (isLeft && isRight) return "\\overleftrightarrow{" + s0 + "}";
          if (isLeft) return "\\overleftarrow{" + s0 + "}";
          return "\\overrightarrow{" + s0 + "}";
        }
        case 15: { // tmINTEG (tích phân chuẩn MTEF v5: BigOpBoxClass)
          // tvINT_1=0x01, tvINT_2=0x02, tvINT_3=0x03, tvINT_LOOP=0x04, tvINT_CW_LOOP=0x08, tvINT_CCW_LOOP=0x0c
          // tvBO_LOWER=0x10, tvBO_UPPER=0x20, tvBO_SUM=0x40
          const intCount = variation & 0x03;
          const hasLoop = (variation & 0x0c) !== 0;
          let cmd = "\\int";
          if (hasLoop) {
            cmd = intCount === 2 ? "\\oiint" : intCount === 3 ? "\\oiiint" : "\\oint";
          } else if (intCount === 2) {
            cmd = "\\iint";
          } else if (intCount === 3) {
            cmd = "\\iiint";
          } else if (intCount === 0 && charSlots.length > 0) {
            const opTxt = charSlots.map((c) => c.text).join("");
            if (opTxt.includes("\\oiint")) cmd = "\\oiint";
            else if (opTxt.includes("\\oint")) cmd = "\\oint";
            else if (opTxt.includes("\\iiint") || (opTxt.match(/\\int/g) || []).length >= 3) cmd = "\\iiint";
            else if (opTxt.includes("\\iint") || (opTxt.match(/\\int/g) || []).length === 2) cmd = "\\iint";
          }
          return renderBigOpTemplate(cmd, variation, lineSlots);
        }
        case 16: // tmSUM (tổng Sigma)
          return renderBigOpTemplate("\\sum", variation, lineSlots);
        case 17: // tmPROD (tích Pi)
          return renderBigOpTemplate("\\prod", variation, lineSlots);
        case 18: // tmCOPROD
          return renderBigOpTemplate("\\coprod", variation, lineSlots);
        case 19: // tmUNION
          return renderBigOpTemplate("\\bigcup", variation, lineSlots);
        case 20: // tmINTER
          return renderBigOpTemplate("\\bigcap", variation, lineSlots);
        case 21: { // tmINTOP (toán tử lớn kiểu tích phân)
          const opText = charSlots.map((c) => c.text).filter(Boolean).join("") || "\\int";
          return renderBigOpTemplate(opText, variation, lineSlots);
        }
        case 22: { // tmSUMOP (toán tử lớn kiểu tổng)
          const opText = charSlots.map((c) => c.text).filter(Boolean).join("") || "\\sum";
          return renderBigOpTemplate(opText, variation, lineSlots);
        }
        case 23: // tmLIM (giới hạn)
          return (s0 || "\\lim") + (s1 ? "_" + formatLatexScriptArg(s1) : "") + (s2 ? "^" + formatLatexScriptArg(s2) : "") + " ";
        case 24: // tmHBRACE (ngoặc ngang trên/dưới)
          return (variation & 0x01)
            ? "\\overbrace{" + s0 + "}" + (s1 ? "^" + formatLatexScriptArg(s1) : "")
            : "\\underbrace{" + s0 + "}" + (s1 ? "_" + formatLatexScriptArg(s1) : "");
        case 25: // tmHBRACK (ngoặc vuông ngang)
          return (variation & 0x01)
            ? "\\overbracket{" + s0 + "}" + (s1 ? "^" + formatLatexScriptArg(s1) : "")
            : "\\underbracket{" + s0 + "}" + (s1 ? "_" + formatLatexScriptArg(s1) : "");
        case 26: // tmLDIV (phép chia dài)
          return s1 ? s1 + " \\overline{)" + s0 + "}" : "\\overline{)" + s0 + "}";
        case 27: // tmSUB (chỉ số dưới: slot 0 = sub, slot 1 = L_NULL)
          return "_" + formatLatexScriptArg(s0 || s1);
        case 28: // tmSUP (số mũ: hỗ trợ cả chuẩn ScrBoxClass [L_NULL, sup] lẫn 1-slot [sup])
          return "^" + formatLatexScriptArg(s1 || s0);
        case 29: // tmSUBSUP (cả chỉ số dưới & số mũ)
          return (s0 ? "_" + formatLatexScriptArg(s0) : "") + (s1 ? "^" + formatLatexScriptArg(s1) : "");
        case 30: // tmDIRAC
          return "\\left\\langle " + s0 + " \\middle| " + s1 + " \\right\\rangle";
        case 31: { // tmVEC (mũi tên vectơ)
          const isLeft = (variation & 0x01) !== 0;
          const isRight = (variation & 0x02) !== 0;
          if (isLeft && isRight) return "\\overleftrightarrow{" + s0 + "}";
          if (isLeft && !isRight) return "\\overleftarrow{" + s0 + "}";
          return s0.length <= 1 ? "\\vec{" + s0 + "}" : "\\overrightarrow{" + s0 + "}";
        }
        case 32: // tmTILDE
          return s0.length <= 1 ? "\\tilde{" + s0 + "}" : "\\widetilde{" + s0 + "}";
        case 33: // tmHAT
          return s0.length <= 1 ? "\\hat{" + s0 + "}" : "\\widehat{" + s0 + "}";
        case 34: // tmARC
          return "\\overset{\\frown}{" + s0 + "}";
        case 36: // tmSTRIKE
          return "\\cancel{" + s0 + "}";
        case 37: // tmBOX
          return "\\boxed{" + s0 + "}";
        default:
          return effectiveSlots.map(slotToText).filter(Boolean).join(" ");
      }
    }

    function readRecordList(depth) {
      if (depth > 64) return [];
      const items = [];

      while (pos < limit) {
        const recStartPos = pos;
        const rawTag = readU8();
        let recType = rawTag;
        let opts = 0;

        if (mtefVersion < 5) {
          recType = rawTag & 0x0f;
          opts = (rawTag >> 4) & 0x0f;
        }

        if (recType === 0) {
          // END record: kết thúc danh sách bản ghi hiện tại
          break;
        }

        // FUTURE record (>= 100 trong MTEF 5): bỏ qua đúng độ dài khai báo
        if (mtefVersion >= 5 && recType >= 100) {
          const skipLen = readMtefUInt();
          pos = Math.min(limit, pos + skipLen);
          continue;
        }

        try {
          switch (recType) {
            case 1: { // LINE
              if (mtefVersion >= 5) opts = readU8();
              if (opts & 0x08) readNudge();
              if (opts & 0x04) readU16(); // line spacing
              if (opts & 0x02) skipEmbeddedRuler();
              if (opts & 0x01) {
                // L_NULL: slot rỗng, không có danh sách con và không có END
                items.push({ kind: "line", text: "" });
              } else {
                const children = readRecordList(depth + 1);
                if (children.length === 1 && (children[0].kind === "pile" || children[0].kind === "matrix")) {
                  items.push(children[0]);
                } else {
                  items.push({ kind: "line", text: joinLineChildren(children) });
                }
              }
              break;
            }

            case 2: { // CHAR
              if (mtefVersion >= 5) opts = readU8();
              if (opts & 0x08) readNudge();

              const rawTypeface = mtefVersion >= 5 ? readMtefUInt() : readU8();
              const typeface = mtefVersion >= 5 ? rawTypeface - 128 : rawTypeface;
              let mtCode = 0;
              let fontPos = 0;

              if (mtefVersion >= 5) {
                if (!(opts & 0x20)) mtCode = readU16();    // mtefOPT_CHAR_ENC_NO_MTCODE
                if (opts & 0x04) fontPos = readU8();       // mtefOPT_CHAR_ENC_CHAR_8
                else if (opts & 0x10) fontPos = readU16(); // mtefOPT_CHAR_ENC_CHAR_16
              } else {
                fontPos = readU16();
              }

              const embells = [];
              const hasEmbell = mtefVersion >= 5 ? (opts & 0x01) !== 0 : (opts & 0x02) !== 0;
              if (hasEmbell) {
                // Danh sách EMBELL kết thúc bằng END (0x00)
                const embRecords = readRecordList(depth + 1);
                embRecords.forEach((er) => {
                  if (er && er.kind === "embell") embells.push(er.embellType);
                });
              }

              const baseChar = mtCodeToLatex(mtCode, typeface, fontPos);
              const finalChar = embells.length > 0 && baseChar ? applyEmbellishments(baseChar, embells) : baseChar;
              const isFn = typeface === 2 && embells.length === 0 && /^[a-zA-Z]$/.test(finalChar);
              items.push({ kind: "char", text: finalChar, isFn });
              break;
            }

            case 3: { // TMPL (Template: tích phân, tổng, phân số, căn, mũ, ngoặc...)
              if (mtefVersion >= 5) opts = readU8();
              if (opts & 0x08) readNudge();
              const selector = readU8();
              let variation = readU8();
              if (variation & 0x80) {
                const hi = readU8();
                variation = (variation & 0x7f) | (hi << 8);
              }
              readU8(); // template-specific options
              // Đọc toàn bộ các ô con (LINE / CHAR) cho tới khi gặp END (0x00) để không lệch offset
              const slots = readRecordList(depth + 1);
              items.push({ kind: "text", text: renderTemplate(selector, variation, slots) });
              break;
            }

            case 4: { // PILE (xếp chồng nhiều dòng, dùng trong hệ phương trình)
              if (mtefVersion >= 5) opts = readU8();
              if (opts & 0x08) readNudge();
              readU8(); // halign
              readU8(); // valign
              if (opts & 0x02) skipEmbeddedRuler();
              const lines = readRecordList(depth + 1);
              items.push({ kind: "pile", rows: lines.map(slotToText) });
              break;
            }

            case 5: { // MATRIX
              if (mtefVersion >= 5) opts = readU8();
              if (opts & 0x08) readNudge();
              readU8(); // valign
              readU8(); // h_just
              readU8(); // v_just
              const rows = readU8();
              const cols = readU8();
              const rowPartBytes = Math.ceil((rows + 1) / 4);
              const colPartBytes = Math.ceil((cols + 1) / 4);
              pos = Math.min(limit, pos + rowPartBytes + colPartBytes);
              const cells = readRecordList(depth + 1);
              items.push({ kind: "matrix", rows, cols, cells });
              break;
            }

            case 6: { // EMBELL
              if (mtefVersion >= 5) opts = readU8();
              if (opts & 0x08) readNudge();
              const embellType = readU8();
              items.push({ kind: "embell", embellType });
              break;
            }

            case 7: // RULER
              skipRuler();
              break;

            case 8: // FONT_STYLE_DEF
              readMtefUInt();
              readU8();
              break;

            case 9: { // SIZE
              const lsize = readU8();
              if (lsize === 101) readI16();
              else if (lsize === 100) {
                readU8();
                readI16();
              } else {
                readU8();
              }
              break;
            }

            case 10: // FULL
            case 11: // SUB
            case 12: // SUB2
            case 13: // SYM
            case 14: // SUBSYM
              break;

            case 15: // COLOR
              readMtefUInt();
              break;

            case 16: { // COLOR_DEF
              const cOpts = readU8();
              const compCount = (cOpts & 0x01) ? 4 : 3; // CMYK vs RGB
              for (let c = 0; c < compCount && pos < limit; c++) readU16();
              if (cOpts & 0x04) readCString();
              break;
            }

            case 17: { // FONT_DEF (lưu bảng phông chữ để nhận diện Symbol / MT Extra khi typeface < 0)
              const encDefIndex = readMtefUInt();
              const fontName = readCString();
              fontDefs.push({ encDefIndex, name: fontName });
              break;
            }

            case 18: { // EQN_PREFS
              readU8(); // options
              const sizeCount = readU8();
              skipDimensionArray(sizeCount);
              const spaceCount = readU8();
              skipDimensionArray(spaceCount);
              const styleCount = readU8();
              for (let i = 0; i < styleCount && pos < limit; i++) {
                const fontDef = readMtefUInt();
                if (fontDef !== 0) readU8(); // char style
              }
              break;
            }

            case 19: { // ENCODING_DEF
              const encName = readCString();
              encodingDefs.push(encName);
              break;
            }

            default:
              // Bản ghi không xác định: bỏ qua an toàn mà không làm hỏng phần công thức đã giải mã
              break;
          }
        } catch (_recordErr) {
          // Bắt lỗi riêng từng bản ghi: đảm bảo con trỏ luôn tiến về phía trước và tiếp tục đọc công thức
          if (pos <= recStartPos && pos < limit) {
            pos = recStartPos + 1;
          }
        }
      }

      return items;
    }

    const topRecords = readRecordList(0);
    const latex = topRecords
      .map(slotToText)
      .filter(Boolean)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim();

    if (!latex) {
      throw new Error("Giải mã MTEF không thu được ký tự toán học nào.");
    }

    return { latex, isInline, mtefVersion };
  }

  function normalizePackagePath(partPath) {
    const clean = (partPath || "").trim().replace(/\\/g, "/");
    if (clean.startsWith("/")) return clean.toLowerCase();
    if (clean.startsWith("word/")) return ("/" + clean).toLowerCase();
    return ("/word/" + clean.replace(/^\.\//, "")).toLowerCase();
  }

  function getAttrByLocalName(el, localName) {
    if (!el || !el.attributes) return "";
    for (let i = 0; i < el.attributes.length; i++) {
      const attr = el.attributes[i];
      if (attr.localName === localName || attr.name === localName) {
        return attr.value || "";
      }
    }
    return "";
  }

  /**
   * Module độc lập: Chuyển đổi trực tiếp đối tượng MathType OLE (<w:object>)
   * sang chuỗi LaTeX $...$ ngay trong Word mà không cần cài MathType.
   */
  async function convertMathTypeToLatex(options) {
    if (!ensureWordAvailable() || state.isBusy) return null;

    const requestedScope = (options && options.scope) || state.scanScope || "selection";
    state.cancelRequested = false;
    setBusy(true, true);
    renderErrorReport([]);

    let totalFound = 0;
    let convertedCount = 0;
    let errorCount = 0;
    let autoSwitched = false;
    const errorItems = [];

    try {
      await Word.run(async (context) => {
        const target = await resolveTargetContainer(context, requestedScope);
        autoSwitched = target.autoSwitchedToBody;

        // 1. Lấy toàn bộ Flat OPC OOXML của vùng chọn hoặc toàn tài liệu
        const ooxmlRes = target.container.getOoxml();
        await context.sync();

        const parser = new DOMParser();
        const xmlDoc = parser.parseFromString(ooxmlRes.value || "", "application/xml");
        if (xmlDoc.querySelector("parsererror")) {
          throw new Error("Không thể phân tích cú pháp OOXML trả về từ Word.");
        }

        const wNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const allParts = Array.from(xmlDoc.getElementsByTagName("*")).filter(
          (el) => el.localName === "part"
        );

        // 2. Xây dựng ánh xạ quan hệ (r:id -> /word/embeddings/oleObject*.bin) và dữ liệu Base64
        const relMap = new Map();
        const binaryPartMap = new Map();
        let documentPart = null;

        allParts.forEach((part) => {
          const partName = (getAttrByLocalName(part, "name") || "").toLowerCase();
          if (partName === "/word/document.xml") {
            documentPart = part;
          } else if (partName.endsWith("document.xml.rels")) {
            const relNodes = Array.from(part.getElementsByTagName("*")).filter(
              (el) => el.localName === "Relationship"
            );
            relNodes.forEach((rel) => {
              const id = getAttrByLocalName(rel, "Id");
              const targetPath = getAttrByLocalName(rel, "Target");
              if (id && targetPath) {
                relMap.set(id, normalizePackagePath(targetPath));
              }
            });
          }

          const binNode = Array.from(part.children).find((c) => c.localName === "binaryData");
          if (binNode && partName) {
            binaryPartMap.set(partName, binNode.textContent || "");
          }
        });

        const searchRoot = documentPart || xmlDoc;

        // 3. Tìm tất cả thẻ <w:object> chứa <o:OLEObject ProgID="Equation.DSMT4" ...>
        const wObjects = Array.from(searchRoot.getElementsByTagName("*")).filter(
          (el) => el.localName === "object"
        );

        const mathTypeTargets = [];
        wObjects.forEach((wObj) => {
          const oleNode = Array.from(wObj.getElementsByTagName("*")).find(
            (el) => el.localName === "OLEObject"
          );
          if (!oleNode) return;
          const progId = getAttrByLocalName(oleNode, "ProgID");
          if (!MATHTYPE_PROGID_RE.test(progId)) return;

          const relId = getAttrByLocalName(oleNode, "id");
          mathTypeTargets.push({ wObj, oleNode, progId, relId });
        });

        totalFound = mathTypeTargets.length;
        if (totalFound === 0) {
          updateProgressUI(0, 0, 0, 0);
          return;
        }

        updateProgressUI(
          0,
          totalFound,
          0,
          0,
          "Đang giải mã MathType 0/" + totalFound + "..."
        );
        await yieldToUi();

        // 4. Giải mã nhị phân từng đối tượng MathType OLE và thay thế <w:object> -> <w:r><w:t>$...$</w:t></w:r>
        for (let idx = 0; idx < mathTypeTargets.length; idx++) {
          if (state.cancelRequested) break;

          const { wObj, progId, relId } = mathTypeTargets[idx];
          try {
            if (!relId) {
              throw new Error("Thiếu thuộc tính r:id trên thẻ OLEObject.");
            }
            const binPath = relMap.get(relId);
            if (!binPath || !binaryPartMap.has(binPath)) {
              throw new Error("Không tìm thấy tệp nhị phân OLE cho " + relId + ".");
            }

            const oleBytes = base64ToUint8Array(binaryPartMap.get(binPath));
            const nativeStream = extractEquationNativeFromCfb(oleBytes);
            const decoded = parseMtefToLatex(nativeStream);

            const latexWrapped = decoded.isInline
              ? "$" + decoded.latex + "$"
              : "$$" + decoded.latex + "$$";

            const parent = wObj.parentNode;
            if (!parent) continue;

            // Tạo thẻ văn bản <w:r><w:t xml:space="preserve">$...$</w:t></w:r>
            const newRun = xmlDoc.createElementNS(wNs, "w:r");
            const newText = xmlDoc.createElementNS(wNs, "w:t");
            newText.setAttribute("xml:space", "preserve");
            newText.textContent = latexWrapped;
            newRun.appendChild(newText);

            if (parent.localName === "r" && parent.parentNode) {
              // Kiểm tra xem thẻ <w:r> bao ngoài có chỉ chứa <w:object> (và tùy chọn <w:rPr>) không
              const meaningfulSiblings = Array.from(parent.children).filter(
                (ch) => ch !== wObj && ch.localName !== "rPr"
              );
              if (meaningfulSiblings.length === 0) {
                parent.parentNode.replaceChild(newRun, parent);
              } else {
                parent.replaceChild(newText, wObj);
              }
            } else {
              parent.replaceChild(newRun, wObj);
            }

            convertedCount += 1;
          } catch (itemErr) {
            errorCount += 1;
            errorItems.push({
              paragraphIndex: idx + 1,
              raw: "[" + progId + " · " + (relId || "no-id") + "]",
              latex: "",
              displayMode: false,
              message: itemErr && itemErr.message ? itemErr.message : String(itemErr)
            });
          }

          updateProgressUI(
            idx + 1,
            totalFound,
            convertedCount,
            errorCount,
            "Đang giải mã MathType " + (idx + 1) + "/" + totalFound + "..."
          );
          await yieldToUi();
        }

        // 5. Ghi lại OOXML đã thay thế vào Word
        if (convertedCount > 0) {
          const serializer = new XMLSerializer();
          const updatedOoxml = serializer.serializeToString(xmlDoc);
          target.container.insertOoxml(updatedOoxml, Word.InsertLocation.replace);
          await context.sync();
        }
      });

      renderErrorReport(errorItems);
      const prefix = autoSwitched ? "Tự động áp dụng cho toàn tài liệu. " : "";

      if (totalFound === 0) {
        showStatus(
          prefix + "Không tìm thấy đối tượng MathType (Equation.DSMT4/Equation.3) nào.",
          "warn"
        );
      } else {
        updateProgressUI(
          totalFound,
          totalFound,
          convertedCount,
          errorCount,
          "Hoàn tất giải mã " + convertedCount + "/" + totalFound + " đối tượng MathType"
        );
        showStatus(
          prefix +
            "Đã chuyển " +
            convertedCount +
            "/" +
            totalFound +
            " công thức MathType sang LaTeX $...$." +
            (errorCount > 0 ? " (" + errorCount + " đối tượng lỗi được bỏ qua)." : ""),
          errorCount > 0 ? "warn" : "success"
        );
      }

      return { totalFound, convertedCount, errorCount, errorItems };
    } catch (err) {
      updateProgressUI(0, 0, 0, 0);
      showStatus(
        "Lỗi chuyển đổi MathType: " + (err && err.message ? err.message : String(err)),
        "error"
      );
      return null;
    } finally {
      setBusy(false, false);
      state.cancelRequested = false;
    }
  }

  // Xuất module độc lập lên window để có thể gọi trực tiếp từ bên ngoài nếu cần
  window.convertMathTypeToLatex = convertMathTypeToLatex;

  /* ------------------------------------------------------------------------
   * 9. MODULE ĐỘC LẬP: CHUYỂN ĐỔI HÀNG LOẠT LATEX ($...$, $$...$$) SANG
   *    MATHTYPE OLE (Equation.DSMT4) — MÃ HÓA NHỊ PHÂN MTEF v5 + CFBF + PNG
   * ------------------------------------------------------------------------ */
  const MT_FN_TEXT = 1;
  const MT_FN_FUNCTION = 2;
  const MT_FN_VARIABLE = 3;
  const MT_FN_LCGREEK = 4;
  const MT_FN_UCGREEK = 5;
  const MT_FN_SYMBOL = 6;
  const MT_FN_VECTOR = 7;
  const MT_FN_NUMBER = 8;
  const MT_FN_EXPAND = 22; // fnEXPAND: typeface = 22 + 128 = 150 (0x96) bắt buộc cho ngoặc tự giãn trong TMPL

  // Bảng ánh xạ lệnh LaTeX sang ký tự Unicode & typeface chuẩn MTEF v5
  const LATEX_TO_MT_SYMBOL = {
    alpha: { ch: "α", code: 0x03b1, tf: MT_FN_LCGREEK },
    beta: { ch: "β", code: 0x03b2, tf: MT_FN_LCGREEK },
    gamma: { ch: "γ", code: 0x03b3, tf: MT_FN_LCGREEK },
    delta: { ch: "δ", code: 0x03b4, tf: MT_FN_LCGREEK },
    epsilon: { ch: "ε", code: 0x03b5, tf: MT_FN_LCGREEK },
    varepsilon: { ch: "ε", code: 0x03b5, tf: MT_FN_LCGREEK },
    zeta: { ch: "ζ", code: 0x03b6, tf: MT_FN_LCGREEK },
    eta: { ch: "η", code: 0x03b7, tf: MT_FN_LCGREEK },
    theta: { ch: "θ", code: 0x03b8, tf: MT_FN_LCGREEK },
    vartheta: { ch: "ϑ", code: 0x03d1, tf: MT_FN_LCGREEK },
    iota: { ch: "ι", code: 0x03b9, tf: MT_FN_LCGREEK },
    kappa: { ch: "κ", code: 0x03ba, tf: MT_FN_LCGREEK },
    lambda: { ch: "λ", code: 0x03bb, tf: MT_FN_LCGREEK },
    mu: { ch: "μ", code: 0x03bc, tf: MT_FN_LCGREEK },
    nu: { ch: "ν", code: 0x03bd, tf: MT_FN_LCGREEK },
    xi: { ch: "ξ", code: 0x03be, tf: MT_FN_LCGREEK },
    pi: { ch: "π", code: 0x03c0, tf: MT_FN_LCGREEK },
    rho: { ch: "ρ", code: 0x03c1, tf: MT_FN_LCGREEK },
    sigma: { ch: "σ", code: 0x03c3, tf: MT_FN_LCGREEK },
    tau: { ch: "τ", code: 0x03c4, tf: MT_FN_LCGREEK },
    upsilon: { ch: "υ", code: 0x03c5, tf: MT_FN_LCGREEK },
    phi: { ch: "φ", code: 0x03c6, tf: MT_FN_LCGREEK },
    varphi: { ch: "φ", code: 0x03c6, tf: MT_FN_LCGREEK },
    chi: { ch: "χ", code: 0x03c7, tf: MT_FN_LCGREEK },
    psi: { ch: "ψ", code: 0x03c8, tf: MT_FN_LCGREEK },
    omega: { ch: "ω", code: 0x03c9, tf: MT_FN_LCGREEK },
    Gamma: { ch: "Γ", code: 0x0393, tf: MT_FN_UCGREEK },
    Delta: { ch: "Δ", code: 0x0394, tf: MT_FN_UCGREEK },
    Theta: { ch: "Θ", code: 0x0398, tf: MT_FN_UCGREEK },
    Lambda: { ch: "Λ", code: 0x039b, tf: MT_FN_UCGREEK },
    Xi: { ch: "Ξ", code: 0x039e, tf: MT_FN_UCGREEK },
    Pi: { ch: "Π", code: 0x03a0, tf: MT_FN_UCGREEK },
    Sigma: { ch: "Σ", code: 0x03a3, tf: MT_FN_UCGREEK },
    Phi: { ch: "Φ", code: 0x03a6, tf: MT_FN_UCGREEK },
    Psi: { ch: "Ψ", code: 0x03a8, tf: MT_FN_UCGREEK },
    Omega: { ch: "Ω", code: 0x03a9, tf: MT_FN_UCGREEK },
    pm: { ch: "±", code: 0x00b1, tf: MT_FN_SYMBOL },
    mp: { ch: "∓", code: 0x2213, tf: MT_FN_SYMBOL },
    times: { ch: "×", code: 0x00d7, tf: MT_FN_SYMBOL },
    div: { ch: "÷", code: 0x00f7, tf: MT_FN_SYMBOL },
    cdot: { ch: "·", code: 0x22c5, tf: MT_FN_SYMBOL },
    ast: { ch: "∗", code: 0x2217, tf: MT_FN_SYMBOL },
    le: { ch: "≤", code: 0x2264, tf: MT_FN_SYMBOL },
    leq: { ch: "≤", code: 0x2264, tf: MT_FN_SYMBOL },
    ge: { ch: "≥", code: 0x2265, tf: MT_FN_SYMBOL },
    geq: { ch: "≥", code: 0x2265, tf: MT_FN_SYMBOL },
    ne: { ch: "≠", code: 0x2260, tf: MT_FN_SYMBOL },
    neq: { ch: "≠", code: 0x2260, tf: MT_FN_SYMBOL },
    approx: { ch: "≈", code: 0x2248, tf: MT_FN_SYMBOL },
    equiv: { ch: "≡", code: 0x2261, tf: MT_FN_SYMBOL },
    sim: { ch: "∼", code: 0x223c, tf: MT_FN_SYMBOL },
    infty: { ch: "∞", code: 0x221e, tf: MT_FN_SYMBOL },
    to: { ch: "→", code: 0x2192, tf: MT_FN_SYMBOL },
    rightarrow: { ch: "→", code: 0x2192, tf: MT_FN_SYMBOL },
    leftarrow: { ch: "←", code: 0x2190, tf: MT_FN_SYMBOL },
    leftrightarrow: { ch: "↔", code: 0x2194, tf: MT_FN_SYMBOL },
    Rightarrow: { ch: "⇒", code: 0x21d2, tf: MT_FN_SYMBOL },
    Leftarrow: { ch: "⇐", code: 0x21d0, tf: MT_FN_SYMBOL },
    Leftrightarrow: { ch: "⇔", code: 0x21d4, tf: MT_FN_SYMBOL },
    implies: { ch: "⇒", code: 0x21d2, tf: MT_FN_SYMBOL },
    impliedby: { ch: "⇐", code: 0x21d0, tf: MT_FN_SYMBOL },
    iff: { ch: "⇔", code: 0x21d4, tf: MT_FN_SYMBOL },
    Longrightarrow: { ch: "⇒", code: 0x21d2, tf: MT_FN_SYMBOL },
    Longleftarrow: { ch: "⇐", code: 0x21d0, tf: MT_FN_SYMBOL },
    Longleftrightarrow: { ch: "⇔", code: 0x21d4, tf: MT_FN_SYMBOL },
    in: { ch: "∈", code: 0x2208, tf: MT_FN_SYMBOL },
    notin: { ch: "∉", code: 0x2209, tf: MT_FN_SYMBOL },
    subset: { ch: "⊂", code: 0x2282, tf: MT_FN_SYMBOL },
    supset: { ch: "⊃", code: 0x2283, tf: MT_FN_SYMBOL },
    subseteq: { ch: "⊆", code: 0x2286, tf: MT_FN_SYMBOL },
    supseteq: { ch: "⊇", code: 0x2287, tf: MT_FN_SYMBOL },
    cup: { ch: "∪", code: 0x222a, tf: MT_FN_SYMBOL },
    cap: { ch: "∩", code: 0x2229, tf: MT_FN_SYMBOL },
    emptyset: { ch: "∅", code: 0x2205, tf: MT_FN_SYMBOL },
    varnothing: { ch: "∅", code: 0x2205, tf: MT_FN_SYMBOL },
    setminus: { ch: "∖", code: 0x2216, tf: MT_FN_SYMBOL },
    forall: { ch: "∀", code: 0x2200, tf: MT_FN_SYMBOL },
    exists: { ch: "∃", code: 0x2203, tf: MT_FN_SYMBOL },
    nexists: { ch: "∄", code: 0x2204, tf: MT_FN_SYMBOL },
    neg: { ch: "¬", code: 0x00ac, tf: MT_FN_SYMBOL },
    lnot: { ch: "¬", code: 0x00ac, tf: MT_FN_SYMBOL },
    land: { ch: "∧", code: 0x2227, tf: MT_FN_SYMBOL },
    lor: { ch: "∨", code: 0x2228, tf: MT_FN_SYMBOL },
    wedge: { ch: "∧", code: 0x2227, tf: MT_FN_SYMBOL },
    vee: { ch: "∨", code: 0x2228, tf: MT_FN_SYMBOL },
    partial: { ch: "∂", code: 0x2202, tf: MT_FN_SYMBOL },
    nabla: { ch: "∇", code: 0x2207, tf: MT_FN_SYMBOL },
    angle: { ch: "∠", code: 0x2220, tf: MT_FN_SYMBOL },
    perp: { ch: "⊥", code: 0x22a5, tf: MT_FN_SYMBOL },
    parallel: { ch: "∥", code: 0x2225, tf: MT_FN_SYMBOL },
    triangle: { ch: "△", code: 0x25b3, tf: MT_FN_SYMBOL },
    circ: { ch: "°", code: 0x00b0, tf: MT_FN_SYMBOL },
    dots: { ch: "…", code: 0x2026, tf: MT_FN_SYMBOL },
    ldots: { ch: "…", code: 0x2026, tf: MT_FN_SYMBOL },
    cdots: { ch: "⋯", code: 0x22ef, tf: MT_FN_SYMBOL },
    prime: { ch: "′", code: 0x2032, tf: MT_FN_SYMBOL },
    "{": { ch: "{", code: 0x007b, tf: MT_FN_SYMBOL },
    "}": { ch: "}", code: 0x007d, tf: MT_FN_SYMBOL },
    lbrace: { ch: "{", code: 0x007b, tf: MT_FN_SYMBOL },
    rbrace: { ch: "}", code: 0x007d, tf: MT_FN_SYMBOL },
    vert: { ch: "|", code: 0x007c, tf: MT_FN_SYMBOL },
    lvert: { ch: "|", code: 0x007c, tf: MT_FN_SYMBOL },
    rvert: { ch: "|", code: 0x007c, tf: MT_FN_SYMBOL },
    mid: { ch: "|", code: 0x007c, tf: MT_FN_SYMBOL, isSetBar: true },
    "|": { ch: "‖", code: 0x2016, tf: MT_FN_SYMBOL },
    "%": { ch: "%", code: 0x0025, tf: MT_FN_TEXT }
  };

  const LATEX_KNOWN_FUNCS = new Set([
    "sin", "cos", "tan", "cot", "sec", "csc",
    "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
    "log", "ln", "max", "min", "exp", "det", "deg",
    "gcd", "sup", "inf", "arg", "dim", "hom", "ker", "Pr"
  ]);

  const BLACKBOARD_MAP = {
    R: { ch: "ℝ", code: 0x211d },
    Z: { ch: "ℤ", code: 0x2124 },
    N: { ch: "ℕ", code: 0x2115 },
    Q: { ch: "ℚ", code: 0x211a },
    C: { ch: "ℂ", code: 0x2102 }
  };

  /**
   * Bộ ghi nhị phân tự động mở rộng dùng Uint8Array & DataView thuần.
   */
  function createBinaryWriter(initialCap) {
    let buf = new Uint8Array(initialCap || 256);
    let view = new DataView(buf.buffer);
    let len = 0;

    function ensure(extra) {
      if (len + extra <= buf.length) return;
      let nextSize = buf.length * 2;
      while (nextSize < len + extra) nextSize *= 2;
      const grown = new Uint8Array(nextSize);
      grown.set(buf.subarray(0, len));
      buf = grown;
      view = new DataView(buf.buffer);
    }

    return {
      u8(v) {
        ensure(1);
        buf[len++] = v & 0xff;
      },
      u16(v) {
        ensure(2);
        view.setUint16(len, v & 0xffff, true);
        len += 2;
      },
      u32(v) {
        ensure(4);
        view.setUint32(len, v >>> 0, true);
        len += 4;
      },
      bytes(arr) {
        ensure(arr.length);
        buf.set(arr, len);
        len += arr.length;
      },
      cstr(str) {
        ensure(str.length + 1);
        for (let i = 0; i < str.length; i++) {
          buf[len++] = str.charCodeAt(i) & 0xff;
        }
        buf[len++] = 0;
      },
      toUint8Array() {
        return buf.slice(0, len);
      }
    };
  }

  function uint8ArrayToBase64(bytes) {
    const chunkSize = 0x8000;
    let binary = "";
    for (let i = 0; i < bytes.length; i += chunkSize) {
      const slice = bytes.subarray(i, Math.min(i + chunkSize, bytes.length));
      binary += String.fromCharCode.apply(null, Array.from(slice));
    }
    return window.btoa(binary);
  }

  /**
   * Bộ phân tích cú pháp LaTeX -> Cây biểu thức toán học (AST) dùng chung
   * cho cả bộ mã hóa nhị phân MTEF v5 và bộ vẽ ảnh xem trước PNG trên Canvas.
   */
  function parseLatexToAst(rawLatex) {
    const src = normalizeLatexForConversion(rawLatex || "", { forWordOmml: false });
    if (!src) {
      throw new Error("Công thức LaTeX trống.");
    }

    // Quy ước độ rộng các lệnh khoảng trắng LaTeX (tính theo tỷ lệ * fontSize)
    const SPACE_CMD_EM = {
      ",": 0.17,
      ":": 0.22,
      ";": 0.28,
      " ": 0.30,
      "~": 0.30,
      quad: 1.0,
      qquad: 2.0
    };

    // Kiểm tra nhanh ngoặc nhọn cân bằng
    let braceDepth = 0;
    for (let i = 0; i < src.length; i++) {
      if (src[i] === "\\" && i + 1 < src.length) {
        i += 1;
        continue;
      }
      if (src[i] === "{") braceDepth += 1;
      else if (src[i] === "}") {
        braceDepth -= 1;
        if (braceDepth < 0) throw new Error("Thừa dấu ngoặc nhọn đóng '}'.");
      }
    }
    if (braceDepth !== 0) {
      throw new Error("Thiếu dấu ngoặc nhọn đóng '}' trong biểu thức LaTeX.");
    }

    let pos = 0;

    function skipSpaces() {
      while (pos < src.length && /\s/.test(src[pos])) pos += 1;
    }

    function readCommandName() {
      if (pos >= src.length || src[pos] !== "\\") return "";
      pos += 1;
      if (pos >= src.length) return "";
      if (!/[a-zA-Z]/.test(src[pos])) {
        return src[pos++];
      }
      const start = pos;
      while (pos < src.length && /[a-zA-Z]/.test(src[pos])) pos += 1;
      return src.slice(start, pos);
    }

    function readBracedRaw() {
      skipSpaces();
      if (pos >= src.length) {
        throw new Error("Thiếu tham số cho lệnh LaTeX.");
      }
      if (src[pos] !== "{") {
        if (src[pos] === "\\") return "\\" + readCommandName();
        return src[pos++];
      }
      pos += 1;
      let depth = 1;
      const start = pos;
      while (pos < src.length && depth > 0) {
        if (src[pos] === "\\" && pos + 1 < src.length) {
          pos += 2;
          continue;
        }
        if (src[pos] === "{") depth += 1;
        else if (src[pos] === "}") depth -= 1;
        if (depth > 0) pos += 1;
      }
      const inside = src.slice(start, pos);
      if (pos < src.length && src[pos] === "}") pos += 1;
      return inside;
    }

    function readOptionalBracketRaw() {
      skipSpaces();
      if (pos >= src.length || src[pos] !== "[") return null;
      pos += 1;
      let depth = 1;
      const start = pos;
      while (pos < src.length && depth > 0) {
        if (src[pos] === "[") depth += 1;
        else if (src[pos] === "]") depth -= 1;
        if (depth > 0) pos += 1;
      }
      const inside = src.slice(start, pos);
      if (pos < src.length && src[pos] === "]") pos += 1;
      return inside;
    }

    function readGroupNodes() {
      skipSpaces();
      if (pos >= src.length) {
        throw new Error("Thiếu nhóm biểu thức LaTeX.");
      }
      if (src[pos] === "{") {
        pos += 1;
        const nodes = parseSequence("}");
        if (pos >= src.length || src[pos] !== "}") {
          throw new Error("Thiếu dấu '}' đóng nhóm.");
        }
        pos += 1;
        return nodes;
      }
      const atom = parseAtom();
      return atom ? [atom] : [];
    }

    function readDelimiterChar() {
      skipSpaces();
      if (pos >= src.length) return ".";
      if (src[pos] === "\\") {
        const cmd = readCommandName();
        if (cmd === "{" || cmd === "lbrace") return "{";
        if (cmd === "}" || cmd === "rbrace") return "}";
        if (cmd === "lvert" || cmd === "rvert" || cmd === "vert") return "|";
        if (cmd === "|" || cmd === "lVert" || cmd === "rVert" || cmd === "Vert") return "‖";
        if (cmd === "langle") return "⟨";
        if (cmd === "rangle") return "⟩";
        if (cmd === "lfloor") return "⌊";
        if (cmd === "rfloor") return "⌋";
        if (cmd === "lceil") return "⌈";
        if (cmd === "rceil") return "⌉";
        return ".";
      }
      return src[pos++];
    }

    function isAtRightDelimiterCmd() {
      return (
        src.slice(pos, pos + 6) === "\\right" &&
        (pos + 6 >= src.length || !/[a-zA-Z]/.test(src[pos + 6]))
      );
    }

    function parseEnvironment(envName) {
      if (envName === "array") {
        skipSpaces();
        if (pos < src.length && src[pos] === "[") {
          readOptionalBracketRaw();
          skipSpaces();
        }
        if (pos < src.length && src[pos] === "{") {
          readBracedRaw();
        }
      }
      const endToken = "\\end{" + envName + "}";
      const endIdx = src.indexOf(endToken, pos);
      if (endIdx === -1) {
        throw new Error("Thiếu " + endToken + ".");
      }
      const bodyRaw = src.slice(pos, endIdx);
      pos = endIdx + endToken.length;

      // Tách hàng theo \\ và cột theo & ở cấp ngoặc 0
      const rowStrings = [];
      let cur = "";
      let depth = 0;
      for (let i = 0; i < bodyRaw.length; i++) {
        if (bodyRaw[i] === "{") depth += 1;
        else if (bodyRaw[i] === "}") depth = Math.max(0, depth - 1);
        if (depth === 0 && bodyRaw[i] === "\\" && bodyRaw[i + 1] === "\\") {
          rowStrings.push(cur.trim());
          cur = "";
          i += 1;
          continue;
        }
        cur += bodyRaw[i];
      }
      if (cur.trim()) rowStrings.push(cur.trim());

      const rows = rowStrings.map((rowStr) => {
        const cellStrings = [];
        let cell = "";
        let d = 0;
        for (let i = 0; i < rowStr.length; i++) {
          if (rowStr[i] === "\\" && i + 1 < rowStr.length) {
            cell += rowStr[i] + rowStr[i + 1];
            i += 1;
            continue;
          }
          if (rowStr[i] === "{") d += 1;
          else if (rowStr[i] === "}") d = Math.max(0, d - 1);
          if (d === 0 && rowStr[i] === "&") {
            cellStrings.push(cell.trim());
            cell = "";
            continue;
          }
          cell += rowStr[i];
        }
        cellStrings.push(cell.trim());
        return cellStrings.map((c) => (c ? parseLatexToAst(c) : []));
      });

      return { kind: "env", env: envName, rows };
    }

    function parseSubSupSuffix() {
      let sub = null;
      let sup = null;
      while (true) {
        skipSpaces();
        if (pos < src.length && src[pos] === "_" && !sub) {
          pos += 1;
          sub = readGroupNodes();
        } else if (pos < src.length && src[pos] === "^" && !sup) {
          pos += 1;
          sup = readGroupNodes();
        } else {
          break;
        }
      }
      return { sub, sup };
    }

    function parseAtom() {
      skipSpaces();
      if (pos >= src.length) return null;
      const ch = src[pos];

      if (ch === "{") {
        pos += 1;
        const inner = parseSequence("}");
        if (pos < src.length && src[pos] === "}") pos += 1;
        return { kind: "group", items: inner };
      }

      if (ch === "(") {
        // Kiểm tra xem có dấu ')' đóng tương ứng ở cùng cấp ngoặc không
        let scan = pos + 1;
        let pDepth = 1;
        let bDepth = 0;
        let matchedClose = -1;
        while (scan < src.length) {
          const c = src[scan];
          if (c === "\\" && scan + 1 < src.length) {
            scan += 2;
            continue;
          }
          if (c === "{") bDepth += 1;
          else if (c === "}") {
            if (bDepth === 0) break;
            bDepth -= 1;
          } else if (bDepth === 0) {
            if (c === "(") pDepth += 1;
            else if (c === ")") {
              pDepth -= 1;
              if (pDepth === 0) {
                matchedClose = scan;
                break;
              }
            }
          }
          scan += 1;
        }
        if (matchedClose !== -1) {
          pos += 1;
          const body = parseSequence(")");
          if (pos < src.length && src[pos] === ")") pos += 1;
          return { kind: "fence", left: "(", right: ")", body };
        }
        pos += 1;
        return { kind: "char", ch: "(", code: 0x0028, tf: MT_FN_SYMBOL };
      }

      // Ký tự dấu ngã '~' (không có '\' phía trước) là khoảng trắng không ngắt dòng chuẩn LaTeX
      if (ch === "~") {
        pos += 1;
        return { kind: "space", spaceCmd: "~", em: SPACE_CMD_EM["~"], ch: " ", code: 0x0020 };
      }

      if (ch === "\\") {
        const cmd = readCommandName();
        if (!cmd) return null;

        // Các lệnh khoảng trắng chuẩn LaTeX (\,, \:, \;, \ , \quad, \qquad)
        if (cmd === "," || cmd === ";" || cmd === ":" || cmd === " " || cmd === "quad" || cmd === "qquad") {
          return {
            kind: "space",
            spaceCmd: cmd,
            em: SPACE_CMD_EM[cmd] || 0.30,
            ch: " ",
            code: 0x0020
          };
        }

        // Dấu gạch đứng "sao cho" trong tập hợp (\mid hoặc \middle| / \middle\vert còn sót)
        if (cmd === "mid") {
          return { kind: "char", ch: "|", code: 0x007c, tf: MT_FN_SYMBOL, isSetBar: true };
        }
        if (cmd === "middle") {
          const midDelim = readDelimiterChar();
          const barCh = !midDelim || midDelim === "." ? "|" : midDelim;
          return {
            kind: "char",
            ch: barCh,
            code: barCh.charCodeAt(0),
            tf: MT_FN_SYMBOL,
            isSetBar: true
          };
        }

        if (
          cmd === "!" ||
          cmd === "displaystyle" ||
          cmd === "textstyle" ||
          cmd === "limits" ||
          cmd === "nolimits" ||
          cmd === "big" ||
          cmd === "Big" ||
          cmd === "bigg" ||
          cmd === "Bigg" ||
          cmd === "bigl" ||
          cmd === "Bigl" ||
          cmd === "biggl" ||
          cmd === "Biggl" ||
          cmd === "bigr" ||
          cmd === "Bigr" ||
          cmd === "biggr" ||
          cmd === "Biggr"
        ) {
          return null;
        }

        if (cmd === "frac" || cmd === "dfrac" || cmd === "tfrac") {
          const num = readGroupNodes();
          const den = readGroupNodes();
          return { kind: "frac", num, den };
        }

        if (cmd === "sqrt") {
          const degRaw = readOptionalBracketRaw();
          const body = readGroupNodes();
          const deg = degRaw ? parseLatexToAst(degRaw) : null;
          return { kind: "root", deg, body };
        }

        if (cmd === "left") {
          const leftDelim = readDelimiterChar();
          const body = parseSequence("\\right");
          if (isAtRightDelimiterCmd()) {
            pos += 6;
            const rightDelim = readDelimiterChar();
            return { kind: "fence", left: leftDelim, right: rightDelim, body };
          }
          return { kind: "fence", left: leftDelim, right: ".", body };
        }

        if (cmd === "begin") {
          const envName = readBracedRaw().trim();
          return parseEnvironment(envName);
        }

        if (
          cmd === "int" ||
          cmd === "iint" ||
          cmd === "iiint" ||
          cmd === "oint" ||
          cmd === "sum" ||
          cmd === "prod" ||
          cmd === "coprod" ||
          cmd === "bigcup" ||
          cmd === "bigcap"
        ) {
          const limits = parseSubSupSuffix();
          return { kind: "nary", op: cmd, sub: limits.sub, sup: limits.sup };
        }

        if (cmd === "lim") {
          const limits = parseSubSupSuffix();
          return { kind: "lim", sub: limits.sub, sup: limits.sup };
        }

        if (
          cmd === "vec" ||
          cmd === "overrightarrow" ||
          cmd === "overline" ||
          cmd === "bar" ||
          cmd === "underline" ||
          cmd === "hat" ||
          cmd === "widehat" ||
          cmd === "tilde" ||
          cmd === "widetilde" ||
          cmd === "dot" ||
          cmd === "ddot"
        ) {
          const body = readGroupNodes();
          return { kind: "accent", cmd, body };
        }

        if (cmd === "mathbb") {
          const raw = readBracedRaw().trim();
          const mapped = BLACKBOARD_MAP[raw];
          if (mapped) {
            return { kind: "char", ch: mapped.ch, code: mapped.code, tf: MT_FN_SYMBOL };
          }
          return { kind: "text", text: raw, tf: MT_FN_VECTOR };
        }

        if (cmd === "text" || cmd === "mathrm" || cmd === "operatorname" || cmd === "mathbf") {
          const raw = readBracedRaw();
          const tf =
            cmd === "operatorname"
              ? MT_FN_FUNCTION
              : cmd === "mathbf"
                ? MT_FN_VECTOR
                : MT_FN_TEXT;
          return { kind: "text", text: raw, tf };
        }

        if (LATEX_KNOWN_FUNCS.has(cmd)) {
          return { kind: "func", name: cmd };
        }

        if (LATEX_TO_MT_SYMBOL[cmd]) {
          const sym = LATEX_TO_MT_SYMBOL[cmd];
          const nodeOut = { kind: "char", ch: sym.ch, code: sym.code, tf: sym.tf };
          if (sym.isSetBar) nodeOut.isSetBar = true;
          return nodeOut;
        }

        // Fallback cho lệnh chữ chưa có trong bảng
        return { kind: "text", text: cmd, tf: MT_FN_FUNCTION };
      }

      // Ký tự thông thường
      pos += 1;
      if (/[a-zA-Z]/.test(ch)) {
        return { kind: "char", ch, code: ch.charCodeAt(0), tf: MT_FN_VARIABLE };
      }
      if (/[0-9]/.test(ch)) {
        return { kind: "char", ch, code: ch.charCodeAt(0), tf: MT_FN_NUMBER };
      }
      if (ch === "-") {
        return { kind: "char", ch: "−", code: 0x2212, tf: MT_FN_SYMBOL };
      }
      if (ch === "'") {
        return { kind: "char", ch: "′", code: 0x2032, tf: MT_FN_SYMBOL };
      }
      if (/[+=<>|[\]/!*,;:.]/.test(ch)) {
        return { kind: "char", ch, code: ch.charCodeAt(0), tf: MT_FN_SYMBOL };
      }
      return { kind: "char", ch, code: ch.charCodeAt(0), tf: MT_FN_TEXT };
    }

    function parseSequence(stopToken) {
      const list = [];
      while (pos < src.length) {
        skipSpaces();
        if (pos >= src.length) break;

        if (stopToken === "}" && src[pos] === "}") break;
        if (stopToken === ")" && src[pos] === ")") break;
        if (stopToken === "\\right" && isAtRightDelimiterCmd()) break;

        // Xử lý chỉ số trên/dưới ngay sau phần tử trước đó
        if (src[pos] === "_" || src[pos] === "^") {
          const scripts = parseSubSupSuffix();
          if (scripts.sub || scripts.sup) {
            list.push({ kind: "script", sub: scripts.sub, sup: scripts.sup });
          }
          continue;
        }

        const atom = parseAtom();
        if (atom) {
          list.push(atom);
          // Nếu atom không phải nary/lim đã tự đọc cận, kiểm tra _ và ^ liền sau
          if (atom.kind !== "nary" && atom.kind !== "lim") {
            const scripts = parseSubSupSuffix();
            if (scripts.sub || scripts.sup) {
              list.push({ kind: "script", sub: scripts.sub, sup: scripts.sup });
            }
          }
        }
      }
      return list;
    }

    return parseSequence(null);
  }

  /**
   * Mã hóa một mảng kích thước (Dimension Array) chuẩn MTEF v5 EQN_PREFS:
   * Toàn bộ các kích thước được nén liên tục thành 1 luồng nibble (4-bit, high nibble trước),
   * mỗi kích thước kết thúc bằng nibble 0xF, và CHỈ đệm thêm 1 nibble 0xF ở cuối mảng nếu tổng số nibble là lẻ.
   * unitCode: 2 = pt, 4 = %
   */
  function encodeMtefDimensionArray(dims) {
    const nibbles = [];
    for (let d = 0; d < dims.length; d++) {
      const unitCode = dims[d][0];
      const s = String(dims[d][1]);
      nibbles.push(unitCode & 0x0f);
      for (let i = 0; i < s.length; i++) {
        const c = s[i];
        if (c >= "0" && c <= "9") nibbles.push(c.charCodeAt(0) - 48);
        else if (c === ".") nibbles.push(0x0a);
        else if (c === "-") nibbles.push(0x0b);
      }
      nibbles.push(0x0f);
    }
    if (nibbles.length % 2 === 1) nibbles.push(0x0f);

    const out = [];
    for (let i = 0; i < nibbles.length; i += 2) {
      out.push(((nibbles[i] & 0x0f) << 4) | (nibbles[i + 1] & 0x0f));
    }
    return out;
  }

  /**
   * Bộ mã hóa nhị phân MTEF v5 (MathType Equation Format 5) sạch và tối giản từ cây AST:
   * - 5 byte Header: [5, 1, 0, 7, 0] (MTEF v5, Windows, MathType 7.0) + "DSMT7\0" + equationOptions
   * - Đặt bản ghi SIZE (FULL = 10) ngay trước dòng công thức chính
   * - Mọi bản ghi LINE / TMPL / PILE / MATRIX đóng chuẩn bằng END (0x00) và kết thúc toàn luồng bằng END (0x00)
   */
  function encodeAstToMtefV5(astNodes, options) {
    const displayMode = Boolean(options && options.displayMode);
    const w = createBinaryWriter(256);

    // 1. MTEF v5 Header sạch chuẩn Design Science MathType 7.4
    w.u8(5); // Byte 0: MTEF version 5
    w.u8(1); // Byte 1: Platform = Windows (1)
    w.u8(0); // Byte 2: Product = MathType (0)
    w.u8(7); // Byte 3: Product version = 7
    w.u8(0); // Byte 4: Product subversion = 0
    w.cstr("DSMT7"); // Chuỗi tên ứng dụng kết thúc bằng 0x00
    w.u8(displayMode ? 0 : 1); // 0 = display equation, 1 = inline equation

    // 2. Các byte chuyển cỡ chữ chuẩn MTEF v5: FULL = 0x0A (100%), SUB = 0x0B (~58%), SUB2 = 0x0C (~42%)
    const MTEF_SIZE_FULL = 0x0a;
    const MTEF_SIZE_SUB = 0x0b;
    const MTEF_SIZE_SUB2 = 0x0c;
    let sizeDepth = 0;

    function getSizeByteForDepth(depth) {
      if (depth <= 0) return MTEF_SIZE_FULL;
      if (depth === 1) return MTEF_SIZE_SUB;
      return MTEF_SIZE_SUB2;
    }

    // Đặt bản ghi SIZE (FULL = 0x0A) ngay trước nội dung chính
    w.u8(MTEF_SIZE_FULL);

    function writeChar(code, typeface) {
      w.u8(2); // CHAR record
      w.u8(0); // options: có MTCode 16-bit, không embellishment
      w.u8((typeface + 128) & 0xff); // MTEF v5 typeface = style + 128
      w.u16(code & 0xffff);
    }

    function writeNullLine() {
      w.u8(1);    // LINE record
      w.u8(0x01); // xfNULL / L_NULL (KHÔNG ghi byte END = 0x00)
    }

    function writeStandardLine(nodes) {
      w.u8(1); // LINE record
      w.u8(0); // options = 0x00
      if (nodes && nodes.length > 0) {
        writeNodeList(nodes);
      }
      w.u8(0); // END LINE = 0x00
    }

    function writeSubLine(nodes) {
      if (!nodes || nodes.length === 0) {
        writeNullLine();
        return;
      }
      const prevDepth = sizeDepth;
      sizeDepth = prevDepth + 1;
      w.u8(1); // LINE record
      w.u8(0); // options = 0x00
      // Chèn ngay byte SUB (0x0B) hoặc SUB2 (0x0C) vào đầu ô số mũ / chỉ số / cận
      w.u8(getSizeByteForDepth(sizeDepth));
      writeNodeList(nodes);
      w.u8(0); // END LINE = 0x00
      sizeDepth = prevDepth;
    }

    function writeLine(nodes) {
      if (!nodes || nodes.length === 0) {
        writeNullLine();
        return;
      }
      writeStandardLine(nodes);
    }

    function writeTemplate(selector, variation, slotWriters) {
      w.u8(3); // TMPL record (tag 0x03)
      w.u8(0); // options = 0x00
      w.u8(selector & 0xff);
      if (variation > 0x7f) {
        w.u8((variation & 0x7f) | 0x80);
        w.u8((variation >> 8) & 0xff);
      } else {
        w.u8(variation & 0x7f);
      }
      w.u8(0); // tmpl_opts = 0x00
      for (let i = 0; i < slotWriters.length; i++) {
        slotWriters[i]();
      }
      w.u8(0); // END TMPL = 0x00
    }

    function writePileFromRows(rows) {
      const safeRows = rows && rows.length > 0 ? rows : [[[]]];
      w.u8(4);    // Byte 0: PILE record (tag 0x04)
      w.u8(0x00); // Byte 1: options = 0x00
      w.u8(0x01); // Byte 2: halign = 0x01 (căn trái — bắt buộc trong khoảng 1..5)
      w.u8(0x04); // Byte 3: valign = 0x04 (căn giữa theo trục toán học)
      for (let r = 0; r < safeRows.length; r++) {
        const flattenedRow = [];
        const rowCells = safeRows[r] || [];
        rowCells.forEach((cell, cIdx) => {
          if (cIdx > 0) flattenedRow.push({ kind: "space", ch: " ", code: 0x0020 });
          if (Array.isArray(cell)) {
            cell.forEach((n) => flattenedRow.push(n));
          }
        });
        writeStandardLine(flattenedRow);
      }
      w.u8(0x00); // END PILE = 0x00
    }

    function writeFenceTemplate(selector, leftCode, rightCode, contentWriter) {
      const hasLeft = Boolean(leftCode);
      const hasRight = Boolean(rightCode);
      const variation = (hasLeft ? 0x01 : 0) | (hasRight ? 0x02 : 0);
      const children = [contentWriter];
      // Bắt buộc dùng typeface = 0x96 (fnEXPAND = 22 + 128) cho ký tự ngoặc CHAR bên trong TMPL
      // để MathType 7.4 tự động kéo giãn ngoặc theo chiều cao nội dung (phân số, hệ phương trình...)
      if (hasLeft) children.push(() => writeChar(leftCode, MT_FN_EXPAND));
      if (hasRight) children.push(() => writeChar(rightCode, MT_FN_EXPAND));
      writeTemplate(selector, variation, children);
    }

    function getDelimiterCode(delim) {
      switch (delim) {
        case "(": return 0x0028;
        case ")": return 0x0029;
        case "[": return 0x005b;
        case "]": return 0x005d;
        case "{":
        case "\\{": return 0x007b;
        case "}":
        case "\\}": return 0x007d;
        case "|": return 0x007c;
        case "‖":
        case "\\|": return 0x2016;
        case "⟨": return 0x2329;
        case "⟩": return 0x232a;
        case "⌊": return 0x230a;
        case "⌋": return 0x230b;
        case "⌈": return 0x2308;
        case "⌉": return 0x2309;
        default: return 0;
      }
    }

    function getFenceSelector(left, right) {
      const primary = left && left !== "." ? left : right;
      switch (primary) {
        case "(":
        case ")":
          return 1; // tmPAREN
        case "{":
        case "}":
        case "\\{":
        case "\\}":
          return 2; // tmBRACE
        case "[":
        case "]":
          return 3; // tmBRACK
        case "|":
          return 4; // tmBAR
        case "‖":
        case "\\|":
          return 5; // tmDBAR
        case "⟨":
        case "⟩":
          return 0; // tmANGLE
        case "⌊":
        case "⌋":
          return 6; // tmFLOOR
        case "⌈":
        case "⌉":
          return 7; // tmCEILING
        default:
          return 1; // tmPAREN
      }
    }

    function extractSingleStackEnv(nodes) {
      if (!Array.isArray(nodes)) return null;
      const significant = nodes.filter((n) => n && n.kind !== "space");
      if (significant.length !== 1) return null;
      const single = significant[0];
      if (single.kind === "group") return extractSingleStackEnv(single.items);
      if (
        single.kind === "env" &&
        (single.env === "array" || single.env === "aligned" || single.env === "gathered" || single.env === "cases")
      ) {
        return single;
      }
      return null;
    }

    function writeTextString(str, tf) {
      for (let i = 0; i < str.length; i++) {
        writeChar(str.charCodeAt(i), tf);
      }
    }

    function writeNode(node) {
      if (!node) return;
      switch (node.kind) {
        case "char":
          if (node.isSetBar) {
            writeChar(0x0020, MT_FN_TEXT);
            writeChar(node.code || 0x007c, node.tf || MT_FN_SYMBOL);
            writeChar(0x0020, MT_FN_TEXT);
          } else {
            writeChar(node.code, node.tf || MT_FN_VARIABLE);
          }
          break;

        case "space":
          if (node.spaceCmd === "qquad") {
            writeChar(0x2003, MT_FN_TEXT);
            writeChar(0x2003, MT_FN_TEXT);
          } else if (node.spaceCmd === "quad") {
            writeChar(0x2003, MT_FN_TEXT);
          } else {
            writeChar(0x0020, MT_FN_TEXT);
          }
          break;

        case "text":
          writeTextString(node.text || "", node.tf || MT_FN_TEXT);
          break;

        case "func":
          writeTextString(node.name || "", MT_FN_FUNCTION);
          break;

        case "group":
          writeNodeList(node.items || []);
          break;

        case "frac":
          // tmFRACT (11) chuẩn MTEF v5: slot 0 = tử số, slot 1 = mẫu số
          writeTemplate(11, 0, [
            () => writeStandardLine(node.num),
            () => writeStandardLine(node.den)
          ]);
          break;

        case "root": {
          // tmROOT (10) chuẩn MTEF v5: luôn đủ 2 ô con theo đúng thứ tự:
          // - Ô 1 (biểu thức dưới dấu căn): LINE chuẩn [0x01, 0x00, ...nội dung..., 0x00]
          // - Ô 2 (bậc căn): xfNULL [0x01, 0x01] (KHÔNG END) cho căn bậc hai (variation=0x00),
          //   hoặc LINE chứa bậc n với cỡ SUB (0x0B) cho căn bậc n (variation=0x01)
          const hasDeg = Boolean(node.deg && node.deg.length > 0);
          writeTemplate(10, hasDeg ? 0x01 : 0x00, [
            () => writeStandardLine(node.body),
            () => (hasDeg ? writeSubLine(node.deg) : writeNullLine())
          ]);
          if (hasDeg) {
            w.u8(getSizeByteForDepth(sizeDepth)); // Khôi phục cỡ chữ cha (0x0A FULL)
          }
          break;
        }

        case "script":
          if (node.sub && node.sup) {
            // tmSUBSUP (29) — ScrBoxClass: slot 0 = sub (0x0B/0x0C), slot 1 = sup (0x0B/0x0C)
            writeTemplate(29, 0, [
              () => writeSubLine(node.sub),
              () => writeSubLine(node.sup)
            ]);
            w.u8(getSizeByteForDepth(sizeDepth)); // Khôi phục cỡ chữ cha (0x0A FULL hoặc 0x0B SUB)
          } else if (node.sub) {
            // tmSUB (27) — ScrBoxClass: slot 0 = sub (0x0B/0x0C), slot 1 = L_NULL
            writeTemplate(27, 0, [
              () => writeSubLine(node.sub),
              () => writeNullLine()
            ]);
            w.u8(getSizeByteForDepth(sizeDepth)); // Khôi phục cỡ chữ cha (0x0A FULL hoặc 0x0B SUB)
          } else if (node.sup) {
            // tmSUP (28) — ScrBoxClass: slot 0 = L_NULL (sub trống), slot 1 = sup (0x0B/0x0C)
            writeTemplate(28, 0, [
              () => writeNullLine(),
              () => writeSubLine(node.sup)
            ]);
            w.u8(getSizeByteForDepth(sizeDepth)); // Khôi phục cỡ chữ cha (0x0A FULL hoặc 0x0B SUB)
          }
          break;

        case "fence": {
          const left = node.left && node.left !== "." ? node.left : "";
          const right = node.right && node.right !== "." ? node.right : "";
          const leftCode = getDelimiterCode(left);
          const rightCode = getDelimiterCode(right);
          const stackEnv = extractSingleStackEnv(node.body);

          if (!leftCode && !rightCode) {
            if (stackEnv) {
              writePileFromRows(stackEnv.rows);
            } else {
              writeNodeList(node.body || []);
            }
            break;
          }

          // Chuẩn MTEF v5: tmPAREN=1, tmBRACE=2, tmBRACK=3, tmBAR=4
          // Con 1: LINE chuẩn (hoặc PILE nếu bọc hệ phương trình \begin{array} / \begin{cases})
          // Con 2 (nếu tvFENCE_L): CHAR ngoặc trái [0x02, 0x00, 0x96, lo, hi] (typeface = 0x96 fnEXPAND)
          // Con 3 (nếu tvFENCE_R): CHAR ngoặc phải [0x02, 0x00, 0x96, lo, hi] (typeface = 0x96 fnEXPAND)
          const selector = getFenceSelector(left, right);
          writeFenceTemplate(selector, leftCode, rightCode, () => {
            if (stackEnv) {
              writePileFromRows(stackEnv.rows);
            } else {
              writeStandardLine(node.body);
            }
          });
          break;
        }

        case "nary": {
          // Bảng selector BigOpBoxClass chuẩn MTEF v5:
          // tmINTEG=15, tmSUM=16, tmPROD=17, tmCOPROD=18, tmUNION=19, tmINTER=20
          let selector = 15; // tmINTEG
          let variation = 0x01; // tvINT_1
          let opCode = 0x222b;  // ∫
          if (node.op === "iint") {
            variation = 0x02; // tvINT_2
            opCode = 0x222c;
          } else if (node.op === "iiint") {
            variation = 0x03; // tvINT_3
            opCode = 0x222d;
          } else if (node.op === "oint") {
            variation = 0x05; // tvINT_1 | tvINT_LOOP
            opCode = 0x222e;
          } else if (node.op === "sum") {
            selector = 16;
            variation = 0x00;
            opCode = 0x2211;
          } else if (node.op === "prod") {
            selector = 17;
            variation = 0x00;
            opCode = 0x220f;
          } else if (node.op === "coprod") {
            selector = 18;
            variation = 0x00;
            opCode = 0x2210;
          } else if (node.op === "bigcup") {
            selector = 19;
            variation = 0x00;
            opCode = 0x22c3;
          } else if (node.op === "bigcap") {
            selector = 20;
            variation = 0x00;
            opCode = 0x22c2;
          }

          if (node.sub) variation |= 0x10; // tvBO_LOWER
          if (node.sup) variation |= 0x20; // tvBO_UPPER

          const hasLimits = Boolean(node.sub || node.sup);
          // Slot 0 = integrand (L_NULL để nối tiếp tự nhiên), Slot 1 = cận dưới (0x0B), Slot 2 = cận trên (0x0B), Slot 3 = toán tử CHAR (0x0A FULL)
          writeTemplate(selector, variation, [
            () => writeNullLine(),
            () => (node.sub ? writeSubLine(node.sub) : writeNullLine()),
            () => (node.sup ? writeSubLine(node.sup) : writeNullLine()),
            () => {
              if (hasLimits) w.u8(getSizeByteForDepth(sizeDepth));
              writeChar(opCode, MT_FN_SYMBOL);
            }
          ]);
          if (hasLimits) {
            w.u8(getSizeByteForDepth(sizeDepth)); // Khôi phục cỡ chữ cha (0x0A FULL) ngay sau TMPL
          }
          break;
        }

        case "lim": {
          // tmLIM (23) chuẩn MTEF v5: slot 0 = "lim", slot 1 = cận dưới (0x0B), slot 2 = cận trên (0x0B)
          const hasLimSubSup = Boolean(node.sub || node.sup);
          writeTemplate(23, 0, [
            () => {
              w.u8(1);
              w.u8(0);
              writeTextString("lim", MT_FN_FUNCTION);
              w.u8(0);
            },
            () => (node.sub ? writeSubLine(node.sub) : writeNullLine()),
            () => (node.sup ? writeSubLine(node.sup) : writeNullLine())
          ]);
          if (hasLimSubSup) {
            w.u8(getSizeByteForDepth(sizeDepth)); // Khôi phục cỡ chữ cha (0x0A FULL) ngay sau TMPL
          }
          break;
        }

        case "accent": {
          let selector = 31; // tmVEC
          if (node.cmd === "overline" || node.cmd === "bar") selector = 13; // tmOBAR
          else if (node.cmd === "underline") selector = 12; // tmUBAR
          else if (node.cmd === "tilde" || node.cmd === "widetilde") selector = 32; // tmTILDE
          else if (node.cmd === "hat" || node.cmd === "widehat") selector = 33; // tmHAT
          else if (node.cmd === "vec" || node.cmd === "overrightarrow") selector = 31; // tmVEC
          else selector = 33;
          writeTemplate(selector, 0, [() => writeStandardLine(node.body)]);
          break;
        }

        case "env": {
          const rows = node.rows || [];
          const rowCount = rows.length || 1;
          const colCount = Math.max(1, ...rows.map((r) => r.length));

          function writeMatrixRecord() {
            w.u8(5); // MATRIX record
            w.u8(0); // options
            w.u8(1); // valign: center
            w.u8(1); // h_just: center
            w.u8(1); // v_just: center
            w.u8(rowCount & 0xff);
            w.u8(colCount & 0xff);
            const rowPartBytes = Math.ceil((rowCount + 1) / 4);
            const colPartBytes = Math.ceil((colCount + 1) / 4);
            for (let i = 0; i < rowPartBytes + colPartBytes; i++) w.u8(0);
            for (let r = 0; r < rowCount; r++) {
              for (let c = 0; c < colCount; c++) {
                const cellNodes = (rows[r] && rows[r][c]) || [];
                writeStandardLine(cellNodes);
              }
            }
            w.u8(0); // END MATRIX
          }

          if (node.env === "cases") {
            // Hệ phương trình \begin{cases}: tmBRACE (selector=2, variation=0x01)
            // Con 1: PILE (halign=1, valign=4), Con 2: CHAR '{' [0x02, 0x00, 0x96, 0x7B, 0x00], END (0x00)
            writeFenceTemplate(2, 0x007b, 0, () => writePileFromRows(rows));
          } else if (node.env === "pmatrix") {
            writeFenceTemplate(1, 0x0028, 0x0029, () => {
              w.u8(1);
              w.u8(0);
              writeMatrixRecord();
              w.u8(0);
            });
          } else if (node.env === "bmatrix") {
            writeFenceTemplate(3, 0x005b, 0x005d, () => {
              w.u8(1);
              w.u8(0);
              writeMatrixRecord();
              w.u8(0);
            });
          } else if (node.env === "vmatrix") {
            writeFenceTemplate(4, 0x007c, 0x007c, () => {
              w.u8(1);
              w.u8(0);
              writeMatrixRecord();
              w.u8(0);
            });
          } else if (node.env === "Vmatrix") {
            writeFenceTemplate(5, 0x2016, 0x2016, () => {
              w.u8(1);
              w.u8(0);
              writeMatrixRecord();
              w.u8(0);
            });
          } else if (node.env === "aligned" || node.env === "gathered" || (node.env === "array" && colCount <= 1)) {
            writePileFromRows(rows);
          } else {
            writeMatrixRecord();
          }
          break;
        }

        default:
          break;
      }
    }

    function writeNodeList(nodes) {
      for (let i = 0; i < nodes.length; i++) {
        writeNode(nodes[i]);
      }
    }

    // 5. Dòng công thức chính (top-level LINE) + END toàn gói MTEF
    writeLine(astNodes);
    w.u8(0); // END MTEF

    return w.toUint8Array();
  }

  /**
   * CLSID chuẩn của Design Science / Wiris MathType 7.4 (Equation.DSMT4) theo thứ tự Little-Endian:
   * {0002CE03-0000-0000-C000-000000000046}
   */
  const MATHTYPE7_CLSID = new Uint8Array([
    0x03, 0xce, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00,
    0xc0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46
  ]);

  /**
   * Đệm luồng dữ liệu nhị phân bằng byte 0x00 lên tối thiểu 4096 bytes (bội số của 512 bytes)
   * để mọi luồng trong tệp OLE2 CFBF đều nằm hoàn toàn trong các FAT Sector chuẩn (không dùng MiniFAT).
   */
  function padStreamToFat4096(rawBytes) {
    const paddedLen = Math.max(4096, Math.ceil(rawBytes.length / 512) * 512);
    const out = new Uint8Array(paddedLen); // Khởi tạo toàn bộ bằng 0x00
    out.set(rawBytes, 0);
    return out;
  }

  /**
   * Đóng gói luồng byte MTEF v5 vào cấu trúc chuẩn luồng "Equation Native"
   * (Header 28-byte EQNOLEFILEHDR chuẩn Design Science MathType 7.4:
   *  cbHdr = 28, version = 0x00020000, cf = 0xC10C, cbObject = độ dài MTEF thực tế, reserved1..4 = 0).
   * Đệm đủ tối thiểu 4096 bytes (bội số 512 bytes) để lưu hoàn toàn trong FAT Sector chuẩn.
   */
  function wrapMtefInEquationNative(mtefBytes) {
    const rawLen = 28 + mtefBytes.length;
    const paddedLen = Math.max(4096, Math.ceil(rawLen / 512) * 512);
    const out = new Uint8Array(paddedLen); // Mặc định khởi tạo toàn bộ là 0x00
    const dv = new DataView(out.buffer);
    dv.setUint16(0, 28, true);               // cbHdr = 28 bytes (0x1C, 0x00)
    dv.setUint32(2, 0x00020000, true);       // version = 0x00020000 (0x00, 0x00, 0x02, 0x00)
    dv.setUint16(6, 0xc10c, true);           // cf = 0xC10C (chuẩn Design Science MathType)
    dv.setUint32(8, mtefBytes.length, true); // cbObject = đúng độ dài thực tế của mảng MTEF v5 (không tính padding)
    dv.setUint32(12, 0, true);               // reserved1
    dv.setUint32(16, 0, true);               // reserved2
    dv.setUint32(20, 0, true);               // reserved3
    dv.setUint32(24, 0, true);               // reserved4
    out.set(mtefBytes, 28);
    return out;
  }

  /**
   * Tạo luồng "\x01CompObj" chuẩn OLE2 cho MathType 7.4 (đệm đủ 4096 bytes vào FAT Sector):
   * - Header: 01 00 FE FF 03 0A 00 00 FF FF FF FF
   * - CLSID: {0002CE03-0000-0000-C000-000000000046}
   * - UserType: "MathType 7.0 Equation\0"
   * - ClipboardFormat: "Equation Native\0"
   * - ProgID: "Equation.DSMT4\0"
   */
  function buildCompObjStream() {
    const w = createBinaryWriter(160);
    const userType = "MathType 7.0 Equation";
    const clipFormat = "Equation Native";
    const progId = "Equation.DSMT4";

    // Header chuẩn 12 bytes: 01 00 FE FF 03 0A 00 00 FF FF FF FF
    w.bytes(new Uint8Array([
      0x01, 0x00, 0xfe, 0xff,
      0x03, 0x0a, 0x00, 0x00,
      0xff, 0xff, 0xff, 0xff
    ]));

    // 16-byte CLSID chuẩn Design Science / Wiris MathType 7.4 ({0002CE03-...})
    w.bytes(MATHTYPE7_CLSID);

    // AnsiUserType: "MathType 7.0 Equation\0"
    w.u32(userType.length + 1);
    w.cstr(userType);

    // AnsiClipboardFormat: "Equation Native\0" (định danh Clipboard Format chuẩn của MathType)
    w.u32(clipFormat.length + 1);
    w.cstr(clipFormat);

    // Reserved1 (ProgID): "Equation.DSMT4\0"
    w.u32(progId.length + 1);
    w.cstr(progId);

    // Khối Unicode kết thúc chuẩn CompObjStream
    w.u32(0x71b239f4); // Unicode marker
    w.u32(0); // UnicodeUserType length = 0
    w.u32(0); // UnicodeClipboardFormat length = 0
    w.u32(0); // Reserved2 length = 0

    return padStreamToFat4096(w.toUint8Array());
  }

  /**
   * Tạo luồng "\x01Ole" chuẩn OLE2 Embedded Object (20 bytes đầu chuẩn MS-OLEDS,
   * đệm đủ 4096 bytes vào FAT Sector để không dùng MiniFAT).
   */
  function buildOleStream() {
    const raw = new Uint8Array([
      0x01, 0x00, 0x00, 0x02,
      0x00, 0x00, 0x00, 0x00,
      0x00, 0x00, 0x00, 0x00,
      0x00, 0x00, 0x00, 0x00,
      0x00, 0x00, 0x00, 0x00
    ]);
    return padStreamToFat4096(raw);
  }

  /**
   * Đóng gói đầy đủ 3 luồng bắt buộc ("\x01CompObj", "\x01Ole", "Equation Native")
   * vào tệp nhị phân chuẩn OLE2 Compound File Binary Format (CFBF v3 — 512-byte sectors):
   * - Cả 3 luồng đều được đệm tối thiểu 4096 bytes và lưu trực tiếp trong FAT Sector thường (không dùng MiniFAT).
   * - Root Entry (SID 0) mang đúng CLSID {0002CE03-0000-0000-C000-000000000046} tại offset 0x50.
   * - Cây đỏ-đen (Red-Black Tree) dưới Root Entry hợp lệ tuyệt đối theo chuẩn MS-CFB:
   *   Root(0).child = 1 ("\x01CompObj", Black, len 8) -> Left = 2 ("\x01Ole", Red, len 4), Right = 3 ("Equation Native", Red, len 15).
   */
  function buildOleCfbWithEquationNative(nativeBytes) {
    const SECTOR_SIZE = 512;
    const MINI_CUTOFF = 4096;
    const FREESECT = 0xffffffff;
    const ENDOFCHAIN = 0xfffffffe;
    const FATSECT = 0xfffffffd;
    const NOSTREAM = 0xffffffff;

    const compObjBytes = buildCompObjStream();
    const oleBytes = buildOleStream();
    const eqNativeBytes =
      nativeBytes && nativeBytes.length >= MINI_CUTOFF && nativeBytes.length % SECTOR_SIZE === 0
        ? nativeBytes
        : padStreamToFat4096(nativeBytes || new Uint8Array(0));

    const streams = [
      { name: "\x01CompObj", data: compObjBytes, dirIdx: 1 },
      { name: "\x01Ole", data: oleBytes, dirIdx: 2 },
      { name: "Equation Native", data: eqNativeBytes, dirIdx: 3 }
    ];

    // Cấp phát các sector 512-byte thuần FAT (không dùng MiniFAT / MiniStream):
    // Sector 0: FAT #0
    // Sector 1: Directory (4 entries x 128 bytes = 512 bytes)
    // Sector 2..: lần lượt các chuỗi FAT Sector của \x01CompObj, \x01Ole, Equation Native
    const fat = [];
    const dataSectors = [];
    const fatSectorIndices = [];

    function allocChain(payloadBytes) {
      const count = Math.max(1, Math.ceil(payloadBytes.length / SECTOR_SIZE));
      const startSect = dataSectors.length;
      for (let i = 0; i < count; i++) {
        const sec = new Uint8Array(SECTOR_SIZE);
        const srcOff = i * SECTOR_SIZE;
        sec.set(payloadBytes.subarray(srcOff, Math.min(srcOff + SECTOR_SIZE, payloadBytes.length)));
        dataSectors.push(sec);
        fat.push(i === count - 1 ? ENDOFCHAIN : startSect + i + 1);
      }
      return { startSect, count };
    }

    // Sector 0 = FAT #0, Sector 1 = Directory
    dataSectors.push(new Uint8Array(SECTOR_SIZE));
    fat.push(FATSECT);
    fatSectorIndices.push(0);

    dataSectors.push(new Uint8Array(SECTOR_SIZE));
    fat.push(ENDOFCHAIN);

    // Cấp phát toàn bộ 3 luồng (>= 4096 bytes) vào FAT thường
    const streamMeta = new Map();
    streams.forEach((st) => {
      const alloc = allocChain(st.data);
      streamMeta.set(st.dirIdx, { start: alloc.startSect, size: st.data.length });
    });

    // Nếu công thức quá lớn vượt quá 128 sector, cấp thêm FAT sector tự động
    while (fat.length > fatSectorIndices.length * 128) {
      const extraFatIdx = dataSectors.length;
      dataSectors.push(new Uint8Array(SECTOR_SIZE));
      fat.push(FATSECT);
      fatSectorIndices.push(extraFatIdx);
    }

    // Ghi toàn bộ bảng FAT vào các FAT sector tương ứng
    for (let fIdx = 0; fIdx < fatSectorIndices.length; fIdx++) {
      const sec = dataSectors[fatSectorIndices[fIdx]];
      const fv = new DataView(sec.buffer);
      for (let i = 0; i < 128; i++) {
        const entryIdx = fIdx * 128 + i;
        fv.setUint32(i * 4, entryIdx < fat.length ? fat[entryIdx] : FREESECT, true);
      }
    }

    // Ghi Directory Entries vào Sector 1 (4 entries x 128 bytes = 512 bytes)
    const dirSector = dataSectors[1];
    function writeDirEntry(slotIdx, name, objType, color, leftId, rightId, childId, startSect, size, clsidBytes) {
      const off = slotIdx * 128;
      const dv = new DataView(dirSector.buffer, off, 128);
      for (let i = 0; i < name.length && i < 31; i++) {
        dv.setUint16(i * 2, name.charCodeAt(i), true);
      }
      dv.setUint16(name.length * 2, 0, true);
      dv.setUint16(64, (name.length + 1) * 2, true); // Name length in bytes (UTF-16LE + NUL)
      dv.setUint8(66, objType);                      // 5 = Root Storage, 2 = Stream
      dv.setUint8(67, color);                        // 0 = Red, 1 = Black
      dv.setUint32(68, leftId, true);                // Left Sibling SID
      dv.setUint32(72, rightId, true);               // Right Sibling SID
      dv.setUint32(76, childId, true);               // Child SID
      if (clsidBytes) {
        dirSector.set(clsidBytes, off + 80);         // CLSID tại offset 0x50 (byte 80)
      }
      dv.setUint32(116, startSect, true);            // Starting Sector Location
      dv.setUint32(120, size >>> 0, true);           // Stream Size (32-bit low)
      dv.setUint32(124, 0, true);                    // Stream Size (32-bit high = 0 cho CFBF v3)
    }

    // Entry 0: Root Entry — CLSID {0002CE03-0000-0000-C000-000000000046}, không dùng MiniStream (ENDOFCHAIN, size = 0)
    // Cây đỏ-đen chuẩn MS-CFB theo độ dài tên: "\x01Ole" (4) < "\x01CompObj" (8) < "Equation Native" (15)
    writeDirEntry(0, "Root Entry", 5, 1, NOSTREAM, NOSTREAM, 1, ENDOFCHAIN, 0, MATHTYPE7_CLSID);
    const m1 = streamMeta.get(1);
    const m2 = streamMeta.get(2);
    const m3 = streamMeta.get(3);
    writeDirEntry(1, "\x01CompObj", 2, 1, 2, 3, NOSTREAM, m1.start, m1.size, null);
    writeDirEntry(2, "\x01Ole", 2, 0, NOSTREAM, NOSTREAM, NOSTREAM, m2.start, m2.size, null);
    writeDirEntry(3, "Equation Native", 2, 0, NOSTREAM, NOSTREAM, NOSTREAM, m3.start, m3.size, null);

    // Header 512 bytes chuẩn CFBF v3 (không dùng MiniFAT)
    const header = new Uint8Array(SECTOR_SIZE);
    const hv = new DataView(header.buffer);
    header.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0); // Magic signature
    hv.setUint16(24, 0x003e, true);                 // Minor version (0x003E)
    hv.setUint16(26, 0x0003, true);                 // Major version 3
    hv.setUint16(28, 0xfffe, true);                 // Little-endian byte order
    hv.setUint16(30, 9, true);                      // Sector shift (2^9 = 512)
    hv.setUint16(32, 6, true);                      // Mini-sector shift (2^6 = 64)
    hv.setUint32(40, 0, true);                      // Number of Directory sectors (0 cho v3)
    hv.setUint32(44, fatSectorIndices.length, true);// Number of FAT sectors
    hv.setUint32(48, 1, true);                      // First Directory sector = 1
    hv.setUint32(52, 0, true);                      // Transaction signature = 0
    hv.setUint32(56, MINI_CUTOFF, true);            // Mini stream cutoff = 4096
    hv.setUint32(60, ENDOFCHAIN, true);             // First MiniFAT sector = ENDOFCHAIN (không dùng MiniFAT)
    hv.setUint32(64, 0, true);                      // Number of MiniFAT sectors = 0
    hv.setUint32(68, ENDOFCHAIN, true);             // First DIFAT sector = ENDOFCHAIN
    hv.setUint32(72, 0, true);                      // Number of DIFAT sectors = 0

    // DIFAT array (109 entries): liệt kê các FAT sector, còn lại FREESECT
    for (let i = 0; i < 109; i++) {
      hv.setUint32(76 + i * 4, i < fatSectorIndices.length ? fatSectorIndices[i] : FREESECT, true);
    }

    // Gộp Header + tất cả các Sector thành tệp OLE2 hoàn chỉnh
    const total = new Uint8Array((1 + dataSectors.length) * SECTOR_SIZE);
    total.set(header, 0);
    for (let i = 0; i < dataSectors.length; i++) {
      total.set(dataSectors[i], (i + 1) * SECTOR_SIZE);
    }
    return total;
  }

  /**
   * Vẽ nhanh hình ảnh xem trước PNG Base64 từ cây AST trên HTML5 <canvas> ẩn
   * dùng font Times New Roman sắc nét (tỷ lệ 2x DPI, không bị lỗi taint canvas).
   */
  /**
   * Ngưỡng chiều rộng tối thiểu (tỉ lệ theo fontSize) cho ký hiệu Unicode vẽ bằng Cambria Math
   * nhằm khắc phục sai lệch đo glyph (đặc biệt trên macOS/WKWebView) gây dính sát ký tự bên phải.
   */
  function getMinMathGlyphWidthRatio(ch) {
    if (!ch) return 0;
    if ("=<>≤≥≠≈≡∈∉⊂⊄⊃⊆⊇∪∩".indexOf(ch) !== -1) return 0.74;
    if ("⇒⇔→←↔⇐".indexOf(ch) !== -1) return 0.95;
    if ("ℝℕℤℚℂ".indexOf(ch) !== -1) return 0.72;
    return 0;
  }

  /**
   * Nhóm toán tử quan hệ nhận khoảng đệm đối xứng \thickmuskip (0.26 * fontSize) ở cả hai phía.
   */
  function isThickSpaceRelOp(ch) {
    return Boolean(ch && /^[=<>≤≥≠≈≡∈∉⊂⊄⊃⊆⊇⇒⇔⇐]$/.test(ch));
  }

  function renderAstPreviewPng(astNodes, fontSizePt, displayMode) {
    // Fallback PNG 1x1 trong suốt nếu môi trường không có Canvas 2D
    const FALLBACK_PNG =
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=";

    const canvas = dom.mtPreviewCanvas || document.createElement("canvas");
    if (!canvas || typeof canvas.getContext !== "function") {
      return { pngBase64: FALLBACK_PNG, widthPt: 48, heightPt: fontSizePt * 1.4, descentPt: fontSizePt * 0.25 };
    }
    const ctx = canvas.getContext("2d");
    if (!ctx) {
      return { pngBase64: FALLBACK_PNG, widthPt: 48, heightPt: fontSizePt * 1.4, descentPt: fontSizePt * 0.25 };
    }

    const ptToPx = 96 / 72;
    const basePx = fontSizePt * ptToPx * (displayMode ? 1.12 : 1.0);
    const scale = 2; // 2x Retina để hiển thị rõ nét trên Word

    function fontStr(sizePx, italic, bold, useMathFont) {
      const style = italic ? "italic " : "";
      const weight = bold ? "700 " : "400 ";
      const stack = useMathFont
        ? '"Cambria Math", "Segoe UI Symbol", "Times New Roman", serif'
        : '"Times New Roman", "Cambria Math", Georgia, serif';
      return style + weight + Math.max(7, sizePx).toFixed(1) + "px " + stack;
    }

    function measureTextBox(text, sizePx, italic, bold, useMathFont) {
      const str = String(text || "");
      const effMathFont = useMathFont !== undefined ? Boolean(useMathFont) : (str.length === 1 && isMathSymbolFont(str));
      ctx.font = fontStr(sizePx, italic, bold, effMathFont);
      const m = ctx.measureText(str);
      const minRatio = str.length === 1 ? getMinMathGlyphWidthRatio(str) : 0;
      const minW = minRatio > 0 ? sizePx * minRatio : sizePx * 0.25;
      const w = Math.max(m.width, sizePx * 0.25, minW);
      const ascent = sizePx * 0.78;
      const descent = sizePx * 0.24;
      return { width: w, ascent, descent, draw: (c, x, y) => {
        c.font = fontStr(sizePx, italic, bold, effMathFont);
        c.fillText(str, x, y);
      }};
    }

    function isLeadingSignAtPreview(nodes, idx) {
      const node = nodes[idx];
      if (!node || node.kind !== "char") return false;
      if (node.ch !== "−" && node.ch !== "-" && node.ch !== "+" && node.ch !== "±" && node.ch !== "∓") return false;
      let p = idx - 1;
      while (p >= 0 && nodes[p] && nodes[p].kind === "space") p -= 1;
      return p < 0;
    }

    function collectSetBarIndicesCanvas(nodes, inBraceSet) {
      const setBarIndices = new Set();
      if (!Array.isArray(nodes) || nodes.length === 0) return setBarIndices;
      if (inBraceSet) {
        const plainBars = [];
        for (let i = 0; i < nodes.length; i++) {
          const n = nodes[i];
          if (!n || n.kind !== "char") continue;
          if (n.isSetBar) setBarIndices.add(i);
          else if (n.ch === "|" || n.ch === "∣") plainBars.push(i);
        }
        if (plainBars.length === 1) setBarIndices.add(plainBars[0]);
        return setBarIndices;
      }
      let openIdx = -1;
      let depth = 0;
      let plainBars = [];
      for (let i = 0; i < nodes.length; i++) {
        const n = nodes[i];
        if (!n || n.kind !== "char") continue;
        if (n.isSetBar) {
          setBarIndices.add(i);
          continue;
        }
        if (n.ch === "{") {
          if (depth === 0) {
            openIdx = i;
            plainBars = [];
          }
          depth += 1;
        } else if (n.ch === "}") {
          if (depth > 0) {
            depth -= 1;
            if (depth === 0 && openIdx !== -1) {
              if (plainBars.length === 1) setBarIndices.add(plainBars[0]);
              openIdx = -1;
              plainBars = [];
            }
          }
        } else if (depth === 1 && (n.ch === "|" || n.ch === "∣")) {
          plainBars.push(i);
        }
      }
      return setBarIndices;
    }

    function layoutSeq(nodes, sizePx, inBraceSet) {
      const boxes = [];
      const setBarIndices = collectSetBarIndicesCanvas(nodes, Boolean(inBraceSet));
      for (let i = 0; i < nodes.length; i++) {
        const node = nodes[i];
        const next = nodes[i + 1];
        const isLeading = isLeadingSignAtPreview(nodes, i);
        const isSetBar = setBarIndices.has(i) || Boolean(node && node.isSetBar);
        if (next && next.kind === "script" && node.kind !== "nary" && node.kind !== "lim") {
          const baseBox = layoutNode(node, sizePx, isLeading, isSetBar);
          const subBox = next.sub ? layoutSeq(next.sub, sizePx * 0.68) : null;
          const supBox = next.sup ? layoutSeq(next.sup, sizePx * 0.68) : null;
          const scriptW = Math.max(subBox ? subBox.width : 0, supBox ? supBox.width : 0);
          const supRaise = sizePx * 0.42;
          const subDrop = sizePx * 0.28;
          const ascent = Math.max(baseBox.ascent, supBox ? supRaise + supBox.ascent : 0);
          const descent = Math.max(baseBox.descent, subBox ? subDrop + subBox.descent : 0);
          boxes.push({
            width: baseBox.width + scriptW + 1,
            ascent,
            descent,
            draw: (c, x, y) => {
              baseBox.draw(c, x, y);
              if (supBox) supBox.draw(c, x + baseBox.width + 0.5, y - supRaise);
              if (subBox) subBox.draw(c, x + baseBox.width + 0.5, y + subDrop);
            }
          });
          i += 1;
        } else {
          boxes.push(layoutNode(node, sizePx, isLeading, isSetBar));
        }
      }

      let totalW = 0;
      let maxAsc = sizePx * 0.72;
      let maxDesc = sizePx * 0.22;
      boxes.forEach((b) => {
        totalW += b.width;
        if (b.ascent > maxAsc) maxAsc = b.ascent;
        if (b.descent > maxDesc) maxDesc = b.descent;
      });

      return {
        width: totalW,
        ascent: maxAsc,
        descent: maxDesc,
        draw: (c, x, y) => {
          let cx = x;
          boxes.forEach((b) => {
            b.draw(c, cx, y);
            cx += b.width;
          });
        }
      };
    }

    function layoutNode(node, sizePx, isLeadingSign, isSetBar) {
      if (!node) return { width: 0, ascent: 0, descent: 0, draw: () => {} };

      switch (node.kind) {
        case "char": {
          const ch = node.ch || "";
          // Vẽ dấu trừ ('-' 0x2D và '−' \u2212) bằng nét ngang vector chuẩn (không dùng ký tự font)
          if (ch === "-" || ch === "−") {
            const padL = isLeadingSign ? 0 : sizePx * 0.24;
            const barW = sizePx * 0.56;
            const padR = sizePx * 0.24;
            const strokePx = Math.max(0.8, sizePx * 0.055);
            const axisOffset = sizePx * 0.30;
            return {
              width: padL + barW + padR,
              ascent: sizePx * 0.78,
              descent: sizePx * 0.24,
              draw: (c, x, y) => {
                const prevCap = c.lineCap;
                const lineY = y - axisOffset;
                c.beginPath();
                c.lineCap = "butt";
                c.lineWidth = strokePx;
                c.moveTo(x + padL, lineY);
                c.lineTo(x + padL + barW, lineY);
                c.stroke();
                c.lineCap = prevCap;
              }
            };
          }

          const isVar = node.tf === MT_FN_VARIABLE || node.tf === MT_FN_LCGREEK;
          const isAddOp = ch === "+" || ch === "±" || ch === "∓";
          const isRelOp = isThickSpaceRelOp(ch);
          const isLogicArrow = isLogicArrowChar(ch);
          const isOtherBinOp = /^[×÷·∪∩∖→←∧∨⊥∥∼]$/.test(ch);
          const isSetBarChar = Boolean(isSetBar || node.isSetBar);
          const padL = isAddOp
            ? (isLeadingSign ? 0 : sizePx * 0.24)
            : isRelOp || isLogicArrow || isSetBarChar
            ? sizePx * 0.26
            : isOtherBinOp
            ? sizePx * 0.22
            : 0;
          const padR = isAddOp
            ? sizePx * 0.24
            : isRelOp || isLogicArrow || isSetBarChar
            ? sizePx * 0.26
            : isOtherBinOp
            ? sizePx * 0.22
            : 0;
          const inner = measureTextBox(ch, sizePx, isVar, node.tf === MT_FN_VECTOR, isMathSymbolFont(ch));
          return {
            width: padL + inner.width + padR,
            ascent: inner.ascent,
            descent: inner.descent,
            draw: (c, x, y) => inner.draw(c, x + padL, y)
          };
        }

        case "space": {
          const em = typeof node.em === "number" ? node.em : 0.30;
          return { width: sizePx * em, ascent: sizePx * 0.5, descent: 0, draw: () => {} };
        }

        case "text":
          return measureTextBox(node.text || "", sizePx, false, node.tf === MT_FN_VECTOR);

        case "func": {
          const b = measureTextBox(node.name || "", sizePx, false, false);
          return {
            width: b.width + sizePx * 0.16,
            ascent: b.ascent,
            descent: b.descent,
            draw: (c, x, y) => b.draw(c, x, y)
          };
        }

        case "group":
          return layoutSeq(node.items || [], sizePx);

        case "script": {
          const subBox = node.sub ? layoutSeq(node.sub, sizePx * 0.68) : null;
          const supBox = node.sup ? layoutSeq(node.sup, sizePx * 0.68) : null;
          const w = Math.max(subBox ? subBox.width : 0, supBox ? supBox.width : 0);
          return {
            width: w + 1,
            ascent: supBox ? sizePx * 0.42 + supBox.ascent : sizePx * 0.5,
            descent: subBox ? sizePx * 0.28 + subBox.descent : sizePx * 0.2,
            draw: (c, x, y) => {
              if (supBox) supBox.draw(c, x, y - sizePx * 0.42);
              if (subBox) subBox.draw(c, x, y + sizePx * 0.28);
            }
          };
        }

        case "frac": {
          const childSize = sizePx * 0.86;
          const numBox = layoutSeq(node.num || [], childSize);
          const denBox = layoutSeq(node.den || [], childSize);
          const barPad = sizePx * 0.18;
          const barW = Math.max(numBox.width, denBox.width) + barPad * 2;
          const axisY = sizePx * 0.30; // Trục phân số phía trên baseline
          const gap = sizePx * 0.14;
          const ascent = axisY + gap + numBox.descent + numBox.ascent;
          const descent = Math.max(sizePx * 0.22, gap + denBox.ascent + denBox.descent - axisY);
          return {
            width: barW + sizePx * 0.16,
            ascent,
            descent,
            draw: (c, x, y) => {
              const bx = x + sizePx * 0.08;
              const lineY = y - axisY;
              numBox.draw(c, bx + (barW - numBox.width) / 2, lineY - gap - numBox.descent);
              denBox.draw(c, bx + (barW - denBox.width) / 2, lineY + gap + denBox.ascent);
              c.beginPath();
              c.lineWidth = Math.max(0.85, sizePx * 0.065);
              c.moveTo(bx, lineY);
              c.lineTo(bx + barW, lineY);
              c.stroke();
            }
          };
        }

        case "root": {
          const bodyBox = layoutSeq(node.body || [], sizePx);
          const degBox = node.deg ? layoutSeq(node.deg, sizePx * 0.58) : null;
          const radW = sizePx * 0.58;
          const degW = degBox ? Math.max(0, degBox.width - radW * 0.45) : 0;
          const topPad = sizePx * 0.18;
          const ascent = Math.max(bodyBox.ascent + topPad, degBox ? degBox.ascent + sizePx * 0.55 : 0);
          const descent = Math.max(bodyBox.descent, sizePx * 0.22);
          return {
            width: degW + radW + bodyBox.width + sizePx * 0.14,
            ascent,
            descent,
            draw: (c, x, y) => {
              const rx = x + degW;
              const topY = y - bodyBox.ascent - topPad + 1;
              const botY = y + Math.min(bodyBox.descent, sizePx * 0.18);
              if (degBox) {
                degBox.draw(c, x, y - sizePx * 0.42);
              }
              c.beginPath();
              c.lineWidth = Math.max(0.9, sizePx * 0.065);
              c.moveTo(rx + radW * 0.05, y - sizePx * 0.22);
              c.lineTo(rx + radW * 0.24, y - sizePx * 0.28);
              c.lineTo(rx + radW * 0.48, botY);
              c.lineTo(rx + radW * 0.88, topY);
              c.lineTo(rx + radW + bodyBox.width + sizePx * 0.08, topY);
              c.stroke();
              bodyBox.draw(c, rx + radW, y);
            }
          };
        }

        case "fence": {
          const left = node.left && node.left !== "." ? node.left : "";
          const right = node.right && node.right !== "." ? node.right : "";
          const isBraceSetFence = left === "{" && right === "}";
          const bodyBox = layoutSeq(node.body || [], sizePx, isBraceSetFence);
          const totalH = bodyBox.ascent + bodyBox.descent;
          const delimSize = Math.max(sizePx, Math.min(totalH * 0.96, sizePx * 2.4));
          const lBox = left ? measureTextBox(left, delimSize, false, false) : { width: 0, ascent: 0, descent: 0, draw: () => {} };
          const rBox = right ? measureTextBox(right, delimSize, false, false) : { width: 0, ascent: 0, descent: 0, draw: () => {} };
          const delimYOffset = (bodyBox.descent - bodyBox.ascent) / 2 + delimSize * 0.30;
          return {
            width: lBox.width + bodyBox.width + rBox.width + 2,
            ascent: Math.max(bodyBox.ascent, delimSize * 0.72),
            descent: Math.max(bodyBox.descent, delimSize * 0.24),
            draw: (c, x, y) => {
              if (left) lBox.draw(c, x, y + delimYOffset);
              bodyBox.draw(c, x + lBox.width + 1, y);
              if (right) rBox.draw(c, x + lBox.width + bodyBox.width + 1, y + delimYOffset);
            }
          };
        }

        case "nary": {
          const symMap = {
            int: "∫", iint: "∬", iiint: "∭", oint: "∮",
            sum: "∑", prod: "∏", coprod: "∐", bigcup: "⋃", bigcap: "⋂"
          };
          const sym = symMap[node.op] || "∫";
          const isInt = (node.op || "").indexOf("int") !== -1;
          const bigSize = isInt ? sizePx * 1.65 : sizePx * 1.55;
          const limSize = sizePx * 0.62;
          const symBox = measureTextBox(sym, bigSize, false, false, true);
          const subBox = node.sub ? layoutSeq(node.sub, limSize) : null;
          const supBox = node.sup ? layoutSeq(node.sup, limSize) : null;

          if (isInt) {
            ctx.font = fontStr(bigSize, false, false, true);
            const mInt = ctx.measureText(sym);
            const bboxRight =
              mInt && typeof mInt.actualBoundingBoxRight === "number" && mInt.actualBoundingBoxRight > 0
                ? mInt.actualBoundingBoxRight
                : 0;
            const minIntRatio =
              node.op === "iiint" ? 1.24 :
              node.op === "iint" ? 0.90 :
              node.op === "oint" ? 0.68 :
              0.62;
            const intWidth = Math.max(symBox.width, bboxRight, bigSize * minIntRatio);
            const upperOffset = intWidth + sizePx * 0.12;
            const lowerOffset = intWidth * 0.72;
            const supY = sizePx * 0.96;
            const subY = sizePx * 0.72;
            const rightEdge = Math.max(
              intWidth,
              supBox ? upperOffset + supBox.width : 0,
              subBox ? lowerOffset + subBox.width : 0
            );
            return {
              width: rightEdge + sizePx * 0.18,
              ascent: Math.max(symBox.ascent * 0.88, supBox ? supY + supBox.ascent : 0),
              descent: Math.max(symBox.descent + sizePx * 0.24, subBox ? subY + subBox.descent : 0),
              draw: (c, x, y) => {
                symBox.draw(c, x, y + sizePx * 0.22);
                if (supBox) supBox.draw(c, x + upperOffset, y - supY);
                if (subBox) subBox.draw(c, x + lowerOffset, y + subY);
              }
            };
          }

          const colW = Math.max(symBox.width, subBox ? subBox.width : 0, supBox ? supBox.width : 0);
          const asc = symBox.ascent * 0.82 + (supBox ? supBox.ascent + supBox.descent + 2 : 0);
          const desc = symBox.descent + sizePx * 0.12 + (subBox ? subBox.ascent + subBox.descent + 2 : 0);
          return {
            width: colW + sizePx * 0.22,
            ascent: asc,
            descent: desc,
            draw: (c, x, y) => {
              symBox.draw(c, x + (colW - symBox.width) / 2, y + sizePx * 0.12);
              if (supBox) supBox.draw(c, x + (colW - supBox.width) / 2, y - symBox.ascent * 0.82 - supBox.descent - 1);
              if (subBox) subBox.draw(c, x + (colW - subBox.width) / 2, y + symBox.descent + sizePx * 0.12 + subBox.ascent + 1);
            }
          };
        }

        case "lim": {
          const limBox = measureTextBox("lim", sizePx, false, false);
          const subBox = node.sub ? layoutSeq(node.sub, sizePx * 0.65) : null;
          const colW = Math.max(limBox.width, subBox ? subBox.width : 0);
          return {
            width: colW + sizePx * 0.22,
            ascent: limBox.ascent,
            descent: limBox.descent + (subBox ? subBox.ascent + subBox.descent + 1 : 0),
            draw: (c, x, y) => {
              limBox.draw(c, x + (colW - limBox.width) / 2, y);
              if (subBox) subBox.draw(c, x + (colW - subBox.width) / 2, y + limBox.descent + subBox.ascent + 1);
            }
          };
        }

        case "accent": {
          const bodyBox = layoutSeq(node.body || [], sizePx);
          const extraTop = node.cmd === "underline" ? 0 : sizePx * 0.30;
          const extraBot = node.cmd === "underline" ? sizePx * 0.20 : 0;
          return {
            width: bodyBox.width + 2,
            ascent: bodyBox.ascent + extraTop,
            descent: bodyBox.descent + extraBot,
            draw: (c, x, y) => {
              bodyBox.draw(c, x + 1, y);
              c.beginPath();
              c.lineWidth = Math.max(0.85, sizePx * 0.06);
              if (node.cmd === "underline") {
                const uy = y + bodyBox.descent + sizePx * 0.10;
                c.moveTo(x + 1, uy);
                c.lineTo(x + 1 + bodyBox.width, uy);
                c.stroke();
              } else if (node.cmd === "vec" || node.cmd === "overrightarrow") {
                const ay = y - bodyBox.ascent - sizePx * 0.12;
                c.moveTo(x + 1, ay);
                c.lineTo(x + 1 + bodyBox.width, ay);
                c.lineTo(x + 1 + bodyBox.width - 3, ay - 2.5);
                c.moveTo(x + 1 + bodyBox.width, ay);
                c.lineTo(x + 1 + bodyBox.width - 3, ay + 2.5);
                c.stroke();
              } else if (node.cmd === "hat" || node.cmd === "widehat") {
                const hy = y - bodyBox.ascent - sizePx * 0.08;
                c.moveTo(x + 1, hy);
                c.lineTo(x + 1 + bodyBox.width / 2, hy - sizePx * 0.18);
                c.lineTo(x + 1 + bodyBox.width, hy);
                c.stroke();
              } else {
                const oy = y - bodyBox.ascent - sizePx * 0.10;
                c.moveTo(x + 1, oy);
                c.lineTo(x + 1 + bodyBox.width, oy);
                c.stroke();
              }
            }
          };
        }

        case "env": {
          const rows = (node.rows || []).map((r) => r.map((cell) => layoutSeq(cell, sizePx * 0.92)));
          const rowCount = rows.length || 1;
          const colCount = Math.max(1, ...rows.map((r) => r.length));
          const colWidths = new Array(colCount).fill(0);
          const rowHeights = rows.map((r) => {
            let maxA = sizePx * 0.7;
            let maxD = sizePx * 0.25;
            r.forEach((cell, cIdx) => {
              if (cell.width > colWidths[cIdx]) colWidths[cIdx] = cell.width;
              if (cell.ascent > maxA) maxA = cell.ascent;
              if (cell.descent > maxD) maxD = cell.descent;
            });
            return { ascent: maxA, descent: maxD };
          });

          const colGap = sizePx * 0.5;
          const rowGap = sizePx * 0.28;
          const gridW = colWidths.reduce((a, b) => a + b, 0) + colGap * Math.max(0, colCount - 1);
          const totalH =
            rowHeights.reduce((a, r) => a + r.ascent + r.descent, 0) +
            rowGap * Math.max(0, rowCount - 1);
          const leftDelim = node.env === "cases" ? "{" : node.env === "pmatrix" ? "(" : node.env === "bmatrix" ? "[" : "";
          const rightDelim = node.env === "pmatrix" ? ")" : node.env === "bmatrix" ? "]" : "";
          const delimW = leftDelim ? sizePx * 0.55 : 0;
          const rDelimW = rightDelim ? sizePx * 0.55 : 0;
          const halfH = totalH / 2;

          return {
            width: delimW + gridW + rDelimW + 4,
            ascent: halfH + sizePx * 0.25,
            descent: Math.max(sizePx * 0.25, halfH - sizePx * 0.25),
            draw: (c, x, y) => {
              const topY = y - halfH - sizePx * 0.25;
              if (leftDelim) {
                const ds = Math.min(totalH * 1.05, sizePx * 3.2);
                c.font = fontStr(ds, false, false);
                c.fillText(leftDelim, x, topY + totalH * 0.78);
              }
              let cy = topY;
              for (let r = 0; r < rows.length; r++) {
                const rh = rowHeights[r];
                let cx = x + delimW + 2;
                for (let col = 0; col < rows[r].length; col++) {
                  const cell = rows[r][col];
                  const alignX = node.env === "cases" ? cx : cx + (colWidths[col] - cell.width) / 2;
                  cell.draw(c, alignX, cy + rh.ascent);
                  cx += colWidths[col] + colGap;
                }
                cy += rh.ascent + rh.descent + rowGap;
              }
              if (rightDelim) {
                const ds = Math.min(totalH * 1.05, sizePx * 3.2);
                c.font = fontStr(ds, false, false);
                c.fillText(rightDelim, x + delimW + gridW + 3, topY + totalH * 0.78);
              }
            }
          };
        }

        default:
          return { width: 0, ascent: 0, descent: 0, draw: () => {} };
      }
    }

    const rootBox = layoutSeq(astNodes, basePx);
    const padX = Math.ceil(basePx * 0.22);
    const padY = Math.ceil(basePx * 0.16);
    const cssW = Math.max(16, Math.ceil(rootBox.width + padX * 2));
    const cssH = Math.max(16, Math.ceil(rootBox.ascent + rootBox.descent + padY * 2));

    canvas.width = cssW * scale;
    canvas.height = cssH * scale;
    ctx.setTransform(scale, 0, 0, scale, 0, 0);
    ctx.clearRect(0, 0, cssW, cssH);
    ctx.fillStyle = "#000000";
    ctx.strokeStyle = "#000000";
    ctx.textBaseline = "alphabetic";

    rootBox.draw(ctx, padX, padY + rootBox.ascent);

    const dataUrl = canvas.toDataURL("image/png");
    const pngBase64 = dataUrl.replace(/^data:image\/png;base64,/, "") || FALLBACK_PNG;

    return {
      pngBase64,
      widthPt: Number((cssW / ptToPx).toFixed(2)),
      heightPt: Number((cssH / ptToPx).toFixed(2)),
      descentPt: Number(((rootBox.descent + padY) / ptToPx).toFixed(2))
    };
  }

  /**
  /**
   * Đọc thông báo lỗi kỹ thuật đầy đủ từ Office.js / Word API (gồm error code và debugInfo).
   */
  function formatWordApiError(err) {
    if (!err) return "Lỗi không xác định từ Word API.";
    const parts = [];
    if (err.code) parts.push("[" + err.code + "]");
    if (err.message) parts.push(String(err.message));
    if (err.debugInfo && err.debugInfo.message && err.debugInfo.message !== err.message) {
      parts.push(String(err.debugInfo.message));
    }
    if (err.debugInfo && err.debugInfo.errorLocation) {
      parts.push("(tại " + err.debugInfo.errorLocation + ")");
    }
    return parts.length > 0 ? parts.join(" ") : String(err);
  }

  /**
   * Bộ tạo tệp nhị phân Vector EMF (Windows Enhanced Metafile — MS-EMF) thuần JavaScript
   * bằng Uint8Array & DataView (1 pt = 20 logical units, 1440 DPI chuẩn Word twips).
   * Sinh đầy đủ các bản ghi GDI:
   * - EMR_HEADER (108 bytes), EMR_SETMAPMODE, EMR_SETWINDOWEXTEX/VIEWPORTEXTEX
   * - EMR_SETBKMODE (TRANSPARENT), EMR_SETTEXTCOLOR, EMR_SETTEXTALIGN (TA_LEFT | TA_BASELINE)
   * - EMR_EXTCREATEFONTINDIRECTW (Times New Roman, in nghiêng cho biến, đứng cho số & phép toán)
   * - EMR_EXTTEXTOUTW (UTF-16LE + OutputDx), EMR_CREATEPEN + EMR_MOVETOEX + EMR_LINETO
   * - EMR_DELETEOBJECT giải phóng handle GDI & EMR_EOF.
   *
   * Trả về { emfBase64, emfBytes, widthPt, heightPt, depthPt } với depthPt là khoảng cách
   * từ đường cơ sở (baseline của dấu '=') xuống đáy công thức để căn <w:position> chuẩn xác.
   */
  const MATH_SYMBOL_EXPLICIT_SET = new Set([
    "⇔", "⇒", "⇐", "→", "←", "↔",
    "∃", "∀", "∈", "∉", "⊂", "⊃", "⊆", "⊇", "∪", "∩", "∅", "∖",
    "≠", "≤", "≥", "≈", "≡", "±", "∓", "×", "÷", "·", "−", "∼", "¬", "∧", "∨",
    "∞", "⊥", "∥", "∠", "△", "°", "∂", "∇",
    "ℕ", "ℤ", "ℚ", "ℝ", "ℂ",
    "∫", "∬", "∭", "∮", "∑", "∏", "∐", "⋃", "⋂"
  ]);

  function isGreekChar(ch) {
    if (!ch) return false;
    const code = ch.charCodeAt(0);
    return (code >= 0x0370 && code <= 0x03ff) || (code >= 0x1f00 && code <= 0x1fff);
  }

  function isLogicArrowChar(ch) {
    return ch === "⇔" || ch === "⇒" || ch === "⇐" || ch === "↔";
  }

  /**
   * Nhận diện các ký tự toán học, logic, tập hợp, mũi tên, tập số, Hy Lạp
   * và dải Unicode 0x2100–0x2AFF cần chuyển sang font "Cambria Math"
   * (vì Times New Roman trên Windows GDI không có đủ glyph và sẽ hiện ô vuông □).
   */
  function isMathSymbolFont(ch) {
    if (!ch) return false;
    const s = String(ch);
    if (MATH_SYMBOL_EXPLICIT_SET.has(s)) return true;
    const code = s.codePointAt(0);
    if (code === undefined) return false;
    if (code >= 0x2100 && code <= 0x2aff) return true;
    if (code >= 0x0370 && code <= 0x03ff) return true;
    if (code >= 0x1f00 && code <= 0x1fff) return true;
    if (code >= 0x1d400 && code <= 0x1d7ff) return true;
    return false;
  }

  window.isMathSymbolFont = isMathSymbolFont;

  function layoutAstVectorMetrics(astNodes, fontSizePt, displayMode) {
    const UNITS_PER_PT = 20; // 1 pt = 20 twips (1440 DPI -> khớp hoàn toàn đơn vị dxa của Word)
    const baseSizePt = Number(fontSizePt || 12) * (displayMode ? 1.08 : 1.0);
    const baseSizeU = Math.round(baseSizePt * UNITS_PER_PT);

    // Dùng Canvas 2D ẩn (nếu có) để đo bề rộng ký tự chính xác theo font Times New Roman / Cambria Math
    let measureCtx = null;
    try {
      const c = dom.mtPreviewCanvas || (typeof document !== "undefined" ? document.createElement("canvas") : null);
      if (c && typeof c.getContext === "function") {
        measureCtx = c.getContext("2d");
      }
    } catch {
      measureCtx = null;
    }

    function estimateCharWidthRatio(ch, italic, bold) {
      if (ch === " ") return 0.28;
      if ("iljtI1.,;:'|!()[]".indexOf(ch) !== -1) return italic ? 0.34 : 0.32;
      if ("fr".indexOf(ch) !== -1) return 0.38;
      if (isLogicArrowChar(ch)) return 0.92;
      if ("mwMW∑∏∫∬∭∮∞".indexOf(ch) !== -1) return 0.80;
      if ("∃∀∈∉⊂⊃⊆⊇∪∩∅∖ℕℤℚℝℂ".indexOf(ch) !== -1) return 0.68;
      if (/[A-Z]/.test(ch)) return bold ? 0.72 : 0.68;
      if (/[0-9]/.test(ch)) return 0.52;
      if ("+-−=<>≤≥≠≈≡±∓×÷·→←⊥∥∠△¬∧∨∼".indexOf(ch) !== -1) return 0.60;
      return bold ? 0.54 : 0.50;
    }

    function measureCharAdvanceU(ch, sizeU, italic, bold) {
      const useMathFont = isMathSymbolFont(ch);
      const effItalic = useMathFont ? (italic && isGreekChar(ch)) : italic;
      const minRatio = getMinMathGlyphWidthRatio(ch);
      const minGlyphU = minRatio > 0 ? Math.round(sizeU * minRatio) : 0;
      if (measureCtx) {
        try {
          const pxSize = (sizeU / UNITS_PER_PT) * (96 / 72);
          const stylePrefix = (effItalic ? "italic " : "") + (bold ? "bold " : "");
          const fontStack = useMathFont
            ? '"Cambria Math", "Segoe UI Symbol", "Times New Roman", serif'
            : '"Times New Roman", serif';
          measureCtx.font = stylePrefix + Math.max(6, pxSize).toFixed(2) + "px " + fontStack;
          const wPx = measureCtx.measureText(ch).width;
          if (wPx > 0) {
            return Math.max(Math.round(sizeU * 0.20), minGlyphU, Math.round((wPx * 72 / 96) * UNITS_PER_PT));
          }
        } catch {
          // Rơi về bảng đo chuẩn
        }
      }
      return Math.max(Math.round(sizeU * 0.22), minGlyphU, Math.round(sizeU * estimateCharWidthRatio(ch, effItalic, bold)));
    }

    function measureTextRun(text, sizeU, italic, bold) {
      const str = String(text || "");
      const dx = [];
      let totalW = 0;
      for (let i = 0; i < str.length; i++) {
        const adv = measureCharAdvanceU(str[i], sizeU, italic, bold);
        dx.push(adv);
        totalW += adv;
      }
      // Bù nhẹ độ nghiêng bên phải (italic overhang) cho biến chữ nghiêng để không bị cắt sát mép
      const italicExtra = italic && str.length > 0 ? Math.round(sizeU * 0.08) : 0;
      const ascent = Math.round(sizeU * 0.80);
      const descent = Math.round(sizeU * 0.24);
      return {
        width: totalW + italicExtra,
        ascent,
        descent,
        draw: (emf, x, baselineY) => {
          if (!str) return;
          emf.drawText(str, dx, x, baselineY, sizeU, italic, bold, totalW + italicExtra);
        }
      };
    }

    const STANDARD_STROKE_U = Math.round(0.6 * UNITS_PER_PT); // 0.6pt = 12 Twips chuẩn MathType gốc

    function isLeadingSignAt(nodes, idx) {
      const node = nodes[idx];
      if (!node || node.kind !== "char") return false;
      if (node.ch !== "−" && node.ch !== "-" && node.ch !== "+" && node.ch !== "±" && node.ch !== "∓") return false;
      let p = idx - 1;
      while (p >= 0 && nodes[p] && nodes[p].kind === "space") p -= 1;
      return p < 0;
    }

    function collectSetBarIndicesVector(nodes, inBraceSet) {
      const setBarIndices = new Set();
      if (!Array.isArray(nodes) || nodes.length === 0) return setBarIndices;
      if (inBraceSet) {
        const plainBars = [];
        for (let i = 0; i < nodes.length; i++) {
          const n = nodes[i];
          if (!n || n.kind !== "char") continue;
          if (n.isSetBar) setBarIndices.add(i);
          else if (n.ch === "|" || n.ch === "∣") plainBars.push(i);
        }
        // Chỉ đệm dấu '|' đơn lẻ (nghĩa "sao cho" trong tập hợp), không chạm cặp trị tuyệt đối |x|
        if (plainBars.length === 1) setBarIndices.add(plainBars[0]);
        return setBarIndices;
      }
      let openIdx = -1;
      let depth = 0;
      let plainBars = [];
      for (let i = 0; i < nodes.length; i++) {
        const n = nodes[i];
        if (!n || n.kind !== "char") continue;
        if (n.isSetBar) {
          setBarIndices.add(i);
          continue;
        }
        if (n.ch === "{") {
          if (depth === 0) {
            openIdx = i;
            plainBars = [];
          }
          depth += 1;
        } else if (n.ch === "}") {
          if (depth > 0) {
            depth -= 1;
            if (depth === 0 && openIdx !== -1) {
              if (plainBars.length === 1) setBarIndices.add(plainBars[0]);
              openIdx = -1;
              plainBars = [];
            }
          }
        } else if (depth === 1 && (n.ch === "|" || n.ch === "∣")) {
          plainBars.push(i);
        }
      }
      return setBarIndices;
    }

    function layoutSeq(nodes, sizeU, ctx) {
      const curCtx = ctx || { fracDepth: 0, inScript: false, inBraceSet: false };
      const boxes = [];
      const setBarIndices = collectSetBarIndicesVector(nodes, Boolean(curCtx.inBraceSet));
      for (let i = 0; i < nodes.length; i++) {
        const node = nodes[i];
        const next = nodes[i + 1];
        const isLeading = isLeadingSignAt(nodes, i);
        const isSetBar = setBarIndices.has(i) || Boolean(node && node.isSetBar);

        if (next && next.kind === "script" && node.kind !== "nary" && node.kind !== "lim") {
          const baseBox = layoutNode(node, sizeU, curCtx, isLeading, isSetBar);
          const scriptSizeU = Math.max(100, Math.round(sizeU * 0.64));
          const scriptCtx = { fracDepth: curCtx.fracDepth, inScript: true, inBraceSet: false };
          const subBox = next.sub ? layoutSeq(next.sub, scriptSizeU, scriptCtx) : null;
          const supBox = next.sup ? layoutSeq(next.sup, scriptSizeU, scriptCtx) : null;
          const scriptW = Math.max(subBox ? subBox.width : 0, supBox ? supBox.width : 0);
          const supRaise = Math.round(sizeU * 0.42);
          const subDrop = Math.round(sizeU * 0.26);
          const gapX = Math.round(sizeU * 0.04);
          const ascent = Math.max(baseBox.ascent, supBox ? supRaise + supBox.ascent : 0);
          const descent = Math.max(baseBox.descent, subBox ? subDrop + subBox.descent : 0);

          boxes.push({
            width: baseBox.width + gapX + scriptW,
            ascent,
            descent,
            draw: (emf, x, y) => {
              baseBox.draw(emf, x, y);
              if (supBox) supBox.draw(emf, x + baseBox.width + gapX, y - supRaise);
              if (subBox) subBox.draw(emf, x + baseBox.width + gapX, y + subDrop);
            }
          });
          i += 1;
        } else {
          boxes.push(layoutNode(node, sizeU, curCtx, isLeading, isSetBar));
        }
      }

      let totalW = 0;
      let maxAsc = Math.round(sizeU * 0.76);
      let maxDesc = Math.round(sizeU * 0.22);
      boxes.forEach((b) => {
        totalW += b.width;
        if (b.ascent > maxAsc) maxAsc = b.ascent;
        if (b.descent > maxDesc) maxDesc = b.descent;
      });

      return {
        width: totalW,
        ascent: maxAsc,
        descent: maxDesc,
        draw: (emf, x, y) => {
          let cx = x;
          boxes.forEach((b) => {
            b.draw(emf, cx, y);
            cx += b.width;
          });
        }
      };
    }

    function layoutNode(node, sizeU, ctx, isLeadingSign, isSetBar) {
      if (!node) return { width: 0, ascent: 0, descent: 0, draw: () => {} };
      const curCtx = ctx || { fracDepth: 0, inScript: false, inBraceSet: false };

      switch (node.kind) {
        case "char": {
          const ch = node.ch || "";
          // Vẽ dấu trừ ('-' 0x2D và '−' \u2212) bằng nét ngang vector sắc nét (không dùng EMR_EXTTEXTOUTW)
          // để loại bỏ sai lệch bề rộng glyph Cambria Math trên Windows GDI.
          if (ch === "-" || ch === "−") {
            const padL = isLeadingSign ? 0 : Math.round(sizeU * 0.24);
            const barW = Math.round(sizeU * 0.56);
            const padR = Math.round(sizeU * 0.24);
            const strokeU = Math.max(1, Math.round(sizeU * 0.055)); // ~0.66pt ở cỡ 12pt
            const axisOffset = Math.round(sizeU * 0.30); // Căn giữa chuẩn theo chiều cao dấu '+' và '='
            return {
              width: padL + barW + padR,
              ascent: Math.round(sizeU * 0.80),
              descent: Math.round(sizeU * 0.24),
              draw: (emf, x, y) => {
                const lineY = y - axisOffset;
                emf.drawLine(x + padL, lineY, x + padL + barW, lineY, strokeU);
              }
            };
          }

          const isLogicArrow = isLogicArrowChar(ch);
          // Chuẩn hóa kích thước mũi tên logic (⇔, ⇒, ⇐, ↔) bằng 1.1x cỡ chữ cơ bản & căn giữa theo trục ngang dấu '='
          const charSizeU = isLogicArrow ? Math.round(sizeU * 1.1) : sizeU;
          const isItalic = !isLogicArrow && (node.tf === MT_FN_VARIABLE || node.tf === MT_FN_LCGREEK);
          const isBold = node.tf === MT_FN_VECTOR;
          const isAddOp = ch === "+" || ch === "±" || ch === "∓";
          const isRelOp = isThickSpaceRelOp(ch);
          const isOtherBinOp = /^[×÷·∪∩∖→←∧∨⊥∥∼]$/.test(ch);
          const isSetBarChar = Boolean(isSetBar || node.isSetBar);

          // Khoảng đệm đối xứng 2 bên chuẩn \thickmuskip (0.26 * fontSize) cho nhóm quan hệ, mũi tên logic và \mid / '|' tập hợp
          const padL = isAddOp
            ? (isLeadingSign ? 0 : Math.round(sizeU * 0.24))
            : isRelOp || isLogicArrow || isSetBarChar
            ? Math.round(sizeU * 0.26)
            : isOtherBinOp
            ? Math.round(sizeU * 0.22)
            : 0;
          const padR = isAddOp
            ? Math.round(sizeU * 0.24)
            : isRelOp || isLogicArrow || isSetBarChar
            ? Math.round(sizeU * 0.26)
            : isOtherBinOp
            ? Math.round(sizeU * 0.22)
            : 0;

          const inner = measureTextRun(ch, charSizeU, isItalic, isBold);
          const arrowAxisShiftY = isLogicArrow ? Math.round((charSizeU - sizeU) * 0.30) : 0;
          return {
            width: padL + inner.width + padR,
            ascent: Math.max(inner.ascent, Math.round(sizeU * 0.80)),
            descent: Math.max(inner.descent, Math.round(sizeU * 0.24)),
            draw: (emf, x, y) => inner.draw(emf, x + padL, y - arrowAxisShiftY)
          };
        }

        case "space": {
          const em = typeof node.em === "number" ? node.em : 0.30;
          return { width: Math.round(sizeU * em), ascent: Math.round(sizeU * 0.5), descent: 0, draw: () => {} };
        }

        case "text":
          return measureTextRun(node.text || "", sizeU, false, node.tf === MT_FN_VECTOR);

        case "func": {
          const b = measureTextRun(node.name || "", sizeU, false, false);
          return {
            width: b.width + Math.round(sizeU * 0.14),
            ascent: b.ascent,
            descent: b.descent,
            draw: (emf, x, y) => b.draw(emf, x, y)
          };
        }

        case "group":
          return layoutSeq(node.items || [], sizeU, curCtx);

        case "script": {
          const scriptSizeU = Math.max(100, Math.round(sizeU * 0.64));
          const scriptCtx = { fracDepth: curCtx.fracDepth, inScript: true };
          const subBox = node.sub ? layoutSeq(node.sub, scriptSizeU, scriptCtx) : null;
          const supBox = node.sup ? layoutSeq(node.sup, scriptSizeU, scriptCtx) : null;
          const w = Math.max(subBox ? subBox.width : 0, supBox ? supBox.width : 0);
          const supRaise = Math.round(sizeU * 0.42);
          const subDrop = Math.round(sizeU * 0.26);
          return {
            width: w + Math.round(sizeU * 0.05),
            ascent: supBox ? supRaise + supBox.ascent : Math.round(sizeU * 0.5),
            descent: subBox ? subDrop + subBox.descent : Math.round(sizeU * 0.22),
            draw: (emf, x, y) => {
              if (supBox) supBox.draw(emf, x, y - supRaise);
              if (subBox) subBox.draw(emf, x, y + subDrop);
            }
          };
        }

        case "frac": {
          // Chuẩn MathType gốc: phân số bậc 1 giữ nguyên 100% cỡ chữ (1.0x = 12pt);
          // chỉ thu nhỏ còn 0.75x khi là phân số lồng nhau hoặc nằm trong chỉ số/số mũ.
          const isNestedOrScript = curCtx.fracDepth > 0 || curCtx.inScript;
          const fracScale = isNestedOrScript ? 0.75 : 1.0;
          const childSizeU = Math.max(100, Math.round(sizeU * fracScale));
          const childCtx = { fracDepth: curCtx.fracDepth + 1, inScript: curCtx.inScript };
          const numBox = layoutSeq(node.num || [], childSizeU, childCtx);
          const denBox = layoutSeq(node.den || [], childSizeU, childCtx);
          const barPad = Math.round(sizeU * 0.16);
          const sideMargin = Math.round(sizeU * 0.08);
          const barW = Math.max(numBox.width, denBox.width) + barPad * 2;
          // Trục toán học (ngang giữa dấu '=' và gạch phân số) nằm trên baseline 0.30 * sizeU
          const axisOffset = Math.round(sizeU * 0.30);
          const gap = Math.round(sizeU * 0.14);
          const strokeU = STANDARD_STROKE_U; // 0.6pt = 12 Twips chuẩn MathType gốc
          const ascent = axisOffset + gap + numBox.descent + numBox.ascent;
          const descent = Math.max(Math.round(sizeU * 0.24), gap + denBox.ascent + denBox.descent - axisOffset);

          return {
            width: barW + sideMargin * 2,
            ascent,
            descent,
            draw: (emf, x, y) => {
              const bx = x + sideMargin;
              const lineY = y - axisOffset;
              numBox.draw(emf, bx + Math.round((barW - numBox.width) / 2), lineY - gap - numBox.descent);
              denBox.draw(emf, bx + Math.round((barW - denBox.width) / 2), lineY + gap + denBox.ascent);
              emf.drawLine(bx, lineY, bx + barW, lineY, strokeU);
            }
          };
        }

        case "root": {
          const bodyBox = layoutSeq(node.body || [], sizeU, curCtx);
          const degSizeU = Math.max(96, Math.round(sizeU * 0.56));
          const degBox =
            node.deg && node.deg.length > 0
              ? layoutSeq(node.deg, degSizeU, { fracDepth: curCtx.fracDepth, inScript: true })
              : null;
          const radW = Math.round(sizeU * 0.58);
          const degW = degBox ? Math.max(0, degBox.width - Math.round(radW * 0.42)) : 0;
          const topPad = Math.round(sizeU * 0.18);
          const strokeU = STANDARD_STROKE_U; // 0.6pt = 12 Twips chuẩn MathType gốc
          const ascent = Math.max(bodyBox.ascent + topPad, degBox ? degBox.ascent + Math.round(sizeU * 0.54) : 0);
          const descent = Math.max(bodyBox.descent, Math.round(sizeU * 0.22));
          const tailPad = Math.round(sizeU * 0.12);

          return {
            width: degW + radW + bodyBox.width + tailPad,
            ascent,
            descent,
            draw: (emf, x, y) => {
              const rx = x + degW;
              const topY = y - bodyBox.ascent - topPad + Math.round(strokeU * 0.5);
              const botY = y + Math.min(bodyBox.descent, Math.round(sizeU * 0.18));
              if (degBox) {
                degBox.draw(emf, x, y - Math.round(sizeU * 0.42));
              }
              emf.drawPolyline(
                [
                  [rx + Math.round(radW * 0.05), y - Math.round(sizeU * 0.20)],
                  [rx + Math.round(radW * 0.24), y - Math.round(sizeU * 0.28)],
                  [rx + Math.round(radW * 0.48), botY],
                  [rx + Math.round(radW * 0.88), topY],
                  [rx + radW + bodyBox.width + Math.round(tailPad * 0.6), topY]
                ],
                strokeU
              );
              bodyBox.draw(emf, rx + radW, y);
            }
          };
        }

        case "fence": {
          const left = node.left && node.left !== "." ? node.left : "";
          const right = node.right && node.right !== "." ? node.right : "";
          const fenceCtx = {
            fracDepth: curCtx.fracDepth,
            inScript: curCtx.inScript,
            inBraceSet: left === "{" && right === "}"
          };
          const bodyBox = layoutSeq(node.body || [], sizeU, fenceCtx);
          const vPad = Math.round(sizeU * 0.06);
          const delimAsc = bodyBox.ascent + vPad;
          const delimDesc = bodyBox.descent + vPad;
          const totalH = delimAsc + delimDesc;
          const isTall = totalH > Math.round(sizeU * 1.18);

          const lVec = left && isTall ? makeVectorDelimiterBox(left, totalH, sizeU) : null;
          const rVec = right && isTall ? makeVectorDelimiterBox(right, totalH, sizeU) : null;
          const lText = left && !lVec ? measureTextRun(left, sizeU, false, false) : null;
          const rText = right && !rVec ? measureTextRun(right, sizeU, false, false) : null;

          const lWidth = lVec ? lVec.width : (lText ? lText.width : 0);
          const rWidth = rVec ? rVec.width : (rText ? rText.width : 0);
          const pad = Math.round(sizeU * 0.05);

          return {
            width: lWidth + bodyBox.width + rWidth + pad * 2,
            ascent: Math.max(bodyBox.ascent, isTall ? delimAsc : Math.round(sizeU * 0.80)),
            descent: Math.max(bodyBox.descent, isTall ? delimDesc : Math.round(sizeU * 0.24)),
            draw: (emf, x, y) => {
              const topY = y - delimAsc;
              const botY = y + delimDesc;
              if (lVec) {
                lVec.draw(emf, x, topY, botY);
              } else if (lText) {
                lText.draw(emf, x, y);
              }
              bodyBox.draw(emf, x + lWidth + pad, y);
              if (rVec) {
                rVec.draw(emf, x + lWidth + bodyBox.width + pad * 2, topY, botY);
              } else if (rText) {
                rText.draw(emf, x + lWidth + bodyBox.width + pad * 2, y);
              }
            }
          };
        }

        case "nary": {
          const symMap = {
            int: "∫", iint: "∬", iiint: "∭", oint: "∮",
            sum: "∑", prod: "∏", coprod: "∐", bigcup: "⋃", bigcap: "⋂"
          };
          const sym = symMap[node.op] || "∫";
          const isInt = (node.op || "").indexOf("int") !== -1;
          // Dấu tích phân dùng Cambria Math kích thước 1.65 * fontSize, nét thường (lfWeight = 400)
          const bigSizeU = Math.round(sizeU * (isInt ? 1.65 : 1.55));
          const limSizeU = Math.max(96, Math.round(sizeU * 0.62));
          const limCtx = { fracDepth: curCtx.fracDepth, inScript: true };
          const symBox = measureTextRun(sym, bigSizeU, false, false);
          const subBox = node.sub ? layoutSeq(node.sub, limSizeU, limCtx) : null;
          const supBox = node.sup ? layoutSeq(node.sup, limSizeU, limCtx) : null;

          if (isInt) {
            // Tính bề rộng thực của dấu tích phân (kể cả phần móc trên vươn sang phải trong Cambria Math)
            let intVisualW = symBox.width;
            if (measureCtx) {
              try {
                const pxSize = (bigSizeU / UNITS_PER_PT) * (96 / 72);
                measureCtx.font =
                  "400 " +
                  Math.max(6, pxSize).toFixed(2) +
                  'px "Cambria Math", "Segoe UI Symbol", "Times New Roman", serif';
                const mInt = measureCtx.measureText(sym);
                if (
                  mInt &&
                  typeof mInt.actualBoundingBoxRight === "number" &&
                  mInt.actualBoundingBoxRight > 0
                ) {
                  const bboxRightU = Math.round((mInt.actualBoundingBoxRight * 72 / 96) * UNITS_PER_PT);
                  if (bboxRightU > intVisualW) intVisualW = bboxRightU;
                }
              } catch (_err) {
                // Giữ nguyên symBox.width
              }
            }
            const minIntRatio =
              node.op === "iiint" ? 1.24 :
              node.op === "iint" ? 0.90 :
              node.op === "oint" ? 0.68 :
              0.62;
            const intWidth = Math.max(intVisualW, Math.round(bigSizeU * minIntRatio));

            // Tách riêng tọa độ ngang cho cận trên (thoát hẳn móc trên) và cận dưới (gọn sát chân dưới)
            const upperOffset = intWidth + Math.round(sizeU * 0.12);
            const lowerOffset = Math.round(intWidth * 0.72);
            const supY = Math.round(sizeU * 0.96);
            const subY = Math.round(sizeU * 0.72);
            const rightExtent = Math.max(
              intWidth,
              supBox ? upperOffset + supBox.width : 0,
              subBox ? lowerOffset + subBox.width : 0
            );
            return {
              width: rightExtent + Math.round(sizeU * 0.18),
              ascent: Math.max(Math.round(symBox.ascent * 0.88), supBox ? supY + supBox.ascent : 0),
              descent: Math.max(symBox.descent + Math.round(sizeU * 0.24), subBox ? subY + subBox.descent : 0),
              draw: (emf, x, y) => {
                symBox.draw(emf, x, y + Math.round(sizeU * 0.22));
                if (supBox) supBox.draw(emf, x + upperOffset, y - supY);
                if (subBox) subBox.draw(emf, x + lowerOffset, y + subY);
              }
            };
          }

          const colW = Math.max(symBox.width, subBox ? subBox.width : 0, supBox ? supBox.width : 0);
          const vGap = Math.round(sizeU * 0.10);
          const asc = Math.round(symBox.ascent * 0.82) + (supBox ? supBox.ascent + supBox.descent + vGap : 0);
          const desc = symBox.descent + Math.round(sizeU * 0.12) + (subBox ? subBox.ascent + subBox.descent + vGap : 0);
          return {
            width: colW + Math.round(sizeU * 0.20),
            ascent: asc,
            descent: desc,
            draw: (emf, x, y) => {
              symBox.draw(emf, x + Math.round((colW - symBox.width) / 2), y + Math.round(sizeU * 0.12));
              if (supBox) {
                supBox.draw(
                  emf,
                  x + Math.round((colW - supBox.width) / 2),
                  y - Math.round(symBox.ascent * 0.82) - supBox.descent - vGap
                );
              }
              if (subBox) {
                subBox.draw(
                  emf,
                  x + Math.round((colW - subBox.width) / 2),
                  y + symBox.descent + Math.round(sizeU * 0.12) + subBox.ascent + vGap
                );
              }
            }
          };
        }

        case "lim": {
          const limBox = measureTextRun("lim", sizeU, false, false);
          const limCtx = { fracDepth: curCtx.fracDepth, inScript: true };
          const subBox = node.sub ? layoutSeq(node.sub, Math.max(96, Math.round(sizeU * 0.62)), limCtx) : null;
          const colW = Math.max(limBox.width, subBox ? subBox.width : 0);
          const vGap = Math.round(sizeU * 0.08);
          return {
            width: colW + Math.round(sizeU * 0.20),
            ascent: limBox.ascent,
            descent: limBox.descent + (subBox ? subBox.ascent + subBox.descent + vGap : 0),
            draw: (emf, x, y) => {
              limBox.draw(emf, x + Math.round((colW - limBox.width) / 2), y);
              if (subBox) {
                subBox.draw(emf, x + Math.round((colW - subBox.width) / 2), y + limBox.descent + subBox.ascent + vGap);
              }
            }
          };
        }

        case "accent": {
          const bodyBox = layoutSeq(node.body || [], sizeU, curCtx);
          const strokeU = STANDARD_STROKE_U; // 0.6pt = 12 Twips chuẩn MathType gốc
          const extraTop = node.cmd === "underline" ? 0 : Math.round(sizeU * 0.30);
          const extraBot = node.cmd === "underline" ? Math.round(sizeU * 0.22) : 0;
          const pad = Math.round(sizeU * 0.06);
          return {
            width: bodyBox.width + pad * 2,
            ascent: bodyBox.ascent + extraTop,
            descent: bodyBox.descent + extraBot,
            draw: (emf, x, y) => {
              const bx = x + pad;
              bodyBox.draw(emf, bx, y);
              if (node.cmd === "underline") {
                const uy = y + bodyBox.descent + Math.round(sizeU * 0.10);
                emf.drawLine(bx, uy, bx + bodyBox.width, uy, strokeU);
              } else if (node.cmd === "vec" || node.cmd === "overrightarrow") {
                const ay = y - bodyBox.ascent - Math.round(sizeU * 0.12);
                const head = Math.max(24, Math.round(sizeU * 0.16));
                emf.drawLine(bx, ay, bx + bodyBox.width, ay, strokeU);
                emf.drawPolyline(
                  [
                    [bx + bodyBox.width - head, ay - Math.round(head * 0.7)],
                    [bx + bodyBox.width, ay],
                    [bx + bodyBox.width - head, ay + Math.round(head * 0.7)]
                  ],
                  strokeU
                );
              } else if (node.cmd === "hat" || node.cmd === "widehat") {
                const hy = y - bodyBox.ascent - Math.round(sizeU * 0.08);
                emf.drawPolyline(
                  [
                    [bx, hy],
                    [bx + Math.round(bodyBox.width / 2), hy - Math.round(sizeU * 0.18)],
                    [bx + bodyBox.width, hy]
                  ],
                  strokeU
                );
              } else {
                const oy = y - bodyBox.ascent - Math.round(sizeU * 0.10);
                emf.drawLine(bx, oy, bx + bodyBox.width, oy, strokeU);
              }
            }
          };
        }

        case "env": {
          const cellSizeU = Math.max(120, Math.round(sizeU * 0.92));
          const rows = (node.rows || []).map((r) => r.map((cell) => layoutSeq(cell, cellSizeU, curCtx)));
          const rowCount = rows.length || 1;
          const colCount = Math.max(1, ...rows.map((r) => r.length));
          const colWidths = new Array(colCount).fill(0);
          const rowHeights = rows.map((r) => {
            let maxA = Math.round(cellSizeU * 0.74);
            let maxD = Math.round(cellSizeU * 0.24);
            r.forEach((cell, cIdx) => {
              if (cell.width > colWidths[cIdx]) colWidths[cIdx] = cell.width;
              if (cell.ascent > maxA) maxA = cell.ascent;
              if (cell.descent > maxD) maxD = cell.descent;
            });
            return { ascent: maxA, descent: maxD };
          });

          const colGap = Math.round(sizeU * 0.50);
          const rowGap = Math.round(sizeU * 0.28);
          const gridW = colWidths.reduce((a, b) => a + b, 0) + colGap * Math.max(0, colCount - 1);
          const totalH =
            rowHeights.reduce((a, r) => a + r.ascent + r.descent, 0) +
            rowGap * Math.max(0, rowCount - 1);
          const leftDelim =
            node.env === "cases"
              ? "{"
              : node.env === "pmatrix"
              ? "("
              : node.env === "bmatrix"
              ? "["
              : node.env === "vmatrix"
              ? "|"
              : node.env === "Vmatrix"
              ? "‖"
              : "";
          const rightDelim =
            node.env === "pmatrix"
              ? ")"
              : node.env === "bmatrix"
              ? "]"
              : node.env === "vmatrix"
              ? "|"
              : node.env === "Vmatrix"
              ? "‖"
              : "";
          const vPad = Math.round(sizeU * 0.08);
          const delimTotalH = totalH + vPad * 2;
          const lVec = leftDelim ? makeVectorDelimiterBox(leftDelim, delimTotalH, sizeU) : null;
          const rVec = rightDelim ? makeVectorDelimiterBox(rightDelim, delimTotalH, sizeU) : null;
          const lWidth = lVec ? lVec.width : 0;
          const rWidth = rVec ? rVec.width : 0;
          const innerPad = Math.round(sizeU * 0.12);
          const halfH = Math.round(delimTotalH / 2);
          const axisOffset = Math.round(sizeU * 0.28);

          return {
            width: lWidth + gridW + rWidth + innerPad * 2,
            ascent: halfH + axisOffset,
            descent: Math.max(Math.round(sizeU * 0.24), halfH - axisOffset),
            draw: (emf, x, y) => {
              const boxTopY = y - halfH - axisOffset;
              const boxBotY = boxTopY + delimTotalH;
              if (lVec) {
                lVec.draw(emf, x, boxTopY, boxBotY);
              }
              let cy = boxTopY + vPad;
              for (let r = 0; r < rows.length; r++) {
                const rh = rowHeights[r];
                let cx = x + lWidth + innerPad;
                for (let col = 0; col < rows[r].length; col++) {
                  const cell = rows[r][col];
                  const alignX = node.env === "cases" ? cx : cx + Math.round((colWidths[col] - cell.width) / 2);
                  cell.draw(emf, alignX, cy + rh.ascent);
                  cx += colWidths[col] + colGap;
                }
                cy += rh.ascent + rh.descent + rowGap;
              }
              if (rVec) {
                rVec.draw(emf, x + lWidth + innerPad + gridW + innerPad, boxTopY, boxBotY);
              }
            }
          };
        }

        default:
          return { width: 0, ascent: 0, descent: 0, draw: () => {} };
      }
    }

    /**
     * Vẽ các dấu ngoặc cao (tall delimiters):
     * - Ngoặc tròn (, ) và ngoặc nhọn {, }: vẽ khối đường cong kín chuẩn chữ in ấn (Filled Typographic Bezier Path)
     *   bằng EMR_BEGINPATH -> EMR_MOVETOEX -> EMR_POLYBEZIERTO -> EMR_CLOSEFIGURE -> EMR_ENDPATH -> EMR_FILLPATH
     *   (và ctx.beginPath/bezierCurveTo/closePath/fill cho PNG), tạo dáng trăng khuyết vuốt nhọn 2 đầu & mũi nhọn sắc nét.
     * - Ngoặc vuông [, ] và giá trị tuyệt đối |, ‖: nét thẳng mảnh chuẩn 0.6pt (12 Twips).
     */
    function makeVectorDelimiterBox(rawDelim, totalH, sizeU) {
      const ch = rawDelim === "\\{" ? "{" : rawDelim === "\\}" ? "}" : rawDelim === "\\|" ? "‖" : rawDelim;
      const strokeU = STANDARD_STROKE_U; // Độ dày nét cố định 0.6pt = 12 Twips chuẩn MathType gốc
      const h = Math.max(sizeU, totalH);

      if (ch === "(" || ch === ")") {
        const heightPt = h / UNITS_PER_PT;
        const bowW = Math.min(heightPt * 0.24, 6.5) * UNITS_PER_PT; // Độ rộng cong w = Math.min(heightPt * 0.24, 6.5) pt
        const sidePad = Math.round(0.45 * UNITS_PER_PT);
        const delimW = Math.max(Math.round(sizeU * 0.36), Math.round(bowW + sidePad * 2));
        return {
          width: delimW,
          draw: (driver, x, topY, botY) => {
            const dh = Math.max(20, botY - topY);
            const actualHeightPt = dh / UNITS_PER_PT;
            const curBowW = Math.min(actualHeightPt * 0.24, 6.5) * UNITS_PER_PT;
            const isLeft = ch === "(";
            const mx = (u) => (isLeft ? x + u : x + delimW - u);

            const uOut = (delimW - curBowW) / 2;
            const uIn = uOut + curBowW;
            const bellyThick = Math.min(1.0 * UNITS_PER_PT, curBowW * 0.42); // Bụng giữa ~1.0pt = 20 Twips
            const tipThick = 0.25 * UNITS_PER_PT; // Vuốt mỏng ~0.25pt = 5 Twips ở 2 đầu mút
            const midY = (topY + botY) / 2;
            const halfH = dh / 2;

            const uTopOut = uIn - tipThick * 0.5;
            const uMidIn = uOut + bellyThick;
            const innerSpan = Math.max(4, uIn - uMidIn);
            const tipYBevel = Math.min(tipThick * 0.85, halfH * 0.12);

            const startPt = [mx(uTopOut), topY];
            const bezierPts = [
              // Viền ngoài nửa trên: từ đầu mút trên -> đỉnh bụng giữa
              [mx(uOut + curBowW * 0.30), topY + halfH * 0.20],
              [mx(uOut), midY - halfH * 0.44],
              [mx(uOut), midY],
              // Viền ngoài nửa dưới: từ bụng giữa -> đầu mút dưới
              [mx(uOut), midY + halfH * 0.44],
              [mx(uOut + curBowW * 0.30), botY - halfH * 0.20],
              [mx(uTopOut), botY],
              // Đoạn khép mảnh đầu mút dưới (~0.25pt)
              [mx(uTopOut), botY],
              [mx(uIn), botY - tipYBevel],
              [mx(uIn), botY - tipYBevel],
              // Viền trong nửa dưới: từ đầu mút dưới -> mặt trong bụng giữa
              [mx(uMidIn + innerSpan * 0.34), botY - halfH * 0.22],
              [mx(uMidIn), midY + halfH * 0.42],
              [mx(uMidIn), midY],
              // Viền trong nửa trên: từ mặt trong bụng giữa -> đầu mút trên
              [mx(uMidIn), midY - halfH * 0.42],
              [mx(uMidIn + innerSpan * 0.34), topY + halfH * 0.22],
              [mx(uIn), topY + tipYBevel]
            ];

            driver.drawFilledBezierPath(startPt, bezierPts);
          }
        };
      }

      if (ch === "[" || ch === "]") {
        const delimW = Math.round(sizeU * 0.44);
        const hook = Math.round(delimW * 0.62);
        return {
          width: delimW,
          draw: (driver, x, topY, botY) => {
            if (ch === "[") {
              const xL = x + Math.round(delimW * 0.22);
              const xR = xL + hook;
              driver.drawPolyline(
                [
                  [xR, topY],
                  [xL, topY],
                  [xL, botY],
                  [xR, botY]
                ],
                strokeU
              );
            } else {
              const xR = x + Math.round(delimW * 0.78);
              const xL = xR - hook;
              driver.drawPolyline(
                [
                  [xL, topY],
                  [xR, topY],
                  [xR, botY],
                  [xL, botY]
                ],
                strokeU
              );
            }
          }
        };
      }

      if (ch === "{" || ch === "}") {
        const heightPt = h / UNITS_PER_PT;
        const braceW = Math.min(Math.max(heightPt * 0.22, 5.2), 7.8) * UNITS_PER_PT;
        const sidePad = Math.round(0.45 * UNITS_PER_PT);
        const delimW = Math.round(braceW + sidePad * 2);
        return {
          width: delimW,
          draw: (driver, x, topY, botY) => {
            const dh = Math.max(24, botY - topY);
            const actualHeightPt = dh / UNITS_PER_PT;
            const curBraceW = Math.min(Math.max(actualHeightPt * 0.22, 5.2), 7.8) * UNITS_PER_PT;
            const isLeft = ch === "{";
            const mx = (u) => (isLeft ? x + u : x + delimW - u);

            const uTip = (delimW - curBraceW) / 2;
            const uInner = uTip + curBraceW;
            const stemThick = Math.min(0.95 * UNITS_PER_PT, curBraceW * 0.28); // Thân đứng dày ~0.95pt = 19 Twips
            const tipThick = 0.30 * UNITS_PER_PT; // Đầu mút trên/dưới vuốt mảnh ~0.3pt = 6 Twips
            const beakHalf = tipThick * 0.35; // Mũi nhọn giữa thanh mảnh sắc nét

            const uStemCenter = uTip + curBraceW * 0.50;
            const uStemOut = uStemCenter - stemThick / 2;
            const uStemIn = uStemCenter + stemThick / 2;
            const uMidNotch = Math.min(uStemOut - 4, uTip + stemThick * 1.15);

            const midY = (topY + botY) / 2;
            const halfH = dh / 2;
            const q = Math.min(halfH * 0.44, Math.max(4.8 * UNITS_PER_PT, curBraceW * 0.85));
            const y1 = topY + q;
            const y2 = Math.max(y1, midY - q);
            const y3 = Math.min(botY - q, midY + q);
            const y4 = botY - q;

            const startPt = [mx(uInner), topY];
            const bezierPts = [
              // 1. Móc cong ngoài phía trên -> đỉnh thân đứng trên
              [mx(uStemOut + (uInner - uStemOut) * 0.22), topY],
              [mx(uStemOut), topY + q * 0.30],
              [mx(uStemOut), y1],
              // 2. Thân đứng thẳng ngoài phía trên
              [mx(uStemOut), y1 + (y2 - y1) / 3],
              [mx(uStemOut), y1 + ((y2 - y1) * 2) / 3],
              [mx(uStemOut), y2],
              // 3. Bẻ cong sắc nét ra mũi nhọn giữa (mép trên)
              [mx(uStemOut), midY - q * 0.34],
              [mx(uTip + (uStemOut - uTip) * 0.32), midY - beakHalf - q * 0.08],
              [mx(uTip), midY - beakHalf],
              // 4. Mũi nhọn giữa hướng ra ngoài
              [mx(uTip), midY - beakHalf * 0.33],
              [mx(uTip), midY + beakHalf * 0.33],
              [mx(uTip), midY + beakHalf],
              // 5. Bẻ cong từ mũi nhọn giữa xuống thân đứng dưới
              [mx(uTip + (uStemOut - uTip) * 0.32), midY + beakHalf + q * 0.08],
              [mx(uStemOut), midY + q * 0.34],
              [mx(uStemOut), y3],
              // 6. Thân đứng thẳng ngoài phía dưới
              [mx(uStemOut), y3 + (y4 - y3) / 3],
              [mx(uStemOut), y3 + ((y4 - y3) * 2) / 3],
              [mx(uStemOut), y4],
              // 7. Móc cong ngoài phía dưới -> đầu mút dưới
              [mx(uStemOut), botY - q * 0.30],
              [mx(uStemOut + (uInner - uStemOut) * 0.22), botY],
              [mx(uInner), botY],
              // 8. Đầu mút dưới vuốt mảnh (~0.3pt)
              [mx(uInner), botY - tipThick * 0.33],
              [mx(uInner), botY - tipThick * 0.67],
              [mx(uInner), botY - tipThick],
              // 9. Móc cong trong phía dưới -> chân thân đứng dưới
              [mx(uStemIn + (uInner - uStemIn) * 0.30), botY - tipThick],
              [mx(uStemIn), botY - q * 0.36],
              [mx(uStemIn), y4],
              // 10. Thân đứng thẳng trong phía dưới
              [mx(uStemIn), y4 - (y4 - y3) / 3],
              [mx(uStemIn), y4 - ((y4 - y3) * 2) / 3],
              [mx(uStemIn), y3],
              // 11. Mép trong đi vào khía nhọn giữa (mép dưới)
              [mx(uStemIn), midY + q * 0.44],
              [mx(uMidNotch + (uStemIn - uMidNotch) * 0.36), midY + q * 0.08],
              [mx(uMidNotch), midY],
              // 12. Mép trong từ khía nhọn giữa lên thân đứng trên
              [mx(uMidNotch + (uStemIn - uMidNotch) * 0.36), midY - q * 0.08],
              [mx(uStemIn), midY - q * 0.44],
              [mx(uStemIn), y2],
              // 13. Thân đứng thẳng trong phía trên
              [mx(uStemIn), y2 - (y2 - y1) / 3],
              [mx(uStemIn), y2 - ((y2 - y1) * 2) / 3],
              [mx(uStemIn), y1],
              // 14. Móc cong trong phía trên -> đầu mút trên
              [mx(uStemIn), topY + q * 0.36],
              [mx(uStemIn + (uInner - uStemIn) * 0.30), topY + tipThick],
              [mx(uInner), topY + tipThick]
            ];

            driver.drawFilledBezierPath(startPt, bezierPts);
          }
        };
      }

      if (ch === "|" || ch === "‖") {
        const delimW = ch === "‖" ? Math.round(sizeU * 0.42) : Math.round(sizeU * 0.28);
        return {
          width: delimW,
          draw: (driver, x, topY, botY) => {
            if (ch === "‖") {
              driver.drawLine(x + delimW * 0.34, topY, x + delimW * 0.34, botY, strokeU);
              driver.drawLine(x + delimW * 0.66, topY, x + delimW * 0.66, botY, strokeU);
            } else {
              driver.drawLine(x + delimW * 0.50, topY, x + delimW * 0.50, botY, strokeU);
            }
          }
        };
      }

      return null;
    }

    // 1. Tính toán bố cục vector toàn công thức theo đơn vị logical units (20 units = 1 pt = 1440 DPI Twips)
    const rootBox = layoutSeq(astNodes, baseSizeU, { fracDepth: 0, inScript: false });
    const padX = Math.round(baseSizeU * 0.14);
    const padY = Math.round(baseSizeU * 0.10);
    const widthU = Math.max(120, Math.ceil(rootBox.width + padX * 2));
    const heightU = Math.max(160, Math.ceil(rootBox.ascent + rootBox.descent + padY * 2));
    const baselineY = padY + rootBox.ascent;
    const depthU = heightU - baselineY; // Độ sâu từ đường cơ sở (dấu '=') xuống đáy công thức

    const widthPt = Number((widthU / UNITS_PER_PT).toFixed(2));
    const heightPt = Number((heightU / UNITS_PER_PT).toFixed(2));
    const depthPt = Number((depthU / UNITS_PER_PT).toFixed(2));

    // Quy đổi chuẩn 96 DPI (1 pt = 96/72 px) dùng cho Canvas 2D PNG chế độ nét cao
    const PX_PER_PT = 96 / 72;
    const PX_PER_U = PX_PER_PT / UNITS_PER_PT;
    const widthPx = Math.max(8, Math.round(widthPt * PX_PER_PT));
    const heightPx = Math.max(10, Math.round(heightPt * PX_PER_PT));

    return {
      rootBox,
      padX,
      padY,
      baselineY,
      UNITS_PER_PT,
      widthU,
      heightU,
      widthPt,
      heightPt,
      depthPt,
      widthPx,
      heightPx,
      PX_PER_U
    };
  }

  /**
   * Tạo tệp ảnh vector nhị phân MS-EMF (Enhanced Metafile) chuẩn Windows GDI 1440 DPI (Twips, 1 pt = 20 Twips):
   * - EMR_HEADER (108 bytes): rclBounds [0,0,round(widthPt*20),round(heightPt*20)],
   *   rclFrame [0,0,round(widthPt*35.2778),round(heightPt*35.2778)] (0.01mm HIMETRIC giữ nguyên kích thước hiển thị),
   *   szlDevice [14400,14400], szlMillimeters [254,254], szlMicrometers [254000,254000].
   * - EMR_EXTCREATEFONTINDIRECTW: lfHeight = -Math.round(fontSizePt * 20), lfOutPrecision = 4 (OUT_TT_PRECIS),
   *   lfQuality = 4 (ANTIALIASED_QUALITY), đa font Times New Roman + Cambria Math (DEFAULT_CHARSET = 1).
   * - Nét vẽ vector phân số/ngoặc mảnh chuẩn 0.6pt = 12 Twips, khử răng cưa hoàn toàn trên Word Windows.
   */
  function buildEmfBase64(astNodes, fontSizePt, displayMode) {
    const layout = layoutAstVectorMetrics(astNodes, fontSizePt, displayMode);
    const {
      rootBox,
      padX,
      baselineY,
      UNITS_PER_PT,
      widthPt,
      heightPt,
      depthPt,
      widthPx,
      heightPx
    } = layout;

    // Hệ tọa độ logic EMF 1440 DPI (1 pt = 20 Twips) -> triệt tiêu hoàn toàn răng cưa vector
    const SCALE = 20;
    const TWIPS_PER_U = SCALE / (UNITS_PER_PT || 20); // = 1 khi UNITS_PER_PT = 20
    const widthTwips = Math.max(20, Math.round(widthPt * SCALE));
    const heightTwips = Math.max(20, Math.round(heightPt * SCALE));

    // Bộ ghi bản ghi nhị phân MS-EMF (4-byte aligned records)
    const chunks = [];
    let totalBytes = 0;
    let recordCount = 0;

    function pushRecord(buf) {
      chunks.push(buf);
      totalBytes += buf.length;
      recordCount += 1;
    }

    function makeRec(type, size) {
      const buf = new Uint8Array(size);
      const dv = new DataView(buf.buffer);
      dv.setUint32(0, type, true);
      dv.setUint32(4, size, true);
      return { buf, dv };
    }

    function writeUtf16Fixed(dv, byteOffset, str, maxChars) {
      const len = Math.min(str.length, maxChars - 1);
      for (let i = 0; i < len; i++) {
        dv.setUint16(byteOffset + i * 2, str.charCodeAt(i), true);
      }
      dv.setUint16(byteOffset + len * 2, 0, true);
    }

    function emitSimpleRec(type) {
      const r = makeRec(type, 8);
      pushRecord(r.buf);
    }

    function emitU32Rec(type, val) {
      const r = makeRec(type, 12);
      r.dv.setUint32(8, val, true);
      pushRecord(r.buf);
    }

    function emitPointRec(type, x, y) {
      const r = makeRec(type, 16);
      r.dv.setInt32(8, Math.round(x), true);
      r.dv.setInt32(12, Math.round(y), true);
      pushRecord(r.buf);
    }

    // Bản ghi 0: EMR_HEADER (108 bytes — sẽ cập nhật nBytes, nRecords, nHandles ở bước cuối)
    const headerRec = makeRec(1, 108);
    const hdv = headerRec.dv;
    // rclBounds (logical bounds theo hệ 1440 DPI Twips: 1 pt = 20 Twips)
    hdv.setInt32(8, 0, true);
    hdv.setInt32(12, 0, true);
    hdv.setInt32(16, widthTwips, true);
    hdv.setInt32(20, heightTwips, true);
    // rclFrame (0.01 mm HIMETRIC: 1 pt = 35.2778 -> giữ nguyên kích thước hiển thị chuẩn trên Word)
    const frameW = Math.max(1, Math.round(widthPt * 35.2778));
    const frameH = Math.max(1, Math.round(heightPt * 35.2778));
    hdv.setInt32(24, 0, true);
    hdv.setInt32(28, 0, true);
    hdv.setInt32(32, frameW, true);
    hdv.setInt32(36, frameH, true);
    // dSignature = " EMF" (0x464D4520), nVersion = 0x00010000
    hdv.setUint32(40, 0x464d4520, true);
    hdv.setUint32(44, 0x00010000, true);
    // szlDevice = [14400, 14400], szlMillimeters = [254, 254] (chuẩn 1440 DPI = 14400 / 10 inch)
    hdv.setInt32(72, 14400, true);
    hdv.setInt32(76, 14400, true);
    hdv.setInt32(80, 254, true);
    hdv.setInt32(84, 254, true);
    // szlMicrometers = [254000, 254000] (khớp szlMillimeters * 1000)
    hdv.setInt32(100, 254000, true);
    hdv.setInt32(104, 254000, true);
    pushRecord(headerRec.buf);

    // Các bản ghi thiết lập GDI bắt buộc trước khi vẽ
    emitU32Rec(17, 1);          // EMR_SETMAPMODE (MM_TEXT = 1)
    emitU32Rec(18, 1);          // EMR_SETBKMODE (TRANSPARENT = 1)
    emitU32Rec(19, 2);          // EMR_SETPOLYFILLMODE (WINDING = 2)
    emitU32Rec(24, 0x00000000); // EMR_SETTEXTCOLOR (RGB Black)
    emitU32Rec(22, 24);         // EMR_SETTEXTALIGN (TA_LEFT | TA_BASELINE = 24)

    // Quản lý đa handle GDI (Times New Roman + Cambria Math cho ký hiệu toán học, pen & brush tô khối)
    let nextHandle = 1;
    const allocatedHandles = [];
    const fontHandles = new Map();
    const penHandles = new Map();
    let solidBlackBrushHandle = 0;
    let activeFontHandle = 0;
    let activePenHandle = 0;
    let activeBrushHandle = 0;

    function selectObject(ihObject) {
      emitU32Rec(37, ihObject); // EMR_SELECTOBJECT
    }

    function ensureSolidBlackBrush() {
      if (!solidBlackBrushHandle) {
        solidBlackBrushHandle = nextHandle++;
        allocatedHandles.push(solidBlackBrushHandle);

        // EMR_CREATEBRUSHINDIRECT (Type 39, 24 bytes — BS_SOLID, RGB Black 0x00000000)
        const rec = makeRec(39, 24);
        const dv = rec.dv;
        dv.setUint32(8, solidBlackBrushHandle, true); // ihBrush
        dv.setUint32(12, 0, true);                    // lbStyle = BS_SOLID (0)
        dv.setUint32(16, 0x00000000, true);           // lbColor = RGB(0, 0, 0)
        dv.setUint32(20, 0, true);                    // lbHatch = 0
        pushRecord(rec.buf);
      }

      if (activeBrushHandle !== solidBlackBrushHandle) {
        selectObject(solidBlackBrushHandle);
        activeBrushHandle = solidBlackBrushHandle;
      }
    }

    function ensureFont(sizeU, italic, bold, fontFamily) {
      const faceName = fontFamily || "Times New Roman";
      const heightTwipsFont = Math.max(40, Math.round((sizeU / (UNITS_PER_PT || 20)) * SCALE));
      const key = faceName + "_" + heightTwipsFont + "_" + (italic ? 1 : 0) + "_" + (bold ? 1 : 0);
      let handle = fontHandles.get(key);
      if (!handle) {
        handle = nextHandle++;
        fontHandles.set(key, handle);
        allocatedHandles.push(handle);

        // EMR_EXTCREATEFONTINDIRECTW (Type 82, 332 bytes — EXTLOGFONTW)
        const rec = makeRec(82, 332);
        const dv = rec.dv;
        dv.setUint32(8, handle, true);
        dv.setInt32(12, -heightTwipsFont, true); // lfHeight = -Math.round(fontSizePt * 20) khớp 100% 12pt (240 Twips)
        dv.setInt32(16, 0, true);                // lfWidth = 0
        dv.setInt32(20, 0, true);                // lfEscapement
        dv.setInt32(24, 0, true);                // lfOrientation
        dv.setInt32(28, bold ? 700 : 400, true); // lfWeight
        dv.setUint8(32, italic ? 1 : 0);         // lfItalic
        dv.setUint8(33, 0);                      // lfUnderline
        dv.setUint8(34, 0);                      // lfStrikeOut
        dv.setUint8(35, 1);                      // lfCharSet = DEFAULT_CHARSET (1)
        dv.setUint8(36, 4);                      // lfOutPrecision = OUT_TT_PRECIS (4)
        dv.setUint8(37, 0);                      // lfClipPrecision = CLIP_DEFAULT_PRECIS (0)
        dv.setUint8(38, 4);                      // lfQuality = ANTIALIASED_QUALITY (4)
        dv.setUint8(39, 0x12);                   // lfPitchAndFamily = VARIABLE_PITCH | FF_ROMAN
        writeUtf16Fixed(dv, 40, faceName, 32);
        writeUtf16Fixed(dv, 104, faceName, 64);
        writeUtf16Fixed(
          dv,
          232,
          bold ? (italic ? "Bold Italic" : "Bold") : (italic ? "Italic" : "Regular"),
          32
        );
        pushRecord(rec.buf);
      }

      if (activeFontHandle !== handle) {
        selectObject(handle);
        activeFontHandle = handle;
      }
    }

    function ensurePen(strokeU) {
      const wTwips = Math.max(6, Math.round(strokeU * TWIPS_PER_U)); // Chuẩn 0.6pt = 12 Twips
      let handle = penHandles.get(wTwips);
      if (!handle) {
        handle = nextHandle++;
        penHandles.set(wTwips, handle);
        allocatedHandles.push(handle);

        // EMR_CREATEPEN (Type 38, 28 bytes)
        const rec = makeRec(38, 28);
        const dv = rec.dv;
        dv.setUint32(8, handle, true);
        dv.setUint32(12, 0, true);          // PS_SOLID
        dv.setInt32(16, wTwips, true);      // Width.x (1440 DPI Twips: 0.6pt = 12)
        dv.setInt32(20, 0, true);           // Width.y
        dv.setUint32(24, 0x00000000, true); // RGB Black
        pushRecord(rec.buf);
      }

      if (activePenHandle !== handle) {
        selectObject(handle);
        activePenHandle = handle;
      }
    }

    function emitExtTextOutRun(subStr, rxU, ryU, sizeU, italic, bold, subRunWU, useMathFont) {
      if (!subStr || subStr.length === 0) return;
      const fontFamily = useMathFont ? "Cambria Math" : "Times New Roman";
      const effItalic = useMathFont ? (italic && isGreekChar(subStr[0])) : italic;
      ensureFont(sizeU, effItalic, bold, fontFamily);

      const nChars = subStr.length;
      const strBytes = nChars * 2;
      const alignedStrBytes = Math.ceil(strBytes / 4) * 4;
      const offString = 76;
      const recSize = offString + alignedStrBytes; // Tổng độ dài luôn chia hết cho 4, không truyền Dx

      // EMR_EXTTEXTOUTW (Type 84)
      const rec = makeRec(84, recSize);
      const dv = rec.dv;
      const rx = Math.round(rxU * TWIPS_PER_U);
      const ry = Math.round(ryU * TWIPS_PER_U);
      const sizeTwips = Math.max(40, Math.round(sizeU * TWIPS_PER_U));
      const runWTwips = Math.max(20, Math.round(subRunWU * TWIPS_PER_U));

      const bLeft = Math.max(0, Math.min(widthTwips, rx));
      const bTop = Math.max(0, Math.min(heightTwips, ry - sizeTwips));
      const bRight = Math.max(bLeft, Math.min(widthTwips, rx + runWTwips));
      const bBottom = Math.max(bTop, Math.min(heightTwips, ry + Math.round(sizeTwips * 0.35)));

      // rclBounds (1440 DPI Twips)
      dv.setInt32(8, bLeft, true);
      dv.setInt32(12, bTop, true);
      dv.setInt32(16, bRight, true);
      dv.setInt32(20, bBottom, true);
      dv.setUint32(24, 1, true);         // iGraphicsMode = GM_COMPATIBLE (1)
      dv.setFloat32(28, 1.0, true);      // exScale = 1.0
      dv.setFloat32(32, 1.0, true);      // eyScale = 1.0
      // EmrText header (bắt đầu tại byte 36, dài đúng 40 bytes -> kết thúc tại byte 76)
      dv.setInt32(36, rx, true);         // Reference.x (Twips)
      dv.setInt32(40, ry, true);         // Reference.y (TA_BASELINE, Twips)
      dv.setUint32(44, nChars, true);    // nChars
      dv.setUint32(48, offString, true); // offString = 76
      dv.setUint32(52, 0, true);         // fOptions = 0
      dv.setInt32(56, 0, true);          // rcl.left
      dv.setInt32(60, 0, true);          // rcl.top
      dv.setInt32(64, 0, true);          // rcl.right
      dv.setInt32(68, 0, true);          // rcl.bottom
      dv.setUint32(72, 0, true);         // offDx = 0 (không truyền mảng Dx)

      // Chuỗi UTF-16LE tại byte 76 (các byte dư tới alignedStrBytes mặc định đã là 0x00)
      for (let i = 0; i < nChars; i++) {
        dv.setUint16(offString + i * 2, subStr.charCodeAt(i), true);
      }
      pushRecord(rec.buf);
    }

    const emfDriver = {
      drawText(str, dxArr, x, y, sizeU, italic, bold, runW) {
        if (!str || str.length === 0) return;
        // Tách chuỗi thành các đoạn liên tiếp cùng họ font (Cambria Math vs Times New Roman)
        let segStart = 0;
        let segIsMath = isMathSymbolFont(str[0]);
        let segX = x;
        let segW = 0;

        for (let i = 0; i < str.length; i++) {
          const chIsMath = isMathSymbolFont(str[i]);
          const chAdv = (dxArr && dxArr[i]) || Math.round(sizeU * 0.5);
          if (i > segStart && chIsMath !== segIsMath) {
            emitExtTextOutRun(str.slice(segStart, i), segX, y, sizeU, italic, bold, segW, segIsMath);
            segStart = i;
            segIsMath = chIsMath;
            segX += segW;
            segW = chAdv;
          } else {
            segW += chAdv;
          }
        }
        const finalW = segStart === 0 ? runW : segW;
        emitExtTextOutRun(str.slice(segStart), segX, y, sizeU, italic, bold, finalW, segIsMath);
      },

      drawLine(x1, y1, x2, y2, strokeU) {
        ensurePen(strokeU);
        emitPointRec(27, x1 * TWIPS_PER_U, y1 * TWIPS_PER_U); // EMR_MOVETOEX
        emitPointRec(54, x2 * TWIPS_PER_U, y2 * TWIPS_PER_U); // EMR_LINETO
      },

      drawPolyline(points, strokeU) {
        if (!points || points.length < 2) return;
        ensurePen(strokeU);
        emitPointRec(27, points[0][0] * TWIPS_PER_U, points[0][1] * TWIPS_PER_U); // EMR_MOVETOEX
        for (let i = 1; i < points.length; i++) {
          emitPointRec(54, points[i][0] * TWIPS_PER_U, points[i][1] * TWIPS_PER_U); // EMR_LINETO
        }
      },

      drawPolyBezier(points, strokeU) {
        if (!points || points.length < 4 || (points.length - 1) % 3 !== 0) return;
        ensurePen(strokeU);
        const count = points.length;
        const recSize = 28 + count * 8; // EMR_POLYBEZIER (Type 2) luôn chia hết cho 4
        const rec = makeRec(2, recSize);
        const dv = rec.dv;

        let minX = widthTwips;
        let minY = heightTwips;
        let maxX = 0;
        let maxY = 0;
        const twipsPts = new Array(count);
        for (let i = 0; i < count; i++) {
          const px = Math.round(points[i][0] * TWIPS_PER_U);
          const py = Math.round(points[i][1] * TWIPS_PER_U);
          twipsPts[i] = [px, py];
          if (px < minX) minX = px;
          if (py < minY) minY = py;
          if (px > maxX) maxX = px;
          if (py > maxY) maxY = py;
        }

        const bLeft = Math.max(0, Math.min(widthTwips, minX));
        const bTop = Math.max(0, Math.min(heightTwips, minY));
        const bRight = Math.max(bLeft, Math.min(widthTwips, maxX));
        const bBottom = Math.max(bTop, Math.min(heightTwips, maxY));

        dv.setInt32(8, bLeft, true);
        dv.setInt32(12, bTop, true);
        dv.setInt32(16, bRight, true);
        dv.setInt32(20, bBottom, true);
        dv.setUint32(24, count, true);
        for (let i = 0; i < count; i++) {
          dv.setInt32(28 + i * 8, twipsPts[i][0], true);
          dv.setInt32(28 + i * 8 + 4, twipsPts[i][1], true);
        }
        pushRecord(rec.buf);
      },

      drawFilledBezierPath(startPt, bezierPts) {
        if (!startPt || !bezierPts || bezierPts.length < 3 || bezierPts.length % 3 !== 0) return;

        const sx = Math.round(startPt[0] * TWIPS_PER_U);
        const sy = Math.round(startPt[1] * TWIPS_PER_U);
        let minX = sx;
        let minY = sy;
        let maxX = sx;
        let maxY = sy;

        const count = bezierPts.length;
        const twipsPts = new Array(count);
        for (let i = 0; i < count; i++) {
          const px = Math.round(bezierPts[i][0] * TWIPS_PER_U);
          const py = Math.round(bezierPts[i][1] * TWIPS_PER_U);
          twipsPts[i] = [px, py];
          if (px < minX) minX = px;
          if (py < minY) minY = py;
          if (px > maxX) maxX = px;
          if (py > maxY) maxY = py;
        }

        const bLeft = Math.max(0, Math.min(widthTwips, minX));
        const bTop = Math.max(0, Math.min(heightTwips, minY));
        const bRight = Math.max(bLeft, Math.min(widthTwips, maxX));
        const bBottom = Math.max(bTop, Math.min(heightTwips, maxY));

        // Chuỗi GDI Filled Path chuẩn: BEGINPATH(59) -> MOVETOEX(27) -> POLYBEZIERTO(5) -> CLOSEFIGURE(61) -> ENDPATH(60) -> BRUSH(39) -> FILLPATH(62)
        emitSimpleRec(59);          // EMR_BEGINPATH
        emitPointRec(27, sx, sy);   // EMR_MOVETOEX

        const polyRec = makeRec(5, 28 + count * 8); // EMR_POLYBEZIERTO (Type 5)
        const pdv = polyRec.dv;
        pdv.setInt32(8, bLeft, true);
        pdv.setInt32(12, bTop, true);
        pdv.setInt32(16, bRight, true);
        pdv.setInt32(20, bBottom, true);
        pdv.setUint32(24, count, true);
        for (let i = 0; i < count; i++) {
          pdv.setInt32(28 + i * 8, twipsPts[i][0], true);
          pdv.setInt32(28 + i * 8 + 4, twipsPts[i][1], true);
        }
        pushRecord(polyRec.buf);

        emitSimpleRec(61);          // EMR_CLOSEFIGURE
        emitSimpleRec(60);          // EMR_ENDPATH
        ensureSolidBlackBrush();    // EMR_CREATEBRUSHINDIRECT (39, 0x00000000) + EMR_SELECTOBJECT (37)

        const fillRec = makeRec(62, 24); // EMR_FILLPATH (Type 62, 24 bytes: Type + Size + rclBounds)
        const fdv = fillRec.dv;
        fdv.setInt32(8, bLeft, true);
        fdv.setInt32(12, bTop, true);
        fdv.setInt32(16, bRight, true);
        fdv.setInt32(20, bBottom, true);
        pushRecord(fillRec.buf);
      }
    };

    // Vẽ toàn bộ cây công thức toán học ra các bản ghi vector EMF 1440 DPI
    rootBox.draw(emfDriver, padX, baselineY);

    // Chọn lại STOCK_OBJECT trước khi EMR_DELETEOBJECT để giải phóng sạch handle GDI
    if (activeFontHandle) selectObject(0x8000000d);  // SYSTEM_FONT
    if (activePenHandle) selectObject(0x80000007);   // BLACK_PEN
    if (activeBrushHandle) selectObject(0x80000005); // NULL_BRUSH
    for (let i = 0; i < allocatedHandles.length; i++) {
      emitU32Rec(40, allocatedHandles[i]); // EMR_DELETEOBJECT
    }

    // Bản ghi cuối: EMR_EOF (Type 14, 20 bytes)
    const eofRec = makeRec(14, 20);
    eofRec.dv.setUint32(8, 0, true);   // nPalEntries
    eofRec.dv.setUint32(12, 16, true); // offPalEntries
    eofRec.dv.setUint32(16, 20, true); // nSizeLast
    pushRecord(eofRec.buf);

    // Cập nhật chính xác tổng số byte (nBytes), tổng số bản ghi (nRecords) và số handle (nHandles)
    hdv.setUint32(48, totalBytes, true);  // nBytes
    hdv.setUint32(52, recordCount, true); // nRecords
    hdv.setUint16(56, nextHandle, true);  // nHandles = maxHandle + 1

    const emfBytes = new Uint8Array(totalBytes);
    let cursor = 0;
    for (let i = 0; i < chunks.length; i++) {
      emfBytes.set(chunks[i], cursor);
      cursor += chunks[i].length;
    }

    const emfBase64 = uint8ArrayToBase64(emfBytes);
    return {
      imageFormat: "emf",
      emfBytes,
      emfBase64,
      imageBase64: emfBase64,
      widthPt,
      heightPt,
      depthPt,
      widthPx,
      heightPx,
      widthTwips,
      heightTwips
    };
  }

  /**
   * Tùy chọn dự phòng an toàn: Vẽ công thức trực tiếp bằng Canvas 2D độ phân giải cao (scale = 4, ~384 DPI)
   * với font Times New Roman sắc nét, màu đen, nền trong suốt, xuất ra PNG Base64 (media/image1.png).
   */
  function buildHighDpiPngBase64(astNodes, fontSizePt, displayMode) {
    const layout = layoutAstVectorMetrics(astNodes, fontSizePt, displayMode);
    const {
      rootBox,
      padX,
      baselineY,
      widthPt,
      heightPt,
      depthPt,
      widthPx,
      heightPx,
      PX_PER_U
    } = layout;

    const canvas =
      dom.mtPreviewCanvas ||
      (typeof document !== "undefined" ? document.createElement("canvas") : null);
    if (!canvas || typeof canvas.getContext !== "function" || typeof canvas.toDataURL !== "function") {
      return null;
    }

    const SCALE = 4; // 96 DPI * 4 = 384 DPI (> 300 DPI)
    canvas.width = Math.max(16, Math.ceil(widthPx * SCALE));
    canvas.height = Math.max(16, Math.ceil(heightPx * SCALE));

    const ctx = canvas.getContext("2d");
    if (!ctx) return null;

    ctx.save();
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    // Tô nền trắng #FFFFFF trước khi vẽ chữ đen #000000 để VML trên Word 2019 Windows hiển thị rõ 100%
    ctx.fillStyle = "#FFFFFF";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.scale(SCALE, SCALE);
    ctx.fillStyle = "#000000";
    ctx.strokeStyle = "#000000";
    ctx.textBaseline = "alphabetic";
    ctx.textAlign = "left";
    ctx.lineCap = "round";
    ctx.lineJoin = "round";

    const canvasDriver = {
      drawText(str, dxArr, x, y, sizeU, italic, bold) {
        if (!str || str.length === 0) return;
        const pxSize = Math.max(6, sizeU * PX_PER_U);
        ctx.fillStyle = "#000000";

        const drawSub = (subStr, sxU, useMathFont) => {
          if (!subStr) return;
          const effItalic = useMathFont ? (italic && isGreekChar(subStr[0])) : italic;
          const prefix = (effItalic ? "italic " : "") + (bold ? "700 " : "400 ");
          const fontStack = useMathFont
            ? '"Cambria Math", "Segoe UI Symbol", "Times New Roman", serif'
            : '"Times New Roman", serif';
          ctx.font = prefix + pxSize.toFixed(2) + "px " + fontStack;
          ctx.fillText(subStr, sxU * PX_PER_U, y * PX_PER_U);
        };

        let segStart = 0;
        let segIsMath = isMathSymbolFont(str[0]);
        let segX = x;
        let segW = 0;
        for (let i = 0; i < str.length; i++) {
          const chIsMath = isMathSymbolFont(str[i]);
          const chAdv = (dxArr && dxArr[i]) || Math.round(sizeU * 0.5);
          if (i > segStart && chIsMath !== segIsMath) {
            drawSub(str.slice(segStart, i), segX, segIsMath);
            segStart = i;
            segIsMath = chIsMath;
            segX += segW;
            segW = chAdv;
          } else {
            segW += chAdv;
          }
        }
        drawSub(str.slice(segStart), segX, segIsMath);
      },

      drawLine(x1, y1, x2, y2, strokeU) {
        ctx.strokeStyle = "#000000";
        ctx.lineWidth = Math.max(0.75, strokeU * PX_PER_U);
        ctx.beginPath();
        ctx.moveTo(x1 * PX_PER_U, y1 * PX_PER_U);
        ctx.lineTo(x2 * PX_PER_U, y2 * PX_PER_U);
        ctx.stroke();
      },

      drawPolyline(points, strokeU) {
        if (!points || points.length < 2) return;
        ctx.strokeStyle = "#000000";
        ctx.lineWidth = Math.max(0.75, strokeU * PX_PER_U);
        ctx.beginPath();
        ctx.moveTo(points[0][0] * PX_PER_U, points[0][1] * PX_PER_U);
        for (let i = 1; i < points.length; i++) {
          ctx.lineTo(points[i][0] * PX_PER_U, points[i][1] * PX_PER_U);
        }
        ctx.stroke();
      },

      drawPolyBezier(points, strokeU) {
        if (!points || points.length < 4 || (points.length - 1) % 3 !== 0) return;
        ctx.strokeStyle = "#000000";
        ctx.lineWidth = Math.max(0.75, strokeU * PX_PER_U);
        ctx.beginPath();
        ctx.moveTo(points[0][0] * PX_PER_U, points[0][1] * PX_PER_U);
        for (let i = 1; i + 2 < points.length; i += 3) {
          ctx.bezierCurveTo(
            points[i][0] * PX_PER_U,
            points[i][1] * PX_PER_U,
            points[i + 1][0] * PX_PER_U,
            points[i + 1][1] * PX_PER_U,
            points[i + 2][0] * PX_PER_U,
            points[i + 2][1] * PX_PER_U
          );
        }
        ctx.stroke();
      },

      drawFilledBezierPath(startPt, bezierPts) {
        if (!startPt || !bezierPts || bezierPts.length < 3 || bezierPts.length % 3 !== 0) return;
        ctx.fillStyle = "#000000";
        ctx.beginPath();
        ctx.moveTo(startPt[0] * PX_PER_U, startPt[1] * PX_PER_U);
        for (let i = 0; i + 2 < bezierPts.length; i += 3) {
          ctx.bezierCurveTo(
            bezierPts[i][0] * PX_PER_U,
            bezierPts[i][1] * PX_PER_U,
            bezierPts[i + 1][0] * PX_PER_U,
            bezierPts[i + 1][1] * PX_PER_U,
            bezierPts[i + 2][0] * PX_PER_U,
            bezierPts[i + 2][1] * PX_PER_U
          );
        }
        ctx.closePath();
        ctx.fill();
      }
    };

    rootBox.draw(canvasDriver, padX, baselineY);
    ctx.restore();

    const dataUrl = canvas.toDataURL("image/png");
    const pngBase64 = sanitizeBase64Payload(dataUrl);
    if (!pngBase64) return null;

    return {
      imageFormat: "png",
      pngBase64,
      imageBase64: pngBase64,
      widthPt,
      heightPt,
      depthPt,
      widthPx,
      heightPx
    };
  }

  /**
   * Làm sạch chuỗi Base64 đưa vào <pkg:binaryData>:
   * Cắt bỏ hoàn toàn tiền tố data URI (vd: data:image/png;base64,) và xóa mọi ký tự xuống dòng/khoảng trắng thừa.
   */
  function sanitizeBase64Payload(raw) {
    return String(raw || "")
      .replace(/^data:[^;,]+;base64,/i, "")
      .replace(/\s+/g, "")
      .trim();
  }

  /**
   * Điều phối sinh ảnh hiển thị cho đối tượng MathType:
   * - Mặc định: vector EMF chuẩn GDI 96 DPI (buildEmfBase64)
   * - Khi bật "Dùng ảnh PNG nét cao (300 DPI)": Canvas 2D scale=4 (buildHighDpiPngBase64), tự fallback về EMF nếu không có Canvas.
   */
  function renderMathTypePreview(astNodes, fontSizePt, displayMode, useHighDpiPng) {
    if (useHighDpiPng) {
      const pngRes = buildHighDpiPngBase64(astNodes, fontSizePt, displayMode);
      if (pngRes && pngRes.imageBase64) return pngRes;
    }
    return buildEmfBase64(astNodes, fontSizePt, displayMode);
  }

  function renderAstToEmf(astNodes, fontSizePt, displayMode) {
    return buildEmfBase64(astNodes, fontSizePt, displayMode);
  }

  window.buildEmfBase64 = buildEmfBase64;
  window.buildHighDpiPngBase64 = buildHighDpiPngBase64;
  window.renderAstToEmf = renderAstToEmf;

  /**
   * Tạo gói Flat OPC OOXML (<pkg:package>) chuẩn độc lập cho đối tượng MathType 7.0 (Equation.DSMT4),
   * tương thích đầy đủ cả Word 2019 Windows (đủ <v:shapetype id="_x0000_t75"> với <v:formulas>, <v:stroke>, <v:path>, <o:lock>)
   * lẫn Word 2021 macOS / Word 365:
   * - Ảnh hiển thị: mặc định /word/media/image1.emf (image/x-emf) hoặc /word/media/image1.png (image/png) khi bật chế độ PNG 300 DPI
   * - Căn chỉnh thẳng hàng dòng chữ (Inline Baseline Alignment):
   *   posHalfPt = -Math.round(depthPt * 2), chèn <w:rPr><w:position w:val="${posHalfPt}"/></w:rPr> ngay trước <w:object>
   * - Đủ các quan hệ /_rels/.rels và /word/_rels/document.xml.rels (rId_img -> media/image1.emf|.png, rId_ole -> embeddings/oleObject1.bin)
   * - Nhúng tệp OLE2 CFBF MathType 7.0: /word/embeddings/oleObject1.bin (ProgID="Equation.DSMT4").
   */
  function createMathTypeOoxml(params) {
    const isPng =
      params &&
      (params.imageFormat === "png" || (!params.emfBase64 && Boolean(params.pngBase64)));
    const imageBase64 = sanitizeBase64Payload(
      params && (isPng ? (params.pngBase64 || params.imageBase64) : (params.emfBase64 || params.imageBase64))
    );
    const oleBase64 = sanitizeBase64Payload(params && params.oleBase64);
    if (!imageBase64 || !oleBase64) {
      throw new Error("Thiếu dữ liệu ảnh hiển thị (EMF/PNG) hoặc tệp nhị phân OLE để tạo gói OOXML MathType.");
    }

    const mediaTarget = isPng ? "media/image1.png" : "media/image1.emf";
    const mediaPartName = isPng ? "/word/media/image1.png" : "/word/media/image1.emf";
    const mediaContentType = isPng ? "image/png" : "image/x-emf";

    const widthNum = Math.max(6, Number((params && params.widthPt) || 24));
    const heightNum = Math.max(8, Number((params && params.heightPt) || 14));
    const depthNum = Math.max(0, Number((params && (params.depthPt !== undefined ? params.depthPt : params.descentPt)) || 0));
    const widthPt = widthNum.toFixed(2);
    const heightPt = heightNum.toFixed(2);
    const dxaOrig = Math.max(20, Math.round(widthNum * 20));
    const dyaOrig = Math.max(20, Math.round(heightNum * 20));
    const shapeId = (params && params.shapeId) || "_x0000_i1025";
    const objectId = (params && params.objectId) || "_1700000001";
    const posHalfPt = -Math.round(depthNum * 2);

    const vmlShapeTypeT75 =
      '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">' +
        '<v:stroke joinstyle="miter"/>' +
        "<v:formulas>" +
          '<v:f eqn="if lineDrawn pixelLineWidth 0"/>' +
          '<v:f eqn="sum @0 1 0"/>' +
          '<v:f eqn="sum 0 0 @1"/>' +
          '<v:f eqn="prod @2 1 2"/>' +
          '<v:f eqn="prod @3 21600 pixelWidth"/>' +
          '<v:f eqn="prod @3 21600 pixelHeight"/>' +
          '<v:f eqn="sum @0 0 1"/>' +
          '<v:f eqn="prod @6 1 2"/>' +
          '<v:f eqn="prod @7 21600 pixelWidth"/>' +
          '<v:f eqn="sum @8 21600 0"/>' +
          '<v:f eqn="prod @7 21600 pixelHeight"/>' +
          '<v:f eqn="sum @10 21600 0"/>' +
        "</v:formulas>" +
        '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>' +
        '<o:lock v:ext="edit" aspectratio="t"/>' +
      "</v:shapetype>";

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
        '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
          "<pkg:xmlData>" +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
              '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
            "</Relationships>" +
          "</pkg:xmlData>" +
        "</pkg:part>" +
        '<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
          "<pkg:xmlData>" +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
              '<Relationship Id="rId_img" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="' + mediaTarget + '"/>' +
              '<Relationship Id="rId_ole" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/oleObject1.bin"/>' +
            "</Relationships>" +
          "</pkg:xmlData>" +
        "</pkg:part>" +
        '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
          "<pkg:xmlData>" +
            '<w:document ' +
              'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
              'xmlns:v="urn:schemas-microsoft-com:vml" ' +
              'xmlns:o="urn:schemas-microsoft-com:office:office">' +
              "<w:body>" +
                "<w:p>" +
                  "<w:r>" +
                    '<w:rPr><w:position w:val="' + posHalfPt + '"/></w:rPr>' +
                    '<w:object w:dxaOrig="' + dxaOrig + '" w:dyaOrig="' + dyaOrig + '">' +
                      vmlShapeTypeT75 +
                      '<v:shape id="' + escapeXml(shapeId) + '" type="#_x0000_t75" style="width:' + widthPt + "pt;height:" + heightPt + 'pt" filled="f" stroked="f" o:ole="">' +
                        '<v:imagedata r:id="rId_img" o:title=""/>' +
                      "</v:shape>" +
                      '<o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="' + escapeXml(shapeId) + '" DrawAspect="Content" ObjectID="' + escapeXml(objectId) + '" r:id="rId_ole"/>' +
                    "</w:object>" +
                  "</w:r>" +
                "</w:p>" +
              "</w:body>" +
            "</w:document>" +
          "</pkg:xmlData>" +
        "</pkg:part>" +
        '<pkg:part pkg:name="' + mediaPartName + '" pkg:contentType="' + mediaContentType + '" pkg:compression="store">' +
          "<pkg:binaryData>" + imageBase64 + "</pkg:binaryData>" +
        "</pkg:part>" +
        '<pkg:part pkg:name="/word/embeddings/oleObject1.bin" pkg:contentType="application/vnd.openxmlformats-officedocument.oleObject" pkg:compression="store">' +
          "<pkg:binaryData>" + oleBase64 + "</pkg:binaryData>" +
        "</pkg:part>" +
      "</pkg:package>"
    );
  }

  window.createMathTypeOoxml = createMathTypeOoxml;

  /**
   * Thu thập các đoạn văn bản liên tiếp (<w:r> chỉ chứa <w:t>) trong một <w:p>
   * để nhận diện công thức ngay cả khi Word tự tách 1 công thức qua nhiều thẻ <w:r>
   * mà vẫn giữ nguyên vẹn <w:rPr> (Times New Roman, cỡ chữ, in đậm/nghiêng) xung quanh.
   */
  function collectParagraphTextSpans(pEl) {
    const spans = [];
    let fullText = "";

    Array.from(pEl.children).forEach((child) => {
      if (child.localName !== "r") return;
      // Chỉ xử lý thẻ <w:r> thuần văn bản (không chứa object/drawing/math)
      const hasComplex = Array.from(child.children).some(
        (c) => c.localName !== "rPr" && c.localName !== "t" && c.localName !== "tab"
      );
      if (hasComplex) return;

      const tNodes = Array.from(child.children).filter((c) => c.localName === "t");
      if (tNodes.length === 0) return;

      const text = tNodes.map((t) => t.textContent || "").join("");
      if (!text) return;

      const rPr = Array.from(child.children).find((c) => c.localName === "rPr") || null;
      spans.push({
        runEl: child,
        rPr,
        text,
        start: fullText.length,
        end: fullText.length + text.length
      });
      fullText += text;
    });

    return { spans, fullText };
  }

  function createPreservedTextRun(xmlDoc, text, templateRPr, highlightError) {
    const wNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const run = xmlDoc.createElementNS(wNs, "w:r");
    const rPr = templateRPr
      ? templateRPr.cloneNode(true)
      : highlightError
        ? xmlDoc.createElementNS(wNs, "w:rPr")
        : null;

    if (highlightError && rPr) {
      const color = xmlDoc.createElementNS(wNs, "w:color");
      color.setAttributeNS(wNs, "w:val", "DC2626");
      const bold = xmlDoc.createElementNS(wNs, "w:b");
      const hl = xmlDoc.createElementNS(wNs, "w:highlight");
      hl.setAttributeNS(wNs, "w:val", "yellow");
      rPr.appendChild(color);
      rPr.appendChild(bold);
      rPr.appendChild(hl);
    }

    if (rPr && rPr.childNodes.length > 0) {
      run.appendChild(rPr);
    }
    const tEl = xmlDoc.createElementNS(wNs, "w:t");
    tEl.setAttribute("xml:space", "preserve");
    tEl.textContent = text;
    run.appendChild(tEl);
    return run;
  }

  /**
   * Module độc lập: Chuyển đổi hàng loạt LaTeX ($...$, $$...$$, \(...\), \[...\])
   * trong vùng chọn hoặc toàn tài liệu sang đối tượng MathType 7.0 nhúng (Equation.DSMT4)
   * hoàn toàn bằng JavaScript thuần (không cần cài phần mềm MathType trên máy):
   * 1. Tạo ảnh vector EMF sắc nét (media/image1.emf, image/x-emf) bằng Uint8Array/DataView.
   * 2. Tự động căn chỉnh đường cơ sở dòng chữ qua <w:rPr><w:position w:val="${-Math.round(depthPt*2)}"/></w:rPr>.
   * 3. Mã hóa MTEF v5 (header 5,1,0,7,0) -> Equation Native (>= 4096 bytes FAT) -> OLE2 CFBF
   *    với CLSID chuẩn Design Science/Wiris (02 CE 02 00...) và \x01CompObj ("MathType 7.0 Equation").
   * 4. Định vị từng công thức bằng searchExactInParagraph (matchWildcards: false) và
   *    bọc item.insertOoxml(..., replace) + context.sync() trong try...catch riêng biệt.
   */
  async function convertLatexToMathType(options) {
    if (!ensureWordAvailable() || state.isBusy) return null;

    const requestedScope = (options && options.scope) || state.scanScope || "selection";
    const fontSizePt = Number(
      (options && options.fontSizePt) ||
        (dom.optMathTypeFontSize && dom.optMathTypeFontSize.value) ||
        12
    );
    const useHighDpiPng =
      options && typeof options.useHighDpiPng === "boolean"
        ? options.useHighDpiPng
        : Boolean(dom.optMathTypePng && dom.optMathTypePng.checked);
    const shouldHighlightError =
      options && typeof options.highlightError === "boolean"
        ? options.highlightError
        : dom.optHighlightError
          ? dom.optHighlightError.checked
          : true;

    const extractOpts = getScanOptions();
    if (!extractOpts.useInline && !extractOpts.useDisplay) {
      showStatus("Vui lòng bật ít nhất một cú pháp nhận diện LaTeX.", "warn");
      return null;
    }

    state.cancelRequested = false;
    setBusy(true, true);
    renderErrorReport([]);

    let totalFound = 0;
    let processedCount = 0;
    let convertedCount = 0;
    let errorCount = 0;
    let autoSwitched = false;
    let lastTechError = "";
    const errorItems = [];

    try {
      await Word.run(async (context) => {
        const target = await resolveTargetContainer(context, requestedScope);
        autoSwitched = target.autoSwitchedToBody;

        const paragraphs = target.container.paragraphs;
        paragraphs.load("items/text");
        await context.sync();

        // Duyệt từng đoạn văn và trích xuất công thức LaTeX bằng Regex chuẩn JS
        const tasks = [];
        paragraphs.items.forEach((para, paraIdx) => {
          const matches = extractLatexMatches(para.text || "", extractOpts);
          if (matches.length === 0) return;

          // Gom theo chuỗi raw duy nhất trong cùng 1 đoạn để tránh tìm lặp
          const grouped = new Map();
          matches.forEach((m) => {
            if (!grouped.has(m.raw)) {
              grouped.set(m.raw, { match: m, count: 1 });
            } else {
              grouped.get(m.raw).count += 1;
            }
          });

          grouped.forEach((entry) => {
            totalFound += entry.count;
            tasks.push({
              para,
              paragraphIndex: paraIdx + 1,
              match: entry.match,
              count: entry.count
            });
          });
        });

        if (totalFound === 0) {
          updateProgressUI(0, 0, 0, 0);
          return;
        }

        updateProgressUI(
          0,
          totalFound,
          0,
          0,
          "Đang tạo MathType 0/" + totalFound + " công thức..."
        );
        await yieldToUi();

        let seqNum = 0;
        const baseObjId = 1700000000 + Math.floor(Math.random() * 900000);

        for (let t = 0; t < tasks.length; t++) {
          if (state.cancelRequested) break;
          const { para, paragraphIndex, match, count } = tasks[t];

          // Bước 1 & 2: Phân tích LaTeX -> MTEF v5 (MathType 7.0) -> Equation Native (>=4096B) -> OLE CFBF + ảnh vector EMF
          let ast = null;
          let oleBase64 = "";
          let emfPreview = null;
          try {
            if (typeof temml !== "undefined") {
              try {
                renderLatexToMathML(match.latex, match.displayMode);
              } catch (temmlSyntaxErr) {
                if (!hasBalancedLatexBraces(match.latex)) {
                  throw temmlSyntaxErr;
                }
              }
            }

            ast = parseLatexToAst(match.latex);
            const mtefBytes = encodeAstToMtefV5(ast, {
              displayMode: match.displayMode,
              fontSizePt
            });
            const nativeBytes = wrapMtefInEquationNative(mtefBytes);
            const oleCfbBytes = buildOleCfbWithEquationNative(nativeBytes);
            oleBase64 = uint8ArrayToBase64(oleCfbBytes);
            emfPreview = renderMathTypePreview(ast, fontSizePt, match.displayMode, useHighDpiPng);
          } catch (buildErr) {
            const errMsg = formatWordApiError(buildErr);
            lastTechError = errMsg;
            if (shouldHighlightError) {
              await markSyntaxErrorInPlace(context, para, match.raw);
            }
            errorCount += count;
            processedCount += count;
            errorItems.push({
              paragraphIndex,
              raw: match.raw,
              latex: match.latex,
              displayMode: match.displayMode,
              message: "Lỗi tạo dữ liệu MathType 7.0 / EMF: " + errMsg
            });
            updateProgressUI(
              processedCount,
              totalFound,
              convertedCount,
              errorCount,
              "Đang tạo MathType " + processedCount + "/" + totalFound + " công thức..."
            );
            await yieldToUi();
            continue;
          }

          // Bước 3 & 4: Định vị bằng searchExactInParagraph (matchWildcards: false) và chèn OOXML từng công thức
          let searchResults = { items: [] };
          try {
            searchResults = await searchExactInParagraph(context, para, match.raw);
          } catch (searchErr) {
            const errMsg = formatWordApiError(searchErr);
            lastTechError = errMsg;
            errorCount += count;
            processedCount += count;
            errorItems.push({
              paragraphIndex,
              raw: match.raw,
              latex: match.latex,
              displayMode: match.displayMode,
              message: "Lỗi tìm vị trí công thức trong Word: " + errMsg
            });
            updateProgressUI(
              processedCount,
              totalFound,
              convertedCount,
              errorCount,
              "Đang tạo MathType " + processedCount + "/" + totalFound + " công thức..."
            );
            await yieldToUi();
            continue;
          }

          if (!searchResults.items || searchResults.items.length === 0) {
            const notFoundMsg =
              "Word không định vị được chuỗi \"" +
              match.raw +
              "\" trong đoạn " +
              paragraphIndex +
              " (có thể công thức dài > 250 ký tự hoặc bị ngắt định dạng).";
            lastTechError = notFoundMsg;
            errorCount += count;
            processedCount += count;
            errorItems.push({
              paragraphIndex,
              raw: match.raw,
              latex: match.latex,
              displayMode: match.displayMode,
              message: notFoundMsg
            });
            updateProgressUI(
              processedCount,
              totalFound,
              convertedCount,
              errorCount,
              "Đang tạo MathType " + processedCount + "/" + totalFound + " công thức..."
            );
            await yieldToUi();
            continue;
          }

          // Chèn và đồng bộ từng vị trí với try...catch độc lập để bắt chính xác lỗi nếu Word từ chối OOXML
          for (let k = 0; k < searchResults.items.length; k++) {
            if (state.cancelRequested) break;
            const item = searchResults.items[k];
            seqNum += 1;

            const shapeId = "_x0000_i" + (1024 + seqNum);
            const objectId = "_" + (baseObjId + seqNum);

            try {
              const ooxml = createMathTypeOoxml({
                imageFormat: emfPreview.imageFormat,
                emfBase64: emfPreview.emfBase64,
                pngBase64: emfPreview.pngBase64,
                imageBase64: emfPreview.imageBase64,
                oleBase64,
                widthPt: emfPreview.widthPt,
                heightPt: emfPreview.heightPt,
                depthPt: emfPreview.depthPt,
                shapeId,
                objectId,
                fontSizePt,
                displayMode: match.displayMode
              });

              item.insertOoxml(ooxml, Word.InsertLocation.replace);
              await context.sync();
              convertedCount += 1;
            } catch (insertErr) {
              const techErr = formatWordApiError(insertErr);
              lastTechError = techErr;
              errorCount += 1;
              if (shouldHighlightError) {
                try {
                  item.font.color = "#DC2626";
                  item.font.bold = true;
                  await context.sync();
                } catch {
                  // Bỏ qua nếu không thể tô màu trực tiếp trên range lỗi
                }
              }
              errorItems.push({
                paragraphIndex,
                raw: match.raw,
                latex: match.latex,
                displayMode: match.displayMode,
                message: "Word từ chối chèn OOXML MathType: " + techErr
              });
              showStatus("Lỗi chèn MathType (" + match.raw + "): " + techErr, "error");
            }

            processedCount += 1;
            updateProgressUI(
              processedCount,
              totalFound,
              convertedCount,
              errorCount,
              "Đang tạo MathType " + processedCount + "/" + totalFound + " công thức..."
            );
            await yieldToUi();
          }
        }
      });

      renderErrorReport(errorItems);
      const prefix = autoSwitched ? "Tự động áp dụng cho toàn tài liệu. " : "";

      if (totalFound === 0) {
        showStatus(
          prefix + "Không tìm thấy công thức LaTeX ($...$, $$...$$) nào để đổi sang MathType.",
          "warn"
        );
      } else if (state.cancelRequested) {
        updateProgressUI(
          processedCount,
          totalFound,
          convertedCount,
          errorCount,
          "Đã dừng tại " + processedCount + "/" + totalFound + " công thức"
        );
        showStatus(
          prefix +
            "Đã dừng chuyển đổi MathType. Thành công " +
            convertedCount +
            " công thức" +
            (errorCount > 0 ? ", lỗi " + errorCount + " công thức." : "."),
          "warn"
        );
      } else if (convertedCount === 0 && errorCount > 0) {
        updateProgressUI(
          totalFound,
          totalFound,
          0,
          errorCount,
          "Thất bại 0/" + totalFound + " công thức (" + errorCount + " lỗi)"
        );
        showStatus(
          prefix +
            "Không thể chèn đối tượng MathType (0/" +
            totalFound +
            " thành công). Lỗi kỹ thuật: " +
            lastTechError,
          "error"
        );
      } else {
        updateProgressUI(
          totalFound,
          totalFound,
          convertedCount,
          errorCount,
          "Hoàn tất tạo " + convertedCount + "/" + totalFound + " đối tượng MathType 7.0 (" + fontSizePt + "pt · EMF)"
        );
        showStatus(
          prefix +
            "Đã chuyển " +
            convertedCount +
            "/" +
            totalFound +
            " công thức sang MathType 7.0 (Equation.DSMT4 · EMF · " +
            fontSizePt +
            "pt)." +
            (errorCount > 0 ? " Có " + errorCount + " lỗi: " + lastTechError : ""),
          errorCount > 0 ? "warn" : "success"
        );
      }

      return { totalFound, convertedCount, errorCount, errorItems };
    } catch (err) {
      const techErr = formatWordApiError(err);
      updateProgressUI(0, 0, 0, 0);
      showStatus("Lỗi chuyển LaTeX sang MathType: " + techErr, "error");
      return null;
    } finally {
      setBusy(false, false);
      state.cancelRequested = false;
    }
  }

  // Xuất module độc lập lên window để có thể gọi trực tiếp từ bên ngoài nếu cần
  window.convertLatexToMathType = convertLatexToMathType;

  /* ------------------------------------------------------------------------
   * 10. MODULE SỬA CÔNG THỨC TRỰC TIẾP (TRỰC QUAN — MATHLIVE + OFFICE.JS)
   *     - Lắng nghe Office.EventType.DocumentSelectionChanged có debounce 300ms
   *     - Tự động nhận diện MathType (Equation.DSMT4), Word Equation (<m:oMath>)
   *       hoặc chuỗi LaTeX ($...$) tại vùng đang chọn trong Word
   *     - Đồng bộ 2 chiều giữa <math-field id="visual-math-editor"> và mã LaTeX
   *     - Cập nhật ngược vào Word thành MathType 7.0 (EMF) hoặc Word Equation
   *     - Tự động dự phòng sau 3 giây bằng ô sửa LaTeX + Temml cục bộ nếu CDN bị chặn
   * ------------------------------------------------------------------------ */
  function getVisualMathFieldValue() {
    if (!dom.visualMathEditor) return "";
    if (typeof dom.visualMathEditor.getValue === "function") {
      try {
        return String(dom.visualMathEditor.getValue("latex") || "");
      } catch (_err) {
        // Fallback sang thuộc tính .value
      }
    }
    if (typeof dom.visualMathEditor.value === "string") {
      return dom.visualMathEditor.value;
    }
    return (dom.visualMathEditor.textContent || "").trim();
  }

  function setVisualMathFieldValue(latex) {
    if (!dom.visualMathEditor) return;
    const clean = String(latex || "");
    if (typeof dom.visualMathEditor.setValue === "function") {
      try {
        dom.visualMathEditor.setValue(clean, { suppressChangeNotifications: true });
        return;
      } catch (_err) {
        // Fallback sang thuộc tính .value
      }
    }
    try {
      dom.visualMathEditor.value = clean;
    } catch (_err2) {
      dom.visualMathEditor.textContent = clean;
    }
  }

  function getVisualEditorLatex() {
    if (state.mathLiveReady && !state.mathLiveFallbackMode && dom.visualMathEditor) {
      const fromField = getVisualMathFieldValue().trim();
      if (fromField) return fromField;
    }
    return dom.visualLatexInput ? (dom.visualLatexInput.value || "").trim() : "";
  }

  function setVisualEditorLatex(latex, opts) {
    const clean = String(latex || "").trim();
    const updateField = !opts || opts.updateField !== false;
    const updateTextarea = !opts || opts.updateTextarea !== false;

    state.isSyncingVisual = true;
    try {
      if (updateField) setVisualMathFieldValue(clean);
      if (updateTextarea && dom.visualLatexInput) {
        dom.visualLatexInput.value = clean;
      }
      renderVisualFallbackPreview(clean);
    } finally {
      state.isSyncingVisual = false;
    }
  }

  function updateVisualSourceBadge(kind) {
    if (!dom.visualSourceBadge || !dom.visualSourceText) return;
    dom.visualSourceBadge.classList.remove("source-mathtype", "source-omml", "source-latex");

    if (kind === "mathtype") {
      dom.visualSourceBadge.classList.add("source-mathtype");
      dom.visualSourceText.textContent = "Đang sửa: Công thức MathType";
    } else if (kind === "omml") {
      dom.visualSourceBadge.classList.add("source-omml");
      dom.visualSourceText.textContent = "Đang sửa: Word Equation";
    } else if (kind === "latex") {
      dom.visualSourceBadge.classList.add("source-latex");
      dom.visualSourceText.textContent = "Đang sửa: Chuỗi LaTeX ($...$)";
    } else {
      dom.visualSourceText.textContent = "Hãy kích chọn một công thức trong Word để sửa";
    }
  }

  function renderVisualFallbackPreview(latex) {
    if (!dom.visualFallbackPreview) return;
    if (!state.mathLiveFallbackMode) return;

    const clean = String(latex || "").trim();
    if (!clean) {
      dom.visualFallbackPreview.innerHTML =
        '<span class="preview-placeholder">Nhập mã LaTeX bên dưới để xem trước bằng Temml cục bộ...</span>';
      return;
    }

    if (typeof window.temml !== "undefined" && typeof window.temml.renderToString === "function") {
      try {
        dom.visualFallbackPreview.innerHTML = window.temml.renderToString(clean, {
          displayMode: Boolean(state.visualDisplayMode),
          throwOnError: true,
          strict: false
        });
      } catch (err) {
        dom.visualFallbackPreview.innerHTML =
          '<div class="preview-error">Lỗi cú pháp LaTeX: ' +
          escapeXml(err && err.message ? err.message : String(err)) +
          "</div>";
      }
    } else {
      dom.visualFallbackPreview.innerHTML =
        '<span class="preview-placeholder">' + escapeXml(clean) + "</span>";
    }
  }

  /**
   * Tạo nhãn HTML chỉ gồm đúng ký hiệu/công thức toán học (không có chữ chú thích, không có aside)
   * để thu hẹp tối đa chiều rộng submenu cấp 3 trên khung Task Pane hẹp của Word.
   */
  function renderCompactMenuSymbol(previewLatex, unicodeFallback) {
    if (
      previewLatex &&
      typeof window.temml !== "undefined" &&
      typeof window.temml.renderToString === "function"
    ) {
      try {
        const mathml = window.temml.renderToString(previewLatex, {
          displayMode: false,
          throwOnError: false,
          strict: false
        });
        return '<span class="ml-menu-sym ml-menu-math">' + mathml + "</span>";
      } catch (_err) {
        // Fallback sang ký tự toán học Unicode chuẩn
      }
    }
    return '<span class="ml-menu-sym">' + escapeXml(unicodeFallback) + "</span>";
  }

  /**
   * Tạo 8 nhóm lệnh chèn (Menu cấp 2) và các ký hiệu toán học thuần (Menu cấp 3)
   * cho nút ba gạch (≡) của <math-field>.
   */
  function buildCustomMathLiveSubmenus(mf) {
    const createSymbolItem = (id, latexTemplate, previewLatex, unicodeFallback) => ({
      type: "command",
      id,
      label: renderCompactMenuSymbol(previewLatex, unicodeFallback),
      onMenuSelect: () => {
        if (!mf || typeof mf.executeCommand !== "function") return;
        mf.executeCommand(["insert", latexTemplate, { focus: true }]);
        const updated = getVisualMathFieldValue();
        if (dom.visualLatexInput) dom.visualLatexInput.value = updated;
      }
    });

    return [
      {
        type: "submenu",
        id: "ml-grp-algebra",
        label: "Insert Đại số",
        submenu: [
          createSymbolItem("ml-alg-frac", "\\frac{#@}{#?}", "\\frac{\\square}{\\square}", "□/□"),
          createSymbolItem("ml-alg-sqrt", "\\sqrt{#@}", "\\sqrt{\\square}", "√□"),
          createSymbolItem("ml-alg-nroot", "\\sqrt[#?]{#@}", "\\sqrt[n]{\\square}", "ⁿ√□"),
          createSymbolItem("ml-alg-sup", "#@^{#?}", "x^{n}", "xⁿ"),
          createSymbolItem("ml-alg-sub", "#@_{#?}", "x_{n}", "xₙ"),
          createSymbolItem("ml-alg-abs", "\\left|#@\\right|", "\\left|x\\right|", "|x|"),
          createSymbolItem("ml-alg-log", "\\log_{#?}\\left(#@\\right)", "\\log_{a}(x)", "logₐ(x)"),
          createSymbolItem("ml-alg-ln", "\\ln\\left(#@\\right)", "\\ln(x)", "ln(x)"),
          createSymbolItem("ml-alg-pm", "\\pm", null, "±"),
          createSymbolItem("ml-alg-le", "\\le", null, "≤"),
          createSymbolItem("ml-alg-ge", "\\ge", null, "≥"),
          createSymbolItem("ml-alg-ne", "\\ne", null, "≠"),
          createSymbolItem("ml-alg-approx", "\\approx", null, "≈")
        ]
      },
      {
        type: "submenu",
        id: "ml-grp-numsets",
        label: "Insert Tập số",
        submenu: [
          createSymbolItem("ml-num-n", "\\mathbb{N}", null, "ℕ"),
          createSymbolItem("ml-num-nstar", "\\mathbb{N}^*", "\\mathbb{N}^{*}", "ℕ*"),
          createSymbolItem("ml-num-z", "\\mathbb{Z}", null, "ℤ"),
          createSymbolItem("ml-num-q", "\\mathbb{Q}", null, "ℚ"),
          createSymbolItem("ml-num-r", "\\mathbb{R}", null, "ℝ"),
          createSymbolItem("ml-num-c", "\\mathbb{C}", null, "ℂ")
        ]
      },
      {
        type: "submenu",
        id: "ml-grp-sets",
        label: "Insert Tập hợp",
        submenu: [
          createSymbolItem("ml-set-in", "\\in", null, "∈"),
          createSymbolItem("ml-set-notin", "\\notin", null, "∉"),
          createSymbolItem("ml-set-subset", "\\subset", null, "⊂"),
          createSymbolItem("ml-set-supset", "\\supset", null, "⊃"),
          createSymbolItem("ml-set-cup", "\\cup", null, "∪"),
          createSymbolItem("ml-set-cap", "\\cap", null, "∩"),
          createSymbolItem("ml-set-setminus", "\\setminus", null, "∖"),
          createSymbolItem("ml-set-empty", "\\emptyset", null, "∅")
        ]
      },
      {
        type: "submenu",
        id: "ml-grp-logic",
        label: "Insert Logic",
        submenu: [
          createSymbolItem("ml-log-forall", "\\forall", null, "∀"),
          createSymbolItem("ml-log-exists", "\\exists", null, "∃"),
          createSymbolItem("ml-log-implies", "\\Rightarrow", null, "⇒"),
          createSymbolItem("ml-log-iff", "\\Leftrightarrow", null, "⇔"),
          createSymbolItem("ml-log-neg", "\\neg", null, "¬"),
          createSymbolItem("ml-log-wedge", "\\wedge", null, "∧"),
          createSymbolItem("ml-log-vee", "\\vee", null, "∨")
        ]
      },
      {
        type: "submenu",
        id: "ml-grp-limits",
        label: "Insert Giới hạn (Lim)",
        submenu: [
          createSymbolItem("ml-lim-point", "\\lim_{x \\to #?} #0", "\\lim_{x\\to a}", "lim(x→a)"),
          createSymbolItem("ml-lim-right", "\\lim_{x \\to #?^+} #0", "\\lim_{x\\to a^{+}}", "lim(x→a⁺)"),
          createSymbolItem("ml-lim-left", "\\lim_{x \\to #?^-} #0", "\\lim_{x\\to a^{-}}", "lim(x→a⁻)"),
          createSymbolItem("ml-lim-posinf", "\\lim_{x \\to +\\infty} #0", "\\lim_{x\\to +\\infty}", "lim(x→+∞)"),
          createSymbolItem("ml-lim-neginf", "\\lim_{x \\to -\\infty} #0", "\\lim_{x\\to -\\infty}", "lim(x→−∞)"),
          createSymbolItem("ml-lim-seq", "\\lim_{n \\to +\\infty} #0", "\\lim_{n\\to +\\infty}", "lim(n→+∞)"),
          createSymbolItem("ml-lim-inf", "\\infty", null, "∞")
        ]
      },
      {
        type: "submenu",
        id: "ml-grp-calculus",
        label: "Insert Giải tích",
        submenu: [
          createSymbolItem("ml-calc-int", "\\int #? \\, dx", "\\int f\\,dx", "∫ f dx"),
          createSymbolItem("ml-calc-defint", "\\int_{#?}^{#?} #? \\, dx", "\\int_{a}^{b} f\\,dx", "∫ₐᵇ f dx"),
          createSymbolItem("ml-calc-eval", "\\left. #? \\right|_{#?}^{#?}", "\\left.F\\right|_{a}^{b}", "F|ₐᵇ"),
          createSymbolItem("ml-calc-deriv1", "f'(x)", "f'(x)", "f'(x)"),
          createSymbolItem("ml-calc-deriv2", "f''(x)", "f''(x)", "f''(x)"),
          createSymbolItem("ml-calc-sum", "\\sum_{i=#?}^{#?} #?", "\\sum_{i=1}^{n}", "∑ᵢ₌₁ⁿ"),
          createSymbolItem("ml-calc-prod", "\\prod_{i=#?}^{#?} #?", "\\prod_{i=1}^{n}", "∏ᵢ₌₁ⁿ")
        ]
      },
      {
        type: "submenu",
        id: "ml-grp-systems",
        label: "Insert Hệ PT & Hoặc",
        submenu: [
          createSymbolItem(
            "ml-sys-2",
            "\\begin{cases} #? \\\\ #? \\end{cases}",
            "\\begin{cases}\\square\\\\\\square\\end{cases}",
            "{ □ ; □"
          ),
          createSymbolItem(
            "ml-sys-3",
            "\\begin{cases} #? \\\\ #? \\\\ #? \\end{cases}",
            "\\begin{cases}\\square\\\\\\square\\\\\\square\\end{cases}",
            "{ □ ; □ ; □"
          ),
          createSymbolItem(
            "ml-sys-or",
            "\\left[ \\begin{array}{l} #? \\\\ #? \\end{array} \\right.",
            "\\left[\\begin{array}{l}\\square\\\\\\square\\end{array}\\right.",
            "[ □ ; □"
          )
        ]
      },
      {
        type: "submenu",
        id: "ml-grp-geometry",
        label: "Insert Hình học & Tổ hợp",
        submenu: [
          createSymbolItem("ml-geo-vec1", "\\vec{#@}", "\\vec{a}", "a⃗"),
          createSymbolItem("ml-geo-vec2", "\\overrightarrow{#@}", "\\overrightarrow{AB}", "AB⃗"),
          createSymbolItem("ml-geo-angle", "\\widehat{#@}", "\\widehat{A}", "Â"),
          createSymbolItem("ml-geo-deg", "^\\circ", "^{\\circ}", "°"),
          createSymbolItem("ml-geo-perp", "\\perp", null, "⊥"),
          createSymbolItem("ml-geo-parallel", "\\parallel", null, "∥"),
          createSymbolItem("ml-geo-sim", "\\sim", null, "∼"),
          createSymbolItem("ml-comb-c", "C_{#?}^{#?}", "C_{n}^{k}", "Cₙᵏ"),
          createSymbolItem("ml-comb-a", "A_{#?}^{#?}", "A_{n}^{k}", "Aₙᵏ"),
          createSymbolItem("ml-comb-fact", "#@!", "n!", "n!")
        ]
      }
    ];
  }

  /**
   * Trích xuất có chọn lọc tối đa 4 mục định dạng hữu ích từ menu mặc định của MathLive:
   * Insert Matrix, Mode, Font Style, Color — loại bỏ hoàn toàn Cut, Copy, Paste, Select All,
   * Speak, Compute Engine và các đường kẻ thừa.
   */
  function extractCompactMathLiveDefaults(defaultItems) {
    if (!Array.isArray(defaultItems) || defaultItems.length === 0) return [];

    let matrixItem = null;
    let modeItem = null;
    let fontStyleItem = null;
    let colorItem = null;

    const visit = (items) => {
      for (let i = 0; i < items.length; i++) {
        const item = items[i];
        if (!item || item.type === "divider") continue;
        const id = typeof item.id === "string" ? item.id.toLowerCase() : "";
        const label = typeof item.label === "string" ? item.label.toLowerCase() : "";

        // Loại bỏ tuyệt đối các lệnh clipboard / selection / speak / compute engine
        if (
          id === "cut" ||
          id === "copy" ||
          id === "paste" ||
          id === "select-all" ||
          id.startsWith("copy-") ||
          id.startsWith("ce-") ||
          id === "speak" ||
          id === "undo" ||
          id === "redo"
        ) {
          continue;
        }

        if (!matrixItem && (id === "insert-matrix" || id.includes("matrix") || label.includes("matrix"))) {
          matrixItem = item;
          continue;
        }
        if (!modeItem && id === "mode") {
          modeItem = item;
          continue;
        }
        if (!fontStyleItem && (id === "font-style" || id === "style" || id === "variant")) {
          fontStyleItem = item;
          continue;
        }
        if (!colorItem && (id === "color" || id === "text-color")) {
          colorItem = item;
          continue;
        }

        if (id === "insert" && Array.isArray(item.submenu)) {
          visit(item.submenu);
        }
      }
    };

    visit(defaultItems);

    const kept = [];
    if (matrixItem) kept.push(matrixItem);
    if (modeItem) kept.push(modeItem);
    if (fontStyleItem) kept.push(fontStyleItem);
    if (colorItem) kept.push(colorItem);
    return kept;
  }

  /**
   * Tiêm quy tắc CSS chống tràn màn hình vào Shadow DOM của <math-field> (nếu có)
   * để đảm bảo menu popup không vượt quá 95vw trên khung Task Pane hẹp.
   */
  function injectCompactMathLiveShadowCss(mf) {
    if (!mf || !mf.shadowRoot) return;
    try {
      if (mf.shadowRoot.querySelector('style[data-compact-ml-menu="1"]')) return;
      const style = document.createElement("style");
      style.setAttribute("data-compact-ml-menu", "1");
      style.textContent =
        ":host { --_menu-max-width: 95vw; }\n" +
        "[role='menu'], .ui-menu-container, .ML__menu { max-width: 95vw !important; box-sizing: border-box !important; }\n" +
        ".ml-menu-sym { display: inline-flex; align-items: center; justify-content: center; min-width: 24px; padding: 1px 4px; font-family: 'Cambria Math', 'STIX Two Math', 'Times New Roman', serif; font-size: 14px; line-height: 1.2; white-space: nowrap; }\n" +
        ".ml-menu-sym.ml-menu-math math { font-size: 13.5px; line-height: 1.15; }";
      mf.shadowRoot.appendChild(style);
    } catch (_err) {
      // Bỏ qua nếu Shadow DOM ở chế độ closed
    }
  }

  /**
   * Thiết kế lại hoàn toàn menu nút ba gạch (≡) của <math-field> theo cấu trúc 3 cấp siêu gọn:
   * - Cấp 1: Nút ba gạch (≡)
   * - Cấp 2: 8 nhóm Insert gọn gàng (+ tùy chọn Insert Matrix, Mode, Font Style, Color)
   * - Cấp 3: Chỉ hiển thị ký hiệu/công thức toán học thuần (không chữ chú thích, không aside)
   */
  function extendMathLiveMenuItems(mf, attempt) {
    if (!mf || state.mathLiveMenuCustomized) return false;
    const retryCount = typeof attempt === "number" ? attempt : 0;

    let currentItems;
    try {
      currentItems = mf.menuItems;
    } catch (_err) {
      currentItems = null;
    }

    if (!Array.isArray(currentItems) || currentItems.length === 0) {
      if (retryCount < 8) {
        window.setTimeout(() => extendMathLiveMenuItems(mf, retryCount + 1), 150);
      }
      return false;
    }

    injectCompactMathLiveShadowCss(mf);

    const insertGroups = buildCustomMathLiveSubmenus(mf);
    const keptDefaults = extractCompactMathLiveDefaults(currentItems);

    const compactMenu =
      keptDefaults.length > 0
        ? [...insertGroups, { type: "divider" }, ...keptDefaults]
        : [...insertGroups];

    try {
      mf.menuItems = compactMenu;
      state.mathLiveMenuCustomized = true;
      return true;
    } catch (_err) {
      return false;
    }
  }

  /* ------------------------------------------------------------------------
   * 10B. BỘ SOẠN CÔNG THỨC TRỰC QUAN (TAB "SOẠN CÔNG THỨC") + MENU BIỂU TƯỢNG ☰
   *      - Đồng bộ 2 chiều tức thì giữa <math-field id="editor-math-field"> và #latexInput
   *      - Bảng 6 nhóm Toán phổ thông chỉ hiển thị biểu tượng toán học sắc nét (không chú thích chữ)
   * ------------------------------------------------------------------------ */
  const EDITOR_SYMBOL_GROUPS = [
    {
      id: "greek",
      title: "Hy Lạp",
      items: [
        { ml: "\\alpha", fallback: "\\alpha", preview: "\\alpha", glyph: "α" },
        { ml: "\\beta", fallback: "\\beta", preview: "\\beta", glyph: "β" },
        { ml: "\\gamma", fallback: "\\gamma", preview: "\\gamma", glyph: "γ" },
        { ml: "\\delta", fallback: "\\delta", preview: "\\delta", glyph: "δ" },
        { ml: "\\Delta", fallback: "\\Delta", preview: "\\Delta", glyph: "Δ" },
        { ml: "\\pi", fallback: "\\pi", preview: "\\pi", glyph: "π" },
        { ml: "\\varphi", fallback: "\\varphi", preview: "\\varphi", glyph: "φ" },
        { ml: "\\omega", fallback: "\\omega", preview: "\\omega", glyph: "ω" },
        { ml: "\\theta", fallback: "\\theta", preview: "\\theta", glyph: "θ" },
        { ml: "\\lambda", fallback: "\\lambda", preview: "\\lambda", glyph: "λ" },
        { ml: "\\sigma", fallback: "\\sigma", preview: "\\sigma", glyph: "σ" },
        { ml: "\\Omega", fallback: "\\Omega", preview: "\\Omega", glyph: "Ω" }
      ]
    },
    {
      id: "algebra",
      title: "Đại số & Quan hệ",
      items: [
        { ml: "\\pm", fallback: "\\pm", preview: "\\pm", glyph: "±" },
        { ml: "\\mp", fallback: "\\mp", preview: "\\mp", glyph: "∓" },
        { ml: "\\neq", fallback: "\\neq", preview: "\\neq", glyph: "≠" },
        { ml: "\\leq", fallback: "\\leq", preview: "\\leq", glyph: "≤" },
        { ml: "\\geq", fallback: "\\geq", preview: "\\geq", glyph: "≥" },
        { ml: "\\approx", fallback: "\\approx", preview: "\\approx", glyph: "≈" },
        { ml: "\\equiv", fallback: "\\equiv", preview: "\\equiv", glyph: "≡" },
        { ml: "\\infty", fallback: "\\infty", preview: "\\infty", glyph: "∞" },
        { ml: "\\frac{#@}{#?}", fallback: "\\frac{}{}", preview: "\\frac{\\square}{\\square}", glyph: "□/□" },
        { ml: "\\sqrt{#@}", fallback: "\\sqrt{}", preview: "\\sqrt{\\square}", glyph: "√□" },
        { ml: "\\sqrt[#?]{#@}", fallback: "\\sqrt[]{}", preview: "\\sqrt[\\square]{\\square}", glyph: "ⁿ√□" },
        { ml: "#@^{#?}", fallback: "^{}", preview: "\\square^{\\square}", glyph: "□ⁿ" },
        { ml: "#@_{#?}", fallback: "_{}", preview: "\\square_{\\square}", glyph: "□ₙ" },
        { ml: "\\left|#@\\right|", fallback: "\\left|\\right|", preview: "|\\square|", glyph: "|□|" },
        { ml: "\\left(#@\\right)", fallback: "\\left(\\right)", preview: "\\left(\\square\\right)", glyph: "(□)" },
        {
          ml: "\\begin{cases}#?\\\\#?\\end{cases}",
          fallback: "\\begin{cases} \\\\ \\end{cases}",
          preview: "\\begin{cases}\\square\\\\\\square\\end{cases}",
          glyph: "{□",
          wide: true
        },
        {
          ml: "\\left[\\begin{array}{l}#?\\\\#?\\end{array}\\right.",
          fallback: "\\left[\\begin{array}{l} \\\\ \\end{array}\\right.",
          preview: "\\left[\\begin{array}{l}\\square\\\\\\square\\end{array}\\right.",
          glyph: "[□",
          wide: true
        }
      ]
    },
    {
      id: "sets-logic",
      title: "Tập hợp & Logic",
      items: [
        { ml: "\\forall", fallback: "\\forall", preview: "\\forall", glyph: "∀" },
        { ml: "\\exists", fallback: "\\exists", preview: "\\exists", glyph: "∃" },
        { ml: "\\in", fallback: "\\in", preview: "\\in", glyph: "∈" },
        { ml: "\\notin", fallback: "\\notin", preview: "\\notin", glyph: "∉" },
        { ml: "\\subset", fallback: "\\subset", preview: "\\subset", glyph: "⊂" },
        { ml: "\\not\\subset", fallback: "\\not\\subset", preview: "\\not\\subset", glyph: "⊄" },
        { ml: "\\cup", fallback: "\\cup", preview: "\\cup", glyph: "∪" },
        { ml: "\\cap", fallback: "\\cap", preview: "\\cap", glyph: "∩" },
        { ml: "\\setminus", fallback: "\\setminus", preview: "\\setminus", glyph: "∖" },
        { ml: "\\emptyset", fallback: "\\emptyset", preview: "\\emptyset", glyph: "∅" },
        { ml: "\\Rightarrow", fallback: "\\Rightarrow", preview: "\\Rightarrow", glyph: "⇒" },
        { ml: "\\Leftrightarrow", fallback: "\\Leftrightarrow", preview: "\\Leftrightarrow", glyph: "⇔" },
        { ml: "\\mathbb{N}", fallback: "\\mathbb{N}", preview: "\\mathbb{N}", glyph: "ℕ" },
        { ml: "\\mathbb{Z}", fallback: "\\mathbb{Z}", preview: "\\mathbb{Z}", glyph: "ℤ" },
        { ml: "\\mathbb{Q}", fallback: "\\mathbb{Q}", preview: "\\mathbb{Q}", glyph: "ℚ" },
        { ml: "\\mathbb{R}", fallback: "\\mathbb{R}", preview: "\\mathbb{R}", glyph: "ℝ" },
        { ml: "\\mathbb{C}", fallback: "\\mathbb{C}", preview: "\\mathbb{C}", glyph: "ℂ" }
      ]
    },
    {
      id: "geometry",
      title: "Hình học",
      items: [
        { ml: "\\vec{#@}", fallback: "\\vec{a}", preview: "\\vec{a}", glyph: "a⃗" },
        { ml: "\\overrightarrow{#@}", fallback: "\\overrightarrow{AB}", preview: "\\overrightarrow{AB}", glyph: "AB⃗", wide: true },
        { ml: "\\widehat{#@}", fallback: "\\widehat{ABC}", preview: "\\widehat{ABC}", glyph: "Â", wide: true },
        { ml: "\\triangle", fallback: "\\triangle", preview: "\\triangle", glyph: "△" },
        { ml: "\\perp", fallback: "\\perp", preview: "\\perp", glyph: "⊥" },
        { ml: "\\parallel", fallback: "\\parallel", preview: "\\parallel", glyph: "∥" },
        { ml: "\\angle", fallback: "\\angle", preview: "\\angle", glyph: "∠" },
        { ml: "^\\circ", fallback: "^\\circ", preview: "{}^{\\circ}", glyph: "°" }
      ]
    },
    {
      id: "trig",
      title: "Lượng giác",
      items: [
        { ml: "\\sin", fallback: "\\sin", preview: "\\sin", glyph: "sin" },
        { ml: "\\cos", fallback: "\\cos", preview: "\\cos", glyph: "cos" },
        { ml: "\\tan", fallback: "\\tan", preview: "\\tan", glyph: "tan" },
        { ml: "\\cot", fallback: "\\cot", preview: "\\cot", glyph: "cot" },
        { ml: "\\arcsin", fallback: "\\arcsin", preview: "\\arcsin", glyph: "arcsin", wide: true },
        { ml: "\\arccos", fallback: "\\arccos", preview: "\\arccos", glyph: "arccos", wide: true },
        { ml: "\\arctan", fallback: "\\arctan", preview: "\\arctan", glyph: "arctan", wide: true }
      ]
    },
    {
      id: "calculus",
      title: "Giải tích",
      items: [
        { ml: "\\lim_{x \\to #?}", fallback: "\\lim_{x \\to }", preview: "\\lim_{x \\to \\square}", glyph: "lim", wide: true },
        { ml: "\\int_{#?}^{#?}", fallback: "\\int_{}^{}", preview: "\\int_{\\square}^{\\square}", glyph: "∫" },
        { ml: "\\sum_{#?}^{#?}", fallback: "\\sum_{}^{}", preview: "\\sum_{\\square}^{\\square}", glyph: "∑" },
        { ml: "\\log_{#?}#?", fallback: "\\log_{}", preview: "\\log_{\\square}\\square", glyph: "log", wide: true },
        { ml: "\\ln", fallback: "\\ln", preview: "\\ln", glyph: "ln" },
        { ml: "e^{#?}", fallback: "e^{}", preview: "e^{\\square}", glyph: "eˣ" },
        { ml: "y'", fallback: "y'", preview: "y'", glyph: "y'" },
        { ml: "f'(x)", fallback: "f'(x)", preview: "f'(x)", glyph: "f'(x)", wide: true }
      ]
    }
  ];

  function getEditorMathFieldValue() {
    if (!dom.editorMathField) return "";
    if (typeof dom.editorMathField.getValue === "function") {
      try {
        return String(dom.editorMathField.getValue("latex") || "");
      } catch (_err) {
        // Fallback sang thuộc tính .value
      }
    }
    if (typeof dom.editorMathField.value === "string") {
      return dom.editorMathField.value;
    }
    return (dom.editorMathField.textContent || "").trim();
  }

  function setEditorMathFieldValue(latex) {
    if (!dom.editorMathField) return;
    const clean = String(latex || "");
    if (typeof dom.editorMathField.setValue === "function") {
      try {
        dom.editorMathField.setValue(clean, { suppressChangeNotifications: true });
        return;
      } catch (_err) {
        // Fallback sang thuộc tính .value
      }
    }
    try {
      dom.editorMathField.value = clean;
    } catch (_err2) {
      dom.editorMathField.textContent = clean;
    }
  }

  function getEditorLatex() {
    if (state.mathLiveReady && !state.mathLiveFallbackMode && dom.editorMathField) {
      const fromField = getEditorMathFieldValue().trim();
      if (fromField) return fromField;
    }
    return dom.latexInput ? (dom.latexInput.value || "").trim() : "";
  }

  function renderEditorFallbackPreview(latex) {
    if (!dom.editorFallbackPreview || !state.mathLiveFallbackMode) return;
    const raw = String(latex || "").trim();
    if (!raw) {
      dom.editorFallbackPreview.innerHTML =
        '<span class="preview-placeholder">Công thức sẽ hiển thị tại đây...</span>';
      return;
    }
    const clean = stripOuterDelimiters(raw);
    try {
      dom.editorFallbackPreview.innerHTML = "";
      temml.render(clean, dom.editorFallbackPreview, {
        displayMode: false,
        throwOnError: true
      });
    } catch (err) {
      dom.editorFallbackPreview.innerHTML = "";
      const errSpan = document.createElement("span");
      errSpan.className = "preview-error";
      errSpan.textContent =
        "Lỗi cú pháp LaTeX: " + (err && err.message ? err.message : String(err));
      dom.editorFallbackPreview.appendChild(errSpan);
    }
  }

  function setEditorLatex(latex, opts) {
    const clean = String(latex || "");
    const updateField = !opts || opts.updateField !== false;
    const updateTextarea = !opts || opts.updateTextarea !== false;

    state.isSyncingEditor = true;
    try {
      if (updateField) setEditorMathFieldValue(clean);
      if (updateTextarea && dom.latexInput) {
        dom.latexInput.value = clean;
      }
      renderEditorFallbackPreview(clean);
    } finally {
      state.isSyncingEditor = false;
    }
  }

  function initEditorMathFieldState() {
    const initialLatex =
      dom.latexInput && dom.latexInput.value.trim()
        ? dom.latexInput.value.trim()
        : DEFAULT_EDITOR_LATEX;
    setEditorLatex(initialLatex, { updateField: true, updateTextarea: true });
  }

  function configureEditorMathFieldInstance() {
    if (!dom.editorMathField) return;
    try {
      // Ẩn menu mặc định của MathLive vì tab Soạn công thức dùng menu biểu tượng ☰ chuyên biệt
      dom.editorMathField.menuItems = [];
    } catch (_err) {
      // Bỏ qua nếu trình duyệt chưa nâng cấp phần tử
    }
  }

  function openEditorSymbolMenu() {
    if (!dom.editorSymbolPopup || !dom.btnEditorSymbolMenu) return;
    state.editorSymbolMenuOpen = true;
    dom.editorSymbolPopup.classList.remove("hidden");
    dom.btnEditorSymbolMenu.classList.add("open");
    dom.btnEditorSymbolMenu.setAttribute("aria-expanded", "true");
  }

  function closeEditorSymbolMenu() {
    if (!dom.editorSymbolPopup || !dom.btnEditorSymbolMenu) return;
    state.editorSymbolMenuOpen = false;
    dom.editorSymbolPopup.classList.add("hidden");
    dom.btnEditorSymbolMenu.classList.remove("open");
    dom.btnEditorSymbolMenu.setAttribute("aria-expanded", "false");
  }

  function toggleEditorSymbolMenu() {
    if (state.editorSymbolMenuOpen) {
      closeEditorSymbolMenu();
    } else {
      openEditorSymbolMenu();
    }
  }

  function insertEditorSymbol(item) {
    if (!item) return;
    const mlSnippet = item.ml || item.fallback || "";
    const fbSnippet = item.fallback || item.ml || "";

    if (
      state.mathLiveReady &&
      !state.mathLiveFallbackMode &&
      dom.editorMathField &&
      typeof dom.editorMathField.executeCommand === "function"
    ) {
      try {
        dom.editorMathField.focus();
        dom.editorMathField.executeCommand(["insert", mlSnippet, { focus: true }]);
        const updated = getEditorMathFieldValue();
        state.isSyncingEditor = true;
        try {
          if (dom.latexInput) dom.latexInput.value = updated;
        } finally {
          state.isSyncingEditor = false;
        }
        closeEditorSymbolMenu();
        return;
      } catch (_err) {
        // Fallback chèn trực tiếp vào ô LaTeX
      }
    }

    if (dom.latexInput) {
      const input = dom.latexInput;
      const start = input.selectionStart ?? input.value.length;
      const end = input.selectionEnd ?? input.value.length;
      input.value = input.value.slice(0, start) + fbSnippet + input.value.slice(end);
      const cursorPos = start + fbSnippet.length;
      input.setSelectionRange(cursorPos, cursorPos);
      input.focus();
      setEditorMathFieldValue(input.value);
      renderEditorFallbackPreview(input.value);
    }
    closeEditorSymbolMenu();
  }

  function renderEditorSymbolPalette() {
    if (!dom.editorSymbolPopup) return;
    dom.editorSymbolPopup.innerHTML = "";

    EDITOR_SYMBOL_GROUPS.forEach((group) => {
      const section = document.createElement("div");
      section.className = "editor-sym-group";

      const title = document.createElement("div");
      title.className = "editor-sym-group-title";
      title.textContent = group.title;
      section.appendChild(title);

      const grid = document.createElement("div");
      grid.className = "editor-sym-grid";

      group.items.forEach((item) => {
        const cell = document.createElement("button");
        cell.type = "button";
        cell.className = item.wide ? "editor-sym-cell wide" : "editor-sym-cell";
        cell.setAttribute("aria-label", item.fallback || item.ml);

        // Hiển thị DUY NHẤT biểu tượng toán học sắc nét căn giữa, tuyệt đối không kèm chú thích văn bản
        let rendered = false;
        if (typeof temml !== "undefined" && typeof temml.render === "function" && item.preview) {
          try {
            temml.render(item.preview, cell, {
              displayMode: false,
              throwOnError: true
            });
            rendered = true;
          } catch (_err) {
            rendered = false;
          }
        }
        if (!rendered) {
          cell.textContent = item.glyph || item.fallback || "";
        }

        cell.addEventListener("click", (event) => {
          event.stopPropagation();
          insertEditorSymbol(item);
        });

        grid.appendChild(cell);
      });

      section.appendChild(grid);
      dom.editorSymbolPopup.appendChild(section);
    });
  }

  function activateMathLiveReady() {
    state.mathLiveReady = true;
    state.mathLiveFallbackMode = false;
    if (dom.visualFallbackNotice) dom.visualFallbackNotice.classList.add("hidden");
    if (dom.visualFallbackPreview) dom.visualFallbackPreview.classList.add("hidden");
    if (dom.visualMathEditor) {
      dom.visualMathEditor.classList.remove("hidden");
      const currentVal = dom.visualLatexInput
        ? dom.visualLatexInput.value
        : getVisualMathFieldValue();
      setVisualMathFieldValue(currentVal);
      extendMathLiveMenuItems(dom.visualMathEditor, 0);
    }

    if (dom.editorFallbackPreview) dom.editorFallbackPreview.classList.add("hidden");
    if (dom.editorMathField) {
      dom.editorMathField.classList.remove("hidden");
      configureEditorMathFieldInstance();
      const editorVal = dom.latexInput ? dom.latexInput.value : DEFAULT_EDITOR_LATEX;
      setEditorMathFieldValue(editorVal);
    }
  }

  function activateMathLiveFallback() {
    if (state.mathLiveReady) return;
    state.mathLiveFallbackMode = true;
    if (dom.visualMathEditor) dom.visualMathEditor.classList.add("hidden");
    if (dom.visualFallbackNotice) dom.visualFallbackNotice.classList.remove("hidden");
    if (dom.visualFallbackPreview) dom.visualFallbackPreview.classList.remove("hidden");
    if (dom.visualLatexWrap) dom.visualLatexWrap.classList.remove("hidden");
    if (dom.btnToggleVisualLatex) dom.btnToggleVisualLatex.textContent = "Ẩn mã LaTeX";
    renderVisualFallbackPreview(dom.visualLatexInput ? dom.visualLatexInput.value : "");

    if (dom.editorMathField) dom.editorMathField.classList.add("hidden");
    if (dom.editorFallbackPreview) dom.editorFallbackPreview.classList.remove("hidden");
    renderEditorFallbackPreview(dom.latexInput ? dom.latexInput.value : "");
  }

  /**
   * Kiểm tra sẵn sàng của thư viện MathLive (customElements.get("math-field")).
   * Nếu sau 3 giây CDN bị chặn hoặc chưa tải xong, tự động chuyển sang chế độ dự phòng
   * dùng ô sửa LaTeX + xem trước cục bộ bằng Temml để không làm đứng ứng dụng.
   */
  function initVisualEditorWithFallback() {
    const initialLatex = dom.visualLatexInput ? dom.visualLatexInput.value : "";
    setVisualEditorLatex(initialLatex, { updateField: true, updateTextarea: true });

    if (typeof window.customElements !== "undefined" && window.customElements.get("math-field")) {
      activateMathLiveReady();
      return;
    }

    const startTime = Date.now();
    const TIMEOUT_MS = 3000;
    const pollId = window.setInterval(() => {
      if (typeof window.customElements !== "undefined" && window.customElements.get("math-field")) {
        window.clearInterval(pollId);
        activateMathLiveReady();
        return;
      }
      if (Date.now() - startTime >= TIMEOUT_MS) {
        window.clearInterval(pollId);
        activateMathLiveFallback();
      }
    }, 200);

    // Nếu mạng chậm tải xong MathLive sau mốc 3 giây, tự động nâng cấp lại mượt mà
    if (typeof window.customElements !== "undefined" && typeof window.customElements.whenDefined === "function") {
      window.customElements.whenDefined("math-field").then(() => {
        window.clearInterval(pollId);
        activateMathLiveReady();
      });
    }
  }

  function insertVisualTemplate(mathLiveSnippet, fallbackSnippet) {
    if (
      state.mathLiveReady &&
      !state.mathLiveFallbackMode &&
      dom.visualMathEditor &&
      typeof dom.visualMathEditor.executeCommand === "function"
    ) {
      try {
        dom.visualMathEditor.focus();
        dom.visualMathEditor.executeCommand(["insert", mathLiveSnippet || fallbackSnippet, { focus: true }]);
        const updated = getVisualMathFieldValue();
        if (dom.visualLatexInput) dom.visualLatexInput.value = updated;
        return;
      } catch (_err) {
        // Fallback sang chèn vào ô LaTeX
      }
    }

    if (dom.visualLatexInput) {
      const input = dom.visualLatexInput;
      const snippet = fallbackSnippet || mathLiveSnippet || "";
      const start = input.selectionStart ?? input.value.length;
      const end = input.selectionEnd ?? input.value.length;
      input.value = input.value.slice(0, start) + snippet + input.value.slice(end);
      const cursorPos = start + snippet.length;
      input.setSelectionRange(cursorPos, cursorPos);
      input.focus();
      setVisualMathFieldValue(input.value);
      renderVisualFallbackPreview(input.value);
    }
  }

  function handleVisualEditorKeydown(event) {
    if ((event.ctrlKey || event.metaKey) && event.key === "Enter") {
      event.preventDefault();
      if (state.visualSourceKind === "mathtype") {
        updateWordSelectionAsMathType();
      } else {
        updateWordSelectionAsWordEquation();
      }
    }
  }

  /**
   * Phân tích OOXML vùng đang chọn trong Word để nhận diện 1 trong 3 loại công thức:
   * 1. Đối tượng MathType OLE (<w:object> có <o:OLEObject ProgID="Equation.DSMT4"> hoặc tương đương)
   * 2. Word Equation (<m:oMath> / <m:oMathPara>)
   * 3. Chuỗi LaTeX ($...$, $$...$$, \(...\), \[...\])
   */
  function extractSingleFormulaFromSelectionOoxml(ooxmlString, plainText) {
    if (ooxmlString && typeof DOMParser !== "undefined") {
      try {
        const parser = new DOMParser();
        const pkgDoc = parser.parseFromString(ooxmlString, "application/xml");
        if (pkgDoc.getElementsByTagName("parsererror").length === 0) {
          // 1. Ưu tiên kiểm tra đối tượng MathType OLE (<w:object> + <o:OLEObject>)
          const parts = Array.from(pkgDoc.getElementsByTagName("*")).filter(
            (el) => el.localName === "part"
          );
          const relMap = new Map();
          const binMap = new Map();
          let documentPartEl = null;

          parts.forEach((part) => {
            const pName = (part.getAttribute("pkg:name") || part.getAttribute("name") || "").trim();
            const normName = normalizePackagePath(pName);

            if (normName.endsWith("/word/document.xml") || normName === "/word/document.xml") {
              documentPartEl = part;
            }
            if (normName.endsWith("/word/_rels/document.xml.rels")) {
              const relNodes = Array.from(part.getElementsByTagName("*")).filter(
                (el) => el.localName === "Relationship"
              );
              relNodes.forEach((rel) => {
                const id = rel.getAttribute("Id") || "";
                const target = rel.getAttribute("Target") || "";
                if (id && target) {
                  relMap.set(id, normalizePackagePath(target));
                }
              });
            }

            const binEl = Array.from(part.getElementsByTagName("*")).find(
              (el) => el.localName === "binaryData"
            );
            if (binEl && binEl.textContent) {
              binMap.set(normName, binEl.textContent.trim());
            }
          });

          const searchRoot = documentPartEl || pkgDoc;
          const objectNodes = Array.from(searchRoot.getElementsByTagName("*")).filter(
            (el) => el.localName === "object"
          );

          for (let i = 0; i < objectNodes.length; i++) {
            const oleEl = Array.from(objectNodes[i].getElementsByTagName("*")).find(
              (el) => el.localName === "OLEObject"
            );
            if (!oleEl) continue;
            const progId = getAttrByLocalName(oleEl, "ProgID");
            if (!MATHTYPE_PROGID_RE.test(progId)) continue;

            const rId = getAttrByLocalName(oleEl, "id");
            let binBase64 = "";
            if (rId && relMap.has(rId)) {
              binBase64 = binMap.get(relMap.get(rId)) || "";
            }
            if (!binBase64) {
              for (const [k, v] of binMap.entries()) {
                if (k.includes("oleobject") && k.endsWith(".bin")) {
                  binBase64 = v;
                  break;
                }
              }
            }

            if (binBase64) {
              const oleBytes = base64ToUint8Array(binBase64);
              const nativeBytes = extractEquationNativeFromCfb(oleBytes);
              const decoded = parseMtefToLatex(nativeBytes);
              if (decoded && decoded.latex) {
                return {
                  kind: "mathtype",
                  latex: decoded.latex,
                  displayMode: !decoded.isInline
                };
              }
            }
          }

          // 2. Kiểm tra Word Equation (<m:oMath> / <m:oMathPara>)
          const ommlExtracted = extractLatexFromOoxml(ooxmlString);
          if (ommlExtracted && ommlExtracted.latex) {
            return {
              kind: "omml",
              latex: ommlExtracted.latex,
              displayMode: Boolean(ommlExtracted.isDisplay)
            };
          }

          // 3. Trích xuất văn bản thuần từ <w:t> nếu plainText chưa có
          if (!plainText) {
            const tNodes = Array.from(searchRoot.getElementsByTagName("*")).filter(
              (el) => el.localName === "t"
            );
            plainText = tNodes.map((n) => n.textContent || "").join("");
          }
        }
      } catch (_parseErr) {
        // Bỏ qua lỗi XML cục bộ và thử kiểm tra plainText bên dưới
      }
    }

    // 3. Kiểm tra chuỗi LaTeX ($...$, $$...$$, \(...\), \[...\]) trong vùng đang chọn
    const textCandidate = String(plainText || "").trim();
    if (textCandidate) {
      const matches = extractLatexMatches(textCandidate, {
        useInline: true,
        useDisplay: true,
        skipCurrency: true
      });
      if (matches.length > 0) {
        return {
          kind: "latex",
          latex: matches[0].latex,
          displayMode: Boolean(matches[0].displayMode),
          raw: matches[0].raw
        };
      }
    }

    return null;
  }

  /**
   * Đọc vùng đang chọn trong Word và nạp tự động vào khung Sửa trực tiếp (MathLive).
   */
  async function captureFormulaFromWordSelection(options) {
    const silent = Boolean(options && options.silent);
    if (!state.isWordHost || typeof window.Word === "undefined") {
      if (!silent) {
        showStatus("Cần mở tiện ích bên trong Microsoft Word để bắt công thức đang chọn.", "warn");
      }
      return null;
    }
    if (state.isBusy) return null;

    try {
      let ooxmlValue = "";
      let selectionText = "";
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load(["isEmpty", "text"]);
        await context.sync();
        selectionText = selection.text || "";
        if (selection.isEmpty === true) {
          ooxmlValue = "";
          return;
        }
        try {
          const ooxml = selection.getOoxml();
          await context.sync();
          ooxmlValue = ooxml.value || "";
        } catch (_ooxmlErr) {
          ooxmlValue = "";
        }
      });

      const detected = extractSingleFormulaFromSelectionOoxml(ooxmlValue, selectionText);
      if (!detected || !detected.latex) {
        state.visualSourceKind = null;
        updateVisualSourceBadge(null);
        if (!silent) {
          showStatus("Hãy kích chọn một công thức MathType, Word Equation hoặc chuỗi $...$ trong Word.", "warn");
        }
        return null;
      }

      state.visualSourceKind = detected.kind;
      state.visualDisplayMode = Boolean(detected.displayMode);
      setVisualEditorLatex(detected.latex, { updateField: true, updateTextarea: true });
      updateVisualSourceBadge(detected.kind);

      if (!silent) {
        const label =
          detected.kind === "mathtype"
            ? "Công thức MathType"
            : detected.kind === "omml"
              ? "Word Equation"
              : "Chuỗi LaTeX";
        showStatus("Đã nạp " + label + " vào khung sửa trực quan.", "success");
      }
      return detected;
    } catch (err) {
      if (!silent) {
        showStatus("Không thể đọc công thức đang chọn: " + formatWordApiError(err), "error");
      }
      return null;
    }
  }

  /**
   * Hàm xử lý sự kiện Office.EventType.DocumentSelectionChanged có debounce 300ms
   * để tránh gây giật lag khi giáo viên gõ hoặc di chuyển con trỏ trên văn bản thường.
   */
  function onWordSelectionChanged() {
    if (!state.autoCaptureWord || state.isBusy) return;
    if (Date.now() < state.suppressSelectionCaptureUntil) return;

    if (state.selectionDebounceTimer) {
      window.clearTimeout(state.selectionDebounceTimer);
    }
    state.selectionDebounceTimer = window.setTimeout(() => {
      state.selectionDebounceTimer = null;
      if (!state.autoCaptureWord || state.isBusy) return;
      if (Date.now() < state.suppressSelectionCaptureUntil) return;
      captureFormulaFromWordSelection({ silent: true });
    }, 300);
  }

  function registerWordSelectionListener() {
    try {
      if (
        typeof window.Office !== "undefined" &&
        window.Office.context &&
        window.Office.context.document &&
        window.Office.EventType &&
        window.Office.EventType.DocumentSelectionChanged &&
        typeof window.Office.context.document.addHandlerAsync === "function"
      ) {
        window.Office.context.document.addHandlerAsync(
          window.Office.EventType.DocumentSelectionChanged,
          onWordSelectionChanged
        );
      }
    } catch (_err) {
      // An toàn bỏ qua nếu host Office không hỗ trợ sự kiện chọn
    }
  }

  /**
   * Tạo chuỗi XML cho thẻ <w:r> chứa đối tượng MathType 7.0 (<w:object>) với rId và kích thước tùy chỉnh,
   * dùng chung cho cơ chế thay thế phẫu thuật OOXML (Surgical OOXML Replacement).
   */
  function buildMathTypeRunXmlFragment(params) {
    const widthNum = Math.max(6, Number((params && params.widthPt) || 24));
    const heightNum = Math.max(8, Number((params && params.heightPt) || 14));
    const depthNum = Math.max(
      0,
      Number((params && (params.depthPt !== undefined ? params.depthPt : params.descentPt)) || 0)
    );
    const widthPt = widthNum.toFixed(2);
    const heightPt = heightNum.toFixed(2);
    const dxaOrig = Math.max(20, Math.round(widthNum * 20));
    const dyaOrig = Math.max(20, Math.round(heightNum * 20));
    const posHalfPt = -Math.round(depthNum * 2);
    const shapeId = (params && params.shapeId) || "_x0000_i1025";
    const objectId = (params && params.objectId) || "_1700000001";
    const rIdImg = (params && params.rIdImg) || "rId_img";
    const rIdOle = (params && params.rIdOle) || "rId_ole";

    const vmlShapeTypeT75 =
      '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">' +
        '<v:stroke joinstyle="miter"/>' +
        "<v:formulas>" +
          '<v:f eqn="if lineDrawn pixelLineWidth 0"/>' +
          '<v:f eqn="sum @0 1 0"/>' +
          '<v:f eqn="sum 0 0 @1"/>' +
          '<v:f eqn="prod @2 1 2"/>' +
          '<v:f eqn="prod @3 21600 pixelWidth"/>' +
          '<v:f eqn="prod @3 21600 pixelHeight"/>' +
          '<v:f eqn="sum @0 0 1"/>' +
          '<v:f eqn="prod @6 1 2"/>' +
          '<v:f eqn="prod @7 21600 pixelWidth"/>' +
          '<v:f eqn="sum @8 21600 0"/>' +
          '<v:f eqn="prod @7 21600 pixelHeight"/>' +
          '<v:f eqn="sum @10 21600 0"/>' +
        "</v:formulas>" +
        '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>' +
        '<o:lock v:ext="edit" aspectratio="t"/>' +
      "</v:shapetype>";

    return (
      "<w:r>" +
        '<w:rPr><w:position w:val="' + posHalfPt + '"/></w:rPr>' +
        '<w:object w:dxaOrig="' + dxaOrig + '" w:dyaOrig="' + dyaOrig + '">' +
          vmlShapeTypeT75 +
          '<v:shape id="' + escapeXml(shapeId) + '" type="#_x0000_t75" style="width:' + widthPt + "pt;height:" + heightPt + 'pt" filled="f" stroked="f" o:ole="">' +
            '<v:imagedata r:id="' + escapeXml(rIdImg) + '" o:title=""/>' +
          "</v:shape>" +
          '<o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="' + escapeXml(shapeId) + '" DrawAspect="Content" ObjectID="' + escapeXml(objectId) + '" r:id="' + escapeXml(rIdOle) + '"/>' +
        "</w:object>" +
      "</w:r>"
    );
  }

  function isDescendantOrSelf(ancestor, node) {
    let cur = node;
    while (cur) {
      if (cur === ancestor) return true;
      cur = cur.parentNode;
    }
    return false;
  }

  /**
   * Kiểm tra xem trong <w:body> của vùng chọn có tồn tại văn bản thường hoặc đối tượng khác
   * nằm ngoài nút công thức mục tiêu hay không.
   */
  function hasSurroundingContentOutsideNode(bodyEl, targetNode) {
    if (!bodyEl || !targetNode) return false;

    const allEls = Array.from(bodyEl.getElementsByTagName("*"));
    for (let i = 0; i < allEls.length; i++) {
      const el = allEls[i];
      if (isDescendantOrSelf(targetNode, el)) {
        continue;
      }
      if (el.localName === "t") {
        if ((el.textContent || "").trim().length > 0) {
          return true;
        }
      } else if (
        el.localName === "object" ||
        el.localName === "oMath" ||
        el.localName === "drawing" ||
        el.localName === "pict"
      ) {
        if (isDescendantOrSelf(el, targetNode)) {
          continue;
        }
        return true;
      }
    }
    return false;
  }

  /**
   * Kiểm tra xem trong <w:body> có bất kỳ văn bản thường nào (khác khoảng trắng) không.
   */
  function bodyHasPlainText(bodyEl) {
    if (!bodyEl) return false;
    const tNodes = Array.from(bodyEl.getElementsByTagName("*")).filter((el) => el.localName === "t");
    return tNodes.some((t) => (t.textContent || "").trim().length > 0);
  }

  /**
   * Tìm nút công thức đầu tiên bên trong <w:body> của vùng đang chọn theo thứ tự xuất hiện:
   * 1) MathType (<w:r> chứa <w:object> có ProgID Equation.DSMT4 / Equation.3)
   * 2) Word Equation (<m:oMathPara> hoặc <m:oMath>)
   * 3) Chuỗi LaTeX thô ($...$, $$...$$, \(...\), \[...\]) nằm trong các <w:r><w:t>
   */
  function findFirstFormulaTargetInBody(bodyEl) {
    if (!bodyEl) return null;

    const allEls = Array.from(bodyEl.getElementsByTagName("*"));
    for (let i = 0; i < allEls.length; i++) {
      const el = allEls[i];

      if (el.localName === "object") {
        const oleNode = Array.from(el.getElementsByTagName("*")).find(
          (c) => c.localName === "OLEObject"
        );
        if (oleNode) {
          const progId = getAttrByLocalName(oleNode, "ProgID");
          if (MATHTYPE_PROGID_RE.test(progId)) {
            const parent = el.parentNode;
            if (parent && parent.localName === "r") {
              const otherChildren = Array.from(parent.children).filter(
                (ch) => ch !== el && ch.localName !== "rPr"
              );
              return {
                kind: "mathtype",
                node: otherChildren.length === 0 ? parent : el,
                splitParentRun: otherChildren.length > 0 ? parent : null
              };
            }
            return { kind: "mathtype", node: el, splitParentRun: null };
          }
        }
      }

      if (el.localName === "oMathPara") {
        return { kind: "omml", node: el, splitParentRun: null };
      }

      if (el.localName === "oMath") {
        if (el.parentNode && el.parentNode.localName === "oMathPara") {
          continue;
        }
        return { kind: "omml", node: el, splitParentRun: null };
      }
    }

    // Không thấy đối tượng MathType/Word Equation -> tìm chuỗi LaTeX ($...$ / $$...$$) đầu tiên
    const paragraphs = Array.from(bodyEl.getElementsByTagName("*")).filter(
      (el) => el.localName === "p"
    );
    for (let pIdx = 0; pIdx < paragraphs.length; pIdx++) {
      const pEl = paragraphs[pIdx];
      const { spans, fullText } = collectParagraphTextSpans(pEl);
      if (!fullText || spans.length === 0) continue;
      const matches = extractLatexMatches(fullText, {
        useInline: true,
        useDisplay: true,
        skipCurrency: true
      });
      if (matches.length > 0) {
        return {
          kind: "latex",
          paragraphEl: pEl,
          spans,
          fullText,
          match: matches[0]
        };
      }
    }

    return null;
  }

  /**
   * Thay thế một nút công thức cũ trong <w:body> (hỗ trợ cả nút trực tiếp, nút nằm chung <w:r> với chữ,
   * và đoạn chuỗi LaTeX $...$ trải qua 1 hoặc nhiều <w:r>) bằng nút XML mới mà giữ nguyên văn bản xung quanh.
   */
  function replaceTargetInBodyDom(xmlDoc, target, replacementEl) {
    const wNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    if (target.kind === "latex") {
      const { paragraphEl, spans, match } = target;
      const overlapping = spans.filter((s) => s.end > match.start && s.start < match.end);
      if (overlapping.length === 0) return false;

      const firstSpan = overlapping[0];
      const lastSpan = overlapping[overlapping.length - 1];
      const anchor = firstSpan.runEl;
      if (!anchor || !anchor.parentNode) return false;

      if (match.start > firstSpan.start) {
        const prefixText = firstSpan.text.slice(0, match.start - firstSpan.start);
        if (prefixText) {
          paragraphEl.insertBefore(
            createPreservedTextRun(xmlDoc, prefixText, firstSpan.rPr, false),
            anchor
          );
        }
      }

      paragraphEl.insertBefore(replacementEl, anchor);

      if (match.end < lastSpan.end) {
        const suffixText = lastSpan.text.slice(match.end - lastSpan.start);
        if (suffixText) {
          paragraphEl.insertBefore(
            createPreservedTextRun(xmlDoc, suffixText, lastSpan.rPr, false),
            anchor
          );
        }
      }

      overlapping.forEach((sp) => {
        if (sp.runEl && sp.runEl.parentNode) {
          sp.runEl.parentNode.removeChild(sp.runEl);
        }
      });
      return true;
    }

    if (target.splitParentRun && target.splitParentRun.parentNode) {
      const parentRun = target.splitParentRun;
      const runParent = parentRun.parentNode;
      const rPr = Array.from(parentRun.children).find((c) => c.localName === "rPr") || null;
      const children = Array.from(parentRun.children).filter((c) => c.localName !== "rPr");
      const targetIdx = children.indexOf(target.node);
      if (targetIdx !== -1) {
        const beforeChildren = children.slice(0, targetIdx);
        const afterChildren = children.slice(targetIdx + 1);

        if (beforeChildren.length > 0) {
          const beforeRun = xmlDoc.createElementNS(wNs, "w:r");
          if (rPr) beforeRun.appendChild(rPr.cloneNode(true));
          beforeChildren.forEach((ch) => beforeRun.appendChild(ch.cloneNode(true)));
          runParent.insertBefore(beforeRun, parentRun);
        }

        runParent.insertBefore(replacementEl, parentRun);

        if (afterChildren.length > 0) {
          const afterRun = xmlDoc.createElementNS(wNs, "w:r");
          if (rPr) afterRun.appendChild(rPr.cloneNode(true));
          afterChildren.forEach((ch) => afterRun.appendChild(ch.cloneNode(true)));
          runParent.insertBefore(afterRun, parentRun);
        }

        runParent.removeChild(parentRun);
        return true;
      }
    }

    if (target.node && target.node.parentNode) {
      target.node.parentNode.replaceChild(replacementEl, target.node);
      return true;
    }

    return false;
  }

  /**
   * Vá phẫu thuật gói OOXML của vùng đang chọn (Surgical OOXML Replacement):
   * - Nếu vùng chọn không có công thức -> trả về action "insertEnd" để chèn cuối vùng chọn, tuyệt đối không xóa chữ.
   * - Nếu vùng chọn chỉ có đúng 1 công thức (không có chữ xung quanh) -> trả về action "replaceDirect".
   * - Nếu vùng chọn có chữ đứng trước/sau công thức -> vá trực tiếp cây DOM OOXML và trả về action "replacePatched".
   */
  function patchSelectionOoxmlSurgically(selectionOoxml, targetPayload) {
    const raw = String(selectionOoxml || "").trim();
    if (!raw) {
      return { action: "insertEnd", reason: "empty" };
    }

    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(raw, "application/xml");
    if (!xmlDoc || xmlDoc.getElementsByTagName("parsererror").length > 0) {
      return { action: "insertEnd", reason: "parseError" };
    }

    const pkgRoot = xmlDoc.documentElement;
    if (!pkgRoot || pkgRoot.localName !== "package") {
      return { action: "insertEnd", reason: "notPackage" };
    }

    const allParts = Array.from(pkgRoot.children).filter((el) => el.localName === "part");
    const docPart = allParts.find(
      (p) => (getAttrByLocalName(p, "name") || "").toLowerCase() === "/word/document.xml"
    );
    if (!docPart) {
      return { action: "insertEnd", reason: "noDocumentPart" };
    }

    const docEl = Array.from(docPart.getElementsByTagName("*")).find(
      (el) => el.localName === "document"
    );
    const bodyEl = Array.from(docPart.getElementsByTagName("*")).find(
      (el) => el.localName === "body"
    );
    if (!docEl || !bodyEl) {
      return { action: "insertEnd", reason: "noBody" };
    }

    const target = findFirstFormulaTargetInBody(bodyEl);
    if (!target) {
      return {
        action: "insertEnd",
        reason: bodyHasPlainText(bodyEl) ? "plainTextProtected" : "emptyCursor"
      };
    }

    // Kiểm tra xem vùng chọn có văn bản hoặc phần tử khác xung quanh công thức mục tiêu hay không
    let hasSurrounding = false;
    if (target.kind === "latex") {
      const paragraphsWithText = Array.from(bodyEl.getElementsByTagName("*")).filter(
        (el) => el.localName === "p" && (el.textContent || "").trim().length > 0
      );
      const isOnlyThisLatex =
        paragraphsWithText.length === 1 &&
        target.fullText.trim() === target.match.raw.trim() &&
        !Array.from(bodyEl.getElementsByTagName("*")).some(
          (el) =>
            el.localName === "object" ||
            el.localName === "oMath" ||
            el.localName === "drawing" ||
            el.localName === "pict"
        );
      hasSurrounding = !isOnlyThisLatex;
    } else {
      hasSurrounding = hasSurroundingContentOutsideNode(bodyEl, target.node);
    }

    if (!hasSurrounding) {
      return { action: "replaceDirect", targetKind: target.kind };
    }

    const xmlNsUri = "http://www.w3.org/2000/xmlns/";
    const wNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const mNs = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    const rNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const vNs = "urn:schemas-microsoft-com:vml";
    const oNs = "urn:schemas-microsoft-com:office:office";
    const pkgNs = pkgRoot.namespaceURI || "http://schemas.microsoft.com/office/2006/xmlPackage";
    const relsNs = "http://schemas.openxmlformats.org/package/2006/relationships";

    if (targetPayload.targetKind === "omml") {
      docEl.setAttributeNS(xmlNsUri, "xmlns:w", wNs);
      docEl.setAttributeNS(xmlNsUri, "xmlns:m", mNs);

      const useDisplayPara =
        Boolean(targetPayload.displayMode) &&
        target.kind === "omml" &&
        target.node.localName === "oMathPara" &&
        target.node.parentNode &&
        !hasSurroundingContentOutsideNode(target.node.parentNode, target.node);

      const innerXml = useDisplayPara
        ? "<m:oMathPara>" + targetPayload.oMathXml + "</m:oMathPara>"
        : targetPayload.oMathXml;
      const wrapperXml =
        '<root xmlns:w="' + wNs + '" xmlns:m="' + mNs + '">' + innerXml + "</root>";
      const fragDoc = parser.parseFromString(wrapperXml, "application/xml");
      if (!fragDoc || fragDoc.getElementsByTagName("parsererror").length > 0 || !fragDoc.documentElement.firstElementChild) {
        throw new Error("Không thể khởi tạo nút Word Equation (<m:oMath>) để thay thế.");
      }

      const importedNode = xmlDoc.importNode(fragDoc.documentElement.firstElementChild, true);
      const replaced = replaceTargetInBodyDom(xmlDoc, target, importedNode);
      if (!replaced) {
        return { action: "insertEnd", reason: "replaceFailed" };
      }

      const serializer = new XMLSerializer();
      return {
        action: "replacePatched",
        ooxml: serializer.serializeToString(xmlDoc),
        targetKind: target.kind
      };
    }

    if (targetPayload.targetKind === "mathtype") {
      const isPng = targetPayload.imageFormat === "png";
      const imgExt = isPng ? "png" : "emf";
      const imgContentType = isPng ? "image/png" : "image/x-emf";
      const imageBase64 = sanitizeBase64Payload(targetPayload.imageBase64);
      const oleBase64 = sanitizeBase64Payload(targetPayload.oleBase64);
      if (!imageBase64 || !oleBase64) {
        throw new Error("Thiếu dữ liệu ảnh EMF/PNG hoặc tệp nhị phân OLE để vá gói OOXML.");
      }

      // Tạo mã rId và tên tệp media/embedding hoàn toàn mới, đảm bảo không trùng với gói OOXML hiện có
      const existingIds = new Set();
      const existingPartNames = new Set(
        allParts.map((p) => (getAttrByLocalName(p, "name") || "").toLowerCase())
      );
      let relsPart =
        allParts.find(
          (p) =>
            (getAttrByLocalName(p, "name") || "").toLowerCase() ===
            "/word/_rels/document.xml.rels"
        ) || null;

      if (relsPart) {
        Array.from(relsPart.getElementsByTagName("*"))
          .filter((el) => el.localName === "Relationship")
          .forEach((rel) => {
            const idVal = getAttrByLocalName(rel, "Id");
            if (idVal) existingIds.add(idVal);
          });
      }

      let stamp = String(Date.now());
      let rIdImg = "rId_mt_img_" + stamp;
      let rIdOle = "rId_mt_ole_" + stamp;
      let imgTarget = "media/image_mt_" + stamp + "." + imgExt;
      let oleTarget = "embeddings/oleObject_mt_" + stamp + ".bin";
      let guard = 0;
      while (
        (existingIds.has(rIdImg) ||
          existingIds.has(rIdOle) ||
          existingPartNames.has(("/word/" + imgTarget).toLowerCase()) ||
          existingPartNames.has(("/word/" + oleTarget).toLowerCase())) &&
        guard < 50
      ) {
        guard += 1;
        stamp = Date.now() + "_" + guard + "_" + Math.floor(Math.random() * 9000 + 1000);
        rIdImg = "rId_mt_img_" + stamp;
        rIdOle = "rId_mt_ole_" + stamp;
        imgTarget = "media/image_mt_" + stamp + "." + imgExt;
        oleTarget = "embeddings/oleObject_mt_" + stamp + ".bin";
      }

      const uniqueNum = Math.floor(Math.random() * 900000) + 100;
      const shapeId = "_x0000_i" + (1025 + (uniqueNum % 80000));
      const objectId = "_" + (1750000000 + uniqueNum);

      // Bảo đảm <w:document> có đủ khai báo không gian tên w, r, v, o
      docEl.setAttributeNS(xmlNsUri, "xmlns:w", wNs);
      docEl.setAttributeNS(xmlNsUri, "xmlns:r", rNs);
      docEl.setAttributeNS(xmlNsUri, "xmlns:v", vNs);
      docEl.setAttributeNS(xmlNsUri, "xmlns:o", oNs);

      const runXml = buildMathTypeRunXmlFragment({
        widthPt: targetPayload.widthPt,
        heightPt: targetPayload.heightPt,
        depthPt: targetPayload.depthPt,
        shapeId,
        objectId,
        rIdImg,
        rIdOle
      });

      const wrapperXml =
        '<root xmlns:w="' + wNs +
        '" xmlns:r="' + rNs +
        '" xmlns:v="' + vNs +
        '" xmlns:o="' + oNs + '">' +
          runXml +
        "</root>";
      const fragDoc = parser.parseFromString(wrapperXml, "application/xml");
      if (!fragDoc || fragDoc.getElementsByTagName("parsererror").length > 0 || !fragDoc.documentElement.firstElementChild) {
        throw new Error("Không thể khởi tạo nút MathType (<w:r><w:object>) để thay thế.");
      }

      const importedRun = xmlDoc.importNode(fragDoc.documentElement.firstElementChild, true);
      const replaced = replaceTargetInBodyDom(xmlDoc, target, importedRun);
      if (!replaced) {
        return { action: "insertEnd", reason: "replaceFailed" };
      }

      // 1. Bổ sung 2 thẻ <Relationship> vào /word/_rels/document.xml.rels (tự tạo part nếu chưa có)
      let relsContainer = null;
      if (!relsPart) {
        relsPart = xmlDoc.createElementNS(pkgNs, "pkg:part");
        relsPart.setAttributeNS(pkgNs, "pkg:name", "/word/_rels/document.xml.rels");
        relsPart.setAttributeNS(
          pkgNs,
          "pkg:contentType",
          "application/vnd.openxmlformats-package.relationships+xml"
        );
        const xmlDataEl = xmlDoc.createElementNS(pkgNs, "pkg:xmlData");
        relsContainer = xmlDoc.createElementNS(relsNs, "Relationships");
        xmlDataEl.appendChild(relsContainer);
        relsPart.appendChild(xmlDataEl);
        pkgRoot.insertBefore(relsPart, docPart);
      } else {
        relsContainer = Array.from(relsPart.getElementsByTagName("*")).find(
          (el) => el.localName === "Relationships"
        );
        if (!relsContainer) {
          const xmlDataEl =
            Array.from(relsPart.children).find((el) => el.localName === "xmlData") ||
            relsPart.appendChild(xmlDoc.createElementNS(pkgNs, "pkg:xmlData"));
          relsContainer = xmlDoc.createElementNS(relsNs, "Relationships");
          xmlDataEl.appendChild(relsContainer);
        }
      }

      const relImgEl = xmlDoc.createElementNS(relsNs, "Relationship");
      relImgEl.setAttribute("Id", rIdImg);
      relImgEl.setAttribute(
        "Type",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
      );
      relImgEl.setAttribute("Target", imgTarget);
      relsContainer.appendChild(relImgEl);

      const relOleEl = xmlDoc.createElementNS(relsNs, "Relationship");
      relOleEl.setAttribute("Id", rIdOle);
      relOleEl.setAttribute(
        "Type",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
      );
      relOleEl.setAttribute("Target", oleTarget);
      relsContainer.appendChild(relOleEl);

      // 2. Bổ sung 2 thẻ <pkg:part> nhị phân cho ảnh EMF/PNG và oleObject_mt_*.bin vào gói OOXML
      const imgPartEl = xmlDoc.createElementNS(pkgNs, "pkg:part");
      imgPartEl.setAttributeNS(pkgNs, "pkg:name", "/word/" + imgTarget);
      imgPartEl.setAttributeNS(pkgNs, "pkg:contentType", imgContentType);
      imgPartEl.setAttributeNS(pkgNs, "pkg:compression", "store");
      const imgBinEl = xmlDoc.createElementNS(pkgNs, "pkg:binaryData");
      imgBinEl.textContent = imageBase64;
      imgPartEl.appendChild(imgBinEl);
      pkgRoot.appendChild(imgPartEl);

      const olePartEl = xmlDoc.createElementNS(pkgNs, "pkg:part");
      olePartEl.setAttributeNS(pkgNs, "pkg:name", "/word/" + oleTarget);
      olePartEl.setAttributeNS(
        pkgNs,
        "pkg:contentType",
        "application/vnd.openxmlformats-officedocument.oleObject"
      );
      olePartEl.setAttributeNS(pkgNs, "pkg:compression", "store");
      const oleBinEl = xmlDoc.createElementNS(pkgNs, "pkg:binaryData");
      oleBinEl.textContent = oleBase64;
      olePartEl.appendChild(oleBinEl);
      pkgRoot.appendChild(olePartEl);

      const serializer = new XMLSerializer();
      return {
        action: "replacePatched",
        ooxml: serializer.serializeToString(xmlDoc),
        targetKind: target.kind
      };
    }

    if (targetPayload.targetKind === "latex") {
      docEl.setAttributeNS(xmlNsUri, "xmlns:w", wNs);
      const latexText = String(targetPayload.latexText || "");
      if (!latexText) {
        throw new Error("Thiếu chuỗi LaTeX để thay thế.");
      }

      const runEl = xmlDoc.createElementNS(wNs, "w:r");
      const tEl = xmlDoc.createElementNS(wNs, "w:t");
      tEl.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
      tEl.textContent = latexText;
      runEl.appendChild(tEl);

      const replaced = replaceTargetInBodyDom(xmlDoc, target, runEl);
      if (!replaced) {
        return { action: "insertEnd", reason: "replaceFailed" };
      }

      const serializer = new XMLSerializer();
      return {
        action: "replacePatched",
        ooxml: serializer.serializeToString(xmlDoc),
        targetKind: target.kind
      };
    }

    return { action: "insertEnd", reason: "unsupportedTarget" };
  }

  /**
   * Cập nhật công thức ngược lại vào vùng đang chọn trong Word
   * dưới dạng đối tượng MathType 7.0 (Equation.DSMT4) kèm ảnh vector EMF căn thẳng hàng dòng.
   * Áp dụng cơ chế Surgical OOXML Replacement để giữ nguyên toàn bộ văn bản xung quanh khi bôi đen dư chữ.
   */
  async function updateWordSelectionAsMathType(options) {
    if (!ensureWordAvailable() || state.isBusy) return false;

    const fromEditor = Boolean(options && options.source === "editor");
    const rawLatex =
      options && typeof options.latex === "string"
        ? options.latex
        : getVisualEditorLatex();
    const latex = stripOuterDelimiters(rawLatex);
    if (!latex) {
      showStatus(
        fromEditor
          ? "Khung soạn công thức đang trống. Vui lòng nhập công thức trước khi cập nhật."
          : "Khung sửa trực quan đang trống. Vui lòng nhập hoặc chọn một công thức.",
        "warn"
      );
      return false;
    }

    const fontSizePt = Number((dom.optMathTypeFontSize && dom.optMathTypeFontSize.value) || 12);
    const useHighDpiPng = Boolean(dom.optMathTypePng && dom.optMathTypePng.checked);
    const displayMode =
      options && typeof options.displayMode === "boolean"
        ? options.displayMode
        : Boolean(state.visualDisplayMode);

    setBusy(true, false);
    state.suppressSelectionCaptureUntil = Date.now() + 1200;
    try {
      const ast = parseLatexToAst(latex);
      const mtefBytes = encodeAstToMtefV5(ast, { displayMode, fontSizePt });
      const nativeBytes = wrapMtefInEquationNative(mtefBytes);
      const oleCfbBytes = buildOleCfbWithEquationNative(nativeBytes);
      const oleBase64 = uint8ArrayToBase64(oleCfbBytes);
      const preview = renderMathTypePreview(ast, fontSizePt, displayMode, useHighDpiPng);

      const uniqueNum = Math.floor(Math.random() * 900000) + 100;
      const directOoxml = createMathTypeOoxml({
        imageFormat: preview.imageFormat,
        emfBase64: preview.emfBase64,
        pngBase64: preview.pngBase64,
        imageBase64: preview.imageBase64,
        oleBase64,
        widthPt: preview.widthPt,
        heightPt: preview.heightPt,
        depthPt: preview.depthPt,
        uniqueNum,
        objectId: "_" + (1750000000 + uniqueNum)
      });

      const applyResult = await applySafeSelectionFormulaUpdate({
        targetPayload: {
          targetKind: "mathtype",
          imageFormat: preview.imageFormat,
          imageBase64:
            preview.imageFormat === "png"
              ? (preview.pngBase64 || preview.imageBase64)
              : (preview.emfBase64 || preview.imageBase64),
          oleBase64,
          widthPt: preview.widthPt,
          heightPt: preview.heightPt,
          depthPt: preview.depthPt
        },
        directOoxml
      });
      const appliedAction = applyResult.action;
      const appliedReason = applyResult.reason || "";

      if (!fromEditor) {
        state.visualSourceKind = "mathtype";
        updateVisualSourceBadge("mathtype");
      }
      addToHistory(latex, displayMode);
      const fmtLabel = preview.imageFormat === "png" ? "PNG 300 DPI" : "EMF";
      if (appliedAction === "replacePatched") {
        showStatus(
          "Đã thay thế công thức thành MathType 7.0 (" + fmtLabel + " · " + fontSizePt + "pt) và giữ nguyên văn bản xung quanh.",
          "success"
        );
      } else if (appliedAction === "insertEnd" && appliedReason === "plainTextProtected") {
        showStatus(
          "Vùng chọn chỉ có chữ thường nên đã chèn MathType 7.0 (" + fmtLabel + ") vào cuối vùng chọn để không mất chữ.",
          "success"
        );
      } else {
        showStatus(
          "Đã chèn/cập nhật công thức MathType 7.0 (" + fmtLabel + " · " + fontSizePt + "pt) tại vị trí con trỏ.",
          "success"
        );
      }
      return true;
    } catch (err) {
      showStatus("Lỗi cập nhật MathType (EMF): " + formatWordApiError(err), "error");
      return false;
    } finally {
      state.suppressSelectionCaptureUntil = Date.now() + 900;
      setBusy(false, false);
    }
  }

  /**
   * Thực thi chèn hoặc cập nhật công thức vào vùng chọn Word một cách an toàn tuyệt đối
   * trên cả Word Windows và Word macOS:
   *  1. Kiểm tra selection.load(["isEmpty", "text"]): nếu selection.isEmpty === true
   *     thì tuyệt đối KHÔNG gọi selection.getOoxml(), chèn thẳng tại con trỏ.
   *  2. Khi selection.isEmpty === false: bọc selection.getOoxml() trong try/catch để
   *     thực hiện thay thế giữ nguyên văn bản xung quanh (Surgical OOXML Replacement).
   *  3. Nếu selection.getOoxml() vẫn ném GeneralException -> tự động fallback mượt mà
   *     sang một Word.run sạch để chèn trực tiếp, không bao giờ hiện thông báo lỗi đỏ.
   */
  async function applySafeSelectionFormulaUpdate({ targetPayload, directOoxml, directLatexText }) {
    const isLatexText = typeof directLatexText === "string" && directLatexText.length > 0;
    let appliedAction = "replaceDirect";
    let appliedReason = "";
    let needsFallbackReplace = false;

    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load(["isEmpty", "text"]);
      await context.sync();

      // Bước 1: Con trỏ trống -> tuyệt đối KHÔNG gọi getOoxml(), chèn thẳng công thức mới
      if (selection.isEmpty === true) {
        if (isLatexText) {
          selection.insertText(directLatexText, Word.InsertLocation.replace);
        } else {
          selection.insertOoxml(directOoxml, Word.InsertLocation.replace);
        }
        await context.sync();
        appliedAction = "insertCaret";
        appliedReason = "emptySelection";
        return;
      }

      // Bước 2: Vùng đang bôi đen -> bọc selection.getOoxml() trong try/catch
      let selOoxml = "";
      try {
        const selOoxmlRes = selection.getOoxml();
        await context.sync();
        selOoxml = selOoxmlRes.value || "";
      } catch (_ooxmlErr) {
        needsFallbackReplace = true;
        return;
      }

      const patchResult = patchSelectionOoxmlSurgically(selOoxml, targetPayload);
      appliedAction = patchResult.action;
      appliedReason = patchResult.reason || "";

      if (patchResult.action === "replacePatched" && patchResult.ooxml) {
        selection.insertOoxml(patchResult.ooxml, Word.InsertLocation.replace);
      } else if (patchResult.action === "replaceDirect") {
        if (isLatexText) {
          selection.insertText(directLatexText, Word.InsertLocation.replace);
        } else {
          selection.insertOoxml(directOoxml, Word.InsertLocation.replace);
        }
      } else {
        // Bảo vệ vùng chỉ có chữ thường: chèn vào cuối vùng chọn, không xóa chữ
        if (isLatexText) {
          selection.insertText(directLatexText, Word.InsertLocation.end);
        } else {
          selection.insertOoxml(directOoxml, Word.InsertLocation.end);
        }
      }
      await context.sync();
    });

    // Bước 3: Fallback sạch trên Word.run mới nếu selection.getOoxml() ném GeneralException
    if (needsFallbackReplace) {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        if (isLatexText) {
          selection.insertText(directLatexText, Word.InsertLocation.replace);
        } else {
          selection.insertOoxml(directOoxml, Word.InsertLocation.replace);
        }
        await context.sync();
      });
      appliedAction = "replaceDirect";
      appliedReason = "ooxmlFallback";
    }

    return { action: appliedAction, reason: appliedReason };
  }

  /**
   * Cập nhật công thức ngược lại vào vùng đang chọn trong Word
   * dưới dạng Word Equation (OMML).
   * Áp dụng kiểm tra selection.isEmpty + try/catch fallback và Surgical OOXML Replacement.
   */
  async function updateWordSelectionAsWordEquation(options) {
    if (!ensureWordAvailable() || state.isBusy) return false;

    const fromEditor = Boolean(options && options.source === "editor");
    const rawLatex =
      options && typeof options.latex === "string"
        ? options.latex
        : getVisualEditorLatex();
    const latex = stripOuterDelimiters(rawLatex);
    if (!latex) {
      showStatus(
        fromEditor
          ? "Khung soạn công thức đang trống. Vui lòng nhập công thức trước khi cập nhật."
          : "Khung sửa trực quan đang trống. Vui lòng nhập hoặc chọn một công thức.",
        "warn"
      );
      return false;
    }

    const displayMode =
      options && typeof options.displayMode === "boolean"
        ? options.displayMode
        : Boolean(state.visualDisplayMode);

    setBusy(true, false);
    state.suppressSelectionCaptureUntil = Date.now() + 1200;
    try {
      const oMathXml = latexToOmmlElement(latex, displayMode);
      const directOoxml = buildWordOoxml(oMathXml, displayMode);

      const applyResult = await applySafeSelectionFormulaUpdate({
        targetPayload: {
          targetKind: "omml",
          oMathXml,
          displayMode
        },
        directOoxml
      });
      const appliedAction = applyResult.action;
      const appliedReason = applyResult.reason || "";

      if (!fromEditor) {
        state.visualSourceKind = "omml";
        updateVisualSourceBadge("omml");
      }
      addToHistory(latex, displayMode);
      if (appliedAction === "replacePatched") {
        showStatus(
          "Đã thay thế công thức thành Word Equation (OMML) và giữ nguyên văn bản xung quanh.",
          "success"
        );
      } else if (appliedAction === "insertEnd" && appliedReason === "plainTextProtected") {
        showStatus(
          "Vùng chọn chỉ có chữ thường nên đã chèn Word Equation (OMML) vào cuối vùng chọn để không mất chữ.",
          "success"
        );
      } else {
        showStatus("Đã chèn/cập nhật công thức Word Equation (OMML) tại vị trí con trỏ.", "success");
      }
      return true;
    } catch (err) {
      showStatus("Lỗi cập nhật Word Equation: " + formatWordApiError(err), "error");
      return false;
    } finally {
      state.suppressSelectionCaptureUntil = Date.now() + 900;
      setBusy(false, false);
    }
  }

  /**
   * Cập nhật công thức vào vùng đang chọn trong Word dưới dạng chuỗi văn bản LaTeX ($...$).
   * Áp dụng kiểm tra selection.isEmpty + try/catch fallback và Surgical OOXML Replacement.
   */
  async function updateWordSelectionAsLatex(options) {
    if (!ensureWordAvailable() || state.isBusy) return false;

    const rawLatex =
      options && typeof options.latex === "string"
        ? options.latex
        : getEditorLatex();
    const latex = stripOuterDelimiters(rawLatex);
    if (!latex) {
      showStatus("Khung soạn công thức đang trống. Vui lòng nhập công thức trước khi cập nhật.", "warn");
      return false;
    }

    const wrappedLatex = "$" + latex + "$";

    setBusy(true, false);
    state.suppressSelectionCaptureUntil = Date.now() + 1200;
    try {
      const applyResult = await applySafeSelectionFormulaUpdate({
        targetPayload: {
          targetKind: "latex",
          latexText: wrappedLatex
        },
        directLatexText: wrappedLatex
      });
      const appliedAction = applyResult.action;
      const appliedReason = applyResult.reason || "";

      addToHistory(latex, false);
      if (appliedAction === "replacePatched") {
        showStatus(
          "Đã thay thế công thức thành chuỗi LaTeX ($...$) và giữ nguyên văn bản xung quanh.",
          "success"
        );
      } else if (appliedAction === "insertEnd" && appliedReason === "plainTextProtected") {
        showStatus(
          "Vùng chọn chỉ có chữ thường nên đã chèn chuỗi LaTeX ($...$) vào cuối vùng chọn để không mất chữ.",
          "success"
        );
      } else {
        showStatus("Đã chèn/cập nhật chuỗi LaTeX ($...$) tại vị trí con trỏ.", "success");
      }
      return true;
    } catch (err) {
      showStatus("Lỗi cập nhật LaTeX: " + formatWordApiError(err), "error");
      return false;
    } finally {
      state.suppressSelectionCaptureUntil = Date.now() + 900;
      setBusy(false, false);
    }
  }

  window.onWordSelectionChanged = onWordSelectionChanged;
  window.extractSingleFormulaFromSelectionOoxml = extractSingleFormulaFromSelectionOoxml;
  window.patchSelectionOoxmlSurgically = patchSelectionOoxmlSurgically;
  window.applySafeSelectionFormulaUpdate = applySafeSelectionFormulaUpdate;
  window.updateWordSelectionAsMathType = updateWordSelectionAsMathType;
  window.updateWordSelectionAsWordEquation = updateWordSelectionAsWordEquation;
  window.updateWordSelectionAsLatex = updateWordSelectionAsLatex;
  window.extendMathLiveMenuItems = extendMathLiveMenuItems;
  window.EDITOR_SYMBOL_GROUPS = EDITOR_SYMBOL_GROUPS;

  /* ------------------------------------------------------------------------
   * 11. KHỞI CHẠY OFFICE.ONREADY
   * ------------------------------------------------------------------------ */
  if (typeof window.Office !== "undefined" && typeof window.Office.onReady === "function") {
    window.Office.onReady((info) => {
      const isWord = info && info.host === window.Office.HostType.Word;
      initApp(isWord);
    });
  } else {
    document.addEventListener("DOMContentLoaded", () => initApp(false));
  }
})();


