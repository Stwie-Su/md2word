/*
 * math.js — 离线公式引擎（浏览器端）
 * 流程：LaTeX 文本 ->（容错修复）-> KaTeX 解析为 MathML -> 微软 MML2OMML.XSL 转为 Word 原生 OMML。
 * 依赖：
 *   - vendor/katex.min.js  （全局 katex）
 *   - vendor/mml2omml.xsl.js （全局 window.__MML2OMML_XSL__，离线内嵌；file:// 双击也能用）
 *   - js/latex-repair.js （全局 MD2LATEX，可缺省；缺省时退化为「不修复」）
 *   - vendor/xslt-processor.global.js （全局 XsltProcessor，**仅在浏览器没有原生 XSLTProcessor 时使用**）
 * 暴露：global.MD2MATH = { init, mathToOmml, solveTex, prewarm, mode, setRepair,
 *                          resetReport, getReport, isReady }
 *
 * ★ 兼容性说明（2026-12 实测）：Chrome 158 起 `XSLTProcessor` 已被移除（typeof 为
 *   undefined），Edge 158 仍在。原生 XSLT 不可用时改用 vendor 里的纯 JS XSLT 1.0 引擎
 *   跑同一份 MML2OMML.XSL，输出与原生路径一致。JS 引擎的转换是异步的，因此提供
 *   prewarm()：先把全文公式渲染好放进缓存，转换器仍可保持同步遍历 token。
 *
 * 容错链路（针对「AI 输出的公式已经坏了」的场景）：
 *   ① latex-repair 整体修复（转义、换行、环境名、括号、缺参数……）
 *   ② KaTeX 严格解析；报错就按报错信息定点修复，最多数轮
 *   ③ 仍不行则降级：让 KaTeX 把错误节点也渲染出来（保住能显示的部分）
 *   ④ 全程把「改了什么 / 丢了什么」记进报告，界面据此提示用户
 */
(function (global) {
  'use strict';

  let ready = false;
  let initPromise = null;
  let repairEnabled = true;
  let report = [];

  // 'native'：浏览器自带 XSLTProcessor；'js'：vendor 的 xslt-processor；'none'：都没有
  let mode = 'none';
  let nativeProc = null;
  let jsLib = null;
  let jsParser = null;
  let jsXslDoc = null;

  const cache = new Map();

  // 本脚本自身的地址，用来定位 vendor/ 下的兜底引擎（tests/ 等子目录里的页面也能找到）
  const SELF_SRC =
    typeof document !== 'undefined' && document.currentScript && document.currentScript.src
      ? document.currentScript.src
      : '';

  function jsEngineSrc() {
    if (SELF_SRC) {
      const replaced = SELF_SRC.replace(/js\/math\.js(\?.*)?$/, 'vendor/xslt-processor.global.js');
      if (replaced !== SELF_SRC) return replaced;
    }
    return 'vendor/xslt-processor.global.js';
  }

  function loadJsEngine() {
    return new Promise(function (resolve) {
      if (global.XsltProcessor) return resolve(true);
      if (typeof document === 'undefined') return resolve(false);
      const s = document.createElement('script');
      s.src = jsEngineSrc();
      s.onload = function () {
        resolve(!!global.XsltProcessor);
      };
      s.onerror = function () {
        resolve(false);
      };
      document.head.appendChild(s);
    });
  }

  function cacheKey(tex, display) {
    return (display ? 'D|' : 'I|') + tex;
  }

  function getEmbeddedXslt() {
    return global.window && global.window.__MML2OMML_XSL__
      ? global.window.__MML2OMML_XSL__
      : null;
  }

  function buildProcessor(xsltText) {
    const xsltDoc = new DOMParser().parseFromString(xsltText, 'application/xml');
    if (xsltDoc.querySelector('parsererror')) {
      throw new Error('MML2OMML.XSL 解析失败');
    }
    const proc = new XSLTProcessor();
    proc.importStylesheet(xsltDoc);
    return proc;
  }

  // 初始化公式引擎（异步）。成功 resolve，失败 reject。
  // 优先用浏览器原生 XSLTProcessor；没有（如 Chrome 158+）才按需加载 vendor 里的 JS 引擎。
  function init() {
    if (initPromise) return initPromise;
    initPromise = (async function () {
      const embedded = getEmbeddedXslt();
      let xsltText = embedded;
      if (!xsltText) {
        // 回退：通过 http 服务加载（离线双击 file:// 时应已内嵌，不会走到这里）
        const r = await fetch('vendor/mml2omml.xsl');
        if (!r.ok) throw new Error('HTTP ' + r.status);
        xsltText = await r.text();
      }
      if (typeof XSLTProcessor === 'function') {
        try {
          nativeProc = buildProcessor(xsltText);
          mode = 'native';
          ready = true;
          return;
        } catch (e) {
          /* 落到 JS 引擎 */
        }
      }
      const ok = await loadJsEngine();
      const lib = global.XsltProcessor;
      if (ok && lib && lib.XmlParser && lib.Xslt) {
        jsParser = new lib.XmlParser();
        jsXslDoc = jsParser.xmlParse(xsltText);
        adaptTree(jsXslDoc);
        jsLib = lib;
        mode = 'js';
        ready = true;
        return;
      }
      throw new Error('当前浏览器没有 XSLTProcessor，且内置 JS XSLT 引擎加载失败');
    })();
    return initPromise;
  }

  const MATHML_NS = 'http://www.w3.org/1998/Math/MathML';
  const MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

  // KaTeX 把 \ （控制空格，实为 U+00A0）等渲染成“纯空白 <mtext>”，微软 MML2OMML.XSL
  // 对它不产出任何节点，导致整条公式的 OMML 变空串，cleanOmml 取 documentElement 时
  // 抛 “not of type Node”；<mspace>（\quad/\qquad）则会被该 XSLT 整个丢弃。
  // 处理：① 任何纯空白 mtext 统一换成 U+2005（四点空格，XSLT 认、Word 有字形）；
  //       ② <mspace> 按 width 折算成 N 个 U+2005 的 mtext；负宽/无宽直接删掉。
  function normalizeWhitespaceMtext(mathEl) {
    const doc = mathEl.ownerDocument;
    const pick = (tag) => {
      const list = mathEl.getElementsByTagNameNS(MATHML_NS, tag);
      const arr = [];
      for (let i = 0; i < list.length; i++) arr.push(list[i]);
      return arr;
    };
    for (const el of pick('mtext')) {
      if (!/\S/.test(el.textContent || '')) el.textContent = '\u2005';
    }
    for (const sp of pick('mspace')) {
      const w = sp.getAttribute('width') || '';
      const em = /^([\d.]+)em$/.exec(w);
      const n = em ? Math.max(0, Math.min(8, Math.round(parseFloat(em[1]) / 0.25))) : 0;
      if (n <= 0) {
        sp.parentNode.removeChild(sp);
      } else {
        const mt = doc.createElementNS(MATHML_NS, 'mtext');
        mt.textContent = '\u2005'.repeat(n);
        sp.parentNode.replaceChild(mt, sp);
      }
    }
  }

  // 微软 XSLT 把 n-ary（∑/∫ 等）的操作数放在运算符之外（兄弟节点），并生成空的 <m:e/>；
  // Word 对空的操作数基座会渲染成占位方块 □。这里把紧随其后的操作数搬进 <m:e>，
  // 与 pandoc 的结构一致，从而消除占位框。逆序遍历以支持 ∑∑ 连续链。
  function restructureNary(doc) {
    const list = doc.getElementsByTagNameNS(MATH_NS, 'nary');
    const naries = [];
    for (let i = 0; i < list.length; i++) naries.push(list[i]);
    for (let i = naries.length - 1; i >= 0; i--) {
      const nary = naries[i];
      let e = null;
      for (let c = nary.firstChild; c; c = c.nextSibling) {
        if (c.nodeType === 1 && c.localName === 'e' && c.namespaceURI === MATH_NS) {
          e = c;
          break;
        }
      }
      const isEmpty = !e || !e.firstChild;
      if (!isEmpty) continue;
      let sib = nary.nextSibling;
      while (sib && sib.nodeType !== 1) sib = sib.nextSibling;
      if (!sib) continue; // 无操作数（罕见），保持原样
      if (!e) {
        e = doc.createElementNS(MATH_NS, 'm:e');
        nary.appendChild(e);
      }
      e.appendChild(sib); // 移动兄弟节点进入基座
    }
  }

  // KaTeX 的 \!（负细空格）以及 \max / \operatorname 等函数名，经 MathML 会在 OMML
  // 文本里留下 U+2063（INVISIBLE SEPARATOR）、U+2061（FUNCTION APPLICATION）这类
  // “不可见格式字符”。Word 的 Cambria Math 没有这些字形，会画成虚线豆腐块方框。
  // 序列化前统一剔掉（只删不可见控制符，保留 U+2009 细空格等正常空白）。
  const INVISIBLE_CHARS = /[\u200B-\u200F\u2060-\u2064\uFEFF]/g;
  function stripInvisibleChars(doc) {
    const list = doc.getElementsByTagNameNS(MATH_NS, 't');
    for (let i = 0; i < list.length; i++) {
      const node = list[i].firstChild;
      if (node && typeof node.nodeValue === 'string') {
        node.nodeValue = node.nodeValue.replace(INVISIBLE_CHARS, '');
      }
    }
  }

  // 仅 JS XSLT 引擎需要的补丁：xslt-processor 在「只有一行」的 mtable 上会把
  // <m:mcPr><m:count> 算成 1（原生 XSLT 算的是真实列数）。m:count 决定这一组列属性
  // 管几列，算错会让 Word 的矩阵/对齐排版走默认值，这里按实际列数改回来。
  function fixMatrixColumnCount(doc) {
    const mats = doc.getElementsByTagNameNS(MATH_NS, 'm');
    for (let i = 0; i < mats.length; i++) {
      const mat = mats[i];
      // 只看直接子节点：<m:mr> 的直接 <m:e> 才是列，嵌套结构里的 m:e 不能算
      const rows = directChildren(mat, 'mr');
      let max = 0;
      for (let r = 0; r < rows.length; r++) {
        const cells = directChildren(rows[r], 'e');
        if (cells.length > max) max = cells.length;
      }
      if (!max) continue;
      // <m:mcs> 在 <m:mPr> 里，不是 <m:m> 的直接子节点
      const mPr = directChildren(mat, 'mPr');
      if (mPr.length !== 1) continue;
      const mcs = directChildren(mPr[0], 'mcs');
      if (mcs.length !== 1) continue;
      const mcList = directChildren(mcs[0], 'mc');
      if (mcList.length !== 1) continue; // 多组列属性时不猜
      const mcPr = directChildren(mcList[0], 'mcPr');
      if (mcPr.length !== 1) continue;
      const counts = directChildren(mcPr[0], 'count');
      if (counts.length !== 1) continue;
      const cur = parseInt(
        counts[0].getAttributeNS(MATH_NS, 'val') || counts[0].getAttribute('m:val') || '0',
        10
      );
      if (cur === max) continue;
      counts[0].setAttributeNS(MATH_NS, 'm:val', String(max));
    }
  }

  function directChildren(el, localName) {
    const out = [];
    for (let c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 1 && c.namespaceURI === MATH_NS && c.localName === localName) out.push(c);
    }
    return out;
  }

  function cleanOmml(omml, fixCount) {
    const doc = new DOMParser().parseFromString(String(omml), 'application/xml');
    if (!doc.documentElement) {
      throw new Error('OMML 生成失败（XSLT 输出为空，公式可能含不受支持的构造）');
    }
    if (fixCount) fixMatrixColumnCount(doc);
    restructureNary(doc);
    stripInvisibleChars(doc);
    return new XMLSerializer().serializeToString(doc.documentElement);
  }

  function katexToMathmlElement(tex, display, throwOnError) {
    const katex = global.katex;
    if (!katex) throw new Error('KaTeX 未加载');
    const html = katex.renderToString(tex, {
      output: 'mathml',
      strict: false,
      throwOnError: !!throwOnError,
      displayMode: !!display,
    });
    const div = document.createElement('div');
    div.innerHTML = html;
    const mathEl = div.querySelector('math');
    if (!mathEl) throw new Error('KaTeX 未产出 <math> 元素');
    normalizeWhitespaceMtext(mathEl);
    return mathEl;
  }

  // ★ 原生 XSLTProcessor 必须在「XML 文档」里跑：KaTeX 的 MathML 是塞进 HTML 文档的
  //   （div.innerHTML），直接在 HTML 上下文里转换时，只要 <mtext> 里含空格（KaTeX 把
  //   \text{a b} 的空格写成 &nbsp;），transformToFragment 就会返回 null，整条公式降级成文本。
  //   先序列化再按 XML 重新解析即可规避，输出与原来逐字节一致（Edge 158 实测）。
  function transformNative(mathEl) {
    const xml = new XMLSerializer().serializeToString(mathEl);
    const xmlDoc = new DOMParser().parseFromString(xml, 'application/xml');
    const root = xmlDoc.documentElement;
    if (!root || xmlDoc.querySelector('parsererror')) {
      throw new Error('MathML 序列化失败');
    }
    const frag = nativeProc.transformToFragment(root, document);
    if (!frag) throw new Error('XSLT 未产出结果（公式含不受支持的构造）');
    return new XMLSerializer().serializeToString(frag);
  }

  // xslt-processor 5.x 的 adaptXNode 只给「当前节点」补 _getTextContent / textContent，
  // 父节点递归取子节点文本时会调用 child._getTextContent，而子节点没被适配过，
  // 于是遇到带下标的标识符（<msub> 等）就抛 “Cannot read properties of undefined (reading 'call')”。
  // 这里在转换前把整棵树的适配补齐（语义与库内实现一致），绕开这个 bug。
  function adaptTree(node) {
    if (!node || typeof node !== 'object') return;
    if (node.nodeType === 1) {
      if (typeof node._getTextContent !== 'function') {
        node._getTextContent = function () {
          if (this.nodeType === 3 || this.nodeType === 2 || this.nodeType === 7 || this.nodeType === 8) {
            return this.nodeValue || '';
          }
          if (!this.childNodes) return '';
          let text = '';
          for (const child of this.childNodes) {
            if (child.nodeType === 3) {
              text += child.nodeValue || '';
            } else if (child.nodeType === 1) {
              text +=
                typeof child._getTextContent === 'function'
                  ? child._getTextContent()
                  : child.textContent || '';
            }
          }
          return text;
        };
      }
      if (!('textContent' in node)) {
        Object.defineProperty(node, 'textContent', {
          get() {
            return this._getTextContent();
          },
          enumerable: true,
          configurable: true,
        });
      }
      if (!('attributes' in node)) {
        Object.defineProperty(node, 'attributes', {
          get() {
            return this.childNodes ? this.childNodes.filter((n) => n.nodeType === 2) : [];
          },
          enumerable: true,
          configurable: true,
        });
      }
      if (typeof node.getAttribute !== 'function') {
        node.getAttribute = function (name) {
          return this.getAttributeValue ? this.getAttributeValue(name) : null;
        };
      }
    }
    const kids = node.childNodes;
    if (kids) {
      for (let i = 0; i < kids.length; i++) adaptTree(kids[i]);
    }
  }

  async function transformJs(mathEl) {
    const xmlStr = new XMLSerializer().serializeToString(mathEl);
    const xmlDoc = jsParser.xmlParse(xmlStr);
    adaptTree(xmlDoc);
    const out = await new jsLib.Xslt().xsltProcess(xmlDoc, jsXslDoc);
    return typeof out === 'string' ? out : new XMLSerializer().serializeToString(out);
  }

  function wrapDisplay(omml, display) {
    if (display && !/<m:oMathPara[ >]/.test(omml)) {
      return '<m:oMathPara>' + omml + '</m:oMathPara>';
    }
    return omml;
  }

  // ---------- 容错：修复 + 按报错迭代 ----------

  /**
   * 把（可能已经损坏的）LaTeX 变成 KaTeX 能严格解析的 LaTeX。
   * @returns {{tex:string, display:boolean, issues:Array, ok:boolean, error:?string}}
   */
  function solveTex(tex, display) {
    const R = global.MD2LATEX;
    const issues = [];
    let cur = String(tex == null ? '' : tex).trim();
    let disp = !!display;
    let error = null;
    let flipped = false;

    if (repairEnabled && R && typeof R.repairLatex === 'function') {
      const r = R.repairLatex(cur, { display: disp });
      cur = r.tex;
      for (let i = 0; i < r.issues.length; i++) issues.push(r.issues[i]);
    }

    for (let round = 0; round < 12; round++) {
      try {
        katexToMathmlElement(cur, disp, true); // 严格模式：只为验证能否解析
        return { tex: cur, display: disp, issues: issues, ok: true, error: null };
      } catch (e) {
        error = e;
        const msg = String((e && e.message) || e);
        // 有些构造（\tag、\displaystyle、\limits）只在 display 模式合法
        if (!flipped && /display mode/i.test(msg)) {
          disp = !disp;
          flipped = true;
          continue;
        }
        if (repairEnabled && R && typeof R.fixFromKatexError === 'function') {
          const fix = R.fixFromKatexError(cur, msg, { display: disp });
          if (fix && fix.tex !== cur) {
            cur = fix.tex;
            for (let i = 0; i < fix.issues.length; i++) issues.push(fix.issues[i]);
            continue;
          }
        }
        break;
      }
    }
    return {
      tex: cur,
      display: disp,
      issues: issues,
      ok: false,
      error: error ? String(error.message || error) : '公式无法解析',
    };
  }

  function record(entry) {
    entry.index = report.length + 1;
    report.push(entry);
  }

  function makeEntry(original, solved, omml, degraded, error) {
    let lossy = false;
    for (let i = 0; i < solved.issues.length; i++) {
      if (solved.issues[i].severity === 'loss') {
        lossy = true;
        break;
      }
    }
    return {
      original: original,
      final: solved.tex,
      display: solved.display,
      issues: solved.issues,
      changed: solved.tex !== original,
      lossy: lossy,
      degraded: degraded || !solved.ok,
      ok: !!omml,
      error: omml ? (solved.ok ? null : solved.error) : String((error && error.message) || error || '转换失败'),
      omml: omml,
      solved: solved, // 缓存里要留一份，报告才能显示「修复前 / 修复后」
    };
  }

  // 计算一条公式的 OMML（异步，两种 XSLT 引擎通用）
  async function compute(tex, display) {
    const original = String(tex == null ? '' : tex).trim();
    const solved = solveTex(original, display);
    let omml = null;
    let err = null;
    let degraded = false;
    try {
      const mathEl = katexToMathmlElement(solved.tex, solved.display, true);
      const raw = mode === 'native' ? transformNative(mathEl) : await transformJs(mathEl);
      omml = wrapDisplay(cleanOmml(raw, mode === 'js'), solved.display);
    } catch (e) {
      err = e;
      degraded = true;
      // 降级：允许 KaTeX 把错误节点渲染出来，保住能显示的那部分
      try {
        const mathEl = katexToMathmlElement(solved.tex, solved.display, false);
        const raw = mode === 'native' ? transformNative(mathEl) : await transformJs(mathEl);
        omml = wrapDisplay(cleanOmml(raw, mode === 'js'), solved.display);
      } catch (e2) {
        err = e2;
        omml = null;
      }
    }
    return makeEntry(original, solved, omml, degraded, err);
  }

  // 仅原生 XSLT 可用的同步路径（prewarm 之外的兜底）
  function computeSync(tex, display) {
    const original = String(tex == null ? '' : tex).trim();
    const solved = solveTex(original, display);
    let omml = null;
    let err = null;
    let degraded = false;
    try {
      const mathEl = katexToMathmlElement(solved.tex, solved.display, true);
      omml = wrapDisplay(cleanOmml(transformNative(mathEl)), solved.display);
    } catch (e) {
      err = e;
      degraded = true;
      try {
        const mathEl = katexToMathmlElement(solved.tex, solved.display, false);
        omml = wrapDisplay(cleanOmml(transformNative(mathEl)), solved.display);
      } catch (e2) {
        err = e2;
        omml = null;
      }
    }
    return makeEntry(original, solved, omml, degraded, err);
  }

  /**
   * 预渲染一批公式（JS XSLT 引擎是异步的，转换器本体保持同步）。
   * @param {Array<{tex:string, display:boolean}>} items
   */
  async function prewarm(items) {
    if (!ready || !items || !items.length) return;
    if (cache.size > 800) cache.clear();
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const tex = String(it.tex == null ? '' : it.tex).trim();
      const key = cacheKey(tex, !!it.display);
      if (cache.has(key)) continue;
      cache.set(key, await compute(tex, !!it.display)); // 顺序执行，避免解析器并发问题
    }
  }

  /**
   * LaTeX -> OMML
   * @param {string} tex  LaTeX 源码（不含定界符 $ $ / \( \)）
   * @param {boolean} display 是否行间公式（true 包 oMathPara，false 行内 m:oMath）
   * @returns {string} OMML XML 片段
   */
  function mathToOmml(tex, display) {
    const original = String(tex == null ? '' : tex).trim();
    const key = cacheKey(original, !!display);
    let entry = cache.get(key);
    if (!entry) {
      if (mode === 'native') {
        entry = computeSync(original, !!display);
        cache.set(key, entry);
      } else {
        throw new Error('公式引擎为异步模式，转换前需先调用 MD2MATH.prewarm()');
      }
    }
    const rec = makeEntry(original, entry.solved || { tex: original, display: !!display, issues: [], ok: true, error: null }, entry.omml, entry.degraded, entry.error);
    delete rec.omml; // 报告里不带 OMML 本体，省内存
    delete rec.solved;
    record(rec);
    if (!entry.omml) throw new Error(entry.error || '公式转换失败: ' + original);
    return entry.omml;
  }

  const API = {
    init: init,
    mathToOmml: mathToOmml,
    solveTex: solveTex,
    prewarm: prewarm,
    cleanOmml: cleanOmml,
    mode: function () {
      return mode;
    },
    setRepair: function (on) {
      on = !!on;
      // 只有真的变了才清缓存：convertToDocxAsync 是「先 prewarm 再 convert」，
      // convert 里再调一次 setRepair，若无条件清缓存会把刚预渲染好的公式全清掉。
      if (on !== repairEnabled) {
        repairEnabled = on;
        cache.clear();
      }
    },
    isRepairOn: function () {
      return repairEnabled;
    },
    resetReport: function () {
      report = [];
    },
    getReport: function () {
      return report.slice();
    },
    isReady: function () {
      return ready;
    },
  };
  global.MD2MATH = API;
})(typeof self !== 'undefined' ? self : this);
