/*
 * latex-repair.js — 大模型输出 LaTeX 的「容错修复层」
 *
 * 背景：让 AI 直接吐 Markdown 再转 Word 时，公式经常在到达转换器之前就已经被
 * 弄坏了（聊天前端 / 复制链路 / 模型自身把花括号当模板占位符吃掉等）。典型症状：
 *
 *   \begin{aligned}        ->  \begin\            （花括号连同内容一起消失）
 *   \overline{n}\cdot     ->  \overline\cdot
 *   T_{f}                 ->  T\_                （下标丢失，且 _ 被 Markdown 转义）
 *   a\\b                  ->  a\                 （换行符 \\ 塌成单个 \）
 *   \begin{equation}      ->  KaTeX 不支持的环境
 *   \label{x}\notag       ->  KaTeX 不支持的命令
 *
 * 内容一旦丢失就找不回来，本模块的目标是：
 *   1) 能确定性还原的尽量还原（转义、换行、环境名、括号配对、命令别名）；
 *   2) 找不回来的**不猜**，用可见占位符 \square 标出，并记为 loss 级问题，
 *      让界面把「这条公式缺了什么」明确告诉用户，而不是静默产出错误公式；
 *   3) 绝不让坏公式把整篇文档带崩（math.js 侧还有报错驱动的迭代修复与降级）。
 *
 * 纯字符串实现，不依赖 DOM / KaTeX，浏览器与 Node 通用。
 * 暴露：global.MD2LATEX = { repairLatex, fixFromKatexError, looksLikeMath, isLikelyDamaged }
 */
(function (root, factory) {
  var api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.MD2LATEX = api;
})(typeof self !== 'undefined' ? self : typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  // ---------- 基础扫描工具 ----------

  function skipSpaces(s, i) {
    while (i < s.length && (s[i] === ' ' || s[i] === '\t' || s[i] === '\n')) i++;
    return i;
  }

  // s[i] 必须是 '\'。返回 { name(含反斜杠), end, letters }
  function scanCommand(s, i) {
    var j = i + 1;
    if (j < s.length && /[a-zA-Z]/.test(s[j])) {
      while (j < s.length && /[a-zA-Z]/.test(s[j])) j++;
      return { name: s.slice(i, j), end: j, letters: true };
    }
    var e = Math.min(i + 2, s.length);
    return { name: s.slice(i, e), end: e, letters: false };
  }

  // s[i] === '{' 时返回配对 '}' 的下标，找不到返回 -1
  function matchBrace(s, i) {
    var depth = 0;
    for (var k = i; k < s.length; k++) {
      var c = s[k];
      if (c === '\\') {
        k++;
        continue;
      }
      if (c === '{') depth++;
      else if (c === '}') {
        depth--;
        if (depth === 0) return k;
      }
    }
    return -1;
  }

  // 位置 i 处作为「参数」的东西是什么
  //   group: {…}   char: 单个字母数字/转义字符   cmd: \alpha 这样的命令
  //   break: \\    punct: 标点/运算符    none: 到头了
  function argKind(s, i) {
    if (i >= s.length) return 'none';
    var c = s[i];
    if (c === '{') return 'group';
    if (c === '\\') {
      if (s[i + 1] === '\\') return 'break';
      if (i + 1 < s.length && /[a-zA-Z]/.test(s[i + 1])) return 'cmd';
      return 'char'; // \{ \} \, 之类
    }
    if (/[A-Za-z0-9]/.test(c)) return 'char';
    return 'punct';
  }

  function argEnd(s, i, kind) {
    if (kind === 'group') {
      var e = matchBrace(s, i);
      return e < 0 ? s.length : e + 1;
    }
    if (kind === 'cmd') return scanCommand(s, i).end;
    if (kind === 'char') {
      if (s[i] === '\\') return Math.min(i + 2, s.length);
      return i + 1;
    }
    return i;
  }

  // 文本模式（\text{...} 等）内部不做下标/转义类修复，避免把正常文本改坏
  var TEXT_CMDS = {
    text: 1, textbf: 1, textit: 1, textrm: 1, textsf: 1, texttt: 1,
    textnormal: 1, textsc: 1, textup: 1, textsl: 1, mbox: 1, hbox: 1,
    fbox: 1, emph: 1
  };

  function textMask(s) {
    var mask = new Array(s.length);
    for (var z = 0; z < mask.length; z++) mask[z] = false;
    var i = 0;
    while (i < s.length) {
      if (s[i] !== '\\') {
        i++;
        continue;
      }
      var t = scanCommand(s, i);
      if (t.letters && TEXT_CMDS[t.name.slice(1)]) {
        var k = skipSpaces(s, t.end);
        if (s[k] === '{') {
          var e = matchBrace(s, k);
          var last = e < 0 ? s.length - 1 : e;
          for (var p = k; p <= last && p < s.length; p++) mask[p] = true;
          i = e < 0 ? s.length : e + 1;
          continue;
        }
      }
      i = t.end;
    }
    return mask;
  }

  function issue(issues, code, severity, msg) {
    issues.push({ code: code, severity: severity, msg: msg });
  }

  // ---------- 1. 字符归一化 ----------

  var UNICODE_MAP = {
    '\uFF08': '(', '\uFF09': ')', '\uFF0C': ',', '\uFF1B': ';', '\uFF1A': ':',
    '\uFF0B': '+', '\uFF0D': '-', '\uFF1D': '=', '\uFF08': '(',
    '\u2212': '-', '\u2013': '-', '\u2014': '-', '\u2010': '-', '\u2011': '-',
    '\u00D7': '\\times ', '\u00F7': '\\div ', '\u00B7': '\\cdot ',
    '\u201C': '"', '\u201D': '"', '\u2018': "'", '\u2019': "'",
    '\u3000': ' ', '\u00A0': ' ', '\u2005': ' ', '\u2009': ' ', '\u2002': ' ',
    '\u2003': ' ', '\uFEFF': '', '\u200B': '', '\u200C': '', '\u200D': ''
  };

  function passNormalize(s, issues) {
    var out = '';
    var n = 0;
    for (var i = 0; i < s.length; i++) {
      var c = s[i];
      if (c === '\r') {
        out += '\n';
        if (s[i + 1] === '\n') i++;
        continue;
      }
      if (Object.prototype.hasOwnProperty.call(UNICODE_MAP, c)) {
        out += UNICODE_MAP[c];
        n++;
        continue;
      }
      out += c;
    }
    // 公式内部不该再出现 $$（转换器已剥掉外层定界符）
    var before = out;
    out = out.replace(/(^|[^\\])\$\$/g, '$1');
    if (out !== before) n++;
    if (n) issue(issues, 'UNICODE_FIX', 'fix', '把 ' + n + ' 处全角标点 / 特殊字符换成了 LaTeX 写法');
    return out;
  }

  // ---------- 2. Markdown 转义还原 ----------

  function passUnescape(s, issues) {
    var mask = textMask(s);
    var out = '';
    var i = 0;
    var n = 0;
    while (i < s.length) {
      var c = s[i];
      if (c === '\\') {
        if (s[i + 1] === '\\') {
          out += '\\\\';
          i += 2;
          continue;
        }
        if (s[i + 1] === '_' && !mask[i + 1]) {
          out += '_';
          i += 2;
          n++;
          continue;
        }
        out += c;
        i++;
        continue;
      }
      out += c;
      i++;
    }
    if (n) issue(issues, 'UNESCAPE_UNDERSCORE', 'fix', '把 ' + n + ' 处 \\_ 还原成下标 _（Markdown 转义）');
    return { text: out, count: n };
  }

  // ---------- 3. 环境修复 ----------

  // KaTeX 支持的环境
  var ENV_OK = {
    aligned: 1, gathered: 1, cases: 1, dcases: 1, rcases: 1, drcases: 1,
    matrix: 1, pmatrix: 1, bmatrix: 1, Bmatrix: 1, vmatrix: 1, Vmatrix: 1,
    smallmatrix: 1, subarray: 1, array: 1, alignedat: 1, CD: 1, darray: 1
  };
  // 不支持的环境 → 映射；null 表示直接去掉外壳只留内容
  var ENV_MAP = {
    align: 'aligned', 'align*': 'aligned', alignat: 'aligned', 'alignat*': 'aligned',
    eqnarray: 'aligned', 'eqnarray*': 'aligned', flalign: 'aligned', 'flalign*': 'aligned',
    split: 'aligned', gather: 'gathered', 'gather*': 'gathered',
    equation: null, 'equation*': null, multline: null, 'multline*': null,
    displaymath: null, math: null, eqnarraystar: null
  };

  function guessEnv(body) {
    if (body.indexOf('&') >= 0) return 'aligned';
    if (/\\\\/.test(body)) return 'gathered';
    return 'aligned';
  }

  function passEnv(s, issues) {
    // 收集 \begin / \end 记号
    var toks = [];
    var i = 0;
    while (i < s.length) {
      if (s[i] !== '\\') {
        i++;
        continue;
      }
      var t = scanCommand(s, i);
      if (t.letters && (t.name === '\\begin' || t.name === '\\end')) {
        var k = skipSpaces(s, t.end);
        var name = null;
        var end = t.end;
        if (s[k] === '{') {
          var e = matchBrace(s, k);
          if (e > 0) {
            name = s.slice(k + 1, e).trim();
            end = e + 1;
          }
        }
        toks.push({ type: t.name === '\\begin' ? 'begin' : 'end', start: i, end: end, name: name });
        i = end;
        continue;
      }
      i = t.end;
    }
    if (!toks.length) return { text: s, changed: false };

    // 配对：栈式匹配，裸 \begin / \end 用上下文猜环境名。
    // 注意：遍历期间绝不能改 toks（往头部插元素会让下标错位、反复处理同一个 \end 死循环），
    // 缺 \begin 的情况统一记在 prepend 里，重写时再补。
    var stack = [];
    var changed = false;
    var prepend = null;
    for (var ti = 0; ti < toks.length; ti++) {
      var tk = toks[ti];
      if (tk.type === 'begin') {
        stack.push(tk);
      } else {
        var open = stack.pop();
        if (!open) {
          // 有 \end 没有 \begin：整条公式前面补一个 \begin
          if (!prepend) prepend = { name: guessEnv(s.slice(0, tk.start)) };
          open = { name: prepend.name, virtual: true };
          changed = true;
        }
        if (!open.name) {
          open.name = guessEnv(s.slice(open.end, tk.start));
          open.bare = true;
          changed = true;
        }
        if (!tk.name) {
          tk.name = open.name;
          tk.bare = true;
          changed = true;
        } else if (tk.name !== open.name) {
          tk.name = open.name; // 名字对不上时以 \begin 为准
          changed = true;
        }
      }
    }
    while (stack.length) {
      var left = stack.pop();
      if (!left.name) {
        left.name = guessEnv(s.slice(left.end));
        left.bare = true;
      }
      toks.push({ type: 'end', start: s.length, end: s.length, name: left.name, append: true });
      changed = true;
    }

    // 重写
    var out = prepend ? '\\begin{' + prepend.name + '}' : '';
    if (prepend) {
      issue(
        issues,
        'ENV_GUESSED',
        'loss',
        '只有 \\end 没有 \\begin，已在开头补 \\begin{' + prepend.name + '}（原环境名已丢失）'
      );
    }
    var pos = 0;
    for (var j = 0; j < toks.length; j++) {
      var tk2 = toks[j];
      out += s.slice(pos, tk2.start);
      var nm = tk2.name;
      var mapped = Object.prototype.hasOwnProperty.call(ENV_MAP, nm) ? ENV_MAP[nm] : nm;
      var spec = '';
      if (nm === 'array') {
        // array 需要列格式说明，丢了就退化成 aligned
        var after = skipSpaces(s, tk2.end);
        if (tk2.type === 'begin' && s[after] === '{') {
          var se = matchBrace(s, after);
          if (se > 0) spec = s.slice(after, se + 1);
          tk2.end = se + 1;
        } else if (tk2.type === 'begin') {
          mapped = 'aligned';
        }
      }
      if (mapped === undefined) mapped = nm;
      if (mapped === null) {
        // 去掉外壳
        pos = tk2.end;
        changed = true;
        issue(issues, 'ENV_STRIPPED', 'fix', '去掉 KaTeX 不支持的环境 \\begin{' + nm + '}');
        continue;
      }
      if (mapped !== nm) {
        changed = true;
        issue(issues, 'ENV_MAPPED', 'fix', '环境 ' + nm + ' 改为 KaTeX 支持的 ' + mapped);
      }
      if (tk2.bare) {
        changed = true;
        issue(
          issues,
          'ENV_GUESSED',
          'loss',
          '\\' + tk2.type + ' 后面丢了 {环境名}，按内容猜成 {' + mapped + '}（原环境名已丢失）'
        );
      }
      out += '\\' + tk2.type + '{' + mapped + '}' + spec;
      pos = tk2.end;
    }
    out += s.slice(pos);
    return { text: out, changed: changed };
  }

  // ---------- 4. 换行符修复（\\ 塌成 \） ----------

  function passLineBreak(s, issues) {
    var n = 0;
    var out = s.replace(/([^\\]|^)\\([ \t]*)(?=\n|$)/g, function (m, pre, sp) {
      n++;
      return pre + '\\\\' + sp;
    });
    if (n) issue(issues, 'LINEBREAK_FIX', 'fix', '把 ' + n + ' 处行尾孤立的 \\ 还原成换行 \\\\');
    return { text: out, changed: n > 0 };
  }

  function passStripBreaksNearEnv(s) {
    var before = s;
    s = s.replace(/(\\begin\{[^}]*\})[ \t]*\\\\[ \t]*/g, '$1');
    s = s.replace(/\\\\[ \t]*(\\end\{[^}]*\})/g, '$1');
    s = s.replace(/^[ \t]*\\\\[ \t]*/, ''); // 公式开头的空换行（损坏残留）直接去掉
    s = s.replace(/\\\\[ \t]*$/, '');
    return s;
  }

  // ---------- 5. 命令别名 / 剔除 ----------

  var CMD_ALIAS = {
    '\\mbox': '\\text', '\\hbox': '\\text', '\\bm': '\\mathbf', '\\degree': '^\\circ',
    '\\coloneqq': ':=', '\\newline': '\\\\', '\\cr': '\\\\', '\\linebreak': '\\\\',
    '\\hspace*': '\\hspace', '\\leqslant': '\\leq', '\\geqslant': '\\geq'
  };
  // 需要连同参数一起删掉的命令（KaTeX 不支持，保留会让整条公式报错）
  var CMD_DROP = {
    label: 1, ref: 1, eqref: 1, cite: 1, index: 1, vspace: 1, setlength: 2, sideset: 2,
    notag: 0, nonumber: 0, allowbreak: 0, nobreak: 0, displaybreak: 0, protect: 0,
    arraystretch: 0, small: 0, large: 0, Large: 0, LARGE: 0, huge: 0, Huge: 0,
    normalsize: 0, smallsize: 0, scriptsize: 0, footnotesize: 0, tiny: 0,
    rm: 0, bf: 0, it: 0, cal: 0, tt: 0, sf: 0, sl: 0, sc: 0, em: 0
  };

  function replaceCommand(s, name, repl) {
    var out = '';
    var i = 0;
    var count = 0;
    while (i < s.length) {
      if (s[i] !== '\\') {
        out += s[i];
        i++;
        continue;
      }
      var t = scanCommand(s, i);
      if (t.name === name) {
        out += repl;
        count++;
      } else {
        out += s.slice(i, t.end);
      }
      i = t.end;
    }
    return { text: out, count: count };
  }

  // 删除命令（连同它后面跟着的参数组）
  function dropCommand(s, name) {
    var out = '';
    var i = 0;
    var count = 0;
    while (i < s.length) {
      if (s[i] !== '\\') {
        out += s[i];
        i++;
        continue;
      }
      var t = scanCommand(s, i);
      var bare = t.name.slice(1);
      if (t.name === name && t.letters) {
        var p = t.end;
        var n = Object.prototype.hasOwnProperty.call(CMD_DROP, bare) ? CMD_DROP[bare] : 0;
        for (var a = 0; a < n; a++) {
          var j = skipSpaces(s, p);
          if (s[j] === '{') {
            var e = matchBrace(s, j);
            p = e < 0 ? s.length : e + 1;
          }
        }
        i = p;
        count++;
        continue;
      }
      out += s.slice(i, t.end);
      i = t.end;
    }
    return { text: out, count: count };
  }

  function passCmdMap(s, issues) {
    var changed = false;
    var k;
    for (k in CMD_ALIAS) {
      if (!Object.prototype.hasOwnProperty.call(CMD_ALIAS, k)) continue;
      var r = replaceCommand(s, k, CMD_ALIAS[k]);
      if (r.count) {
        s = r.text;
        changed = true;
        issue(issues, 'CMD_MAPPED', 'fix', k + ' 改为 ' + CMD_ALIAS[k] + '（' + r.count + ' 处）');
      }
    }
    // 删除类：连同后面的参数组一起删
    var out = '';
    var i = 0;
    while (i < s.length) {
      if (s[i] !== '\\') {
        out += s[i];
        i++;
        continue;
      }
      var t = scanCommand(s, i);
      var bare = t.name.slice(1);
      if (t.letters && Object.prototype.hasOwnProperty.call(CMD_DROP, bare)) {
        var p = t.end;
        for (var a = 0; a < CMD_DROP[bare]; a++) {
          var j = skipSpaces(s, p);
          if (s[j] === '{') {
            var e = matchBrace(s, j);
            p = e < 0 ? s.length : e + 1;
          }
        }
        i = p;
        changed = true;
        issue(issues, 'CMD_DROPPED', 'fix', '去掉 KaTeX 不支持的命令 \\' + bare);
        continue;
      }
      out += s.slice(i, t.end);
      i = t.end;
    }
    return { text: out, changed: changed };
  }

  // ---------- 6. 悬空上下标 ----------

  function passScripts(s, aggressive, issues) {
    var mask = textMask(s);
    var out = '';
    var i = 0;
    var n = 0;
    var samples = [];
    while (i < s.length) {
      var c = s[i];
      if (c === '\\') {
        var t = scanCommand(s, i);
        out += s.slice(i, t.end);
        i = t.end;
        continue;
      }
      if ((c === '_' || c === '^') && !mask[i]) {
        var j = skipSpaces(s, i + 1);
        var kind = argKind(s, j);
        var ok = kind === 'group' || kind === 'char' || (kind === 'cmd' && !aggressive);
        if (!ok) {
          out += c + '{}';
          n++;
          if (samples.length < 3) samples.push(s.slice(Math.max(0, i - 10), Math.min(s.length, i + 6)));
          i++;
          continue;
        }
      }
      out += c;
      i++;
    }
    if (n) {
      issue(
        issues,
        'DANGLING_SCRIPT',
        'loss',
        n + ' 处上下标后面没有内容（下标/上标本身已丢失），已补空占位：' + samples.join(' … ')
      );
    }
    return { text: out, changed: n > 0 };
  }

  // ---------- 7. 缺参数的命令 ----------

  var ARG = {
    frac: 2, dfrac: 2, tfrac: 2, cfrac: 2, binom: 2, dbinom: 2, tbinom: 2,
    stackrel: 2, overset: 2, underset: 2,
    overline: 1, underline: 1, widehat: 1, widetilde: 1, hat: 1, tilde: 1, bar: 1,
    vec: 1, dot: 1, ddot: 1, check: 1, breve: 1, acute: 1, grave: 1, mathring: 1,
    boxed: 1, overbrace: 1, underbrace: 1, sqrt: 1,
    text: 1, textbf: 1, textit: 1, textrm: 1, textsf: 1, texttt: 1, textnormal: 1,
    mbox: 1, hbox: 1,
    mathrm: 1, mathbf: 1, mathit: 1, mathcal: 1, mathbb: 1, mathfrak: 1, mathscr: 1,
    mathsf: 1, mathtt: 1, operatorname: 1, substack: 1, boldsymbol: 1, pmb: 1,
    cancel: 1, bcancel: 1, xcancel: 1, phantom: 1, hphantom: 1, vphantom: 1
  };
  var TEXT_FAMILY = {
    text: 1, textbf: 1, textit: 1, textrm: 1, textsf: 1, texttt: 1, textnormal: 1,
    mbox: 1, hbox: 1
  };
  // 这些命令（重音 / 字体 / 文本类）的参数永远是「一个短符号」，正常写法一定带花括号；
  // 后面直接跟别的命令几乎必然是花括号连内容一起丢了 —— 即使 KaTeX 不报错也要判为缺参数。
  // （\frac\partial{\partial x} 这类写法合法，不能一刀切，所以只对这一组严格。）
  var STRICT_ARG = {
    overline: 1, underline: 1, widehat: 1, widetilde: 1, hat: 1, tilde: 1, bar: 1,
    vec: 1, dot: 1, ddot: 1, check: 1, breve: 1, acute: 1, grave: 1, mathring: 1,
    boxed: 1, overbrace: 1, underbrace: 1,
    mathrm: 1, mathbf: 1, mathit: 1, mathcal: 1, mathbb: 1, mathfrak: 1, mathscr: 1,
    mathsf: 1, mathtt: 1, text: 1, textbf: 1, textit: 1, textrm: 1, textsf: 1,
    texttt: 1, textnormal: 1, mbox: 1, hbox: 1
  };

  function findMissingArgs(s, aggressive) {
    var inserts = [];
    var i = 0;
    while (i < s.length) {
      if (s[i] !== '\\') {
        i++;
        continue;
      }
      var t = scanCommand(s, i);
      var bare = t.name.slice(1);
      var arity = ARG[bare];
      if (arity) {
        var strict = aggressive || !!STRICT_ARG[bare];
        var p = t.end;
        if (bare === 'operatorname' && s[p] === '*') p++;
        if (bare === 'sqrt') {
          var q = skipSpaces(s, p);
          if (s[q] === '[') {
            var e = s.indexOf(']', q);
            if (e > 0) p = e + 1;
          }
        }
        for (var k = 0; k < arity; k++) {
          var j = skipSpaces(s, p);
          var kind = argKind(s, j);
          var ok = kind === 'group' || kind === 'char' || (kind === 'cmd' && !strict);
          if (!ok) {
            inserts.push({
              pos: j,
              text: TEXT_FAMILY[bare] ? '{}' : '{\\square}',
              cmd: bare
            });
            break;
          }
          p = argEnd(s, j, kind);
        }
      }
      i = t.end;
    }
    return inserts;
  }

  function applyInserts(s, inserts) {
    var arr = inserts.slice().sort(function (a, b) {
      return b.pos - a.pos;
    });
    for (var i = 0; i < arr.length; i++) {
      var it = arr[i];
      s = s.slice(0, it.pos) + it.text + s.slice(it.pos);
    }
    return s;
  }

  // ---------- 8. 花括号配平 ----------

  function passBraces(s, issues) {
    var depth = 0;
    var surplus = [];
    for (var i = 0; i < s.length; i++) {
      var c = s[i];
      if (c === '\\') {
        i++;
        continue;
      }
      if (c === '{') depth++;
      else if (c === '}') {
        depth--;
        if (depth < 0) {
          surplus.push(i);
          depth = 0;
        }
      }
    }
    var changed = false;
    if (surplus.length) {
      for (var k = surplus.length - 1; k >= 0; k--) {
        s = s.slice(0, surplus[k]) + s.slice(surplus[k] + 1);
        changed = true;
      }
      issue(issues, 'BRACE_DROPPED', 'fix', '删掉 ' + surplus.length + ' 个多余的 }');
    }
    if (depth > 0) {
      // 缺右括号：补在最后一个 \end{...} 之前，否则补在末尾
      var m = /\\end\{[^}]*\}\s*$/.exec(s);
      var closers = new Array(depth + 1).join('}');
      if (m) s = s.slice(0, m.index) + closers + s.slice(m.index);
      else s += closers;
      changed = true;
      issue(issues, 'BRACE_CLOSED', 'loss', '缺 ' + depth + ' 个右花括号，已在末尾补上（括号内的内容可能已丢失）');
    }
    return { text: s, changed: changed };
  }

  // ---------- 9. 环境外的 & ----------

  function passStrayAmp(s, issues) {
    if (s.indexOf('&') < 0) return { text: s, changed: false };
    if (/\\begin\{/.test(s)) return { text: s, changed: false };
    var mask = textMask(s);
    var has = false;
    for (var i = 0; i < s.length; i++) {
      if (s[i] === '&' && !mask[i]) {
        has = true;
        break;
      }
    }
    if (!has) return { text: s, changed: false };
    issue(issues, 'STRAY_AMP', 'fix', '公式里有对齐符号 & 但没有环境，已包进 \\begin{aligned}');
    return { text: '\\begin{aligned}\n' + s + '\n\\end{aligned}', changed: true };
  }

  // ---------- 10. 截断检测 ----------

  function detectTruncation(s, issues) {
    var tail = s.replace(/\s+$/, '');
    if (!tail) return;
    var truncated = false;
    var lastCmd = /\\([a-zA-Z]+)$/.exec(tail);
    if (lastCmd && ARG[lastCmd[1]]) truncated = true; // 结尾是个要参数的命令
    // 结尾停在运算符 / 开括号上（不含逗号：中文技术写作里公式以逗号收尾很常见）
    if (/[-+*/=<>(&^_]$/.test(tail)) truncated = true;
    if (/\\$/.test(tail)) truncated = true; // 结尾是孤立的反斜杠
    if (truncated) issue(issues, 'TRUNCATED', 'loss', '公式在末尾处断掉了，后半截内容缺失');
  }

  // ---------- 对外：整体修复 ----------

  /**
   * @param {string} tex 公式内部 LaTeX（不含 $ 定界符）
   * @param {{aggressive?:boolean}} [opts]
   * @returns {{tex:string, issues:Array, changed:boolean, lossy:boolean, damaged:boolean}}
   */
  function repairLatex(tex, opts) {
    opts = opts || {};
    var issues = [];
    var orig = String(tex == null ? '' : tex);
    var s = orig;

    s = passNormalize(s, issues);
    var un = passUnescape(s, issues);
    s = un.text;
    var env = passEnv(s, issues);
    s = env.text;
    var lb = passLineBreak(s, issues);
    s = lb.text;
    s = passStripBreaksNearEnv(s);
    var cm = passCmdMap(s, issues);
    s = cm.text;

    // 出现过任何「结构性损坏」迹象，才启用激进模式（否则宁可让 KaTeX 报错再定点修）
    var damaged =
      !!opts.aggressive || un.count > 0 || env.changed || lb.changed || cm.changed;

    var sc = passScripts(s, damaged, issues);
    s = sc.text;
    if (sc.changed) damaged = true;

    var inserts = findMissingArgs(s, damaged);
    if (inserts.length) {
      s = applyInserts(s, inserts);
      damaged = true;
      var names = [];
      for (var i = 0; i < inserts.length; i++) {
        if (names.indexOf(inserts[i].cmd) < 0) names.push(inserts[i].cmd);
      }
      issue(
        issues,
        'MISSING_ARG',
        'loss',
        inserts.length + ' 处命令丢了参数（\\' + names.join('、\\') + '），已用 □ 占位'
      );
    }

    var br = passBraces(s, issues);
    s = br.text;
    if (br.changed) damaged = true;

    if (damaged) {
      var amp = passStrayAmp(s, issues);
      s = amp.text;
    }

    detectTruncation(s, issues);

    var lossy = false;
    for (var k = 0; k < issues.length; k++) {
      if (issues[k].severity === 'loss') {
        lossy = true;
        break;
      }
    }
    return { tex: s, issues: issues, changed: s !== orig, lossy: lossy, damaged: damaged };
  }

  // ---------- 对外：按 KaTeX 报错定点修复 ----------

  function fixDoubleScripts(s) {
    var out = '';
    var i = 0;
    var n = 0;
    while (i < s.length) {
      var c = s[i];
      if (c === '\\') {
        var t = scanCommand(s, i);
        out += s.slice(i, t.end);
        i = t.end;
        continue;
      }
      if (c === '_' || c === '^') {
        var j = skipSpaces(s, i + 1);
        var kind = argKind(s, j);
        var end = argEnd(s, j, kind);
        out += s.slice(i, end);
        i = end;
        var nx = skipSpaces(s, i);
        if (s[nx] === c) {
          out += '{}';
          n++;
        }
        continue;
      }
      out += c;
      i++;
    }
    return { text: out, count: n };
  }

  /**
   * 拿 KaTeX 的报错信息做定点修复；没有任何进展时返回 null。
   * @returns {{tex:string, issues:Array}|null}
   */
  function fixFromKatexError(tex, msg, opts) {
    opts = opts || {};
    var issues = [];
    var s = String(tex == null ? '' : tex);
    var m;
    var progressed = false;

    m = /Undefined control sequence:\s*(\\[a-zA-Z]+|\\.)/.exec(msg);
    if (m) {
      var cmd = m[1];
      var alias = CMD_ALIAS[cmd];
      var bare = cmd.slice(1);
      var r;
      if (!alias && Object.prototype.hasOwnProperty.call(CMD_DROP, bare)) {
        r = dropCommand(s, cmd); // \label{...} 这类要连参数一起删
      } else {
        r = replaceCommand(s, cmd, alias || '');
      }
      if (r.count) {
        s = r.text;
        progressed = true;
        issue(
          issues,
          alias ? 'CMD_MAPPED' : 'UNKNOWN_CMD',
          alias ? 'fix' : 'loss',
          alias
            ? cmd + ' 改为 ' + alias
            : 'KaTeX 不认识 ' + cmd + '（' + r.count + ' 处），已删除；它带的参数可能已丢失'
        );
      }
    }

    if (/Double (sub|super)script/i.test(msg)) {
      var d = fixDoubleScripts(s);
      if (d.count) {
        s = d.text;
        progressed = true;
        issue(issues, 'DOUBLE_SCRIPT', 'fix', d.count + ' 处连续上下标之间补了空占位');
      }
    }

    if (/Missing \}|Unexpected \}|Expected 'EOF'|Expected '\}'/i.test(msg)) {
      var b = passBraces(s, issues);
      if (b.changed) {
        s = b.text;
        progressed = true;
      }
    }

    if (/Expected group after/i.test(msg)) {
      var sc = passScripts(s, true, issues);
      var ins = findMissingArgs(s, true);
      if (sc.changed || ins.length) {
        s = applyInserts(sc.text, ins);
        progressed = true;
      }
    }

    m = /\\begin\{([^}]*)\} ended by \\end\{([^}]*)\}/.exec(msg);
    if (m) {
      var e = passEnv(s, issues);
      if (e.changed) {
        s = e.text;
        progressed = true;
      }
    }

    if (/in text mode/i.test(msg)) {
      m = /function '(\\[a-zA-Z]+)'/.exec(msg);
      if (m) {
        var rr = replaceCommand(s, m[1], '');
        if (rr.count) {
          s = rr.text;
          progressed = true;
          issue(issues, 'UNKNOWN_CMD', 'loss', m[1] + ' 不能用在文本模式里，已删除');
        }
      }
    }

    if (!progressed) {
      // 兜底：整体再走一遍激进修复
      var full = repairLatex(s, { aggressive: true });
      if (full.changed) {
        s = full.tex;
        for (var i = 0; i < full.issues.length; i++) issues.push(full.issues[i]);
        progressed = true;
      }
    }

    if (!progressed || s === tex) return null;
    return { tex: s, issues: issues };
  }

  // ---------- 对外：判断 $…$ 里是不是公式（避免把金额当公式） ----------

  function looksLikeMath(s) {
    var t = String(s == null ? '' : s).trim();
    if (!t) return false;
    if (/\\[a-zA-Z]/.test(t)) return true; // 有 LaTeX 命令
    if (/[_^{}]/.test(t)) return true; // 有上下标 / 分组
    if (/[=<>+\-*/]/.test(t) && /[A-Za-z]/.test(t)) return true;
    if (/^[\d\s.,，。%％$¥￥元万亿千百十]+$/.test(t)) return false; // 纯金额
    // 含中文又没有 LaTeX 命令 / 上下标：基本是「$50，利润是 $80」这种正文，不是公式
    if (/[\u4e00-\u9fff]/.test(t) && !/\\[a-zA-Z]/.test(t) && !/[_^{}]/.test(t)) return false;
    if (/^[\d\s.,]+\s*(and|or|to|~|至|到)\s*[\d\s.,]+$/i.test(t)) return false; // $5 and $10
    if (/^[A-Za-z\s]+$/.test(t) && /\s/.test(t)) return false; // 纯英文短语
    if (/^[A-Za-z]+$/.test(t)) return t.length === 1; // 单字母当变量，多字母纯单词不当公式
    if (/\s/.test(t) && !/[\\^_{}=<>]/.test(t)) return false; // 带空格又没有任何数学符号
    return true;
  }

  function isLikelyDamaged(tex) {
    var r = repairLatex(tex, {});
    return r.damaged || r.lossy;
  }

  return {
    repairLatex: repairLatex,
    fixFromKatexError: fixFromKatexError,
    looksLikeMath: looksLikeMath,
    isLikelyDamaged: isLikelyDamaged
  };
});
