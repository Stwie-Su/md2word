/*
 * latex-repair.test.js — 修复层单测（Node 直接跑：node tests/latex-repair.test.js）
 * 覆盖：① 健康公式不被改坏 ② 典型损坏能被修复且 KaTeX 能解析 ③ 货币 $ 不被当公式
 */
'use strict';

const path = require('path');
const assert = require('assert');
const R = require(path.join(__dirname, '..', 'js', 'latex-repair.js'));
const katex = require(path.join(__dirname, '..', 'vendor', 'katex.min.js'));

let pass = 0;
let fail = 0;

function katexOk(tex, display) {
  try {
    katex.renderToString(tex, {
      output: 'mathml',
      strict: false,
      throwOnError: true,
      displayMode: !!display,
    });
    return null;
  } catch (e) {
    return e.message;
  }
}

function check(name, fn) {
  try {
    fn();
    pass++;
    console.log('  ok   ' + name);
  } catch (e) {
    fail++;
    console.log('  FAIL ' + name + '\n       ' + e.message);
  }
}

console.log('\n[1] 健康公式必须原样不动');
const healthy = [
  'E = \\sum_p \\sum_{n_t} \\left[ T_m(p,n_t) - q(p,n_t)\\psi(n_t) \\right]^2',
  '\\overline{n}\\cdot\\lambda\\nabla T_f = q(X,t) + h_f(T_f - T_\\infty)',
  '\\begin{aligned}\na &= b \\\\\nc &= d\n\\end{aligned}',
  'q_{\\mathrm{loss}}(X,t) = h_f(T_f - T_a) + \\varepsilon_f\\sigma(T_f^4 - T_r^4)',
  '\\frac{1}{N}\\sum_{f=1}^{f^{*}} q_f(x,y,t_f)',
  '\\eta_{\\mathrm{loss}}(x,y) = \\frac{q_{\\mathrm{loss}}(x,y)}{q_{\\mathrm{net}}(x,y)} \\leq \\eta_0',
  '\\text{有效时间窗内末尾一帧}',
  '\\sqrt[3]{x^2 + y^2}',
  'x_\\alpha + y^\\beta',
  '\\begin{cases}\na > 0, & x = 1 \\\\\na \\le 0, & x = 2\n\\end{cases}',
];
for (const h of healthy) {
  check(JSON.stringify(h).slice(0, 60), () => {
    const r = R.repairLatex(h, { display: true });
    assert.strictEqual(r.tex, h, '被改动了：\n' + h + '\n->\n' + r.tex);
    assert.strictEqual(r.issues.length, 0, '产生了 issue：' + JSON.stringify(r.issues));
  });
}

// 与 math.js 的真实链路一致：先整体修复 → KaTeX 严格解析 → 按报错迭代修复
function pipeline(src, display) {
  const first = R.repairLatex(src, { display: display });
  let tex = first.tex;
  const issues = first.issues.slice();
  let err = katexOk(tex, display);
  let guard = 0;
  while (err && guard++ < 10) {
    const fix = R.fixFromKatexError(tex, err, { display: display });
    if (!fix) break;
    tex = fix.tex;
    issues.push(...fix.issues);
    err = katexOk(tex, display);
  }
  return { tex: tex, issues: issues, err: err };
}

console.log('\n[2] 损坏公式必须能修复到 KaTeX 可解析');
const damaged = [
  // 用户实际遇到的形态：花括号连内容一起没了 + _ 被转义 + \\ 塌成 \
  '\\begin\\\n\\overline\\cdot\\lambda\\nabla T\\_\\\n=&q(X,t)+h\\_(T\\_-T\\_)\\\\\n&+\\varepsilon\\_\\sigma(T\\_^4-T\\_^4),\\\n\\end\\',
  'q\\_(x,y)=\\alpha_q\\_(x,y)-q\\_(x,y)',
  '\\frac1\\sum\\_',
  // 未闭合 / 括号不配对
  '\\frac{a}{b',
  // KaTeX 不支持的环境与命令
  '\\begin{equation}\nE = mc^2\n\\end{equation}',
  '\\begin{align}\na &= b \\\\\nc &= d\n\\end{align}',
  '\\begin{array}\na & b \\\\\nc & d\n\\end{array}',
  'x = y \\label{eq:1}\\notag',
  '\\mbox{热流密度} = \\bm{q}',
  // 悬空上下标
  'T_ = 300\\,\\mathrm{K}',
  'a^ + b',
  // 行尾孤立反斜杠
  'a + b\\\nc + d',
  // 全角标点
  '（1）q（x，y）＝α·q（x，y）',
  // 环境只有 \end
  'a &= b \\\\\nc &= d\n\\end{aligned}',
  // 环境名对不上
  '\\begin{aligned}\na &= b\n\\end{gathered}',
  // 连续上下标
  'x_i_j + y^2^3',
];
for (const d of damaged) {
  check(JSON.stringify(d).slice(0, 60), () => {
    const r = pipeline(d, true);
    if (r.err) assert.fail('KaTeX 仍报错：' + r.err + '\n修复后：\n' + r.tex);
    assert.ok(r.tex !== d, '没有任何修复动作');
  });
}

console.log('\n[3] 内容丢失必须被标成 loss（不能静默）');
check('丢参数 → loss + 可见占位', () => {
  const r = pipeline('\\overline\\cdot\\lambda', true);
  assert.ok(!r.err, '应能解析：' + r.err);
  assert.ok(
    r.issues.some((i) => i.code === 'MISSING_ARG' && i.severity === 'loss'),
    '应有 MISSING_ARG，实际：' + JSON.stringify(r.issues)
  );
  assert.ok(r.tex.indexOf('\\square') >= 0, '应插入可见占位符：' + r.tex);
});
check('丢环境名 → loss', () => {
  const r = R.repairLatex('\\begin\\\na &= b\n\\end\\', { display: true });
  assert.ok(r.issues.some((i) => i.code === 'ENV_GUESSED' && i.severity === 'loss'));
});
check('丢下标 → loss', () => {
  const r = pipeline('q\\_(x,y)', true);
  assert.ok(r.issues.some((i) => i.code === 'DANGLING_SCRIPT' && i.severity === 'loss'));
});
check('末尾截断 → TRUNCATED / BRACE_CLOSED', () => {
  const r = pipeline('\\frac{1}{N}\\sum_{f=1}^{', true);
  assert.ok(r.issues.some((i) => i.code === 'TRUNCATED' || i.code === 'BRACE_CLOSED'));
});

console.log('\n[4] 货币 / 普通文本不能被当成公式');
const notMath = ['100', '5 and 10', '1,200.50', 'price', 'the total cost', '3 元', '10%', '50，利润是', '80 元'];
for (const s of notMath) {
  check('$' + s + '$', () => {
    assert.strictEqual(R.looksLikeMath(s), false);
  });
}
const isMath = ['x', 'T_f', '\\alpha', 'a+b', 'q_{loss}', 'x^2', ' \\alpha_{abs} ', '(x,y)'];
for (const s of isMath) {
  check('$' + s + '$', () => {
    assert.strictEqual(R.looksLikeMath(s), true);
  });
}

console.log('\n' + (fail ? 'FAILED' : 'ALL PASS') + '  pass=' + pass + ' fail=' + fail + '\n');
process.exit(fail ? 1 : 0);
