/**
 * Expanded symbol, structure, matrix, chemistry, preset, and keyboard-shortcut catalog.
 */

export const SHORTCUTS = [
  { keys: 'Ctrl + Enter', desc: '插入公式 / 应用修改', scope: '全局' },
  { keys: 'Esc', desc: '取消并关闭（Office 弹窗）', scope: '功能区弹窗' },
  { keys: 'Ctrl + F', desc: '插入分式 a/b', scope: '编辑画布', cmd: '\\frac{#@}{#?}' },
  { keys: 'Ctrl + R', desc: '插入平方根 √x', scope: '编辑画布', cmd: '\\sqrt{#@}' },
  { keys: 'Ctrl + H', desc: '插入上标 xⁿ', scope: '编辑画布', cmd: '#@^{#?}' },
  { keys: 'Ctrl + L', desc: '插入下标 xₙ', scope: '编辑画布', cmd: '#@_{#?}' },
  { keys: 'Ctrl + J', desc: '插入上下标 xₙᵐ', scope: '编辑画布', cmd: '#@_{#?}^{#?}' },
  { keys: 'Ctrl + I', desc: '插入定积分 ∫', scope: '编辑画布', cmd: '\\int_{#?}^{#?} #?' },
  { keys: 'Ctrl + Shift + S', desc: '插入求和 ∑', scope: '编辑画布', cmd: '\\sum_{#?}^{#?} #?' },
  { keys: 'Ctrl + 9', desc: '自动伸缩圆括号 (·)', scope: '编辑画布', cmd: '\\left(#@\\right)' },
  { keys: 'Ctrl + [', desc: '自动伸缩方括号 [·]', scope: '编辑画布', cmd: '\\left[#@\\right]' },
  { keys: 'Ctrl + Shift + M', desc: '插入 2×2 矩阵', scope: '编辑画布', cmd: '\\begin{pmatrix}#? & #? \\\\ #? & #?\\end{pmatrix}' },
  { keys: 'Ctrl + Shift + C', desc: '复制当前 LaTeX 源码', scope: '全局' },
  { keys: 'Ctrl + V (图片)', desc: '粘贴公式截图并自动 OCR 识别', scope: '全局' },
  { keys: 'Tab / Shift+Tab', desc: '在占位符间前进 / 后退跳转', scope: '编辑画布' },
];

export const STRUCTURE_GROUPS = [
  {
    name: '分式与根式',
    items: [
      { glyph: 'a/b', label: '分式', cmd: '\\frac{#@}{#?}', kw: 'frac fraction 分式 分数' },
      { glyph: '√x', label: '平方根', cmd: '\\sqrt{#@}', kw: 'sqrt root 根号 开方' },
      { glyph: 'ⁿ√x', label: 'n次根', cmd: '\\sqrt[#?]{#@}', kw: 'nthroot 根式 次根' },
      { glyph: 'xⁿ', label: '上标', cmd: '#@^{#?}', kw: 'sup power 上标 指数 次方' },
      { glyph: 'xₙ', label: '下标', cmd: '#@_{#?}', kw: 'sub 下标 角标' },
      { glyph: 'xₙᵐ', label: '上下标', cmd: '#@_{#?}^{#?}', kw: 'subsup 上下标' },
      { glyph: 'ᵃX', label: '左上标', cmd: '{}^{#?}_{#?}#@', kw: 'prescript 同位素 左上下标' },
    ],
  },
  {
    name: '微积分与大型算符',
    items: [
      { glyph: '∫', label: '积分', cmd: '\\int_{#?}^{#?} #?', kw: 'int integral 积分' },
      { glyph: '∬', label: '二重积分', cmd: '\\iint_{#?} #?', kw: 'iint 二重积分' },
      { glyph: '∮', label: '环路积分', cmd: '\\oint_{#?} #?', kw: 'oint 环路积分 曲线积分' },
      { glyph: '∑', label: '求和', cmd: '\\sum_{#?}^{#?} #?', kw: 'sum 求和 级数' },
      { glyph: '∏', label: '连乘', cmd: '\\prod_{#?}^{#?} #?', kw: 'prod 连乘' },
      { glyph: 'lim', label: '极限', cmd: '\\lim_{#?\\to #?} #?', kw: 'lim limit 极限' },
      { glyph: 'd/dx', label: '导数', cmd: '\\frac{\\mathrm{d}#@}{\\mathrm{d}#?}', kw: 'diff derivative 导数 微分' },
      { glyph: '∂/∂x', label: '偏导', cmd: '\\frac{\\partial #@}{\\partial #?}', kw: 'partial 偏导' },
    ],
  },
  {
    name: '括号与修饰符',
    items: [
      { glyph: '(·)', label: '圆括号', cmd: '\\left(#@\\right)', kw: 'paren 圆括号' },
      { glyph: '[·]', label: '方括号', cmd: '\\left[#@\\right]', kw: 'bracket 方括号 中括号' },
      { glyph: '{·}', label: '花括号', cmd: '\\left\\{#@\\right\\}', kw: 'brace 花括号 集合' },
      { glyph: '|·|', label: '绝对值', cmd: '\\left|#@\\right|', kw: 'abs 绝对值' },
      { glyph: '‖·‖', label: '范数', cmd: '\\left\\|#@\\right\\|', kw: 'norm 范数' },
      { glyph: '⟨·⟩', label: '内积', cmd: '\\left\\langle#@\\right\\rangle', kw: 'angle 内积 尖括号' },
      { glyph: 'x⃗', label: '向量', cmd: '\\vec{#@}', kw: 'vec vector 向量 矢量' },
      { glyph: '𝐄', label: '粗体向量', cmd: '\\mathbf{#@}', kw: 'mathbf bold 粗体 向量' },
      { glyph: 'x̂', label: '尖帽', cmd: '\\hat{#@}', kw: 'hat 估计值 单位向量' },
      { glyph: 'x̄', label: '上划线', cmd: '\\overline{#@}', kw: 'bar overline 均值 共轭' },
      { glyph: 'ẋ', label: '一阶点', cmd: '\\dot{#@}', kw: 'dot 时间导数' },
      { glyph: 'ẍ', label: '二阶点', cmd: '\\ddot{#@}', kw: 'ddot 加速度 二阶导' },
      { glyph: 'x̃', label: '波浪号', cmd: '\\tilde{#@}', kw: 'tilde 波浪' },
      { glyph: '⏞', label: '上花括号', cmd: '\\overbrace{#@}^{#?}', kw: 'overbrace 上括号标注' },
      { glyph: '⏟', label: '下花括号', cmd: '\\underbrace{#@}_{#?}', kw: 'underbrace 下括号标注' },
    ],
  },
];

export const GREEK_LOWER = [
  ['α', '\\alpha', 'alpha 阿尔法'], ['β', '\\beta', 'beta 贝塔'], ['γ', '\\gamma', 'gamma 伽马'],
  ['δ', '\\delta', 'delta 德尔塔'], ['ε', '\\epsilon', 'epsilon 艾普西隆'], ['ε', '\\varepsilon', 'varepsilon 变体'],
  ['ζ', '\\zeta', 'zeta 泽塔'], ['η', '\\eta', 'eta 艾塔'], ['θ', '\\theta', 'theta 西塔'],
  ['ϑ', '\\vartheta', 'vartheta'], ['ι', '\\iota', 'iota'], ['κ', '\\kappa', 'kappa 卡帕'],
  ['λ', '\\lambda', 'lambda 兰姆达 波长'], ['μ', '\\mu', 'mu 缪 微'], ['ν', '\\nu', 'nu 纽 频率'],
  ['ξ', '\\xi', 'xi 克西'], ['π', '\\pi', 'pi 派 圆周率'], ['ρ', '\\rho', 'rho 柔 密度'],
  ['σ', '\\sigma', 'sigma 西格玛 标准差'], ['τ', '\\tau', 'tau 陶'], ['υ', '\\upsilon', 'upsilon'],
  ['φ', '\\phi', 'phi 斐'], ['ϕ', '\\varphi', 'varphi 相位'], ['χ', '\\chi', 'chi 卡方'],
  ['ψ', '\\psi', 'psi 普赛 波函数'], ['ω', '\\omega', 'omega 欧米伽 角频率'],
];

export const GREEK_UPPER = [
  ['Γ', '\\Gamma', 'Gamma 伽马'], ['Δ', '\\Delta', 'Delta 增量 变化量'], ['Θ', '\\Theta', 'Theta'],
  ['Λ', '\\Lambda', 'Lambda'], ['Ξ', '\\Xi', 'Xi'], ['Π', '\\Pi', 'Pi'],
  ['Σ', '\\Sigma', 'Sigma 求和'], ['Υ', '\\Upsilon', 'Upsilon'], ['Φ', '\\Phi', 'Phi 磁通量'],
  ['Ψ', '\\Psi', 'Psi 波函数'], ['Ω', '\\Omega', 'Omega 欧姆'],
];

export const OPERATOR_GROUPS = [
  {
    name: '运算与微积分符号',
    items: [
      ['±', '\\pm', 'pm 正负'], ['∓', '\\mp', 'mp 负正'], ['×', '\\times', 'times 叉乘 乘号'],
      ['·', '\\cdot', 'cdot 点乘'], ['÷', '\\div', 'div 除号'], ['∘', '\\circ', 'circ 复合'],
      ['⊕', '\\oplus', 'oplus 直和 异或'], ['⊗', '\\otimes', 'otimes 张量积'], ['∗', '\\ast', 'ast 卷积'],
      ['∇', '\\nabla', 'nabla 梯度 散度 旋度'], ['∂', '\\partial', 'partial 偏微分'], ['∞', '\\infty', 'infty 无穷'],
      ['ℏ', '\\hbar', 'hbar 约化普朗克常数'], ['ℓ', '\\ell', 'ell'], ['°', '^{\\circ}', 'degree 度 角度'],
      ['′', "'", 'prime 撇'], ['⋯', '\\cdots', 'cdots 居中省略号'], ['⋮', '\\vdots', 'vdots 竖省略号'],
      ['⋱', '\\ddots', 'ddots 斜省略号'],
    ],
  },
  {
    name: '关系、集合与逻辑',
    items: [
      ['≤', '\\le', 'le leq 小于等于'], ['≥', '\\ge', 'ge geq 大于等于'], ['≠', '\\ne', 'ne neq 不等于'],
      ['≈', '\\approx', 'approx 约等于'], ['≡', '\\equiv', 'equiv 恒等于 同余'], ['≅', '\\cong', 'cong 全等'],
      ['∼', '\\sim', 'sim 相似 分布'], ['∝', '\\propto', 'propto 正比于'], ['≪', '\\ll', 'll 远小于'],
      ['≫', '\\gg', 'gg 远大于'], ['∈', '\\in', 'in 属于'], ['∉', '\\notin', 'notin 不属于'],
      ['⊂', '\\subset', 'subset 真子集'], ['⊆', '\\subseteq', 'subseteq 子集'], ['∪', '\\cup', 'cup 并集'],
      ['∩', '\\cap', 'cap 交集'], ['∅', '\\emptyset', 'emptyset 空集'], ['∀', '\\forall', 'forall 任意'],
      ['∃', '\\exists', 'exists 存在'], ['¬', '\\neg', 'neg 非'], ['∧', '\\land', 'land 与'],
      ['∨', '\\lor', 'lor 或'], ['∴', '\\therefore', 'therefore 所以'], ['∵', '\\because', 'because 因为'],
      ['⊥', '\\perp', 'perp 垂直'], ['∥', '\\parallel', 'parallel 平行'], ['∠', '\\angle', 'angle 角'],
    ],
  },
  {
    name: '箭头与数集',
    items: [
      ['→', '\\to', 'to rightarrow 趋于 箭头'], ['←', '\\leftarrow', 'leftarrow 左箭头'],
      ['↔', '\\leftrightarrow', 'leftrightarrow 双向箭头'], ['⇒', '\\Rightarrow', 'Rightarrow 推出'],
      ['⇐', '\\Leftarrow', 'Leftarrow'], ['⇔', '\\Leftrightarrow', 'Leftrightarrow 当且仅当 等价'],
      ['↦', '\\mapsto', 'mapsto 映射到'], ['↑', '\\uparrow', 'uparrow 气体'], ['↓', '\\downarrow', 'downarrow 沉淀'],
      ['⇌', '\\rightleftharpoons', 'rightleftharpoons 可逆'], ['ℝ', '\\mathbb{R}', 'R 实数集'],
      ['ℂ', '\\mathbb{C}', 'C 复数集'], ['ℤ', '\\mathbb{Z}', 'Z 整数集'], ['ℕ', '\\mathbb{N}', 'N 自然数集'],
      ['ℚ', '\\mathbb{Q}', 'Q 有理数集'], ['𝔼', '\\mathbb{E}', 'E 期望'], ['ℙ', '\\mathbb{P}', 'P 概率'],
    ],
  },
];

export const MATRIX_TYPES = [
  { value: 'pmatrix', label: '( ) 圆括号矩阵' },
  { value: 'bmatrix', label: '[ ] 方括号矩阵' },
  { value: 'vmatrix', label: '| | 行列式' },
  { value: 'Vmatrix', label: '‖ ‖ 双竖线矩阵' },
  { value: 'Bmatrix', label: '{ } 花括号矩阵' },
  { value: 'matrix', label: '无括号矩阵' },
];

export function buildMatrixLatex(env, rows, cols) {
  const r = Math.max(1, Math.min(6, Number(rows) || 2));
  const c = Math.max(1, Math.min(6, Number(cols) || 2));
  const body = Array.from({ length: r }, () => Array.from({ length: c }, () => '#?').join(' & ')).join(' \\\\ ');
  return `\\begin{${env}}${body}\\end{${env}}`;
}

export const MATH_PRESETS = [
  { name: '求根公式', latex: 'x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}', kw: 'quadratic 二次方程 求根' },
  { name: '麦克斯韦 · 高斯定律', latex: '\\nabla \\cdot \\mathbf{E} = \\frac{\\rho}{\\varepsilon_0}', kw: 'maxwell gauss 麦克斯韦 电场' },
  { name: '麦克斯韦 · 法拉第定律', latex: '\\nabla \\times \\mathbf{E} = -\\frac{\\partial \\mathbf{B}}{\\partial t}', kw: 'maxwell faraday 麦克斯韦 法拉第' },
  { name: '麦克斯韦 · 安培定律', latex: '\\nabla \\times \\mathbf{B} = \\mu_0 \\mathbf{J} + \\mu_0 \\varepsilon_0 \\frac{\\partial \\mathbf{E}}{\\partial t}', kw: 'maxwell ampere 麦克斯韦 安培' },
  { name: '傅里叶变换', latex: 'F(\\omega) = \\int_{-\\infty}^{\\infty} f(t) e^{-i\\omega t}\\,\\mathrm{d}t', kw: 'fourier 傅里叶 变换' },
  { name: '正态分布密度', latex: 'f(x) = \\frac{1}{\\sigma\\sqrt{2\\pi}} e^{-\\frac{(x-\\mu)^2}{2\\sigma^2}}', kw: 'normal gaussian 正态 高斯 概率' },
  { name: '泰勒展开', latex: 'f(x) = \\sum_{n=0}^{\\infty} \\frac{f^{(n)}(x_0)}{n!}(x - x_0)^n', kw: 'taylor 泰勒 级数' },
  { name: '贝叶斯定理', latex: 'P(A|B) = \\frac{P(B|A)P(A)}{P(B)}', kw: 'bayes 贝叶斯 概率' },
  { name: '薛定谔方程', latex: 'i\\hbar\\frac{\\partial \\psi}{\\partial t} = -\\frac{\\hbar^2}{2m}\\nabla^2\\psi + V\\psi', kw: 'schrodinger 量子 薛定谔' },
  { name: '分段函数', latex: 'f(x) = \\begin{cases} x^2, & x \\ge 0 \\\\ -x, & x < 0 \\end{cases}', kw: 'cases piecewise 分段函数' },
];

export const CHEM_ARROWS = [
  { glyph: '→', label: '反应箭头', snippet: ' -> ' },
  { glyph: '⇌', label: '可逆平衡', snippet: ' <=> ' },
  { glyph: '↔', label: '共振箭头', snippet: ' <-> ' },
  { glyph: '→Δ', label: '加热条件', snippet: ' ->[\\Delta] ' },
  { glyph: '⇌条件', label: '上下条件', snippet: ' <=>[催化剂][高温高压] ' },
  { glyph: '↑', label: '气体逸出', snippet: ' ^ ' },
  { glyph: '↓', label: '沉淀生成', snippet: ' v ' },
];

export const CHEM_SNIPPETS = [
  { glyph: '·', label: '水合点', snippet: '.' },
  { glyph: '—', label: '单键', snippet: '-' },
  { glyph: '=', label: '双键', snippet: '=' },
  { glyph: '≡', label: '三键', snippet: '#' },
  { glyph: 'Xⁿ⁺', label: '阳离子', snippet: '^{2+}' },
  { glyph: 'Xⁿ⁻', label: '阴离子', snippet: '^{2-}' },
  { glyph: 'ᴬ_Z X', label: '同位素', snippet: '^{238}_{92}U' },
  { glyph: '(aq)', label: '水溶液', snippet: '(aq)' },
  { glyph: '(s)', label: '固态', snippet: '(s)' },
  { glyph: '(l)', label: '液态', snippet: '(l)' },
  { glyph: '(g)', label: '气态', snippet: '(g)' },
];

export const CHEM_COMMON_SPECIES = [
  'H2O', 'CO2', 'O2', 'H2', 'N2', 'NH3', 'HCl', 'H2SO4', 'HNO3',
  'NaOH', 'Ca(OH)2', 'NaCl', 'CaCO3', 'Fe2O3', 'CuSO4.5H2O',
  'H+', 'OH-', 'NH4+', 'SO4^{2-}', 'NO3-', 'CO3^{2-}', 'Fe^{2+}', 'Fe^{3+}', 'Cu^{2+}',
  'CH4', 'CH3COOH', 'C2H5OH', 'C6H6',
];

export const CHEM_PRESETS = [
  { name: '氢气燃烧', chem: '2H2 + O2 ->[点燃] 2H2O' },
  { name: '合成氨平衡', chem: 'N2 + 3H2 <=>[催化剂][高温高压] 2NH3' },
  { name: '氯酸钾分解', chem: '2KClO3 ->[MnO2][\\Delta] 2KCl + 3O2 ^' },
  { name: '碳酸钙沉淀', chem: 'Ca^{2+} + CO3^{2-} -> CaCO3 v' },
  { name: '酸碱中和离子式', chem: 'H+(aq) + OH-(aq) <=> H2O(l)' },
  { name: '铀-238 α衰变', chem: '^{238}_{92}U -> ^{234}_{90}Th + ^{4}_{2}He' },
  { name: '乙炔三键结构', chem: 'H-C#C-H' },
  { name: '胆矾水合物', chem: 'CuSO4.5H2O' },
];
