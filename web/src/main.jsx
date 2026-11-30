import React, { Suspense, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import {
  Alert,
  Badge,
  Button,
  ConfigProvider,
  Input,
  InputNumber,
  Modal,
  Segmented,
  Select,
  Space,
  Spin,
  Switch,
  Table,
  Tabs,
  Tag,
  Tooltip,
  message,
} from 'antd';
import {
  CloudSyncOutlined,
  CodeOutlined,
  CopyOutlined,
  ExperimentOutlined,
  FileSearchOutlined,
  KeyOutlined,
  RedoOutlined,
  ScanOutlined,
  SearchOutlined,
  SnippetsOutlined,
  UndoOutlined,
  ZoomInOutlined,
  ZoomOutOutlined,
} from '@ant-design/icons';
import zhCN from 'antd/locale/zh_CN';
import 'antd/dist/reset.css';
import { MathfieldElement } from 'mathlive';
import './style.css';
import RibbonPane from './RibbonPane.jsx';
import StylePicker from './StylePicker.jsx';
import {
  GREEK_LOWER,
  GREEK_UPPER,
  MATH_PRESETS,
  MATRIX_TYPES,
  OPERATOR_GROUPS,
  SHORTCUTS,
  STRUCTURE_GROUPS,
  buildMatrixLatex,
} from './symbols.js';
import defaultStyle from '../../formula_editor/default_style.json';

const OcrPanel = React.lazy(() => import('./OcrPanel.jsx'));
const ChemPanel = React.lazy(() => import('./ChemPanel.jsx'));
const DocumentInspector = React.lazy(() => import('./DocumentInspector.jsx'));
const UpdateModal = React.lazy(() => import('./UpdateModal.jsx'));

const ribbonMode = location.hash === '#ribbon';

MathfieldElement.fontsDirectory = '/fonts';
MathfieldElement.soundsDirectory = '/sounds';

const STORAGE_KEY = 'formula-editor.saved.v1';
const HISTORY_KEY = 'formula-editor.history.v1';
const EXAMPLE_LATEX = 'x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}';
const LAYOUT_BADGES = {
  inline: '行内公式',
  display: '段间居中',
  numbered: '右编号 (1)',
  chapter: '章节编号 (1.1)',
};

const THEME = {
  token: {
    colorPrimary: '#2563eb',
    colorTextBase: '#132033',
    colorBgLayout: '#f3f4f6',
    colorBgContainer: '#ffffff',
    colorBorder: '#dde2ea',
    borderRadius: 8,
    fontFamily: "'Segoe UI', 'Microsoft YaHei UI', 'PingFang SC', sans-serif",
  },
};

function loadJsonList(key, validator) {
  try {
    const parsed = JSON.parse(localStorage.getItem(key) || '[]');
    return Array.isArray(parsed) ? parsed.filter(validator) : [];
  } catch {
    return [];
  }
}

function persistJson(key, value) {
  try {
    localStorage.setItem(key, JSON.stringify(value));
  } catch {
    // Ignore quota/storage errors
  }
}

function getDownloadName(res, host, uploadedFile) {
  const cd = res.headers.get('content-disposition') || '';
  const utf8 = cd.match(/filename\*\s*=\s*UTF-8''([^;]+)/i);
  if (utf8) {
    try {
      return decodeURIComponent(utf8[1].trim());
    } catch {
      // Fallback below
    }
  }
  const plain = cd.match(/filename\s*=\s*"?([^";]+)"?/i);
  if (plain) return plain[1].trim();
  const ext = host === 'word' ? 'docx' : 'pptx';
  if (uploadedFile?.name) return `${uploadedFile.name.replace(/\.(docx|pptx)$/i, '')}-formula.${ext}`;
  return `formula.${ext}`;
}

function App() {
  const [msgApi, msgCtx] = message.useMessage();
  const [workspaceView, setWorkspaceView] = useState('editor');
  const [latex, setLatex] = useState(ribbonMode ? '' : EXAMPLE_LATEX);
  const [style, setStyle] = useState(() =>
    ribbonMode
      ? { font: defaultStyle.font ?? null, fontSize: defaultStyle.fontSize ?? null }
      : { font: defaultStyle.font ?? null, fontSize: defaultStyle.fontSize ?? null }
  );
  const [ribbonLoading, setRibbonLoading] = useState(Boolean(ribbonMode));
  const [ribbonContext, setRibbonContext] = useState(null);
  const [soundOn, setSoundOn] = useState(true);
  const [zoom, setZoom] = useState(1.4);
  const [paletteTab, setPaletteTab] = useState('structures');
  const [paletteSearch, setPaletteSearch] = useState('');
  const [matrixEnv, setMatrixEnv] = useState('pmatrix');
  const [matrixRows, setMatrixRows] = useState(2);
  const [matrixCols, setMatrixCols] = useState(2);

  const [ocrOpen, setOcrOpen] = useState(false);
  const [pastedImage, setPastedImage] = useState(null);
  const [shortcutModalOpen, setShortcutModalOpen] = useState(false);
  const [updateModalOpen, setUpdateModalOpen] = useState(false);
  const [appInfo, setAppInfo] = useState({ version: '0.2.0', repo: 'shu-huangjunjie/formula-editor' });
  const [hasUpdate, setHasUpdate] = useState(false);

  const [saved, setSaved] = useState(() =>
    loadJsonList(STORAGE_KEY, (i) => i && typeof i.id === 'string' && typeof i.latex === 'string')
  );
  const [history, setHistory] = useState(() =>
    loadJsonList(HISTORY_KEY, (i) => typeof i === 'string' && i.trim().length > 0)
  );
  const [saveTitle, setSaveTitle] = useState('');

  // Office output states (standalone mode)
  const [host, setHost] = useState('word');
  const [mode, setMode] = useState('active');
  const [uploadedFile, setUploadedFile] = useState(null);
  const [paragraph, setParagraph] = useState(null);
  const [wordLayout, setWordLayout] = useState('display');
  const [numberingMode, setNumberingMode] = useState('none');
  const [chapterNum, setChapterNum] = useState(1);
  const [chapterSep, setChapterSep] = useState('.');
  const [bookmarkLabel, setBookmarkLabel] = useState('');
  const [slide, setSlide] = useState(1);
  const [offsetX, setOffsetX] = useState(0.5);
  const [offsetY, setOffsetY] = useState(0.5);
  const [submitting, setSubmitting] = useState(false);
  const [feedback, setFeedback] = useState(null);

  const mfRef = useRef(null);
  const fileInputRef = useRef(null);
  const ribbonActionRef = useRef(null);
  const submitRef = useRef(null);
  const latexRef = useRef(ribbonMode ? '' : EXAMPLE_LATEX);
  const syncingRef = useRef(false);
  const editingLatexRef = useRef(false);

  const syncToMathfield = useCallback((val) => {
    const mf = mfRef.current;
    if (!mf || typeof mf.setValue !== 'function') return;
    syncingRef.current = true;
    try {
      mf.setValue(val, { silenceNotifications: true });
    } catch {
      // Permit incomplete/partial LaTeX while typing
    } finally {
      syncingRef.current = false;
    }
  }, []);

  useEffect(() => {
    const mf = mfRef.current;
    if (!mf) return;
    try {
      mf.inlineShortcuts = {
        ...(mf.inlineShortcuts || {}),
        nabla: '\\nabla',
        partial: '\\partial',
        hbar: '\\hbar',
        inf: '\\infty',
        pm: '\\pm',
        mp: '\\mp',
        '<=>': '\\rightleftharpoons',
        '->': '\\to',
        '=>': '\\Rightarrow',
      };
    } catch {
      // Ignore if inlineShortcuts is read-only
    }
    syncToMathfield(latexRef.current);
    const onInput = () => {
      if (syncingRef.current || editingLatexRef.current) return;
      const next = mf.value ?? '';
      latexRef.current = next;
      setLatex(next);
    };
    mf.addEventListener('input', onInput);
    return () => mf.removeEventListener('input', onInput);
  }, [workspaceView, syncToMathfield]);

  const applyFormula = useCallback((val, focusField = false) => {
    editingLatexRef.current = false;
    latexRef.current = val;
    setLatex(val);
    syncToMathfield(val);
    if (focusField) {
      requestAnimationFrame(() => mfRef.current?.focus());
    }
  }, [syncToMathfield]);

  const insertTemplate = useCallback((cmd) => {
    const mf = mfRef.current;
    if (!mf || typeof mf.insert !== 'function') return;
    editingLatexRef.current = false;
    mf.focus();
    const hasPlaceholder = cmd.includes('#?') || cmd.includes('#@');
    mf.insert(cmd, { focus: true, feedback: true, selectionMode: hasPlaceholder ? 'placeholder' : 'after' });
    const next = mf.value ?? '';
    latexRef.current = next;
    setLatex(next);
  }, []);

  const recordHistory = useCallback((expr) => {
    const trimmed = (expr || '').trim();
    if (!trimmed) return;
    setHistory((prev) => {
      const next = [trimmed, ...prev.filter((item) => item !== trimmed)].slice(0, 15);
      persistJson(HISTORY_KEY, next);
      return next;
    });
  }, []);

  const copyLatex = useCallback(async () => {
    const val = latexRef.current.trim();
    if (!val) return;
    try {
      await navigator.clipboard.writeText(val);
      msgApi.success('已复制 LaTeX 源码');
    } catch {
      msgApi.error('复制失败，请手动选中源码复制');
    }
  }, [msgApi]);

  const pasteLatexFromClipboard = useCallback(async () => {
    try {
      const text = (await navigator.clipboard.readText()).trim();
      if (!text) {
        msgApi.info('剪贴板中没有可粘贴的文本');
        return;
      }
      // Strip common outer $ / $$ / \[ \] delimiters if copied from papers or chat
      let cleaned = text;
      if (cleaned.startsWith('$$') && cleaned.endsWith('$$') && cleaned.length > 4) {
        cleaned = cleaned.slice(2, -2).trim();
      } else if (cleaned.startsWith('\\[') && cleaned.endsWith('\\]') && cleaned.length > 4) {
        cleaned = cleaned.slice(2, -2).trim();
      } else if (cleaned.startsWith('$') && cleaned.endsWith('$') && cleaned.length > 2) {
        cleaned = cleaned.slice(1, -1).trim();
      }
      applyFormula(cleaned, true);
      msgApi.success('已粘贴 LaTeX 并更新公式画布');
    } catch {
      msgApi.warning('无法读取剪贴板，请直接点击下方源码框按 Ctrl+V 粘贴');
    }
  }, [applyFormula, msgApi]);

  const copyMathml = useCallback(async () => {
    const val = latexRef.current.trim();
    if (!val) return;
    try {
      const fd = new FormData();
      fd.append('latex', val);
      const res = await fetch('/api/mathml', {
        method: 'POST',
        headers: { 'X-Formula-Editor': '1' },
        body: fd,
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || !data?.ok) throw new Error(data?.error || 'MathML 转换失败');
      await navigator.clipboard.writeText(data.mathml);
      msgApi.success('已复制 MathML（可直接粘贴到 Word / 网页）');
    } catch (err) {
      msgApi.error(err?.message || '复制 MathML 失败');
    }
  }, [msgApi]);

  useEffect(() => {
    if (ribbonMode) return;
    fetch('/api/update/info')
      .then((r) => r.json())
      .then((d) => {
        if (d?.ok) setAppInfo({ version: d.version, repo: d.repo });
      })
      .catch(() => {});
    fetch('/api/update/check')
      .then((r) => r.json())
      .then((d) => { if (d?.ok && d.updateAvailable) setHasUpdate(true); })
      .catch(() => {});
  }, []);

  const runMathCommand = (command) => {
    const mf = mfRef.current;
    if (!mf || typeof mf.executeCommand !== 'function') return;
    mf.focus();
    mf.executeCommand(command);
    const next = mf.value ?? '';
    latexRef.current = next;
    setLatex(next);
  };

  // Global keyboard shortcuts (capture phase so Edge WebView2 Ctrl+R/Ctrl+F & MathLive never steal them)
  useEffect(() => {
    const onKeyDown = (e) => {
      if (ocrOpen || shortcutModalOpen || updateModalOpen) return;
      const mod = e.ctrlKey || e.metaKey;
      const key = e.key.toLowerCase();

      if (mod && e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        if (ribbonMode) {
          ribbonActionRef.current?.apply?.();
        } else if (workspaceView === 'editor') {
          submitRef.current?.();
        }
        return;
      }

      if (e.key === 'Escape' && ribbonMode) {
        e.preventDefault();
        e.stopPropagation();
        ribbonActionRef.current?.cancel?.();
        return;
      }

      if (mod && e.shiftKey && key === 'c') {
        e.preventDefault();
        e.stopPropagation();
        copyLatex();
        return;
      }

      const activeTag = document.activeElement?.tagName;
      if (activeTag === 'INPUT' || activeTag === 'TEXTAREA') return;
      if (workspaceView !== 'editor') return;

      if (mod && !e.shiftKey && !e.altKey) {
        const map = {
          f: '\\frac{#@}{#?}',
          r: '\\sqrt{#@}',
          h: '#@^{#?}',
          l: '#@_{#?}',
          j: '#@_{#?}^{#?}',
          i: '\\int_{#?}^{#?} #?',
          '9': '\\left(#@\\right)',
          '[': '\\left[#@\\right]',
        };
        if (map[key]) {
          e.preventDefault();
          e.stopPropagation();
          insertTemplate(map[key]);
        }
      } else if (mod && e.shiftKey && !e.altKey) {
        if (key === 's') {
          e.preventDefault();
          e.stopPropagation();
          insertTemplate('\\sum_{#?}^{#?} #?');
        } else if (key === 'm') {
          e.preventDefault();
          e.stopPropagation();
          insertTemplate('\\begin{pmatrix}#? & #? \\\\ #? & #?\\end{pmatrix}');
        }
      }
    };

    const onGlobalPaste = (e) => {
      if (ocrOpen || workspaceView !== 'editor') return;
      const items = e.clipboardData?.items;
      if (!items) return;
      for (const item of items) {
        if (item.type?.startsWith('image/')) {
          const file = item.getAsFile();
          if (file) {
            e.preventDefault();
            setPastedImage(file);
            setOcrOpen(true);
            return;
          }
        }
      }
    };

    window.addEventListener('keydown', onKeyDown, true);
    window.addEventListener('paste', onGlobalPaste);
    return () => {
      window.removeEventListener('keydown', onKeyDown, true);
      window.removeEventListener('paste', onGlobalPaste);
    };
  }, [ocrOpen, shortcutModalOpen, updateModalOpen, workspaceView, copyLatex, insertTemplate]);

  const handleLatexChange = (e) => {
    const val = e.target.value;
    latexRef.current = val;
    setLatex(val);
    syncToMathfield(val);
  };

  const handleSoundToggle = (checked) => {
    setSoundOn(checked);
    MathfieldElement.soundsDirectory = checked ? '/sounds' : null;
  };

  const handleSaveFormula = () => {
    const trimmed = latex.trim();
    if (!trimmed) return;
    const entry = { id: `${Date.now()}-${Math.random().toString(36).slice(2, 6)}`, title: saveTitle.trim(), latex: trimmed };
    const next = [entry, ...saved].slice(0, 50);
    setSaved(next);
    persistJson(STORAGE_KEY, next);
    setSaveTitle('');
    msgApi.success('已保存到常用公式');
  };

  const handleDeleteSaved = (id) => {
    const next = saved.filter((item) => item.id !== id);
    setSaved(next);
    persistJson(STORAGE_KEY, next);
  };

  const handleHostChange = (nextHost) => {
    setHost(nextHost);
    setUploadedFile(null);
    if (fileInputRef.current) fileInputRef.current.value = '';
    setSlide(1);
    setFeedback(null);
  };

  const handleFileChange = (e) => {
    const file = e.target.files?.[0] || null;
    if (!file) {
      setUploadedFile(null);
      setSlide(1);
      return;
    }
    const ext = host === 'word' ? '.docx' : '.pptx';
    if (!file.name.toLowerCase().endsWith(ext)) {
      e.target.value = '';
      setUploadedFile(null);
      setSlide(1);
      setFeedback({ type: 'error', text: `仅支持选择 ${ext} 格式文档。` });
      return;
    }
    setUploadedFile(file);
    setFeedback(null);
  };

  const clearUploadedFile = () => {
    setUploadedFile(null);
    setSlide(1);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const handleSubmit = async () => {
    const trimmed = latex.trim();
    if (!trimmed) {
      setFeedback({ type: 'error', text: '公式内容不能为空，请先输入公式。' });
      return;
    }
    setSubmitting(true);
    setFeedback(null);
    try {
      const fd = new FormData();
      fd.append('host', host);
      fd.append('latex', trimmed);
      fd.append('font', style.font != null ? String(style.font) : '');
      fd.append('fontSize', style.fontSize != null ? String(style.fontSize) : '');
      const isFile = mode === 'file';
      if (isFile) {
        if (uploadedFile) fd.append('file', uploadedFile);
        if (host === 'word') {
          if (paragraph != null && paragraph >= 1) {
            fd.append('paragraph', String(Math.floor(paragraph)));
          }
          const effectiveLayout = numberingMode !== 'none' ? 'display' : wordLayout;
          fd.append('layout', effectiveLayout);
          if (numberingMode === 'plain') {
            fd.append('numbered', '1');
          } else if (numberingMode === 'chapter') {
            fd.append('numbered', '1');
            fd.append('chapter', String(Math.max(1, Math.floor(chapterNum || 1))));
            fd.append('chapterSep', chapterSep);
          } else if (numberingMode === 'heading') {
            fd.append('numbered', '1');
            fd.append('chapter', 'heading1');
            fd.append('chapterSep', chapterSep);
          }
          if (numberingMode !== 'none' && bookmarkLabel.trim()) {
            fd.append('label', bookmarkLabel.trim());
          }
        }
        if (host === 'powerpoint') {
          fd.append('slide', String(uploadedFile ? Math.max(1, Math.floor(slide || 1)) : 1));
          fd.append('x', String(Math.max(0, Number(offsetX ?? 0.5))));
          fd.append('y', String(Math.max(0, Number(offsetY ?? 0.5))));
        }
      }
      const res = await fetch(isFile ? '/api/insert' : '/api/active', {
        method: 'POST',
        headers: { 'X-Formula-Editor': '1' },
        body: fd,
      });
      if (!res.ok) {
        let errText = `请求失败（HTTP ${res.status}）`;
        try {
          const errData = await res.json();
          if (typeof errData?.error === 'string' && errData.error.trim()) errText = errData.error;
        } catch {
          // Keep HTTP fallback message
        }
        throw new Error(errText);
      }
      recordHistory(trimmed);
      if (isFile) {
        const blob = await res.blob();
        const filename = getDownloadName(res, host, uploadedFile);
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = filename;
        document.body.appendChild(link);
        link.click();
        link.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
        setFeedback({ type: 'success', text: `已生成并开始下载：${filename}` });
      } else {
        const data = await res.json();
        if (!data?.ok) throw new Error(data?.error || '插入失败，请重试。');
        setFeedback({
          type: 'success',
          text: host === 'word' ? '已插入到当前打开的 Word 光标位置。' : '已插入到当前打开的 PowerPoint 选中幻灯片。',
        });
      }
    } catch (err) {
      setFeedback({ type: 'error', text: err?.message || '无法连接本地服务，请确认服务已启动。' });
    } finally {
      setSubmitting(false);
    }
  };
  submitRef.current = handleSubmit;

  const searchResults = useMemo(() => {
    const q = paletteSearch.trim().toLowerCase();
    if (!q) return null;
    const hits = [];
    for (const grp of STRUCTURE_GROUPS) {
      for (const item of grp.items) {
        if (`${item.label} ${item.cmd} ${item.kw}`.toLowerCase().includes(q)) {
          hits.push({ key: `st-${item.label}`, glyph: item.glyph, label: item.label, cmd: item.cmd, replace: false });
        }
      }
    }
    for (const [glyph, cmd, kw] of [...GREEK_LOWER, ...GREEK_UPPER]) {
      if (`${glyph} ${cmd} ${kw}`.toLowerCase().includes(q)) {
        hits.push({ key: `gr-${cmd}`, glyph, label: cmd, cmd, replace: false });
      }
    }
    for (const grp of OPERATOR_GROUPS) {
      for (const [glyph, cmd, kw] of grp.items) {
        if (`${glyph} ${cmd} ${kw}`.toLowerCase().includes(q)) {
          hits.push({ key: `op-${cmd}`, glyph, label: cmd, cmd, replace: false });
        }
      }
    }
    for (const p of MATH_PRESETS) {
      if (`${p.name} ${p.latex} ${p.kw}`.toLowerCase().includes(q)) {
        hits.push({ key: `pr-${p.name}`, glyph: '∑', label: p.name, cmd: p.latex, replace: true });
      }
    }
    return hits;
  }, [paletteSearch]);

  const handleRibbonSessionReset = useCallback(() => {
    setOcrOpen(false);
    setPastedImage(null);
    setShortcutModalOpen(false);
    setUpdateModalOpen(false);
    setPaletteSearch('');
  }, []);

  const ribbonBadgeText = useMemo(() => {
    if (!ribbonContext || ribbonContext.idle) return '';
    const hostTxt = ribbonContext.host === 'powerpoint' ? 'PowerPoint' : 'Word';
    if (ribbonContext.mode === 'edit') return `${hostTxt} · 编辑公式`;
    const layoutTxt = LAYOUT_BADGES[ribbonContext.layout];
    return layoutTxt ? `${hostTxt} · ${layoutTxt}` : `${hostTxt} · 插入公式`;
  }, [ribbonContext]);

  const ext = host === 'word' ? '.docx' : '.pptx';
  const submitLabel = submitting
    ? mode === 'active' ? '正在插入...' : '正在生成...'
    : mode === 'active'
      ? host === 'word' ? '插入到当前 Word' : '插入到当前 PowerPoint'
      : uploadedFile ? '插入并下载文档副本' : `新建并下载 ${ext}`;

  const paletteSearchInput = (
    <Input
      size="small"
      allowClear
      className="palette-inline-search"
      prefix={<SearchOutlined style={{ color: '#94a3b8' }} />}
      value={paletteSearch}
      onChange={(e) => setPaletteSearch(e.target.value)}
      placeholder="搜索符号 / 模板..."
    />
  );

  const savedAndHistoryCard = (
    <section className="panel library-card" aria-label="常用公式库与历史">
      <Tabs
        size="small"
        className="compact-tabs"
        items={[
          {
            key: 'saved',
            label: `常用公式 (${saved.length})`,
            children: (
              <div className="library-body">
                <div className="save-bar">
                  <Input
                    size="small"
                    maxLength={40}
                    value={saveTitle}
                    onChange={(e) => setSaveTitle(e.target.value)}
                    onPressEnter={handleSaveFormula}
                    placeholder="备注名称（可选）"
                    aria-label="公式备注"
                  />
                  <Button size="small" type="primary" ghost disabled={!latex.trim()} onClick={handleSaveFormula}>
                    收藏
                  </Button>
                </div>
                {saved.length === 0 ? (
                  <p className="empty-note">点击「收藏」可将当前公式保存在本地快速复用。</p>
                ) : (
                  <ul className="saved-list">
                    {saved.map((item) => (
                      <li key={item.id} className="saved-item">
                        <div className="saved-meta" onClick={() => applyFormula(item.latex, true)} role="button" tabIndex={0}>
                          {item.title && <span className="saved-name">{item.title}</span>}
                          <code className="saved-code" title={item.latex}>{item.latex}</code>
                        </div>
                        <div className="btn-row">
                          <Button size="small" type="text" onClick={() => applyFormula(item.latex, true)}>填入</Button>
                          <Button size="small" type="text" danger onClick={() => handleDeleteSaved(item.id)}>删</Button>
                        </div>
                      </li>
                    ))}
                  </ul>
                )}
              </div>
            ),
          },
          {
            key: 'history',
            label: `最近使用 (${history.length})`,
            children: (
              <div className="library-body">
                {history.length === 0 ? (
                  <p className="empty-note">插入公式后会自动记录最近使用列表。</p>
                ) : (
                  <ul className="saved-list">
                    {history.map((expr, idx) => (
                      <li key={`${idx}-${expr}`} className="saved-item">
                        <code className="saved-code" title={expr} onClick={() => applyFormula(expr, true)} role="button" tabIndex={0}>
                          {expr}
                        </code>
                        <Button size="small" type="text" onClick={() => applyFormula(expr, true)}>填入</Button>
                      </li>
                    ))}
                  </ul>
                )}
              </div>
            ),
          },
        ]}
      />
    </section>
  );

  return (
    <ConfigProvider locale={zhCN} theme={THEME}>
      {msgCtx}
      <div className={`app-shell ${ribbonMode ? 'is-ribbon' : 'is-standalone'}`}>
        <header className="topbar">
          <div className="topbar-inner">
            <div className="brand">
              <span className="brand-mark" aria-hidden="true">∑</span>
              <span className="brand-name">Formula Editor</span>
              {ribbonMode ? (
                ribbonBadgeText && <Tag color="geekblue" style={{ margin: 0, fontSize: 11 }}>{ribbonBadgeText}</Tag>
              ) : (
                <Segmented
                  size="small"
                  value={workspaceView}
                  onChange={setWorkspaceView}
                  style={{ marginLeft: 8 }}
                  options={[
                    { label: '公式编辑', value: 'editor' },
                    { label: <span><FileSearchOutlined /> 文档体检与批处理</span>, value: 'inspector' },
                  ]}
                />
              )}
            </div>
            <Space size={6} wrap>
              {workspaceView === 'editor' && (
                <Button
                  size="small"
                  icon={<ScanOutlined />}
                  onClick={() => { setPastedImage(null); setOcrOpen(true); }}
                >
                  手写 / 识图
                </Button>
              )}
              <Button size="small" icon={<KeyOutlined />} onClick={() => setShortcutModalOpen(true)}>
                快捷键
              </Button>
              <Badge dot={hasUpdate} offset={[-2, 2]}>
                <Button size="small" icon={<CloudSyncOutlined />} onClick={() => setUpdateModalOpen(true)}>
                  v{appInfo.version}
                </Button>
              </Badge>
              <label className="sound-toggle">
                <span>按键音</span>
                <Switch size="small" checked={soundOn} onChange={handleSoundToggle} aria-label="切换编辑区按键音" />
              </label>
            </Space>
          </div>
        </header>

        {!ribbonMode && workspaceView === 'inspector' ? (
          <main className="inspector-container">
            <Suspense fallback={<div className="lazy-fallback"><Spin tip="加载文档体检工具..." /></div>}>
              <DocumentInspector
                defaultFont={style.font || 'Times New Roman'}
                defaultSize={style.fontSize || 12}
                onLoadEquation={(eqLatex) => {
                  setWorkspaceView('editor');
                  setTimeout(() => applyFormula(eqLatex, true), 40);
                  msgApi.info('已载入到公式编辑画布');
                }}
              />
            </Suspense>
          </main>
        ) : (
          <main className="workspace">
            <div className="editor-pane">
              {/* Card 1: Visual Formula Canvas + Directly Underneath Bidirectional LaTeX Source */}
              <section className="panel canvas-card" aria-label="可视化公式编辑与 LaTeX 源码">
                <div className="panel-head">
                  <div className="head-left">
                    <h2>公式编辑画布</h2>
                    <span className="head-hint">可视化排版 · 支持 Tab 跳转占位符</span>
                  </div>
                  <Space size={4} wrap>
                    <Tooltip title="撤销 (Ctrl+Z)">
                      <Button size="small" icon={<UndoOutlined />} onClick={() => runMathCommand('undo')} />
                    </Tooltip>
                    <Tooltip title="重做 (Ctrl+Y)">
                      <Button size="small" icon={<RedoOutlined />} onClick={() => runMathCommand('redo')} />
                    </Tooltip>
                    <Tooltip title="缩小画布字号">
                      <Button size="small" icon={<ZoomOutOutlined />} onClick={() => setZoom((z) => Math.max(1.0, +(z - 0.15).toFixed(2)))} />
                    </Tooltip>
                    <Tooltip title="放大画布字号">
                      <Button size="small" icon={<ZoomInOutlined />} onClick={() => setZoom((z) => Math.min(2.4, +(z + 0.15).toFixed(2)))} />
                    </Tooltip>
                    <Button size="small" onClick={() => applyFormula(EXAMPLE_LATEX, true)}>示例</Button>
                    <Button size="small" onClick={() => applyFormula('', true)}>清空</Button>
                  </Space>
                </div>

                <math-field
                  id="math-editor"
                  ref={mfRef}
                  style={{ fontSize: `${zoom}rem` }}
                  aria-label="可视化公式编辑框"
                />

                {/* Inline LaTeX Source directly below the visual canvas */}
                <div className="latex-inline-section">
                  <div className="latex-inline-head">
                    <div className="latex-head-left">
                      <label htmlFor="latex-source" className="latex-badge">LaTeX 源码</label>
                      <span className="latex-sync-note">双向实时同步 · 支持 \ce&#123;...&#125; 化学式与 \pu&#123;...&#125; 单位</span>
                    </div>
                    <Space size={4}>
                      <Tooltip title="从剪贴板粘贴 LaTeX 源码并立即预览">
                        <Button size="small" icon={<SnippetsOutlined />} onClick={pasteLatexFromClipboard}>
                          粘贴
                        </Button>
                      </Tooltip>
                      <Tooltip title="复制 LaTeX 源码 (Ctrl+Shift+C)">
                        <Button size="small" icon={<CopyOutlined />} onClick={copyLatex} disabled={!latex.trim()}>
                          复制
                        </Button>
                      </Tooltip>
                      <Tooltip title="复制 MathML（可直接粘贴到 Word / 网页）">
                        <Button size="small" icon={<CodeOutlined />} onClick={copyMathml} disabled={!latex.trim()}>
                          MathML
                        </Button>
                      </Tooltip>
                    </Space>
                  </div>
                  <Input.TextArea
                    id="latex-source"
                    className="latex-textarea"
                    autoSize={{ minRows: 2, maxRows: 4 }}
                    value={latex}
                    spellCheck={false}
                    placeholder="直接输入或粘贴 LaTeX / mhchem 源码，上方画布会立即渲染对应公式..."
                    onFocus={() => { editingLatexRef.current = true; }}
                    onBlur={() => { editingLatexRef.current = false; }}
                    onChange={handleLatexChange}
                  />
                </div>
              </section>

              {/* Card 2: Compact Searchable Symbol & Template Palette */}
              <section className="panel palette-card" aria-label="符号与公式结构面板">
                {searchResults ? (
                  <div className="palette-search-view">
                    <div className="palette-search-top">
                      <span className="group-label">搜索结果（{searchResults.length}）</span>
                      {paletteSearchInput}
                    </div>
                    <div className="palette-body">
                      {searchResults.length === 0 ? (
                        <p className="empty-note">未找到匹配的符号或模板，试试「偏导」「积分」「nabla」「向量」。</p>
                      ) : (
                        <div className="key-grid">
                          {searchResults.map((item) => (
                            <button
                              key={item.key}
                              type="button"
                              className="key-btn key-struct"
                              title={item.cmd}
                              onMouseDown={(e) => e.preventDefault()}
                              onClick={() => (item.replace ? applyFormula(item.cmd, true) : insertTemplate(item.cmd))}
                            >
                              <span className="key-glyph">{item.glyph}</span>
                              <span className="key-text">{item.label}</span>
                            </button>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>
                ) : (
                  <Tabs
                    size="small"
                    className="palette-tabs"
                    activeKey={paletteTab}
                    onChange={setPaletteTab}
                    tabBarExtraContent={paletteSearchInput}
                    items={[
                      {
                        key: 'structures',
                        label: '常用结构',
                        children: (
                          <div className="palette-body">
                            <div className="palette-stack">
                              {STRUCTURE_GROUPS.map((group) => (
                                <div key={group.name} className="palette-group">
                                  <span className="group-label">{group.name}</span>
                                  <div className="key-grid">
                                    {group.items.map((item) => (
                                      <button
                                        key={item.label}
                                        type="button"
                                        className="key-btn key-struct"
                                        title={`${item.label} (${item.cmd})`}
                                        onMouseDown={(e) => e.preventDefault()}
                                        onClick={() => insertTemplate(item.cmd)}
                                      >
                                        <span className="key-glyph">{item.glyph}</span>
                                        <span className="key-text">{item.label}</span>
                                      </button>
                                    ))}
                                  </div>
                                </div>
                              ))}
                            </div>
                          </div>
                        ),
                      },
                      {
                        key: 'matrix',
                        label: '矩阵与分段',
                        children: (
                          <div className="palette-body">
                            <div className="palette-stack">
                              <div className="matrix-builder">
                                <Select
                                  size="small"
                                  value={matrixEnv}
                                  onChange={setMatrixEnv}
                                  options={MATRIX_TYPES}
                                  style={{ width: 150 }}
                                />
                                <Space size={4}>
                                  <InputNumber size="small" min={1} max={6} value={matrixRows} onChange={(v) => setMatrixRows(v || 2)} style={{ width: 54 }} />
                                  <span>×</span>
                                  <InputNumber size="small" min={1} max={6} value={matrixCols} onChange={(v) => setMatrixCols(v || 2)} style={{ width: 54 }} />
                                </Space>
                                <Button
                                  size="small"
                                  type="primary"
                                  onMouseDown={(e) => e.preventDefault()}
                                  onClick={() => insertTemplate(buildMatrixLatex(matrixEnv, matrixRows, matrixCols))}
                                >
                                  插入 {matrixRows}×{matrixCols} 矩阵
                                </Button>
                              </div>
                              <div className="palette-group">
                                <span className="group-label">快捷矩阵与多行结构</span>
                                <div className="key-grid">
                                  <button type="button" className="key-btn" onMouseDown={(e) => e.preventDefault()} onClick={() => insertTemplate(buildMatrixLatex('pmatrix', 2, 2))}>2×2 ( )</button>
                                  <button type="button" className="key-btn" onMouseDown={(e) => e.preventDefault()} onClick={() => insertTemplate(buildMatrixLatex('bmatrix', 3, 3))}>3×3 [ ]</button>
                                  <button type="button" className="key-btn" onMouseDown={(e) => e.preventDefault()} onClick={() => insertTemplate(buildMatrixLatex('vmatrix', 2, 2))}>2×2 行列式</button>
                                  <button type="button" className="key-btn" onMouseDown={(e) => e.preventDefault()} onClick={() => insertTemplate('\\begin{cases}#? & #? \\\\ #? & #?\\end{cases}')}>分段函数 cases</button>
                                  <button type="button" className="key-btn" onMouseDown={(e) => e.preventDefault()} onClick={() => insertTemplate('\\begin{aligned}#? &= #? \\\\ #? &= #?\\end{aligned}')}>等号对齐方程组</button>
                                </div>
                              </div>
                            </div>
                          </div>
                        ),
                      },
                      {
                        key: 'greek',
                        label: '希腊字母',
                        children: (
                          <div className="palette-body">
                            <div className="palette-stack">
                              <div className="palette-group">
                                <span className="group-label">小写希腊字母</span>
                                <div className="key-grid">
                                  {GREEK_LOWER.map(([glyph, cmd]) => (
                                    <button
                                      key={cmd}
                                      type="button"
                                      className="key-btn key-sym"
                                      title={cmd}
                                      onMouseDown={(e) => e.preventDefault()}
                                      onClick={() => insertTemplate(cmd)}
                                    >
                                      {glyph}
                                    </button>
                                  ))}
                                </div>
                              </div>
                              <div className="palette-group">
                                <span className="group-label">大写希腊字母</span>
                                <div className="key-grid">
                                  {GREEK_UPPER.map(([glyph, cmd]) => (
                                    <button
                                      key={cmd}
                                      type="button"
                                      className="key-btn key-sym"
                                      title={cmd}
                                      onMouseDown={(e) => e.preventDefault()}
                                      onClick={() => insertTemplate(cmd)}
                                    >
                                      {glyph}
                                    </button>
                                  ))}
                                </div>
                              </div>
                            </div>
                          </div>
                        ),
                      },
                      {
                        key: 'operators',
                        label: '运算与关系',
                        children: (
                          <div className="palette-body">
                            <div className="palette-stack">
                              {OPERATOR_GROUPS.map((grp) => (
                                <div key={grp.name} className="palette-group">
                                  <span className="group-label">{grp.name}</span>
                                  <div className="key-grid">
                                    {grp.items.map(([glyph, cmd]) => (
                                      <button
                                        key={cmd}
                                        type="button"
                                        className="key-btn key-sym"
                                        title={cmd}
                                        onMouseDown={(e) => e.preventDefault()}
                                        onClick={() => insertTemplate(cmd)}
                                      >
                                        {glyph}
                                      </button>
                                    ))}
                                  </div>
                                </div>
                              ))}
                            </div>
                          </div>
                        ),
                      },
                      {
                        key: 'chem',
                        label: <span><ExperimentOutlined /> 化学</span>,
                        children: (
                          <div className="palette-body">
                            <Suspense fallback={<Spin size="small" />}>
                              <ChemPanel
                                onApply={(tex) => applyFormula(tex, true)}
                                onInsert={(tex) => insertTemplate(tex)}
                              />
                            </Suspense>
                          </div>
                        ),
                      },
                      {
                        key: 'presets',
                        label: '经典模板',
                        children: (
                          <div className="palette-body">
                            <div className="key-grid">
                              {MATH_PRESETS.map((preset) => (
                                <button
                                  key={preset.name}
                                  type="button"
                                  className="key-btn"
                                  title={preset.latex}
                                  onClick={() => applyFormula(preset.latex, true)}
                                >
                                  {preset.name}
                                </button>
                              ))}
                            </div>
                          </div>
                        ),
                      },
                    ]}
                  />
                )}
              </section>
            </div>

            {/* Right Sidebar: Action / Output + Formula Style + Saved/Recent Formulas */}
            <aside className="sidebar-col" aria-label="操作与样式侧边栏">
              {ribbonMode ? (
                <RibbonPane
                  latex={latex}
                  applyFormula={applyFormula}
                  style={style}
                  setStyle={setStyle}
                  onReady={() => setRibbonLoading(false)}
                  onContextChange={setRibbonContext}
                  onSessionReset={handleRibbonSessionReset}
                  actionRef={ribbonActionRef}
                  onSubmitted={recordHistory}
                />
              ) : (
                <section className="panel office-pane" aria-label="Office 输出设置">
                  <h2 className="aside-title">Office 输出</h2>
                  <div className="field">
                    <span className="field-label">目标程序</span>
                    <Segmented
                      block
                      size="small"
                      value={host}
                      onChange={handleHostChange}
                      options={[{ label: 'Word (.docx)', value: 'word' }, { label: 'PowerPoint (.pptx)', value: 'powerpoint' }]}
                    />
                  </div>

                  <div className="field">
                    <span className="field-label">操作模式</span>
                    <Segmented
                      block
                      size="small"
                      value={mode}
                      onChange={(nextMode) => { setMode(nextMode); setFeedback(null); }}
                      options={[{ label: '插入到当前 Office', value: 'active' }, { label: '导出文档文件', value: 'file' }]}
                    />
                  </div>

                  {mode === 'active' ? (
                    <div className="mode-box">
                      {host === 'word'
                        ? '将公式直接插入到当前桌面已打开 Word 文档的光标位置。'
                        : '将公式直接插入到当前桌面已打开 PowerPoint 中选中的幻灯片。'}
                    </div>
                  ) : (
                    <div className="file-config">
                      <div className="field">
                        <label htmlFor="office-file" className="field-label">已有文档（可选）</label>
                        <div className="file-box">
                          <input
                            key={host}
                            ref={fileInputRef}
                            id="office-file"
                            type="file"
                            accept={ext}
                            className="file-input"
                            onChange={handleFileChange}
                          />
                          {uploadedFile && (
                            <div className="file-picked">
                              <span className="file-name" title={uploadedFile.name}>{uploadedFile.name}</span>
                              <Button size="small" onClick={clearUploadedFile}>移除</Button>
                            </div>
                          )}
                        </div>
                      </div>

                      {host === 'word' ? (
                        <>
                          <div className="field">
                            <label htmlFor="word-paragraph" className="field-label">正文段落位置（可选，从 1 开始）</label>
                            <InputNumber
                              id="word-paragraph"
                              size="small"
                              min={1}
                              precision={0}
                              value={paragraph}
                              onChange={setParagraph}
                              placeholder="留空则在文末追加"
                              style={{ width: '100%' }}
                            />
                          </div>
                          <div className="field">
                            <span className="field-label">公式排版与编号</span>
                            <Select
                              size="small"
                              value={numberingMode}
                              onChange={setNumberingMode}
                              options={[
                                { value: 'none', label: '无编号（行内 / 段间）' },
                                { value: 'plain', label: '右编号 · 顺序 (1), (2)' },
                                { value: 'chapter', label: '右编号 · 章节编号 (1.1)' },
                                { value: 'heading', label: '右编号 · 联动标题1 (STYLEREF)' },
                              ]}
                            />
                          </div>
                          {numberingMode === 'none' && (
                            <div className="field">
                              <Segmented
                                block
                                size="small"
                                value={wordLayout}
                                onChange={setWordLayout}
                                options={[
                                  { label: '段间居中', value: 'display' },
                                  { label: '行内公式', value: 'inline' },
                                ]}
                              />
                            </div>
                          )}
                          {(numberingMode === 'chapter' || numberingMode === 'heading') && (
                            <div className="xy-grid">
                              {numberingMode === 'chapter' && (
                                <div className="field">
                                  <span className="field-label">章节号</span>
                                  <InputNumber
                                    size="small"
                                    min={1}
                                    precision={0}
                                    value={chapterNum}
                                    onChange={(v) => setChapterNum(v || 1)}
                                    style={{ width: '100%' }}
                                  />
                                </div>
                              )}
                              <div className="field">
                                <span className="field-label">分隔符</span>
                                <Select
                                  size="small"
                                  value={chapterSep}
                                  onChange={setChapterSep}
                                  options={[
                                    { value: '.', label: '点号 (1.1)' },
                                    { value: '-', label: '短横 (1-1)' },
                                  ]}
                                />
                              </div>
                            </div>
                          )}
                          {numberingMode !== 'none' && (
                            <div className="field">
                              <span className="field-label">交叉引用书签标签（可选）</span>
                              <Input
                                size="small"
                                value={bookmarkLabel}
                                onChange={(e) => setBookmarkLabel(e.target.value)}
                                placeholder="例如 eq:gauss（留空自动生成 EQ_1）"
                              />
                            </div>
                          )}
                        </>
                      ) : (
                        <>
                          <div className="field">
                            <label htmlFor="ppt-slide" className="field-label">幻灯片页码（从 1 开始）</label>
                            <InputNumber
                              id="ppt-slide"
                              size="small"
                              min={1}
                              precision={0}
                              value={uploadedFile ? slide : 1}
                              disabled={!uploadedFile}
                              onChange={setSlide}
                              onBlur={() => { if (slide == null) setSlide(1); }}
                              style={{ width: '100%' }}
                            />
                          </div>
                          <div className="xy-grid">
                            <div className="field">
                              <label htmlFor="ppt-x" className="field-label">X 偏移（英寸）</label>
                              <InputNumber
                                id="ppt-x"
                                size="small"
                                min={0}
                                step={0.1}
                                value={offsetX}
                                onChange={setOffsetX}
                                onBlur={() => { if (offsetX == null) setOffsetX(0.5); }}
                                style={{ width: '100%' }}
                              />
                            </div>
                            <div className="field">
                              <label htmlFor="ppt-y" className="field-label">Y 偏移（英寸）</label>
                              <InputNumber
                                id="ppt-y"
                                size="small"
                                min={0}
                                step={0.1}
                                value={offsetY}
                                onChange={setOffsetY}
                                onBlur={() => { if (offsetY == null) setOffsetY(0.5); }}
                                style={{ width: '100%' }}
                              />
                            </div>
                          </div>
                        </>
                      )}
                    </div>
                  )}

                  {mode === 'active' && host === 'powerpoint' && (
                    <p className="clipboard-note" role="note">提示：向运行中的 PowerPoint 插入公式会临时使用系统剪贴板。</p>
                  )}

                  <Button type="primary" block loading={submitting} disabled={submitting || !latex.trim()} onClick={handleSubmit}>
                    {submitLabel}
                  </Button>

                  <div className="feedback-slot" aria-live="polite">
                    {feedback && (
                      <Alert type={feedback.type} message={feedback.text} showIcon closable onClose={() => setFeedback(null)} />
                    )}
                  </div>
                </section>
              )}

              <section className="panel style-card" aria-label="公式字体与字号样式">
                <div className="panel-head" style={{ marginBottom: 8 }}>
                  <h2>公式字体与样式</h2>
                </div>
                <StylePicker value={style} onChange={setStyle} disabled={ribbonLoading} compact />
              </section>

              {savedAndHistoryCard}
            </aside>
          </main>
        )}

        {ocrOpen && (
          <Suspense fallback={null}>
            <OcrPanel
              open={ocrOpen}
              initialImage={pastedImage}
              onClose={() => { setOcrOpen(false); setPastedImage(null); }}
              onApply={(val) => applyFormula(val, true)}
              onInsert={(val) => insertTemplate(val)}
            />
          </Suspense>
        )}

        {updateModalOpen && (
          <Suspense fallback={null}>
            <UpdateModal
              open={updateModalOpen}
              initialInfo={appInfo}
              onClose={() => setUpdateModalOpen(false)}
              onInfoChange={(next) => setAppInfo((prev) => ({ ...prev, ...next }))}
            />
          </Suspense>
        )}

        <Modal
          open={shortcutModalOpen}
          onCancel={() => setShortcutModalOpen(false)}
          title="编辑器快捷键速查"
          footer={null}
          width={560}
        >
          <Table
            size="small"
            pagination={false}
            rowKey="keys"
            dataSource={SHORTCUTS}
            columns={[
              {
                title: '快捷键',
                dataIndex: 'keys',
                width: 170,
                render: (k) => <Tag color="geekblue">{k}</Tag>,
              },
              { title: '功能说明', dataIndex: 'desc' },
              { title: '范围', dataIndex: 'scope', width: 95 },
            ]}
          />
        </Modal>
      </div>
    </ConfigProvider>
  );
}

createRoot(document.getElementById('root')).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>,
);
