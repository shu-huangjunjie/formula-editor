import React, { useCallback, useEffect, useRef, useState } from 'react';
import { Alert, Button, Collapse, Input, Modal, Segmented, Space, Tabs, Tag } from 'antd';
import {
  CameraOutlined,
  ClearOutlined,
  DesktopOutlined,
  EditOutlined,
  RollbackOutlined,
  ScanOutlined,
  UploadOutlined,
} from '@ant-design/icons';

const VISION_STORAGE_KEY = 'formula-editor.ocr-vision.v1';

function loadVisionConfig() {
  try {
    return JSON.parse(localStorage.getItem(VISION_STORAGE_KEY) || '{}') || {};
  } catch {
    return {};
  }
}

export default function OcrPanel({ open, initialImage, onClose, onApply, onInsert }) {
  const [tab, setTab] = useState('image');
  const [statusInfo, setStatusInfo] = useState(null);
  const [engine, setEngine] = useState('local');
  const [visionCfg, setVisionCfg] = useState(loadVisionConfig);
  const [previewUrl, setPreviewUrl] = useState('');
  const [imageFile, setImageFile] = useState(null);
  const [penSize, setPenSize] = useState(4);
  const [strokes, setStrokes] = useState([]);
  const [recognizing, setRecognizing] = useState(false);
  const [inkLaunching, setInkLaunching] = useState(false);
  const [result, setResult] = useState(null);
  const [error, setError] = useState('');

  const canvasRef = useRef(null);
  const drawingRef = useRef(false);
  const currentStrokeRef = useRef([]);
  const fileInputRef = useRef(null);
  const previewMfRef = useRef(null);
  const previewUrlRef = useRef('');
  const lastInitialImageRef = useRef(null);
  const runOcrRef = useRef(null);

  useEffect(() => {
    previewUrlRef.current = previewUrl;
  }, [previewUrl]);

  // Revoke ObjectURL on unmount to avoid leaking blob URLs
  useEffect(() => () => {
    if (previewUrlRef.current) URL.revokeObjectURL(previewUrlRef.current);
  }, []);

  useEffect(() => {
    if (!open) return;
    fetch('/api/ocr/status')
      .then((r) => r.json())
      .then((d) => { if (d?.ok) setStatusInfo(d); })
      .catch(() => {});
  }, [open]);

  const redrawCanvas = useCallback((allStrokes) => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.strokeStyle = '#111827';
    for (const stroke of allStrokes) {
      if (!stroke.points.length) continue;
      ctx.lineWidth = stroke.width;
      ctx.beginPath();
      const [first, ...rest] = stroke.points;
      ctx.moveTo(first.x, first.y);
      if (rest.length === 0) {
        ctx.lineTo(first.x + 0.1, first.y + 0.1);
      } else {
        for (let i = 0; i < rest.length; i++) {
          const prev = i === 0 ? first : rest[i - 1];
          const curr = rest[i];
          const mx = (prev.x + curr.x) / 2;
          const my = (prev.y + curr.y) / 2;
          ctx.quadraticCurveTo(prev.x, prev.y, mx, my);
        }
        const last = rest[rest.length - 1];
        ctx.lineTo(last.x, last.y);
      }
      ctx.stroke();
    }
  }, []);

  useEffect(() => {
    if (open && tab === 'handwriting') {
      const id = requestAnimationFrame(() => redrawCanvas(strokes));
      return () => cancelAnimationFrame(id);
    }
  }, [open, tab, strokes, redrawCanvas]);

  useEffect(() => {
    const mf = previewMfRef.current;
    if (mf && typeof mf.setValue === 'function') {
      try {
        mf.setValue(result?.latex || '', { silenceNotifications: true });
      } catch {
        // Ignore partial LaTeX
      }
    }
  }, [result?.latex]);

  const runOcr = useCallback(async ({ file, dataUrl, isHandwriting }) => {
    setRecognizing(true);
    setError('');
    try {
      const fd = new FormData();
      if (file) fd.append('image', file);
      if (dataUrl) fd.append('imageData', dataUrl);
      if (isHandwriting) fd.append('handwriting', '1');
      fd.append('engine', engine);
      if (engine === 'vision') {
        if (visionCfg.apiUrl) fd.append('apiUrl', visionCfg.apiUrl);
        if (visionCfg.apiKey) fd.append('apiKey', visionCfg.apiKey);
        if (visionCfg.model) fd.append('model', visionCfg.model);
      }
      const res = await fetch('/api/ocr', {
        method: 'POST',
        headers: { 'X-Formula-Editor': '1' },
        body: fd,
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || !data?.ok) {
        throw new Error(data?.error || `识别失败（HTTP ${res.status}）`);
      }
      setResult(data);
    } catch (err) {
      setError(err?.message || '公式识别失败，请重试。');
    } finally {
      setRecognizing(false);
    }
  }, [engine, visionCfg]);
  runOcrRef.current = runOcr;

  const acceptImageFile = useCallback((file) => {
    if (!file) return;
    setImageFile(file);
    setResult(null);
    setError('');
    const url = URL.createObjectURL(file);
    setPreviewUrl((prev) => {
      if (prev) URL.revokeObjectURL(prev);
      return url;
    });
    runOcrRef.current?.({ file, isHandwriting: false });
  }, []);

  // Only fire once per newly pasted initialImage (never on engine or visionCfg keystrokes!)
  useEffect(() => {
    if (open && initialImage && initialImage !== lastInitialImageRef.current) {
      lastInitialImageRef.current = initialImage;
      setTab('image');
      acceptImageFile(initialImage);
    }
    if (!open) {
      lastInitialImageRef.current = null;
    }
  }, [open, initialImage, acceptImageFile]);

  const handlePaste = useCallback((e) => {
    if (!open) return;
    const items = e.clipboardData?.items;
    if (!items) return;
    for (const item of items) {
      if (item.type?.startsWith('image/')) {
        const file = item.getAsFile();
        if (file) {
          e.preventDefault();
          setTab('image');
          acceptImageFile(file);
          return;
        }
      }
    }
  }, [open, acceptImageFile]);

  useEffect(() => {
    if (!open) return;
    window.addEventListener('paste', handlePaste);
    return () => window.removeEventListener('paste', handlePaste);
  }, [open, handlePaste]);

  const getPoint = (e) => {
    const canvas = canvasRef.current;
    const rect = canvas.getBoundingClientRect();
    const scaleX = canvas.width / rect.width;
    const scaleY = canvas.height / rect.height;
    return {
      x: (e.clientX - rect.left) * scaleX,
      y: (e.clientY - rect.top) * scaleY,
    };
  };

  const onPointerDown = (e) => {
    e.preventDefault();
    canvasRef.current?.setPointerCapture?.(e.pointerId);
    drawingRef.current = true;
    const pt = getPoint(e);
    currentStrokeRef.current = [pt];
    const next = [...strokes, { width: penSize * 2, points: [pt] }];
    redrawCanvas(next);
  };

  const onPointerMove = (e) => {
    if (!drawingRef.current) return;
    e.preventDefault();
    const pt = getPoint(e);
    currentStrokeRef.current.push(pt);
    redrawCanvas([...strokes, { width: penSize * 2, points: currentStrokeRef.current }]);
  };

  const onPointerUp = (e) => {
    if (!drawingRef.current) return;
    drawingRef.current = false;
    try { canvasRef.current?.releasePointerCapture?.(e.pointerId); } catch {}
    if (currentStrokeRef.current.length) {
      const committed = [...strokes, { width: penSize * 2, points: [...currentStrokeRef.current] }];
      setStrokes(committed);
      currentStrokeRef.current = [];
    }
  };

  const recognizeHandwriting = () => {
    if (!strokes.length || !canvasRef.current) {
      setError('请先在画板上书写公式。');
      return;
    }
    const dataUrl = canvasRef.current.toDataURL('image/png');
    runOcr({ dataUrl, isHandwriting: true });
  };

  const launchWindowsInk = async () => {
    setInkLaunching(true);
    setError('');
    try {
      const res = await fetch('/api/ocr/ink', {
        method: 'POST',
        headers: { 'X-Formula-Editor': '1' },
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || !data?.ok) {
        throw new Error(data?.error || `启动 Windows 手写面板失败（HTTP ${res.status}）`);
      }
      if (!data.cancelled && data.latex) {
        setResult(data);
      }
    } catch (err) {
      setError(err?.message || '启动 Windows 原生手写数学面板失败');
    } finally {
      setInkLaunching(false);
    }
  };

  const updateVisionCfg = (patch) => {
    const next = { ...visionCfg, ...patch };
    setVisionCfg(next);
    try { localStorage.setItem(VISION_STORAGE_KEY, JSON.stringify(next)); } catch {}
  };

  const handleClose = () => {
    setError('');
    onClose?.();
  };

  return (
    <Modal
      open={open}
      onCancel={handleClose}
      title="手写与图片公式识别（OCR）"
      width={720}
      footer={null}
      destroyOnClose={false}
    >
      <div className="ocr-shell">
        <div className="ocr-topbar">
          <Segmented
            size="small"
            value={engine}
            onChange={setEngine}
            options={[
              {
                label: statusInfo?.localAvailable ? '本地离线引擎 (ONNX)' : '本地离线引擎 (未就绪)',
                value: 'local',
                disabled: statusInfo && !statusInfo.localAvailable,
              },
              { label: '自定义视觉 API', value: 'vision' },
            ]}
          />
          <span className="meta-note">支持任意位置按 Ctrl+V 直接粘贴截图</span>
        </div>

        {engine === 'vision' && (
          <Collapse
            size="small"
            defaultActiveKey={['vision']}
            items={[{
              key: 'vision',
              label: '视觉模型 API 配置（OpenAI 兼容接口，仅保存在本地浏览器）',
              children: (
                <div className="ocr-vision-grid">
                  <Input
                    size="small"
                    placeholder="API URL，例如 https://api.openai.com/v1/chat/completions"
                    value={visionCfg.apiUrl || ''}
                    onChange={(e) => updateVisionCfg({ apiUrl: e.target.value })}
                  />
                  <Input.Password
                    size="small"
                    placeholder="API Key"
                    value={visionCfg.apiKey || ''}
                    onChange={(e) => updateVisionCfg({ apiKey: e.target.value })}
                  />
                  <Input
                    size="small"
                    placeholder="模型名，例如 gpt-4o-mini"
                    value={visionCfg.model || ''}
                    onChange={(e) => updateVisionCfg({ model: e.target.value })}
                  />
                </div>
              ),
            }]}
          />
        )}

        <Tabs
          activeKey={tab}
          onChange={(k) => { setTab(k); setError(''); }}
          items={[
            {
              key: 'image',
              label: <span><CameraOutlined /> 图片 / 截图识别</span>,
              children: (
                <div className="ocr-pane">
                  <div
                    className="ocr-dropzone"
                    onDragOver={(e) => e.preventDefault()}
                    onDrop={(e) => {
                      e.preventDefault();
                      const file = e.dataTransfer?.files?.[0];
                      if (file) acceptImageFile(file);
                    }}
                    onClick={() => fileInputRef.current?.click()}
                  >
                    <input
                      ref={fileInputRef}
                      type="file"
                      accept="image/png,image/jpeg,image/webp,image/bmp"
                      style={{ display: 'none' }}
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        if (f) acceptImageFile(f);
                        e.target.value = '';
                      }}
                    />
                    {previewUrl ? (
                      <img src={previewUrl} alt="待识别公式图片" className="ocr-preview-img" />
                    ) : (
                      <div className="ocr-drop-hint">
                        <UploadOutlined style={{ fontSize: 22 }} />
                        <div>点击选择图片、拖入截图，或直接按 <strong>Ctrl + V</strong> 粘贴公式截图</div>
                        <div className="meta-note">自动支持透明背景与深色截图反相</div>
                      </div>
                    )}
                  </div>
                  <div className="ocr-actions">
                    <Button
                      type="primary"
                      icon={<ScanOutlined />}
                      loading={recognizing}
                      disabled={!imageFile}
                      onClick={() => runOcr({ file: imageFile, isHandwriting: false })}
                    >
                      重新识别图片
                    </Button>
                    <Button
                      icon={<UploadOutlined />}
                      onClick={() => fileInputRef.current?.click()}
                    >
                      更换图片
                    </Button>
                  </div>
                </div>
              ),
            },
            {
              key: 'handwriting',
              label: <span><EditOutlined /> 手写画板</span>,
              children: (
                <div className="ocr-pane">
                  <div className="hw-toolbar">
                    <Space size="small">
                      <span className="group-label">笔触粗细</span>
                      <Segmented
                        size="small"
                        value={penSize}
                        onChange={setPenSize}
                        options={[
                          { label: '细', value: 2.5 },
                          { label: '中', value: 4 },
                          { label: '粗', value: 6 },
                        ]}
                      />
                    </Space>
                    <Space size="small">
                      {statusInfo?.windowsInkAvailable && (
                        <Button
                          size="small"
                          type="primary"
                          ghost
                          icon={<DesktopOutlined />}
                          loading={inkLaunching}
                          onClick={launchWindowsInk}
                        >
                          Windows 原生手写面板
                        </Button>
                      )}
                      <Button
                        size="small"
                        icon={<RollbackOutlined />}
                        disabled={!strokes.length}
                        onClick={() => setStrokes((prev) => prev.slice(0, -1))}
                      >
                        撤销一笔
                      </Button>
                      <Button
                        size="small"
                        icon={<ClearOutlined />}
                        disabled={!strokes.length}
                        onClick={() => { setStrokes([]); setResult(null); }}
                      >
                        清空画板
                      </Button>
                    </Space>
                  </div>
                  <canvas
                    ref={canvasRef}
                    width={1280}
                    height={420}
                    className="hw-canvas"
                    onPointerDown={onPointerDown}
                    onPointerMove={onPointerMove}
                    onPointerUp={onPointerUp}
                    onPointerCancel={onPointerUp}
                  />
                  <div className="ocr-actions">
                    <Button
                      type="primary"
                      icon={<ScanOutlined />}
                      loading={recognizing}
                      disabled={!strokes.length}
                      onClick={recognizeHandwriting}
                    >
                      识别手写画板
                    </Button>
                    <span className="meta-note">
                      {statusInfo?.windowsInkAvailable
                        ? '推荐对潦草手写使用「Windows 原生手写面板」，直接返回精确 MathML'
                        : '使用鼠标、触控板或手写笔书写，尽量留出清晰间隔'}
                    </span>
                  </div>
                </div>
              ),
            },
          ]}
        />

        {error && <Alert type="error" showIcon message={error} closable onClose={() => setError('')} />}

        {result && (
          <div className="ocr-result-box">
            <div className="panel-head">
              <div className="title-with-tag">
                <strong>识别结果</strong>
                <Tag color="blue">{result.engine}</Tag>
                <Tag>{result.elapsed}s</Tag>
                {result.validOmml ? <Tag color="green">可转原生公式</Tag> : <Tag color="orange">请微调 LaTeX</Tag>}
              </div>
              <Space size="small">
                <Button
                  size="small"
                  onClick={() => { onInsert?.(result.latex); handleClose(); }}
                  disabled={!result.latex?.trim()}
                >
                  追加到画布
                </Button>
                <Button
                  size="small"
                  type="primary"
                  onClick={() => { onApply?.(result.latex); handleClose(); }}
                  disabled={!result.latex?.trim()}
                >
                  替换画布公式
                </Button>
              </Space>
            </div>
            <math-field ref={previewMfRef} read-only class="ocr-math-preview" />
            <Input.TextArea
              size="small"
              rows={2}
              className="latex-textarea"
              value={result.latex}
              onChange={(e) => setResult((prev) => ({ ...prev, latex: e.target.value }))}
            />
          </div>
        )}
      </div>
    </Modal>
  );
}
