import React, { useCallback, useEffect, useState } from 'react';
import { Alert, Button, Tag } from 'antd';
import { CheckOutlined, CloseOutlined } from '@ant-design/icons';

const LAYOUT_LABELS = {
  inline: '行内公式',
  display: '段间居中',
  numbered: '右编号 (1)',
  chapter: '章节编号 (1.1)',
};

export default function RibbonPane({
  latex,
  applyFormula,
  style,
  setStyle,
  onReady,
  onContextChange,
  actionRef,
  onSubmitted,
  onSessionReset,
}) {
  const setStyleRef = React.useRef(setStyle);
  setStyleRef.current = setStyle;
  const onReadyRef = React.useRef(onReady);
  onReadyRef.current = onReady;
  const onContextRef = React.useRef(onContextChange);
  onContextRef.current = onContextChange;
  const onSubmittedRef = React.useRef(onSubmitted);
  onSubmittedRef.current = onSubmitted;
  const onSessionResetRef = React.useRef(onSessionReset);
  onSessionResetRef.current = onSessionReset;
  const applyRef = React.useRef(applyFormula);
  applyRef.current = applyFormula;
  const inflightRef = React.useRef(false);

  const [info, setInfo] = useState(null);
  const [loading, setLoading] = useState(true);
  const [status, setStatus] = useState('idle');
  const [error, setError] = useState('');

  const hydrateSession = useCallback((data, focusEditor = false) => {
    inflightRef.current = false;
    setInfo(data);
    setStatus('idle');
    setError('');
    setLoading(false);
    onSessionResetRef.current?.();
    onContextRef.current?.(data);
    applyRef.current(data.latex ?? '', focusEditor);
    setStyleRef.current?.({
      font: data.font || null,
      fontSize: data.fontSize != null && data.fontSize !== '' ? data.fontSize : null,
    });
    onReadyRef.current?.();
  }, []);

  // Register instant session handoff hook for the persistent warm daemon (zero page reload).
  useEffect(() => {
    window.__formulaEditorOpenSession = (payload) => {
      if (payload && typeof payload === 'object') {
        hydrateSession(payload, true);
      }
    };
    return () => {
      delete window.__formulaEditorOpenSession;
    };
  }, [hydrateSession]);

  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const res = await fetch('/api/ribbon');
        const data = await res.json().catch(() => null);
        if (!res.ok || !data) throw new Error(data?.error || data?.detail || `加载失败 (${res.status})`);
        if (cancelled) return;
        hydrateSession(data, !data.idle);
      } catch (err) {
        if (!cancelled) {
          setError(err?.message || '无法加载 Office 上下文');
          setLoading(false);
          onReadyRef.current?.();
        }
      }
    })();
    return () => { cancelled = true; };
  }, [hydrateSession]);

  const submit = useCallback(async (action) => {
    if (inflightRef.current || status !== 'idle' || (action === 'apply' && (loading || !info || info.idle))) return;
    inflightRef.current = true;
    setStatus(action);
    setError('');
    try {
      const body = new FormData();
      body.append('action', action);
      body.append('latex', latex || '');
      body.append('font', style?.font != null ? String(style.font) : '');
      body.append('fontSize', style?.fontSize != null ? String(style.fontSize) : '');
      if (info?.sessionId) body.append('sessionId', String(info.sessionId));
      const res = await fetch('/api/ribbon', { method: 'POST', headers: { 'X-Formula-Editor': '1' }, body });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || data?.ok === false) throw new Error(data?.error || data?.detail || `操作失败 (${res.status})`);
      if (action === 'apply' && latex?.trim()) onSubmittedRef.current?.(latex);
      setStatus('done');
    } catch (err) {
      inflightRef.current = false;
      setStatus('idle');
      setError(err?.message || '提交失败，请重试或取消');
    }
  }, [info, latex, loading, status, style]);

  useEffect(() => {
    if (actionRef) {
      actionRef.current = {
        apply: () => submit('apply'),
        cancel: () => submit('cancel'),
      };
    }
  }, [actionRef, submit]);

  const hostKey = String(info?.host || '').toLowerCase();
  const hostLabel = hostKey.includes('power') || hostKey === 'ppt'
    ? 'PowerPoint'
    : hostKey.includes('word')
      ? 'Word 文档'
      : info?.host || 'Office';
  const isEdit = String(info?.mode || '').toLowerCase() === 'edit';
  const modeLabel = isEdit ? '编辑选中公式' : '插入新公式';
  const layoutText = !isEdit && info?.layout ? LAYOUT_LABELS[info.layout] || '' : '';

  return (
    <section className="panel ribbon-action-card" aria-label="Office 操作">
      <div className="ribbon-card-head">
        <div className="ribbon-host-title">
          <strong>{loading ? '正在连接 Office…' : info ? `${hostLabel} · ${modeLabel}` : 'Office 连接失败'}</strong>
          {layoutText && <Tag color="blue" style={{ margin: 0, fontSize: 11 }}>{layoutText}</Tag>}
        </div>
      </div>

      {error && <Alert type="error" showIcon message={error} style={{ padding: '6px 10px', fontSize: 12 }} />}

      <div className="ribbon-btn-row">
        <Button
          type="primary"
          size="middle"
          icon={<CheckOutlined />}
          block
          loading={status === 'apply'}
          disabled={loading || status !== 'idle' || !info || info.idle}
          onClick={() => submit('apply')}
        >
          {isEdit ? '应用修改' : '插入公式'}
        </Button>
        <Button
          size="middle"
          icon={<CloseOutlined />}
          loading={status === 'cancel'}
          disabled={status !== 'idle'}
          onClick={() => submit('cancel')}
          style={{ minWidth: 84 }}
        >
          取消
        </Button>
      </div>

      <div className="shortcut-chips">
        <span><code>Ctrl+Enter</code> {isEdit ? '应用' : '插入'}</span>
        <span><code>Esc</code> 取消</span>
        <span><code>Ctrl+V</code> 截图识别</span>
        <span><code>Ctrl+F</code> 分式</span>
        <span><code>Ctrl+R</code> 根号</span>
      </div>
    </section>
  );
}
