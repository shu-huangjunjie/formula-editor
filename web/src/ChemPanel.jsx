import React, { useEffect, useRef, useState } from 'react';
import { Alert, Button, Input, Space, Tag } from 'antd';
import { CHEM_ARROWS, CHEM_COMMON_SPECIES, CHEM_PRESETS, CHEM_SNIPPETS } from './symbols.js';

export default function ChemPanel({ onApply, onInsert }) {
  const [chem, setChem] = useState('2H2 + O2 ->[\\Delta] 2H2O');
  const [expanded, setExpanded] = useState('');
  const [error, setError] = useState('');
  const previewRef = useRef(null);

  useEffect(() => {
    const trimmed = chem.trim();
    if (!trimmed) {
      setExpanded('');
      setError('');
      return;
    }
    const timer = setTimeout(async () => {
      try {
        const fd = new FormData();
        fd.append('chem', trimmed);
        const res = await fetch('/api/chem/preview', {
          method: 'POST',
          headers: { 'X-Formula-Editor': '1' },
          body: fd,
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok || !data?.ok) {
          throw new Error(data?.error || '化学式语法有误');
        }
        setExpanded(data.expanded || '');
        setError('');
      } catch (err) {
        setError(err?.message || '化学式解析失败');
      }
    }, 180);
    return () => clearTimeout(timer);
  }, [chem]);

  useEffect(() => {
    const mf = previewRef.current;
    if (mf && typeof mf.setValue === 'function') {
      try {
        mf.setValue(expanded || '', { silenceNotifications: true });
      } catch {
        // Ignore partial expression
      }
    }
  }, [expanded]);

  const appendSnippet = (snippet) => {
    setChem((prev) => prev + snippet);
  };

  return (
    <div className="chem-panel">
      <div className="chem-input-row">
        <Input
          size="small"
          value={chem}
          onChange={(e) => setChem(e.target.value)}
          placeholder="输入 mhchem 化学式，如 2H2 + O2 ->[\Delta] 2H2O 或 Fe^{2+} + SO4^{2-}"
          addonBefore="\ce{"
          addonAfter="}"
        />
        <Space size={6}>
          <Button
            size="small"
            type="primary"
            disabled={!expanded}
            onClick={() => onApply?.(expanded)}
          >
            填入画布
          </Button>
          <Button
            size="small"
            disabled={!expanded}
            onClick={() => onInsert?.(expanded)}
          >
            追加
          </Button>
        </Space>
      </div>

      {error ? (
        <Alert type="warning" showIcon message={error} style={{ padding: '4px 10px' }} />
      ) : (
        <div className="chem-preview-bar">
          <Tag color="cyan">正体预览</Tag>
          <math-field ref={previewRef} read-only class="chem-math-preview" />
        </div>
      )}

      <div className="palette-group">
        <span className="group-label">反应箭头与条件</span>
        <div className="key-grid">
          {CHEM_ARROWS.map((item) => (
            <button
              key={item.label}
              type="button"
              className="key-btn key-struct"
              title={item.snippet}
              onClick={() => appendSnippet(item.snippet)}
            >
              <span className="key-glyph">{item.glyph}</span>
              <span className="key-text">{item.label}</span>
            </button>
          ))}
        </div>
      </div>

      <div className="palette-group">
        <span className="group-label">化学键、电荷、同位素与物态</span>
        <div className="key-grid">
          {CHEM_SNIPPETS.map((item) => (
            <button
              key={item.label}
              type="button"
              className="key-btn key-struct"
              title={item.snippet}
              onClick={() => appendSnippet(item.snippet)}
            >
              <span className="key-glyph">{item.glyph}</span>
              <span className="key-text">{item.label}</span>
            </button>
          ))}
        </div>
      </div>

      <div className="palette-group">
        <span className="group-label">常用物质与离子</span>
        <div className="key-grid">
          {CHEM_COMMON_SPECIES.map((sp) => (
            <button
              key={sp}
              type="button"
              className="key-btn"
              onClick={() => appendSnippet(chem && !chem.endsWith(' ') ? ' ' + sp : sp)}
            >
              {sp}
            </button>
          ))}
        </div>
      </div>

      <div className="palette-group">
        <span className="group-label">常见反应模板</span>
        <div className="key-grid">
          {CHEM_PRESETS.map((preset) => (
            <button
              key={preset.name}
              type="button"
              className="key-btn"
              title={preset.chem}
              onClick={() => setChem(preset.chem)}
            >
              {preset.name}
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}
