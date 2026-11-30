import React, { useCallback, useEffect, useId, useMemo, useRef, useState } from 'react';
import {
  Alert,
  Button,
  Input,
  InputNumber,
  Select,
  Space,
  Typography,
  theme,
} from 'antd';

const { Text } = Typography;

const MIN_FONT_SIZE = 1;
const MAX_FONT_SIZE = 1638;
const PREVIEW_TEXT = 'x + β = 2   (1.1)';

function normalizeFont(raw) {
  return typeof raw === 'string' && raw.trim() ? raw.trim() : null;
}

function normalizeFontSize(raw) {
  if (raw === null || raw === undefined || raw === '') return null;
  const num = Number(raw);
  return Number.isFinite(num) && num >= MIN_FONT_SIZE && num <= MAX_FONT_SIZE ? num : null;
}

function normalizeTemplate(raw) {
  if (!raw || typeof raw !== 'object') return null;
  const name = typeof raw.name === 'string' ? raw.name.trim() : '';
  if (!name) return null;
  return {
    name,
    font: normalizeFont(raw.font),
    fontSize: normalizeFontSize(raw.fontSize),
  };
}

function normalizeTemplates(list) {
  if (!Array.isArray(list)) return [];
  const seen = new Set();
  const result = [];
  for (const item of list) {
    const tpl = normalizeTemplate(item);
    if (tpl && !seen.has(tpl.name)) {
      seen.add(tpl.name);
      result.push(tpl);
    }
  }
  return result;
}

function toCssFontFamily(fontName) {
  if (!fontName) return 'inherit';
  return `"${fontName.replace(/\\/g, '\\\\').replace(/"/g, '\\"')}", serif`;
}

export default function StylePicker({ value, onChange, disabled = false, compact = false }) {
  const { token } = theme.useToken();
  const fontId = useId();
  const sizeId = useId();
  const templateId = useId();
  const saveNameId = useId();

  const [fonts, setFonts] = useState([]);
  const [templates, setTemplates] = useState([]);
  const [loadingStyles, setLoadingStyles] = useState(false);
  const [selectedTemplate, setSelectedTemplate] = useState(null);
  const [templateName, setTemplateName] = useState('');
  const [showSaveRow, setShowSaveRow] = useState(!compact);
  const [saving, setSaving] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const [feedback, setFeedback] = useState(null);

  const mountedRef = useRef(false);
  const abortRef = useRef(null);
  const submittingRef = useRef(false);

  const currentFont = normalizeFont(value?.font);
  const currentFontSize = normalizeFontSize(value?.fontSize);

  const loadStyles = useCallback(async () => {
    abortRef.current?.abort();
    const controller = new AbortController();
    abortRef.current = controller;
    setLoadingStyles(true);

    try {
      const res = await fetch('/api/styles', { signal: controller.signal });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || data?.error) {
        throw new Error(data?.error || `加载样式配置失败（HTTP ${res.status}）`);
      }
      if (!mountedRef.current || controller.signal.aborted) return;

      const nextFonts = Array.isArray(data?.fonts)
        ? Array.from(new Set(data.fonts.map(normalizeFont).filter(Boolean)))
        : [];
      setFonts(nextFonts);
      setTemplates(normalizeTemplates(data?.templates));
      setFeedback((prev) => (prev?.canRetry ? null : prev));
    } catch (err) {
      if (err?.name === 'AbortError' || !mountedRef.current) return;
      setFeedback({
        type: 'error',
        text: err?.message || '加载字体与模板列表失败',
        canRetry: true,
      });
    } finally {
      if (mountedRef.current && abortRef.current === controller) {
        setLoadingStyles(false);
      }
    }
  }, []);

  useEffect(() => {
    mountedRef.current = true;
    loadStyles();
    return () => {
      mountedRef.current = false;
      abortRef.current?.abort();
    };
  }, [loadStyles]);

  const emitChange = (nextFont, nextFontSize) => {
    onChange?.({
      font: nextFont ?? null,
      fontSize: nextFontSize ?? null,
    });
  };

  const fontOptions = useMemo(() => {
    const list = currentFont && !fonts.includes(currentFont) ? [currentFont, ...fonts] : fonts;
    return list.map((name) => ({ value: name, label: name }));
  }, [fonts, currentFont]);

  const templateOptions = useMemo(
    () =>
      templates.map((tpl) => ({
        value: tpl.name,
        name: tpl.name,
        searchText: `${tpl.name} ${tpl.font ?? ''} ${tpl.fontSize ?? ''}`.toLowerCase(),
        label: (
          <span style={{ display: 'flex', justifyContent: 'space-between', gap: 8 }}>
            <span style={{ overflow: 'hidden', textOverflow: 'ellipsis' }}>{tpl.name}</span>
            <span style={{ color: token.colorTextSecondary, fontSize: 11, flexShrink: 0 }}>
              {`${tpl.font ?? '原字体'} / ${tpl.fontSize !== null ? `${tpl.fontSize}pt` : '原字号'}`}
            </span>
          </span>
        ),
      })),
    [templates, token.colorTextSecondary]
  );

  const activeTemplateName = useMemo(() => {
    if (!selectedTemplate) return undefined;
    const tpl = templates.find((item) => item.name === selectedTemplate);
    if (!tpl || tpl.font !== currentFont || tpl.fontSize !== currentFontSize) {
      return undefined;
    }
    return tpl.name;
  }, [selectedTemplate, templates, currentFont, currentFontSize]);

  const handleFontChange = (nextFont) => {
    setSelectedTemplate(null);
    emitChange(normalizeFont(nextFont), currentFontSize);
  };

  const handleFontSizeChange = (nextSize) => {
    if (nextSize === null || nextSize === undefined || nextSize === '') {
      setSelectedTemplate(null);
      emitChange(currentFont, null);
      return;
    }
    const normalized = normalizeFontSize(nextSize);
    if (normalized !== null) {
      setSelectedTemplate(null);
      emitChange(currentFont, normalized);
    }
  };

  const handleTemplateChange = (name) => {
    if (!name) {
      setSelectedTemplate(null);
      return;
    }
    const tpl = templates.find((item) => item.name === name);
    if (!tpl) return;
    setSelectedTemplate(tpl.name);
    setFeedback(null);
    emitChange(tpl.font, tpl.fontSize);
  };

  const handleDeleteTemplate = async () => {
    if (disabled || deleting || !activeTemplateName) return;
    setDeleting(true);
    setFeedback(null);
    try {
      const res = await fetch(`/api/styles/${encodeURIComponent(activeTemplateName)}`, {
        method: 'DELETE',
        headers: { 'X-Formula-Editor': '1' },
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || data?.error) {
        throw new Error(data?.error || `删除模板失败（HTTP ${res.status}）`);
      }
      if (!mountedRef.current) return;
      setTemplates((prev) => prev.filter((item) => item.name !== activeTemplateName));
      setSelectedTemplate(null);
      setFeedback({ type: 'success', text: `已删除模板「${activeTemplateName}」` });
    } catch (err) {
      if (!mountedRef.current) return;
      setFeedback({ type: 'error', text: err?.message || '删除模板失败' });
    } finally {
      if (mountedRef.current) setDeleting(false);
    }
  };

  const handleSaveTemplate = async () => {
    if (disabled || submittingRef.current) return;
    const trimmedName = templateName.trim();
    if (!trimmedName) {
      setFeedback({ type: 'error', text: '请输入模板名称' });
      return;
    }

    submittingRef.current = true;
    setSaving(true);
    setFeedback(null);

    try {
      const formData = new FormData();
      formData.append('name', trimmedName);
      if (currentFont !== null) formData.append('font', currentFont);
      if (currentFontSize !== null) formData.append('fontSize', String(currentFontSize));

      const res = await fetch('/api/styles', {
        method: 'POST',
        headers: { 'X-Formula-Editor': '1' },
        body: formData,
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || data?.error) {
        throw new Error(data?.error || `保存模板失败（HTTP ${res.status}）`);
      }
      if (!mountedRef.current) return;

      const saved = normalizeTemplate(data?.template) || {
        name: trimmedName,
        font: currentFont,
        fontSize: currentFontSize,
      };

      setTemplates((prev) => {
        const idx = prev.findIndex((item) => item.name === saved.name);
        if (idx >= 0) {
          const next = [...prev];
          next[idx] = saved;
          return next;
        }
        return [...prev, saved];
      });
      if (saved.font && !fonts.includes(saved.font)) {
        setFonts((prev) => (prev.includes(saved.font) ? prev : [...prev, saved.font]));
      }
      if (saved.font !== currentFont || saved.fontSize !== currentFontSize) {
        emitChange(saved.font, saved.fontSize);
      }
      setSelectedTemplate(saved.name);
      setTemplateName('');
      if (compact) setShowSaveRow(false);
      setFeedback({ type: 'success', text: `已保存模板「${saved.name}」` });
    } catch (err) {
      if (!mountedRef.current) return;
      setFeedback({ type: 'error', text: err?.message || '保存模板失败，请稍后重试' });
    } finally {
      submittingRef.current = false;
      if (mountedRef.current) setSaving(false);
    }
  };

  const ctlSize = compact ? 'small' : 'middle';

  return (
    <div className="style-picker">
      <div className="style-row-two">
        <div className="style-field-grow">
          <label htmlFor={fontId} className="style-field-label">字体</label>
          <Select
            id={fontId}
            size={ctlSize}
            showSearch
            allowClear
            value={currentFont ?? undefined}
            options={fontOptions}
            placeholder="保持原字体"
            loading={loadingStyles}
            disabled={disabled}
            notFoundContent={loadingStyles ? '加载中...' : '无匹配字体'}
            filterOption={(input, option) =>
              (option?.value ?? '').toLowerCase().includes(input.trim().toLowerCase())
            }
            onChange={handleFontChange}
            style={{ width: '100%' }}
          />
        </div>
        <div className="style-field-size">
          <label htmlFor={sizeId} className="style-field-label">字号</label>
          <InputNumber
            id={sizeId}
            size={ctlSize}
            min={MIN_FONT_SIZE}
            max={MAX_FONT_SIZE}
            step={0.5}
            value={currentFontSize}
            placeholder="原字号"
            addonAfter="pt"
            disabled={disabled}
            onChange={handleFontSizeChange}
            style={{ width: '100%' }}
          />
        </div>
      </div>

      <div className="style-template-block">
        <div className="style-template-head">
          <label htmlFor={templateId} className="style-field-label" style={{ marginBottom: 0 }}>
            样式模板
          </label>
          <Button
            type="link"
            size="small"
            style={{ padding: 0, height: 'auto', fontSize: 12 }}
            onClick={() => setShowSaveRow((v) => !v)}
          >
            {showSaveRow ? '收起保存' : '+ 存为模板'}
          </Button>
        </div>
        <Space.Compact style={{ width: '100%' }}>
          <Select
            id={templateId}
            size={ctlSize}
            showSearch
            allowClear
            value={activeTemplateName}
            options={templateOptions}
            optionLabelProp="name"
            placeholder="选择已保存模板"
            loading={loadingStyles}
            disabled={disabled}
            notFoundContent={loadingStyles ? '加载中...' : '暂无模板'}
            filterOption={(input, option) =>
              (option?.searchText ?? '').includes(input.trim().toLowerCase())
            }
            onChange={handleTemplateChange}
            style={{ width: '100%' }}
          />
          {activeTemplateName && (
            <Button
              size={ctlSize}
              htmlType="button"
              danger
              loading={deleting}
              disabled={disabled || deleting}
              onClick={handleDeleteTemplate}
            >
              删除
            </Button>
          )}
        </Space.Compact>

        {showSaveRow && (
          <Space.Compact style={{ width: '100%', marginTop: 6 }}>
            <Input
              id={saveNameId}
              size={ctlSize}
              value={templateName}
              placeholder="输入新模板名称（如 论文正文）"
              maxLength={64}
              allowClear
              disabled={disabled || saving}
              onChange={(e) => setTemplateName(e.target.value)}
              onPressEnter={(e) => {
                e.preventDefault();
                handleSaveTemplate();
              }}
            />
            <Button
              size={ctlSize}
              htmlType="button"
              type="primary"
              ghost
              onClick={handleSaveTemplate}
              loading={saving}
              disabled={disabled || saving || !templateName.trim()}
            >
              保存
            </Button>
          </Space.Compact>
        )}
      </div>

      <div className="style-preview-strip" title="当前字体字号参考预览">
        <span
          className="style-preview-sample"
          style={{
            fontFamily: toCssFontFamily(currentFont),
            fontSize: currentFontSize !== null ? `${Math.min(currentFontSize, 18)}pt` : '12pt',
          }}
        >
          {PREVIEW_TEXT}
        </span>
        <Text type="secondary" style={{ fontSize: 11, flexShrink: 0 }}>
          {currentFontSize !== null ? `${currentFontSize}pt` : '原字号'}
        </Text>
      </div>

      {feedback && (
        <Alert
          type={feedback.type}
          message={feedback.text}
          showIcon
          closable
          onClose={() => setFeedback(null)}
          style={{ padding: '4px 8px', fontSize: 12 }}
          action={
            feedback.canRetry ? (
              <Button size="small" type="link" onClick={loadStyles} disabled={disabled || loadingStyles}>
                重试
              </Button>
            ) : undefined
          }
        />
      )}
    </div>
  );
}
