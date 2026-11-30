import React, { useEffect, useRef, useState } from 'react';
import {
  Alert,
  Button,
  Input,
  InputNumber,
  Modal,
  Select,
  Space,
  Statistic,
  Table,
  Tag,
  message,
} from 'antd';
import {
  CheckCircleOutlined,
  EditOutlined,
  FileSearchOutlined,
  FileZipOutlined,
  ToolOutlined,
  UploadOutlined,
  WarningOutlined,
} from '@ant-design/icons';

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function formatLocation(loc, host) {
  if (!loc) return '-';
  if (host === 'powerpoint' || loc.slide) {
    const base = `第 ${loc.slide} 页`;
    if (loc.shapeName) return `${base} · ${loc.shapeName}${loc.equation ? ` #${loc.equation}` : ''}`;
    return base;
  }
  if (loc.bookmark) return `书签 ${loc.bookmark}`;
  if (loc.paragraph) {
    const part = loc.part && loc.part !== 'word/document.xml' ? `${loc.part} · ` : '';
    return `${part}第 ${loc.paragraph} 段${loc.equation ? ` #${loc.equation}` : ''}`;
  }
  return loc.field || '-';
}

export default function DocumentInspector({ onLoadEquation, defaultFont = 'Times New Roman', defaultSize = 12 }) {
  const [msgApi, msgCtx] = message.useMessage();
  const [files, setFiles] = useState([]);
  const [fonts, setFonts] = useState(['Times New Roman', 'Cambria Math', 'Arial']);
  const [targetFont, setTargetFont] = useState(defaultFont || 'Times New Roman');
  const [targetSize, setTargetSize] = useState(defaultSize || 12);
  const [loading, setLoading] = useState(false);
  const [repairing, setRepairing] = useState(false);
  const [batchReport, setBatchReport] = useState(null);
  const [selectedFileIndex, setSelectedFileIndex] = useState(0);
  const [error, setError] = useState('');
  const [editingRow, setEditingRow] = useState(null);
  const [editLatex, setEditLatex] = useState('');
  const [savingEdit, setSavingEdit] = useState(false);
  const fileRef = useRef(null);

  useEffect(() => {
    fetch('/api/styles')
      .then((r) => r.json())
      .then((d) => {
        if (Array.isArray(d?.fonts) && d.fonts.length) {
          setFonts(Array.from(new Set(d.fonts)));
        }
      })
      .catch(() => {});
  }, []);

  const runInspect = async (pickedFiles, fontVal = targetFont, sizeVal = targetSize) => {
    const targetList = pickedFiles || files;
    if (!targetList.length) return;
    setLoading(true);
    setError('');
    try {
      if (targetList.length === 1) {
        const fd = new FormData();
        fd.append('file', targetList[0]);
        if (fontVal) fd.append('font', fontVal);
        if (sizeVal) fd.append('fontSize', String(sizeVal));
        const res = await fetch('/api/inspect', {
          method: 'POST',
          headers: { 'X-Formula-Editor': '1' },
          body: fd,
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok || !data?.ok) throw new Error(data?.error || `排查失败（HTTP ${res.status}）`);
        setBatchReport({
          fileCount: 1,
          totals: data.summary,
          files: [{ ok: true, ...data }],
        });
        setSelectedFileIndex(0);
      } else {
        const fd = new FormData();
        for (const f of targetList) fd.append('files', f);
        if (fontVal) fd.append('font', fontVal);
        if (sizeVal) fd.append('fontSize', String(sizeVal));
        const res = await fetch('/api/batch-inspect', {
          method: 'POST',
          headers: { 'X-Formula-Editor': '1' },
          body: fd,
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok || !data?.ok) throw new Error(data?.error || `批量排查失败（HTTP ${res.status}）`);
        setBatchReport(data);
        setSelectedFileIndex(0);
      }
    } catch (err) {
      setError(err?.message || '文档排查失败');
    } finally {
      setLoading(false);
    }
  };

  const handleFilesPick = (fileList) => {
    const picked = Array.from(fileList || []).filter((f) => {
      const low = f.name.toLowerCase();
      return low.endsWith('.docx') || low.endsWith('.pptx');
    });
    if (!picked.length) {
      setError('请选择一个或多个 .docx（Word）或 .pptx（PowerPoint）文档。');
      return;
    }
    setFiles(picked);
    runInspect(picked);
  };

  const handleRepairDownload = async () => {
    if (!files.length) return;
    setRepairing(true);
    setError('');
    try {
      if (files.length === 1) {
        const file = files[0];
        const fd = new FormData();
        fd.append('file', file);
        if (targetFont) fd.append('font', targetFont);
        if (targetSize) fd.append('fontSize', String(targetSize));
        fd.append('refreshNumbers', '1');
        const res = await fetch('/api/repair', {
          method: 'POST',
          headers: { 'X-Formula-Editor': '1' },
          body: fd,
        });
        if (!res.ok) {
          const data = await res.json().catch(() => ({}));
          throw new Error(data?.error || `修复失败（HTTP ${res.status}）`);
        }
        const blob = await res.blob();
        const ext = file.name.slice(file.name.lastIndexOf('.'));
        const outName = file.name.slice(0, -ext.length) + '.formatted' + ext;
        triggerDownload(blob, outName);
        msgApi.success(`已完成批量排版与编号修复：${outName}`);
        const repairedFile = new File([blob], outName, { type: file.type });
        setFiles([repairedFile]);
        runInspect([repairedFile]);
      } else {
        const fd = new FormData();
        for (const f of files) fd.append('files', f);
        if (targetFont) fd.append('font', targetFont);
        if (targetSize) fd.append('fontSize', String(targetSize));
        fd.append('refreshNumbers', '1');
        const res = await fetch('/api/batch-repair', {
          method: 'POST',
          headers: { 'X-Formula-Editor': '1' },
          body: fd,
        });
        if (!res.ok) {
          const data = await res.json().catch(() => ({}));
          throw new Error(data?.error || `批量修复失败（HTTP ${res.status}）`);
        }
        const blob = await res.blob();
        triggerDownload(blob, 'formula-editor-repaired.zip');
        msgApi.success(`已完成 ${files.length} 份文档的批量修复并打包下载 formula-editor-repaired.zip`);
      }
    } catch (err) {
      setError(err?.message || '一键修复失败');
    } finally {
      setRepairing(false);
    }
  };

  const activeFile = files[selectedFileIndex] || null;
  const activeReport = batchReport?.files?.[selectedFileIndex] || null;

  const handleInPlaceEdit = async () => {
    if (!activeFile || !editingRow) return;
    setSavingEdit(true);
    try {
      const fd = new FormData();
      fd.append('file', activeFile);
      fd.append('id', editingRow.id);
      fd.append('latex', editLatex);
      const res = await fetch('/api/file-edit', {
        method: 'POST',
        headers: { 'X-Formula-Editor': '1' },
        body: fd,
      });
      if (!res.ok) {
        const data = await res.json().catch(() => ({}));
        throw new Error(data?.error || `修改失败（HTTP ${res.status}）`);
      }
      const blob = await res.blob();
      const ext = activeFile.name.slice(activeFile.name.lastIndexOf('.'));
      const outName = activeFile.name.slice(0, -ext.length) + '.edited' + ext;
      triggerDownload(blob, outName);
      msgApi.success(`已原位更新该公式并下载：${outName}`);
      const updatedFile = new File([blob], outName, { type: activeFile.type });
      const nextFiles = files.map((item, idx) => (idx === selectedFileIndex ? updatedFile : item));
      setFiles(nextFiles);
      setEditingRow(null);
      runInspect(nextFiles);
    } catch (err) {
      msgApi.error(err?.message || '原位修改失败');
    } finally {
      setSavingEdit(false);
    }
  };

  const summary = activeReport?.summary;

  return (
    <div className="inspector-shell">
      {msgCtx}
      <section className="panel">
        <div className="panel-head">
          <h2>Word / PowerPoint 文档公式体检与多文件批处理</h2>
          <Space size="small" wrap>
            <Select
              size="small"
              showSearch
              value={targetFont}
              onChange={setTargetFont}
              style={{ width: 175 }}
              options={fonts.map((name) => ({ value: name, label: name }))}
            />
            <InputNumber
              size="small"
              min={1}
              max={1638}
              step={0.5}
              value={targetSize}
              onChange={(v) => setTargetSize(v || 12)}
              addonAfter="pt"
              style={{ width: 105 }}
            />
            <Button
              size="small"
              icon={<FileSearchOutlined />}
              disabled={!files.length}
              loading={loading}
              onClick={() => runInspect(files)}
            >
              重新体检
            </Button>
            <Button
              size="small"
              type="primary"
              icon={files.length > 1 ? <FileZipOutlined /> : <ToolOutlined />}
              disabled={!files.length || !batchReport}
              loading={repairing}
              onClick={handleRepairDownload}
            >
              {files.length > 1 ? `一键修复全部 ${files.length} 份并打包 ZIP` : '一键批量排版与修复下载'}
            </Button>
          </Space>
        </div>

        <div
          className="ocr-dropzone inspector-drop"
          onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => {
            e.preventDefault();
            handleFilesPick(e.dataTransfer?.files);
          }}
          onClick={() => fileRef.current?.click()}
        >
          <input
            ref={fileRef}
            type="file"
            multiple
            accept=".docx,.pptx"
            style={{ display: 'none' }}
            onChange={(e) => {
              handleFilesPick(e.target.files);
              e.target.value = '';
            }}
          />
          <UploadOutlined style={{ fontSize: 20 }} />
          <div>
            {files.length ? (
              <span>
                已载入 <strong>{files.length === 1 ? files[0].name : `${files.length} 份文档`}</strong>
                （点击或拖入可替换，支持多选同时排查与批处理）
              </span>
            ) : (
              <span>
                点击选择或拖入一个或多个 <strong>.docx / .pptx</strong> 文档，自动排查字体、字号、留白、编号、跳号/重号、交叉引用与旧版 MathType OLE
              </span>
            )}
          </div>
        </div>
        {error && <Alert style={{ marginTop: 10 }} type="error" showIcon message={error} closable onClose={() => setError('')} />}
      </section>

      {batchReport && batchReport.fileCount > 1 && (
        <section className="panel">
          <div className="panel-head">
            <div className="title-with-tag">
              <h2>多文件排查总览</h2>
              <Tag color="blue">{batchReport.fileCount} 份文档</Tag>
              <Tag>共 {batchReport.totals?.nativeEquations || 0} 条公式</Tag>
              <Tag color={(batchReport.totals?.warnings || 0) + (batchReport.totals?.errors || 0) ? 'orange' : 'green'}>
                错误 {batchReport.totals?.errors || 0} · 警告 {batchReport.totals?.warnings || 0}
              </Tag>
            </div>
          </div>
          <Table
            size="small"
            pagination={false}
            rowKey={(r, i) => `${r.file}-${i}`}
            dataSource={batchReport.files}
            columns={[
              {
                title: '文档',
                dataIndex: 'file',
                render: (name, _, idx) => (
                  <Button
                    type={idx === selectedFileIndex ? 'link' : 'text'}
                    size="small"
                    style={{ fontWeight: idx === selectedFileIndex ? 700 : 400, padding: 0 }}
                    onClick={() => setSelectedFileIndex(idx)}
                  >
                    {name}
                  </Button>
                ),
              },
              { title: '原生公式', width: 90, render: (_, r) => r.summary?.nativeEquations ?? '-' },
              {
                title: '错误 / 警告',
                width: 115,
                render: (_, r) => r.ok ? (
                  <Tag color={r.summary.errors ? 'red' : r.summary.warnings ? 'orange' : 'green'}>
                    {r.summary.errors} / {r.summary.warnings}
                  </Tag>
                ) : <Tag color="red">读取失败</Tag>,
              },
              { title: '可一键修复', width: 100, render: (_, r) => r.summary?.autoFixable ?? '-' },
              {
                title: '详情',
                width: 90,
                render: (_, __, idx) => (
                  <Button size="small" type={idx === selectedFileIndex ? 'primary' : 'default'} onClick={() => setSelectedFileIndex(idx)}>
                    {idx === selectedFileIndex ? '当前查看' : '查看'}
                  </Button>
                ),
              },
            ]}
          />
        </section>
      )}

      {activeReport && !activeReport.ok && (
        <Alert type="error" showIcon message={`无法读取 ${activeReport.file}：${activeReport.error}`} />
      )}

      {activeReport && activeReport.ok && summary && (
        <>
          <section className="panel">
            <div className="panel-head">
              <h2>当前文档详情：{activeReport.file}</h2>
            </div>
            <div className="stats-grid">
              <Statistic title="原生公式" value={summary.nativeEquations} />
              <Statistic title="右编号公式" value={summary.numberedEquations} />
              <Statistic title="交叉引用" value={summary.crossReferences} />
              <Statistic
                title="错误 / 警告"
                value={`${summary.errors} / ${summary.warnings}`}
                valueStyle={{ color: summary.errors ? '#dc2626' : summary.warnings ? '#d97706' : '#16a34a' }}
              />
              <Statistic title="可一键修复" value={summary.autoFixable} valueStyle={{ color: '#2563eb' }} />
              <Statistic
                title="旧版 OLE / 疑似图片"
                value={`${summary.legacyOleEquations} / ${summary.imageEquationHints}`}
              />
            </div>

            <div className="dist-row">
              <span className="group-label">字体分布：</span>
              {Object.entries(summary.fontDistribution || {}).map(([k, v]) => (
                <Tag key={`f-${k}`}>{k}: {v}</Tag>
              ))}
              <span className="group-label" style={{ marginLeft: 8 }}>字号分布：</span>
              {Object.entries(summary.sizeDistribution || {}).map(([k, v]) => (
                <Tag key={`s-${k}`}>{k}: {v}</Tag>
              ))}
            </div>
          </section>

          <section className="panel">
            <div className="panel-head">
              <div className="title-with-tag">
                <h2>排查问题清单</h2>
                <Tag color={activeReport.issues.length ? 'orange' : 'green'}>
                  {activeReport.issues.length ? `${activeReport.issues.length} 项` : '全部规范'}
                </Tag>
              </div>
            </div>
            {activeReport.issues.length === 0 ? (
              <Alert
                type="success"
                showIcon
                icon={<CheckCircleOutlined />}
                message="该文档中的所有公式、编号与交叉引用均符合目标排版规范。"
              />
            ) : (
              <Table
                size="small"
                pagination={{ pageSize: 8 }}
                rowKey={(r, i) => `${r.code}-${i}`}
                dataSource={activeReport.issues}
                columns={[
                  {
                    title: '级别',
                    dataIndex: 'severity',
                    width: 82,
                    render: (sev) => (
                      <Tag color={sev === 'error' ? 'red' : sev === 'warning' ? 'orange' : 'blue'}>
                        {sev === 'error' ? '错误' : sev === 'warning' ? '警告' : '提示'}
                      </Tag>
                    ),
                  },
                  {
                    title: '位置',
                    dataIndex: 'location',
                    width: 170,
                    render: (loc) => formatLocation(loc, activeReport.host),
                  },
                  { title: '说明', dataIndex: 'message' },
                  {
                    title: '修复',
                    dataIndex: 'autoFixable',
                    width: 100,
                    render: (fix) => (fix ? <Tag color="blue">可一键修复</Tag> : <Tag>需人工处理</Tag>),
                  },
                ]}
              />
            )}
          </section>

          <section className="panel">
            <div className="panel-head">
              <div className="title-with-tag">
                <h2>原生公式清单</h2>
                <Tag>{activeReport.equations.length}</Tag>
              </div>
            </div>
            <Table
              size="small"
              pagination={{ pageSize: 10 }}
              rowKey="id"
              dataSource={activeReport.equations}
              columns={[
                {
                  title: '位置',
                  dataIndex: 'location',
                  width: 145,
                  render: (loc) => formatLocation(loc, activeReport.host),
                },
                {
                  title: '编号 / 书签',
                  width: 135,
                  render: (_, row) => (
                    <Space size={4} wrap>
                      {row.number && <Tag color="geekblue">{row.number}</Tag>}
                      {row.bookmark && <Tag>{row.bookmark}</Tag>}
                      {!row.number && <span className="meta-note">{row.layout === 'display' ? '段间' : '行内'}</span>}
                    </Space>
                  ),
                },
                {
                  title: 'LaTeX / 内容',
                  render: (_, row) => (
                    <code className="saved-code" style={{ maxWidth: 320, display: 'inline-block' }} title={row.latex || row.text}>
                      {row.latex || row.text || '(空)'}
                    </code>
                  ),
                },
                {
                  title: '当前样式',
                  width: 155,
                  render: (_, row) => `${row.font || '默认'} · ${row.fontSize != null ? `${row.fontSize}pt` : '继承'}`,
                },
                {
                  title: '状态',
                  width: 110,
                  render: (_, row) => (
                    row.issues.length === 0
                      ? <Tag color="green" icon={<CheckCircleOutlined />}>正常</Tag>
                      : <Tag color="orange" icon={<WarningOutlined />}>{row.issues.length} 项待修</Tag>
                  ),
                },
                {
                  title: '操作',
                  width: 165,
                  render: (_, row) => (
                    <Space size={4}>
                      <Button
                        size="small"
                        disabled={!row.latex}
                        onClick={() => onLoadEquation?.(row.latex)}
                      >
                        载入画布
                      </Button>
                      <Button
                        size="small"
                        type="link"
                        icon={<EditOutlined />}
                        onClick={() => {
                          setEditingRow(row);
                          setEditLatex(row.latex || '');
                        }}
                      >
                        原位改
                      </Button>
                    </Space>
                  ),
                },
              ]}
            />
          </section>
        </>
      )}

      <Modal
        open={Boolean(editingRow)}
        title={`原位修改公式（${formatLocation(editingRow?.location, activeReport?.host)}）`}
        onCancel={() => setEditingRow(null)}
        onOk={handleInPlaceEdit}
        okText="原位更新并下载文档"
        confirmLoading={savingEdit}
      >
        <p className="hint" style={{ marginBottom: 8 }}>
          将直接替换文档中原位置的原生公式，保留原有段落、右侧编号和样式。支持 LaTeX 及 <code>\ce{'{...}'}</code> 化学式。
        </p>
        <Input.TextArea
          rows={4}
          className="latex-textarea"
          value={editLatex}
          onChange={(e) => setEditLatex(e.target.value)}
        />
      </Modal>
    </div>
  );
}
