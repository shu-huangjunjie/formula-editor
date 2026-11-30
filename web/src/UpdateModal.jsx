import React, { useEffect, useState } from 'react';
import { Alert, Button, Input, Modal, Space, Tag, Typography } from 'antd';
import { CloudDownloadOutlined, GithubOutlined, ReloadOutlined, SafetyCertificateOutlined } from '@ant-design/icons';

const { Paragraph, Text } = Typography;

export default function UpdateModal({ open, initialInfo, onClose, onInfoChange }) {
  const [version, setVersion] = useState(initialInfo?.version || '0.3.0');
  const [repo, setRepo] = useState(initialInfo?.repo || 'shu-huangjunjie/formula-editor');
  const [savingRepo, setSavingRepo] = useState(false);
  const [checking, setChecking] = useState(false);
  const [applying, setApplying] = useState(false);
  const [checkResult, setCheckResult] = useState(null);
  const [applyResult, setApplyResult] = useState(null);
  const [error, setError] = useState('');

  useEffect(() => {
    if (!open) return;
    fetch('/api/update/info')
      .then((r) => r.json())
      .then((d) => {
        if (d?.ok) {
          setVersion(d.version);
          setRepo(d.repo);
          onInfoChange?.(d);
        }
      })
      .catch(() => {});
  }, [open, onInfoChange]);

  const handleSaveRepo = async () => {
    setSavingRepo(true);
    setError('');
    try {
      const fd = new FormData();
      fd.append('repo', repo.trim());
      const res = await fetch('/api/update/config', {
        method: 'POST',
        headers: { 'X-Formula-Editor': '1' },
        body: fd,
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || !data?.ok) throw new Error(data?.error || '保存仓库配置失败');
      setRepo(data.repo);
      onInfoChange?.({ version, repo: data.repo });
    } catch (err) {
      setError(err?.message || '保存失败');
    } finally {
      setSavingRepo(false);
    }
  };

  const handleCheck = async () => {
    setChecking(true);
    setError('');
    setApplyResult(null);
    try {
      const res = await fetch(`/api/update/check?repo=${encodeURIComponent(repo.trim())}`);
      const data = await res.json().catch(() => ({}));
      if (!res.ok || !data?.ok) throw new Error(data?.error || `检查更新失败（HTTP ${res.status}）`);
      setCheckResult(data);
    } catch (err) {
      setError(err?.message || '无法检查更新');
    } finally {
      setChecking(false);
    }
  };

  const handleApply = async (force = false) => {
    setApplying(true);
    setError('');
    try {
      const fd = new FormData();
      fd.append('repo', repo.trim());
      if (force) fd.append('force', '1');
      const res = await fetch('/api/update/apply', {
        method: 'POST',
        headers: { 'X-Formula-Editor': '1' },
        body: fd,
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || !data?.ok) throw new Error(data?.error || `更新失败（HTTP ${res.status}）`);
      setApplyResult(data);
    } catch (err) {
      setError(err?.message || '应用更新失败');
    } finally {
      setApplying(false);
    }
  };

  return (
    <Modal
      open={open}
      onCancel={onClose}
      title={<span><GithubOutlined /> 检查更新 · Formula Editor</span>}
      width={560}
      footer={null}
    >
      <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8 }}>
          <Space size="small">
            <Text strong>当前安装版本：</Text>
            <Tag color="geekblue">v{version}</Tag>
          </Space>
          <Button type="primary" icon={<ReloadOutlined />} loading={checking} onClick={handleCheck}>
            检查 GitHub 更新
          </Button>
        </div>

        <div className="field">
          <span className="field-label">GitHub 发布仓库（owner/repo）</span>
          <Space.Compact style={{ width: '100%' }}>
            <Input
              size="small"
              value={repo}
              onChange={(e) => setRepo(e.target.value)}
              placeholder="shu-huangjunjie/formula-editor"
            />
            <Button size="small" loading={savingRepo} onClick={handleSaveRepo}>
              保存地址
            </Button>
          </Space.Compact>
          <Text type="secondary" style={{ fontSize: 12 }}>
            推送 <code>v*</code> 标签到 GitHub 后，GitHub Actions 会自动生成 <code>latest.json</code> 与便携更新包，支持在此一键 SHA-256 校验更新并热重载 Word/PPT 功能区。
          </Text>
        </div>

        {error && <Alert type="error" showIcon message={error} closable onClose={() => setError('')} />}

        {checkResult && (
          <div className="ocr-result-box">
            <div className="panel-head">
              <Space size={6}>
                {checkResult.updateAvailable ? (
                  <Tag color="green">发现新版本 v{checkResult.latestVersion}</Tag>
                ) : (
                  <Tag color="blue">已是最新版本 v{checkResult.latestVersion}</Tag>
                )}
                {checkResult.sha256 && <Tag icon={<SafetyCertificateOutlined />} color="cyan">SHA-256 已配置</Tag>}
              </Space>
              {checkResult.releaseUrl && (
                <a href={checkResult.releaseUrl} target="_blank" rel="noreferrer" style={{ fontSize: 12 }}>
                  在 GitHub 查看 Release
                </a>
              )}
            </div>
            {checkResult.notes && (
              <Paragraph style={{ margin: '4px 0', whiteSpace: 'pre-wrap', fontSize: 12.5 }}>
                {checkResult.notes}
              </Paragraph>
            )}
            <Space size="small" style={{ marginTop: 4 }}>
              {checkResult.updateAvailable ? (
                <Button
                  type="primary"
                  icon={<CloudDownloadOutlined />}
                  loading={applying}
                  disabled={!checkResult.downloadUrl}
                  onClick={() => handleApply(false)}
                >
                  立即下载并本地更新
                </Button>
              ) : (
                <Button
                  size="small"
                  icon={<CloudDownloadOutlined />}
                  loading={applying}
                  disabled={!checkResult.downloadUrl}
                  onClick={() => handleApply(true)}
                >
                  重新安装当前 Release
                </Button>
              )}
            </Space>
          </div>
        )}

        {applyResult && (
          <Alert
            type={applyResult.updated ? 'success' : 'info'}
            showIcon
            message={applyResult.message}
            description={
              applyResult.ribbonReloaded
                ? 'Word / PowerPoint 功能区加载项已自动重新编译并注册。'
                : applyResult.ribbonNote || undefined
            }
          />
        )}
      </div>
    </Modal>
  );
}
