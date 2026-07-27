import { useMemo, useState } from 'react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';

const API_BASE = import.meta.env.VITE_API_BASE_URL || 'http://localhost:8000';

const rules = [
  '各渠道花费 Top10',
  '全渠道花费 Top10',
  '日期区间制作素材',
  'D3_ROAS >= 8% 高亮',
  '简单分析与处理说明',
];

const steps = ['读取 Excel', '生成 Top 素材', '筛选日期区间素材', '格式化与高亮', '生成简单分析', '输出文件'];

function formatNumber(value) {
  if (value === null || value === undefined || Number.isNaN(Number(value))) return '-';
  return Number(value).toLocaleString('en-US', { maximumFractionDigits: 0 });
}

function formatMoney(value) {
  if (value === null || value === undefined || Number.isNaN(Number(value))) return '-';
  return `$${Number(value).toLocaleString('en-US', { maximumFractionDigits: 2 })}`;
}

function formatPercent(value) {
  if (value === null || value === undefined || Number.isNaN(Number(value))) return '-';
  return `${(Number(value) * 100).toFixed(2)}%`;
}

function getOverall(analysis, sheetName) {
  return analysis?.[sheetName]?.find((row) => row['范围'] === '整体') || {};
}

function getChannels(analysis, sheetName) {
  return (analysis?.[sheetName] || []).filter((row) => row['范围'] !== '整体');
}

function App() {
  const [file, setFile] = useState(null);
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [result, setResult] = useState(null);

  const canSubmit = file && startDate && endDate && !loading;
  const dateSheetName = useMemo(() => {
    const names = Object.keys(result?.summary?.sheets || {});
    return names.find((name) => name.includes('制作素材')) || '';
  }, [result]);

  const topOverall = getOverall(result?.summary?.analysis, '各渠道花费Top10素材');
  const dateOverall = getOverall(result?.summary?.analysis, dateSheetName);
  const channelRows = getChannels(result?.summary?.analysis, dateSheetName);
  const spendChartRows = channelRows.map((row) => ({
    channel: row['范围'],
    spend: Math.round(row['花费($)'] || 0),
    d3: Number(((row['D3_ROAS'] || 0) * 100).toFixed(2)),
  }));

  async function handleSubmit(event) {
    event.preventDefault();
    if (!canSubmit) return;

    setLoading(true);
    setError('');
    setResult(null);
    const formData = new FormData();
    formData.append('file', file);
    formData.append('start_date', startDate);
    formData.append('end_date', endDate);

    try {
      const response = await fetch(`${API_BASE}/api/process`, {
        method: 'POST',
        body: formData,
      });
      const payload = await response.json();
      if (!response.ok) {
        throw new Error(payload.detail || '处理失败');
      }
      setResult(payload);
    } catch (err) {
      setError(err.message || '处理失败，请检查文件格式和字段');
    } finally {
      setLoading(false);
    }
  }

  return (
    <main className="app-shell">
      <header className="hero">
        <div>
          <p className="eyebrow">HGI Material Excel Automation</p>
          <h1>Media Data Process</h1>
          <p className="hero-copy">
            上传素材看板 Excel，自动生成 Top 素材、日期区间素材、D3 高亮和简单分析。
          </p>
        </div>
        <div className="hero-card">
          <span>固定规则</span>
          <strong>Top10 / 日期素材 / 高亮 / 分析</strong>
        </div>
      </header>

      <section className="grid-two">
        <form className="panel upload-panel" onSubmit={handleSubmit}>
          <div className="panel-header">
            <h2>上传并处理</h2>
            <p>支持 `.xlsx`，制作日期会从 `ad` 中的 YYYYMMDD 提取。</p>
          </div>

          <label className="drop-zone">
            <input
              type="file"
              accept=".xlsx"
              onChange={(event) => setFile(event.target.files?.[0] || null)}
            />
            <span>{file ? file.name : '点击选择或拖入 Excel 文件'}</span>
            <small>{file ? `${(file.size / 1024 / 1024).toFixed(2)} MB` : '仅处理 HGI 素材看板格式'}</small>
          </label>

          <div className="date-grid">
            <label>
              开始日期
              <input type="date" value={startDate} onChange={(event) => setStartDate(event.target.value)} />
            </label>
            <label>
              结束日期
              <input type="date" value={endDate} onChange={(event) => setEndDate(event.target.value)} />
            </label>
          </div>

          <button type="submit" disabled={!canSubmit}>
            {loading ? '处理中...' : '开始处理'}
          </button>

          {error && <p className="error-message">{error}</p>}
        </form>

        <aside className="panel rule-panel">
          <div className="panel-header">
            <h2>生成内容</h2>
            <p>处理完成后会返回可下载的格式化 Excel。</p>
          </div>
          <ul className="rule-list">
            {rules.map((rule) => (
              <li key={rule}>{rule}</li>
            ))}
          </ul>
          {loading && (
            <div className="steps">
              {steps.map((step) => (
                <span key={step}>{step}</span>
              ))}
            </div>
          )}
        </aside>
      </section>

      {result && (
        <section className="results">
          <div className="section-title">
            <div>
              <p className="eyebrow">Processing Result</p>
              <h2>处理结果预览</h2>
            </div>
            <a className="download-button" href={`${API_BASE}${result.download_url}`}>
              下载 Excel
            </a>
          </div>

          <div className="kpi-grid">
            <MetricCard label="原始素材数" value={formatNumber(result.summary.source_rows)} />
            <MetricCard label="渠道数" value={formatNumber(result.summary.channel_count)} />
            <MetricCard label="各渠道 Top10" value={formatNumber(result.summary.sheets['各渠道花费Top10素材'])} />
            <MetricCard label="全渠道 Top10" value={formatNumber(result.summary.sheets['全渠道花费Top10素材'])} />
            <MetricCard label="日期区间素材" value={formatNumber(result.summary.sheets[dateSheetName])} />
            <MetricCard
              label="D3 高亮数"
              value={formatNumber(Object.values(result.summary.highlights).reduce((sum, count) => sum + count, 0))}
            />
          </div>

          <div className="grid-two">
            <section className="panel">
              <h3>总体结论</h3>
              <p>
                各渠道 Top 素材整体 ROAS 为 {formatPercent(topOverall.ROAS)}，D3_ROAS 为{' '}
                {formatPercent(topOverall.D3_ROAS)}。日期区间素材整体 ROAS 为 {formatPercent(dateOverall.ROAS)}，
                D3_ROAS 为 {formatPercent(dateOverall.D3_ROAS)}。
              </p>
              <p>
                日期区间内 D3_ROAS {'>= '}8% 的素材共 {formatNumber(dateOverall['D3>=8%数'])} 条，占比{' '}
                {formatPercent(dateOverall['D3>=8%占比'])}。
              </p>
            </section>

            <section className="panel">
              <h3>需重点关注</h3>
              <p>
                优先关注日期区间内花费较高且 D3_ROAS 达标的渠道；若某渠道素材数多但 ROAS 偏低，应复盘素材方向和投放匹配度。
              </p>
              <p>完整指标和所有生成 sheet 已写入下载的 Excel 文件。</p>
            </section>
          </div>

          <section className="panel chart-panel">
            <div className="panel-header">
              <h3>日期区间渠道花费</h3>
              <p>Source: uploaded Excel · date range {result.summary.date_range.start} to {result.summary.date_range.end}</p>
            </div>
            <ResponsiveContainer width="100%" height={280}>
              <BarChart data={spendChartRows}>
                <CartesianGrid strokeDasharray="3 3" />
                <XAxis dataKey="channel" />
                <YAxis />
                <Tooltip formatter={(value) => formatMoney(value)} />
                <Bar dataKey="spend" name="花费($)" fill="#2563eb" />
              </BarChart>
            </ResponsiveContainer>
          </section>

          <section className="panel">
            <div className="panel-header">
              <h3>日期区间渠道汇总</h3>
              <p>按花费排序，完整明细请下载 Excel。</p>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>渠道</th>
                    <th>素材数</th>
                    <th>花费</th>
                    <th>ROAS</th>
                    <th>D3_ROAS</th>
                    <th>{'D3>=8%数'}</th>
                  </tr>
                </thead>
                <tbody>
                  {channelRows.map((row) => (
                    <tr key={row['范围']}>
                      <td>{row['范围']}</td>
                      <td>{formatNumber(row['素材数'])}</td>
                      <td>{formatMoney(row['花费($)'])}</td>
                      <td>{formatPercent(row.ROAS)}</td>
                      <td>{formatPercent(row.D3_ROAS)}</td>
                      <td>{formatNumber(row['D3>=8%数'])}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        </section>
      )}
    </main>
  );
}

function MetricCard({ label, value }) {
  return (
    <div className="metric-card">
      <span>{label}</span>
      <strong>{value}</strong>
    </div>
  );
}

export default App;
