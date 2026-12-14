import React, { useRef, useState } from 'react';
import {
  Upload,
  Download,
  FileSpreadsheet,
  AlertTriangle,
  CheckCircle2,
  RotateCcw,
  ShieldCheck,
} from 'lucide-react';
import {
  ALLOWED_UNITS,
  BoqRow,
  ParseResult,
  exportReviewExcel,
  parseLedgerFile,
} from './boqConverter';

function formatMoney(n: number): string {
  return n.toFixed(2);
}

export default function App() {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [reviewCode, setReviewCode] = useState('');
  const [result, setResult] = useState<ParseResult | null>(null);
  const [rows, setRows] = useState<BoqRow[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [exporting, setExporting] = useState(false);

  async function handleFile(file: File) {
    setError(null);
    try {
      const parsed = await parseLedgerFile(file, reviewCode);
      setResult(parsed);
      setRows(parsed.rows);
    } catch (err) {
      setResult(null);
      setRows([]);
      setError(err instanceof Error ? err.message : '解析文件失败，请确认上传的是运维台帐 Excel 文件。');
    }
  }

  function onDrop(e: React.DragEvent<HTMLDivElement>) {
    e.preventDefault();
    setDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) void handleFile(file);
  }

  function onFileChange(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (file) void handleFile(file);
    e.target.value = '';
  }

  function updateRowUnit(id: number, newUnit: string) {
    setRows((prev) =>
      prev.map((r) => (r.id === id ? { ...r, unit: newUnit, unitInvalid: false } : r))
    );
  }

  async function handleExport() {
    if (!result || rows.length === 0) return;
    setExporting(true);
    try {
      const blob = await exportReviewExcel(rows, reviewCode);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const cleanName = result.projectTitle.replace(/[\\/:*?"<>|]/g, '').slice(0, 40) || '项目';
      a.href = url;
      a.download = `工程量清单审核明细-${cleanName}.xlsx`;
      a.click();
      URL.revokeObjectURL(url);
    } finally {
      setExporting(false);
    }
  }

  function reset() {
    setResult(null);
    setRows([]);
    setError(null);
  }

  const invalidUnitCount = rows.filter((r) => r.unitInvalid).length;
  const roundedTotal = rows.reduce((sum, r) => sum + r.quantity * r.unitPrice, 0);
  const diff = result ? Math.round((roundedTotal - result.rawTotal) * 100) / 100 : 0;

  return (
    <div className="app">
      <header className="header">
        <div>
          <h1>运维台帐 → 工程量清单审核明细 转换工具</h1>
          <p>上传 V4.3 / V5.0 运维项目工程量清单及台账（.xlsm / .xlsx / .xls），自动生成符合系统导入规范的审核明细表</p>
        </div>
        <span className="badge">
          <ShieldCheck size={14} />
          纯本地浏览器处理 · 文件不上传服务器
        </span>
      </header>

      {!result && (
        <div className="card">
          <div
            className={`upload-zone ${dragging ? 'dragging' : ''}`}
            onClick={() => inputRef.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              setDragging(true);
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={onDrop}
          >
            <div className="upload-icon">
              <Upload size={22} />
            </div>
            <div className="upload-title">点击选择或拖拽台帐文件到此处</div>
            <div className="upload-sub">支持 .xlsm、.xlsx、.xls 格式，自动识别「工程量清单」工作表</div>
            <input
              ref={inputRef}
              type="file"
              accept=".xlsm,.xlsx,.xls"
              style={{ display: 'none' }}
              onChange={onFileChange}
            />
          </div>

          <div className="rules" style={{ marginTop: 18 }}>
            <div className="rule-item">
              <CheckCircle2 size={16} color="#16a34a" style={{ flexShrink: 0, marginTop: 2 }} />
              <span>自动过滤空行及数量/单价为 0 的占位行</span>
            </div>
            <div className="rule-item">
              <CheckCircle2 size={16} color="#16a34a" style={{ flexShrink: 0, marginTop: 2 }} />
              <span>单位自动规范为系统下拉菜单选项，并保留 Excel 下拉校验</span>
            </div>
            <div className="rule-item">
              <CheckCircle2 size={16} color="#16a34a" style={{ flexShrink: 0, marginTop: 2 }} />
              <span>税率自动转为整数（0.06 → 6），单价格式为纯数字两位小数（0.00）</span>
            </div>
            <div className="rule-item">
              <CheckCircle2 size={16} color="#16a34a" style={{ flexShrink: 0, marginTop: 2 }} />
              <span>已移除「失败原因」列，以「审核编号」作为首列</span>
            </div>
          </div>
        </div>
      )}

      {error && (
        <div className="alert alert-error">
          <AlertTriangle size={18} style={{ flexShrink: 0, marginTop: 1 }} />
          <div>{error}</div>
        </div>
      )}

      {result && (
        <>
          <div className="card">
            <div className="toolbar">
              <div className="field">
                <label htmlFor="reviewCode">审核编号（选填，将自动填入首列）</label>
                <input
                  id="reviewCode"
                  type="text"
                  placeholder="例如：BOQR-260708-001（留空也可先导出）"
                  value={reviewCode}
                  onChange={(e) => setReviewCode(e.target.value)}
                />
              </div>
              <div className="actions">
                <button className="btn btn-secondary" onClick={reset}>
                  <RotateCcw size={15} />
                  重新上传
                </button>
                <button
                  className="btn btn-primary"
                  onClick={() => void handleExport()}
                  disabled={exporting || invalidUnitCount > 0}
                >
                  <Download size={15} />
                  {exporting ? '正在生成...' : '导出工程量清单审核明细 (.xlsx)'}
                </button>
              </div>
            </div>
          </div>

          <div className="stats">
            <div className="stat">
              <div className="stat-label">源文件</div>
              <div className="stat-value" style={{ fontSize: 15, display: 'flex', alignItems: 'center', gap: 6 }}>
                <FileSpreadsheet size={18} color="#1d4ed8" style={{ flexShrink: 0 }} />
                <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={result.fileName}>
                  {result.projectTitle}
                </span>
              </div>
              <div className="stat-sub">工作表：{result.sheetName}</div>
            </div>

            <div className="stat">
              <div className="stat-label">有效明细条数</div>
              <div className="stat-value">{rows.length} 条</div>
              <div className="stat-sub">已跳过 {result.skippedCount} 条空/零成本占位行</div>
            </div>

            <div className="stat">
              <div className="stat-label">导出合价（含税）</div>
              <div className="stat-value">{formatMoney(roundedTotal)} 元</div>
              <div className="stat-sub">
                原台帐含税成本：{formatMoney(result.rawTotal)} 元
                {diff !== 0 ? `（尾差 ${diff > 0 ? '+' : ''}${diff.toFixed(2)} 元）` : '（完全一致）'}
              </div>
            </div>
          </div>

          {result.warnings.length > 0 && (
            <div className="alert alert-warn">
              <AlertTriangle size={18} style={{ flexShrink: 0, marginTop: 1 }} />
              <div>
                <strong>单位映射提示：</strong>
                <ul>
                  {result.warnings.map((w, idx) => (
                    <li key={idx}>{w}</li>
                  ))}
                </ul>
              </div>
            </div>
          )}

          <div className="card" style={{ padding: 0, overflow: 'hidden' }}>
            <div className="table-wrap" style={{ border: 'none', borderRadius: 0 }}>
              <table>
                <thead>
                  <tr>
                    <th>#</th>
                    <th>审核编号</th>
                    <th>专业大类</th>
                    <th>规格型号/成本明细</th>
                    <th>供应商</th>
                    <th className="num">数量</th>
                    <th>单位</th>
                    <th className="num">单价（元）</th>
                    <th className="num">税票信息%</th>
                    <th>备注</th>
                  </tr>
                </thead>
                <tbody>
                  {rows.map((r) => (
                    <tr key={r.id}>
                      <td style={{ color: '#94a3b8' }}>{r.id}</td>
                      <td style={{ color: reviewCode ? '#0f172a' : '#94a3b8' }}>
                        {reviewCode.trim() || '（留空）'}
                      </td>
                      <td>{r.profCategory}</td>
                      <td>{r.specDetail}</td>
                      <td>{r.supplier}</td>
                      <td className="num">{r.quantity}</td>
                      <td>
                        <select
                          className={`unit-select ${r.unitInvalid ? 'invalid' : ''}`}
                          value={r.unit}
                          onChange={(e) => updateRowUnit(r.id, e.target.value)}
                        >
                          {r.unitInvalid && <option value={r.unit}>{r.unit}（需修改）</option>}
                          {ALLOWED_UNITS.map((u) => (
                            <option key={u} value={u}>
                              {u}
                            </option>
                          ))}
                        </select>
                      </td>
                      <td className="num">{formatMoney(r.unitPrice)}</td>
                      <td className="num">{r.taxRate}</td>
                      <td style={{ color: '#475569' }}>{r.remark}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}
    </div>
  );
}
