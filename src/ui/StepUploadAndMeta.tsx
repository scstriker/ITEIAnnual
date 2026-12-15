import React, { useRef, useState } from 'react';
import {
  IconAlertCircle,
  IconAlertTriangle,
  IconArrowRight,
  IconCheck,
  IconDatabaseImport,
  IconFileSpreadsheet,
  IconFileText,
  IconInfoCircle,
  IconPhoto,
  IconTrash,
  IconUpload,
} from '@tabler/icons-react';
import type {
  AttachmentImage,
  IngestionAnomaly,
  IngestionBundle,
  MonthlyFileInput,
  UserMetaSupplement,
} from '../core/contract';

export interface StepUploadAndMetaProps {
  files: MonthlyFileInput[];
  priorFileName: string | null;
  meta: UserMetaSupplement;
  bundle: IngestionBundle | null;
  onUploadMonthly: (files: MonthlyFileInput[]) => void;
  onUploadPriorDocx: (name: string, buf: Uint8Array) => void;
  onLoadDemoSample?: () => void;
  onChangeMeta: (next: UserMetaSupplement) => void;
  onProceed: () => void;
  isProcessing: boolean;
}

const ALL_MONTHS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12] as const;

async function readFileBytes(file: File): Promise<Uint8Array> {
  if (typeof file.arrayBuffer === 'function') {
    const ab = await file.arrayBuffer();
    return new Uint8Array(ab);
  }
  const ab = await new Response(file).arrayBuffer();
  return new Uint8Array(ab);
}

function inferMonthFromFilename(filename: string): number | null {
  const cnMatch = filename.match(/(1[0-2]|0?[1-9])\s*月/);
  if (cnMatch) {
    return Number(cnMatch[1]);
  }
  const isoMatch = filename.match(/20\d{2}[-_.]?(1[0-2]|0[1-9])(?!\d)/);
  if (isoMatch) {
    return Number(isoMatch[1]);
  }
  return null;
}

export function StepUploadAndMeta(props: StepUploadAndMetaProps): JSX.Element {
  const {
    files,
    priorFileName,
    meta,
    bundle,
    onUploadMonthly,
    onUploadPriorDocx,
    onLoadDemoSample,
    onChangeMeta,
    onProceed,
    isProcessing,
  } = props;

  const [isDragActive, setIsDragActive] = useState(false);
  const monthlyInputRef = useRef<HTMLInputElement | null>(null);
  const priorInputRef = useRef<HTMLInputElement | null>(null);
  const attachmentInputRef = useRef<HTMLInputElement | null>(null);

  const coveredMonthsSet = new Set<number>(
    bundle
      ? bundle.coveredMonths
      : files
          .map((f) => inferMonthFromFilename(f.filename))
          .filter((m): m is number => m !== null),
  );

  const missingMonthsSet = new Set<number>(
    bundle ? bundle.missingMonths : [],
  );

  const handleMonthlyFileList = async (fileList: FileList | null): Promise<void> => {
    if (!fileList || fileList.length === 0) {
      return;
    }
    const selected = Array.from(fileList).filter((f) =>
      /\.xlsx$/i.test(f.name),
    );
    if (selected.length === 0) {
      return;
    }
    const loaded: MonthlyFileInput[] = await Promise.all(
      selected.map(async (file) => ({
        filename: file.name,
        buffer: await readFileBytes(file),
      })),
    );
    onUploadMonthly(loaded);
  };

  const handlePriorDocxChange = async (
    event: React.ChangeEvent<HTMLInputElement>,
  ): Promise<void> => {
    const file = event.target.files?.[0];
    if (!file) {
      return;
    }
    const bytes = await readFileBytes(file);
    onUploadPriorDocx(file.name, bytes);
    event.target.value = '';
  };

  const handleAttachmentFilesChange = async (
    event: React.ChangeEvent<HTMLInputElement>,
  ): Promise<void> => {
    const fileList = event.target.files;
    if (!fileList || fileList.length === 0) {
      return;
    }
    const imageFiles = Array.from(fileList).filter(
      (f) =>
        f.type === 'image/png' ||
        f.type === 'image/jpeg' ||
        /\.(png|jpe?g)$/i.test(f.name),
    );
    if (imageFiles.length === 0) {
      return;
    }
    const added: AttachmentImage[] = await Promise.all(
      imageFiles.map(async (file) => {
        const isJpeg =
          file.type === 'image/jpeg' || /\.jpe?g$/i.test(file.name);
        return {
          filename: file.name,
          mimeType: isJpeg ? 'image/jpeg' : 'image/png',
          data: await readFileBytes(file),
          caption: file.name.replace(/\.[^.]+$/, ''),
        };
      }),
    );
    onChangeMeta({
      ...meta,
      attachments: [...(meta.attachments ?? []), ...added],
    });
    event.target.value = '';
  };

  const handleRemoveAttachment = (index: number): void => {
    const current = meta.attachments ?? [];
    const next = current.filter((_, idx) => idx !== index);
    onChangeMeta({
      ...meta,
      attachments: next,
    });
  };

  const handleCaptionChange = (index: number, caption: string): void => {
    const current = meta.attachments ?? [];
    const next = current.map((att, idx) =>
      idx === index ? { ...att, caption } : att,
    );
    onChangeMeta({
      ...meta,
      attachments: next,
    });
  };

  const renderAnomalyRow = (anom: IngestionAnomaly): JSX.Element => {
    if (anom.severity === 'error') {
      return (
        <div key={anom.id} className="itei-anomaly-item">
          <span className="itei-badge itei-badge-warn">
            <IconAlertCircle size={14} stroke={2} aria-hidden="true" />
            <span>错误：{anom.message}</span>
          </span>
        </div>
      );
    }
    if (anom.severity === 'warning') {
      return (
        <div key={anom.id} className="itei-anomaly-item">
          <span className="itei-badge itei-badge-warn">
            <IconAlertTriangle size={14} stroke={2} aria-hidden="true" />
            <span>待确认：{anom.message}</span>
          </span>
        </div>
      );
    }
    return (
      <div key={anom.id} className="itei-anomaly-item">
        <span className="itei-badge itei-badge-info">
          <IconInfoCircle size={14} stroke={2} aria-hidden="true" />
          <span>提示：{anom.message}</span>
        </span>
      </div>
    );
  };

  const attachments = meta.attachments ?? [];
  const canProceed = !isProcessing && (files.length > 0 || bundle !== null);

  return (
    <section
      className="itei-step-panel itei-step-upload"
      aria-label="01 月报导入与元数据补录"
    >
      <div className="itei-toolbar-row">
        <div>
          <strong>一、月度考评表导入与考核人元数据补录</strong>
          <span className="itei-badge itei-badge-info">
            已载入 {files.length} 份月报文件 · 已覆盖 {coveredMonthsSet.size} / 12 个月
          </span>
        </div>
        <div className="itei-toolbar-actions">
          {onLoadDemoSample ? (
            <button
              type="button"
              className="itei-btn-secondary"
              onClick={onLoadDemoSample}
              disabled={isProcessing}
            >
              <IconDatabaseImport size={16} stroke={2} aria-hidden="true" />
              <span>加载陈实 2026（1-10月）实测样本</span>
            </button>
          ) : null}
          <button
            type="button"
            className="itei-btn-primary"
            disabled={!canProceed}
            onClick={onProceed}
          >
            <span>
              {isProcessing
                ? '正在执行解析与消歧计算'
                : '进入语义消歧与工时仲裁'}
            </span>
            <IconArrowRight size={16} stroke={2} aria-hidden="true" />
          </button>
        </div>
      </div>

      <div className="itei-grid-2col">
        <div>
          <div className="itei-card">
            <h2 className="itei-section-title">
              <span>
                <IconFileSpreadsheet size={18} stroke={2} aria-hidden="true" /> 1.1 月度工作考评表批量导入（.xlsx）
              </span>
            </h2>

            <div
              className={`itei-dropzone ${isDragActive ? 'is-dragover' : ''}`.trim()}
              onDragOver={(e) => {
                e.preventDefault();
                setIsDragActive(true);
              }}
              onDragLeave={(e) => {
                e.preventDefault();
                setIsDragActive(false);
              }}
              onDrop={(e) => {
                e.preventDefault();
                setIsDragActive(false);
                void handleMonthlyFileList(e.dataTransfer.files);
              }}
            >
              <IconUpload size={24} stroke={2} aria-hidden="true" />
              <p className="itei-dropzone-title">
                将 1 至 12 月个人考评表 .xlsx 拖入此处，或通过文件选择器批量载入
              </p>
              <p className="itei-dropzone-hint">
                本系统支持乱序导入、缺月核验与同月份重复上传自动覆盖，解析过程全部在本地浏览器完成。
              </p>
              <input
                ref={monthlyInputRef}
                id="itei-monthly-xlsx-input"
                type="file"
                className="itei-input"
                accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                multiple
                aria-label="选择月度考评表 .xlsx 文件"
                onChange={(e) => {
                  void handleMonthlyFileList(e.target.files);
                  e.target.value = '';
                }}
              />
            </div>

            <div className="itei-month-coverage-block">
              <div className="itei-label">全年 1 至 12 月份覆盖矩阵</div>
              <div className="itei-month-grid" role="list" aria-label="全年月份覆盖状态">
                {ALL_MONTHS.map((m) => {
                  const isCovered = coveredMonthsSet.has(m);
                  const isMissing = !isCovered && missingMonthsSet.has(m);
                  const cellClass = isCovered
                    ? 'is-covered'
                    : isMissing
                      ? 'is-missing'
                      : 'is-pending';
                  const statusText = isCovered
                    ? '已核定导入'
                    : isMissing
                      ? '缺失月份'
                      : '待导入';

                  return (
                    <div
                      key={m}
                      role="listitem"
                      className={`itei-month-cell ${cellClass}`}
                      data-month={m}
                    >
                      <div>{m}月</div>
                      <div>
                        {isCovered ? (
                          <IconCheck size={13} stroke={2} aria-hidden="true" />
                        ) : isMissing ? (
                          <IconAlertTriangle size={13} stroke={2} aria-hidden="true" />
                        ) : null}{' '}
                        <span>{statusText}</span>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {bundle && bundle.allAnomalies.length > 0 ? (
              <div className="itei-anomaly-panel" aria-label="导入阶段脏数据与异常提示">
                <div className="itei-label">
                  导入阶段检出事项（共 {bundle.allAnomalies.length} 项）
                </div>
                <div>
                  {bundle.allAnomalies.map((anom) => renderAnomalyRow(anom))}
                </div>
              </div>
            ) : null}
          </div>

          <div className="itei-card">
            <h2 className="itei-section-title">
              <span>
                <IconFileText size={18} stroke={2} aria-hidden="true" /> 1.2 往年考核表基线导入（可选 .docx）
              </span>
            </h2>
            <p>
              上传上年《仪综所考核表》（.docx），本系统自动提取考核人姓名、所属部门、技术职务、历史纵向课题简称与年初目标结构基线。
            </p>
            <div className="itei-form-group itei-field">
              <input
                ref={priorInputRef}
                id="itei-prior-docx-input"
                type="file"
                className="itei-input"
                accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                aria-label="选择上年考核表 .docx 基线文件"
                onChange={(e) => {
                  void handlePriorDocxChange(e);
                }}
              />
            </div>
            <div>
              {priorFileName ? (
                <span className="itei-badge itei-badge-info">
                  <IconCheck size={14} stroke={2} aria-hidden="true" />
                  <span>已加载基线：{priorFileName}</span>
                </span>
              ) : (
                <span className="itei-badge">
                  <IconInfoCircle size={14} stroke={2} aria-hidden="true" />
                  <span>状态：未加载往年基线（可选）</span>
                </span>
              )}
            </div>
          </div>
        </div>

        <aside className="itei-card itei-meta-drawer" aria-label="结构化元数据补录抽屉">
          <h2 className="itei-section-title">二、考核人元数据补录</h2>

          <div className="itei-form-group itei-field">
            <label className="itei-label" htmlFor="itei-meta-year">
              考核年度
            </label>
            <input
              id="itei-meta-year"
              type="number"
              className="itei-input"
              value={meta.year}
              onChange={(e) => {
                const parsed = Number(e.target.value);
                onChangeMeta({
                  ...meta,
                  year: Number.isFinite(parsed) && parsed > 0 ? parsed : meta.year,
                });
              }}
            />
          </div>

          <div className="itei-form-group itei-field">
            <label className="itei-label" htmlFor="itei-meta-name">
              考核人姓名
            </label>
            <input
              id="itei-meta-name"
              type="text"
              className="itei-input"
              value={meta.employeeName}
              placeholder="请输入考核人姓名"
              onChange={(e) =>
                onChangeMeta({
                  ...meta,
                  employeeName: e.target.value,
                })
              }
            />
          </div>

          <div className="itei-form-group itei-field">
            <label className="itei-label" htmlFor="itei-meta-dept">
              所属部门
            </label>
            <input
              id="itei-meta-dept"
              type="text"
              className="itei-input"
              value={meta.department}
              placeholder="例如：传感与仪器中心"
              onChange={(e) =>
                onChangeMeta({
                  ...meta,
                  department: e.target.value,
                })
              }
            />
          </div>

          <div className="itei-form-group itei-field">
            <label className="itei-label" htmlFor="itei-meta-job-title">
              技术职务
            </label>
            <input
              id="itei-meta-job-title"
              type="text"
              className="itei-input"
              value={meta.jobTitle}
              placeholder="例如：工程师 / 高级工程师"
              onChange={(e) =>
                onChangeMeta({
                  ...meta,
                  jobTitle: e.target.value,
                })
              }
            />
          </div>

          <div className="itei-form-group itei-field">
            <label className="itei-label" htmlFor="itei-meta-horiz-count">
              横向项目项数
            </label>
            <input
              id="itei-meta-horiz-count"
              type="number"
              min={0}
              step={1}
              className="itei-input"
              value={meta.horizontalContractCount ?? ''}
              placeholder="选填横向合同项数"
              onChange={(e) => {
                const raw = e.target.value.trim();
                onChangeMeta({
                  ...meta,
                  horizontalContractCount: raw === '' ? undefined : Number(raw),
                });
              }}
            />
          </div>

          <div className="itei-form-group itei-field">
            <label className="itei-label" htmlFor="itei-meta-horiz-rev">
              合同到款额［万元］
            </label>
            <input
              id="itei-meta-horiz-rev"
              type="number"
              min={0}
              step="0.01"
              className="itei-input"
              value={meta.horizontalRevenueWan ?? ''}
              placeholder="选填横向到款额（万元）"
              onChange={(e) => {
                const raw = e.target.value.trim();
                onChangeMeta({
                  ...meta,
                  horizontalRevenueWan: raw === '' ? undefined : Number(raw),
                });
              }}
            />
          </div>

          <div className="itei-form-group itei-field">
            <label className="itei-label" htmlFor="itei-meta-goals-override">
              年初重点目标覆写
            </label>
            <textarea
              id="itei-meta-goals-override"
              rows={3}
              className="itei-textarea"
              value={meta.annualGoalsOverviewOverride ?? ''}
              placeholder="选填：覆写考核表第一部分全所和部门重点工作目标表述"
              onChange={(e) =>
                onChangeMeta({
                  ...meta,
                  annualGoalsOverviewOverride: e.target.value,
                })
              }
            />
          </div>

          <div className="itei-form-group itei-field">
            <div className="itei-label">
              <IconPhoto size={15} stroke={2} aria-hidden="true" /> 可选软件截图附件（PNG / JPG）
            </div>
            <input
              ref={attachmentInputRef}
              id="itei-attachments-input"
              type="file"
              className="itei-input"
              accept="image/png,image/jpeg,.png,.jpg,.jpeg"
              multiple
              aria-label="上传软件截图附件 PNG 或 JPG"
              onChange={(e) => {
                void handleAttachmentFilesChange(e);
              }}
            />

            {attachments.length > 0 ? (
              <div className="itei-attachment-list" role="list" aria-label="已上传截图附件列表">
                {attachments.map((att, idx) => (
                  <div
                    key={`${att.filename}-${idx}`}
                    role="listitem"
                    className="itei-arb-item"
                  >
                    <div>
                      <span className="itei-badge itei-badge-info">{att.filename}</span>
                      <span className="itei-tag">{att.mimeType}</span>
                    </div>
                    <div className="itei-form-group">
                      <input
                        type="text"
                        className="itei-input"
                        aria-label={`附件图注 ${att.filename}`}
                        value={att.caption ?? ''}
                        placeholder="填写考核表内嵌图注说明"
                        onChange={(e) => handleCaptionChange(idx, e.target.value)}
                      />
                    </div>
                    <button
                      type="button"
                      className="itei-btn-secondary"
                      aria-label={`移除附件 ${att.filename}`}
                      onClick={() => handleRemoveAttachment(idx)}
                    >
                      <IconTrash size={14} stroke={2} aria-hidden="true" />
                      <span>移除</span>
                    </button>
                  </div>
                ))}
              </div>
            ) : (
              <p className="itei-attachments-empty">
                当前未添加截图附件，导出时将仅编排结构化公文与演进矩阵。
              </p>
            )}
          </div>
        </aside>
      </div>
    </section>
  );
}
