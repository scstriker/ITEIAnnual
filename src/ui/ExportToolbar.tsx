import React from 'react';
import {
  IconFileSpreadsheet,
  IconFileWord,
  IconFileDiff,
  IconPresentation,
  IconPackageExport,
} from '@tabler/icons-react';
import type { CanonicalAnnualLedger } from '../core/contract';

export interface ExportToolbarProps {
  ledger: CanonicalAnnualLedger;
  onExportXlsx: () => Promise<void>;
  onExportCleanDocx: () => Promise<void>;
  onExportTrackChangesDocx: () => Promise<void>;
  onExportPptx: () => Promise<void>;
  onExportAllZip: () => Promise<void>;
  busyTarget: string | null;
}

export function ExportToolbar(props: ExportToolbarProps): JSX.Element {
  const {
    ledger,
    onExportXlsx,
    onExportCleanDocx,
    onExportTrackChangesDocx,
    onExportPptx,
    onExportAllZip,
    busyTarget,
  } = props;

  const isBusy = busyTarget !== null;

  return (
    <div className="itei-export-bar" role="region" aria-label="同源三端产物导出栏">
      <div>
        <strong>同源核定基线：</strong>
        <span>
          {ledger.meta.employeeName} · {ledger.meta.year}年度 · 核定总工作量{' '}
          <strong>{ledger.totalAnnualDays}</strong> 天（覆盖 {ledger.coveredMonths.length} 个考评月，归并{' '}
          {ledger.projects.length} 项业务实体）
        </span>
      </div>

      <div className="itei-toolbar-actions">
        <button
          type="button"
          className="itei-btn-secondary"
          disabled={isBusy}
          onClick={() => void onExportXlsx()}
        >
          <IconFileSpreadsheet size={16} stroke={2} />
          <span>{busyTarget === 'xlsx' ? '正在生成台账...' : '导出 年度总结.xlsx'}</span>
        </button>

        <button
          type="button"
          className="itei-btn-primary"
          disabled={isBusy}
          onClick={() => void onExportCleanDocx()}
        >
          <IconFileWord size={16} stroke={2} />
          <span>{busyTarget === 'docx-clean' ? '正在编译清稿...' : '导出 考核表_正式清稿.docx'}</span>
        </button>

        <button
          type="button"
          className="itei-btn-secondary"
          disabled={isBusy}
          onClick={() => void onExportTrackChangesDocx()}
        >
          <IconFileDiff size={16} stroke={2} />
          <span>{busyTarget === 'docx-track' ? '正在写入修订...' : '导出 考核表_修订溯源版.docx'}</span>
        </button>

        <button
          type="button"
          className="itei-btn-secondary"
          disabled={isBusy}
          onClick={() => void onExportPptx()}
        >
          <IconPresentation size={16} stroke={2} />
          <span>{busyTarget === 'pptx' ? '正在排版幻灯...' : '导出 述职报告.pptx'}</span>
        </button>

        <button
          type="button"
          className="itei-btn-accent"
          disabled={isBusy}
          onClick={() => void onExportAllZip()}
        >
          <IconPackageExport size={16} stroke={2} />
          <span>{busyTarget === 'zip' ? '正在打包归档...' : '一键打包四件套.zip'}</span>
        </button>
      </div>
    </div>
  );
}
