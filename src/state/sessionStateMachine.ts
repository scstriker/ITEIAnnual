import {
  SUMMARY_YEARS,
  type AdvancedPipelineStep,
  type LockedTrackMode,
  type QuickWizardStep,
  type SummaryYear,
  type YearKey,
  type YearSessionState,
} from '../core/contract';

export type YearSourceMutationKind = 'upload' | 'replace' | 'remove' | 'assign_month';

export type DeliverableExportKind = 'docx' | 'pptx' | 'zip';

export type Workflow2026Step = 'upload' | 'organize' | 'preview' | 'ppt';

export function canProceedFromUpload2026(params: {
  employeeName: string;
  validMonthCount: number;
  hasPendingSourceOps?: boolean;
  isBusy?: boolean;
}): { ok: true } | { ok: false; error: string } {
  if (params.isBusy) {
    return { ok: false, error: '错误：当前正在处理其他操作，请稍候。' };
  }
  if (params.hasPendingSourceOps) {
    return { ok: false, error: '错误：仍有待指派月份或待确认替换的文件，请先处理。' };
  }
  if (!params.employeeName.trim()) {
    return { ok: false, error: '错误：请先在首屏填写姓名后再继续。' };
  }
  if (!Number.isInteger(params.validMonthCount) || params.validMonthCount < 1) {
    return { ok: false, error: '错误：请至少上传 1 份有效 2026 年月报后再继续。' };
  }
  return { ok: true };
}

export function canExportInWorkflow2026(
  step: Workflow2026Step,
  validMonthCount: number,
  employeeName: string,
): boolean {
  return (
    (step === 'preview' || step === 'ppt') &&
    validMonthCount >= 1 &&
    employeeName.trim().length > 0
  );
}

export type YearSessionCommand =
  | {
      type: 'MUTATE_SOURCE_FILES';
      operation?: YearSourceMutationKind;
    }
  | {
      type: 'CONFIRM_QUICK_LOCK';
      validMonthCount: number;
      hasPendingSourceOps?: boolean;
    }
  | {
      type: 'QUICK_GO_TO_STEP';
      targetStep: QuickWizardStep;
    }
  | {
      type: 'DISMISS_QUICK_WIZARD';
    }
  | {
      type: 'FINALIZE_QUICK_RESULT';
      documentRevision: number;
    }
  | {
      type: 'CONFIRM_ADVANCED_LOCK';
      validMonthCount: number;
      hasPendingSourceOps?: boolean;
    }
  | {
      type: 'ADVANCED_GO_TO_STEP';
      targetStep: 1 | AdvancedPipelineStep;
    }
  | {
      type: 'FINALIZE_ADVANCED_WORD';
      documentRevision: number;
    }
  | {
      type: 'ENTER_RECOVERY';
      reason: string;
    }
  | {
      type: 'RESET_YEAR';
    };

export type YearSessionTransitionResult =
  | { ok: true; state: YearSessionState }
  | { ok: false; error: string };

export type ExportPermissionResult = { ok: true } | { ok: false; error: string };

const VALID_QUICK_STEPS: ReadonlySet<number> = new Set([1, 2, 3, 4, 5]);
const VALID_SUMMARY_YEARS: ReadonlySet<number> = new Set<number>(SUMMARY_YEARS);

export function isValidSummaryYear(year: unknown): year is SummaryYear {
  return typeof year === 'number' && Number.isInteger(year) && VALID_SUMMARY_YEARS.has(year);
}

export function isValidYearKey(value: unknown): value is YearKey {
  if (typeof value !== 'string' || !value.startsWith('year:')) return false;
  const parsed = Number(value.slice(5));
  return isValidSummaryYear(parsed) && `year:${parsed}` === value;
}

export function toYearKey(year: SummaryYear): YearKey {
  return `year:${year}`;
}

export function createInitialYearSessionState(): YearSessionState {
  return { status: 'uploading' };
}

export function isYearSourceEditable(state: YearSessionState): boolean {
  switch (state.status) {
    case 'uploading':
      return true;
    case 'quickLocked':
    case 'quickResult':
    case 'advancedLocked':
    case 'recoveryRequired':
      return false;
    default: {
      const _exhaustive: never = state;
      return _exhaustive;
    }
  }
}

export function isYearSourceLocked(state: YearSessionState): boolean {
  switch (state.status) {
    case 'uploading':
      return false;
    case 'quickLocked':
    case 'quickResult':
    case 'advancedLocked':
    case 'recoveryRequired':
      return true;
    default: {
      const _exhaustive: never = state;
      return _exhaustive;
    }
  }
}

export function getYearTrackMode(state: YearSessionState): LockedTrackMode | null {
  switch (state.status) {
    case 'uploading':
      return null;
    case 'quickLocked':
    case 'quickResult':
      return 'quick';
    case 'advancedLocked':
      return 'advanced';
    case 'recoveryRequired':
      return state.previousMode;
    default: {
      const _exhaustive: never = state;
      return _exhaustive;
    }
  }
}

export function canExportDocxInState(state: YearSessionState): boolean {
  switch (state.status) {
    case 'quickResult':
      return true;
    case 'advancedLocked':
      return state.step === 3 || state.step === 4;
    case 'uploading':
    case 'quickLocked':
    case 'recoveryRequired':
      return false;
    default: {
      const _exhaustive: never = state;
      return _exhaustive;
    }
  }
}

export function canExportPptxOrZipInState(
  state: YearSessionState,
  currentDocumentRevision: number,
): boolean {
  if (!Number.isInteger(currentDocumentRevision) || currentDocumentRevision < 0) {
    return false;
  }
  switch (state.status) {
    case 'quickResult':
      return state.finalizedRevision === currentDocumentRevision;
    case 'advancedLocked':
      return state.step === 4 && state.finalizedRevision === currentDocumentRevision;
    case 'uploading':
    case 'quickLocked':
    case 'recoveryRequired':
      return false;
    default: {
      const _exhaustive: never = state;
      return _exhaustive;
    }
  }
}

export function validateExportInState(
  state: YearSessionState,
  kind: DeliverableExportKind,
  currentDocumentRevision: number,
): ExportPermissionResult {
  if (state.status === 'recoveryRequired') {
    return {
      ok: false,
      error: '错误：当前年度处于异常恢复态，禁止导出文件。',
    };
  }
  if (kind === 'docx') {
    if (canExportDocxInState(state)) {
      return { ok: true };
    }
    return {
      ok: false,
      error: '错误：当前步骤尚未生成可导出的考核表正式清稿。',
    };
  }
  if (canExportPptxOrZipInState(state, currentDocumentRevision)) {
    return { ok: true };
  }
  return {
    ok: false,
    error: '错误：当前 Word 文稿尚未确认定稿或已发生变更，请重新确认定稿后再导出 PPT 或打包文件。',
  };
}

function rejectTransition(message: string): YearSessionTransitionResult {
  const normalized = message.startsWith('错误：') ? message : `错误：${message}`;
  return { ok: false, error: normalized };
}

export function transitionYearSessionState(
  current: YearSessionState,
  command: YearSessionCommand,
): YearSessionTransitionResult {
  switch (command.type) {
    case 'MUTATE_SOURCE_FILES': {
      if (current.status === 'uploading') {
        return { ok: true, state: { status: 'uploading' } };
      }
      if (current.status === 'recoveryRequired') {
        return rejectTransition('当前年度处于异常恢复态，禁止上传、替换或删除源文件。');
      }
      return rejectTransition('当前年度源文件已锁定，禁止补传、替换或删除单月文件。');
    }

    case 'CONFIRM_QUICK_LOCK': {
      if (current.status === 'advancedLocked') {
        return rejectTransition('当前年度已锁定为高级模式，禁止跨模式切换到快速模式。');
      }
      if (current.status === 'quickLocked' || current.status === 'quickResult') {
        return rejectTransition('当前年度已锁定为快速模式，请勿重复提交锁定。');
      }
      if (current.status === 'recoveryRequired') {
        return rejectTransition('当前年度处于异常恢复态，请先恢复或重新开始。');
      }
      if (Boolean(command.hasPendingSourceOps)) {
        return rejectTransition('仍有未完成的文件读取、月份指派或覆盖确认，暂时无法锁定。');
      }
      if (!Number.isInteger(command.validMonthCount) || command.validMonthCount < 1) {
        return rejectTransition('至少需要 1 个有效月份文件后才能确认锁定。');
      }
      return { ok: true, state: { status: 'quickLocked', step: 2 } };
    }

    case 'QUICK_GO_TO_STEP': {
      if (current.status === 'advancedLocked') {
        return rejectTransition('当前年度已锁定为高级模式，禁止执行快速模式步骤切换。');
      }
      if (current.status === 'quickResult') {
        return rejectTransition('快速模式结果页为只读状态，如需重选请点击重新开始。');
      }
      if (current.status === 'recoveryRequired') {
        return rejectTransition('当前年度处于异常恢复态，无法继续向导步骤。');
      }
      if (current.status !== 'quickLocked') {
        return rejectTransition('当前年度尚未确认锁定快速模式。');
      }
      if (!VALID_QUICK_STEPS.has(command.targetStep)) {
        return rejectTransition('快速模式目标步骤编号无效。');
      }
      return { ok: true, state: { status: 'quickLocked', step: command.targetStep } };
    }

    case 'DISMISS_QUICK_WIZARD': {
      if (current.status === 'uploading') {
        return { ok: true, state: { status: 'uploading' } };
      }
      if (current.status === 'quickLocked') {
        return { ok: true, state: { status: 'quickLocked', step: current.step } };
      }
      return rejectTransition('当前状态不支持收起快速模式向导。');
    }

    case 'FINALIZE_QUICK_RESULT': {
      if (current.status === 'advancedLocked') {
        return rejectTransition('当前年度已锁定为高级模式，禁止提交快速模式结果。');
      }
      if (current.status === 'recoveryRequired') {
        return rejectTransition('当前年度处于异常恢复态，禁止生成或导出结果。');
      }
      if (current.status !== 'quickLocked') {
        return rejectTransition('仅允许在快速模式向导第 5 步提交正式生成。');
      }
      if (current.step !== 5) {
        return rejectTransition('请先完成前序核对并在快速模式第 5 步提交正式生成。');
      }
      if (!Number.isInteger(command.documentRevision) || command.documentRevision < 0) {
        return rejectTransition('定稿文档版本号无效。');
      }
      return {
        ok: true,
        state: { status: 'quickResult', finalizedRevision: command.documentRevision },
      };
    }

    case 'CONFIRM_ADVANCED_LOCK': {
      if (current.status === 'quickLocked' || current.status === 'quickResult') {
        return rejectTransition('当前年度已锁定为快速模式，禁止跨模式切换到高级模式。');
      }
      if (current.status === 'advancedLocked') {
        return rejectTransition('当前年度已锁定为高级模式，请勿重复提交锁定。');
      }
      if (current.status === 'recoveryRequired') {
        return rejectTransition('当前年度处于异常恢复态，请先恢复或重新开始。');
      }
      if (Boolean(command.hasPendingSourceOps)) {
        return rejectTransition('仍有未完成的文件读取、月份指派或覆盖确认，暂时无法锁定。');
      }
      if (!Number.isInteger(command.validMonthCount) || command.validMonthCount < 1) {
        return rejectTransition('至少需要 1 个有效月份文件后才能确认锁定。');
      }
      return { ok: true, state: { status: 'advancedLocked', step: 2 } };
    }

    case 'ADVANCED_GO_TO_STEP': {
      if (current.status === 'quickLocked' || current.status === 'quickResult') {
        return rejectTransition('当前年度已锁定为快速模式，禁止执行高级模式步骤切换。');
      }
      if (current.status === 'recoveryRequired') {
        return rejectTransition('当前年度处于异常恢复态，无法切换高级模式步骤。');
      }
      if (current.status !== 'advancedLocked') {
        return rejectTransition('当前年度尚未确认锁定高级模式。');
      }
      if (command.targetStep === 1) {
        return rejectTransition('当前年度源文件已锁定，不可返回第 1 步传表页，如需重传请点击重新开始。');
      }
      if (command.targetStep === 4) {
        return rejectTransition('必须先在第 3 步确认 Word 定稿后才能进入第 4 步生成 PPT。');
      }
      if (command.targetStep !== 2 && command.targetStep !== 3) {
        return rejectTransition('高级模式目标步骤编号无效。');
      }
      return { ok: true, state: { status: 'advancedLocked', step: command.targetStep } };
    }

    case 'FINALIZE_ADVANCED_WORD': {
      if (current.status === 'quickLocked' || current.status === 'quickResult') {
        return rejectTransition('当前年度已锁定为快速模式，禁止执行高级模式 Word 定稿。');
      }
      if (current.status === 'recoveryRequired') {
        return rejectTransition('当前年度处于异常恢复态，禁止执行定稿操作。');
      }
      if (current.status !== 'advancedLocked') {
        return rejectTransition('当前年度尚未确认锁定高级模式。');
      }
      if (current.step !== 3) {
        return rejectTransition('仅允许在高级模式第 3 步确认 Word 定稿。');
      }
      if (!Number.isInteger(command.documentRevision) || command.documentRevision < 0) {
        return rejectTransition('定稿文档版本号无效。');
      }
      return {
        ok: true,
        state: {
          status: 'advancedLocked',
          step: 4,
          finalizedRevision: command.documentRevision,
        },
      };
    }

    case 'ENTER_RECOVERY': {
      const normalizedReason =
        typeof command.reason === 'string' && command.reason.trim().length > 0
          ? command.reason.trim()
          : '年度分区状态或源清单校验异常';
      return {
        ok: true,
        state: {
          status: 'recoveryRequired',
          previousMode: getYearTrackMode(current),
          reason: normalizedReason,
        },
      };
    }

    case 'RESET_YEAR': {
      return { ok: true, state: { status: 'uploading' } };
    }

    default: {
      const _exhaustive: never = command;
      return _exhaustive;
    }
  }
}
