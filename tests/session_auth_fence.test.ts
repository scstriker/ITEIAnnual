import { describe, expect, it } from 'vitest';
import type { YearSessionState } from '../src/core/contract';
import {
  canExportDocxInState,
  canExportPptxOrZipInState,
  createInitialYearSessionState,
  getYearTrackMode,
  isYearSourceEditable,
  isYearSourceLocked,
  transitionYearSessionState,
  validateExportInState,
} from '../src/state/sessionStateMachine';
import {
  DirtyYearSyncTracker,
  evaluateHealthProbeOutcome,
  executeLogoutSequence,
  sanitizeSameOriginAuthPath,
  SessionFenceController,
  shouldRequireWorkerAuthProbe,
} from '../src/state/sessionFence';

describe('S02 Slice 1: sessionStateMachine query helpers and Quick Mode lifecycle', () => {
  it('derives source edit/lock, track mode, and export permissions accurately across all states', () => {
    const uploading: YearSessionState = createInitialYearSessionState();
    const quickStep1: YearSessionState = { status: 'quickLocked', step: 1 };
    const quickStep5: YearSessionState = { status: 'quickLocked', step: 5 };
    const quickDone: YearSessionState = { status: 'quickResult', finalizedRevision: 4 };
    const advStep2: YearSessionState = { status: 'advancedLocked', step: 2 };
    const advStep3: YearSessionState = { status: 'advancedLocked', step: 3 };
    const advStep4: YearSessionState = { status: 'advancedLocked', step: 4, finalizedRevision: 7 };
    const recoveryQuick: YearSessionState = {
      status: 'recoveryRequired',
      previousMode: 'quick',
      reason: '源清单哈希不一致',
    };
    const recoveryNull: YearSessionState = {
      status: 'recoveryRequired',
      previousMode: null,
      reason: '分区记录缺失',
    };

    expect(isYearSourceEditable(uploading)).toBe(true);
    expect(isYearSourceEditable(quickStep1)).toBe(false);
    expect(isYearSourceEditable(quickStep5)).toBe(false);
    expect(isYearSourceEditable(quickDone)).toBe(false);
    expect(isYearSourceEditable(advStep2)).toBe(false);
    expect(isYearSourceEditable(advStep3)).toBe(false);
    expect(isYearSourceEditable(advStep4)).toBe(false);
    expect(isYearSourceEditable(recoveryQuick)).toBe(false);
    expect(isYearSourceEditable(recoveryNull)).toBe(false);

    expect(isYearSourceLocked(uploading)).toBe(false);
    expect(isYearSourceLocked(quickStep1)).toBe(true);
    expect(isYearSourceLocked(quickStep5)).toBe(true);
    expect(isYearSourceLocked(quickDone)).toBe(true);
    expect(isYearSourceLocked(advStep2)).toBe(true);
    expect(isYearSourceLocked(advStep3)).toBe(true);
    expect(isYearSourceLocked(advStep4)).toBe(true);
    expect(isYearSourceLocked(recoveryQuick)).toBe(true);
    expect(isYearSourceLocked(recoveryNull)).toBe(true);

    expect(getYearTrackMode(uploading)).toBeNull();
    expect(getYearTrackMode(quickStep1)).toBe('quick');
    expect(getYearTrackMode(quickDone)).toBe('quick');
    expect(getYearTrackMode(advStep2)).toBe('advanced');
    expect(getYearTrackMode(advStep4)).toBe('advanced');
    expect(getYearTrackMode(recoveryQuick)).toBe('quick');
    expect(getYearTrackMode(recoveryNull)).toBeNull();

    expect(canExportDocxInState(uploading)).toBe(false);
    expect(canExportDocxInState(quickStep5)).toBe(false);
    expect(canExportDocxInState(quickDone)).toBe(true);
    expect(canExportDocxInState(advStep2)).toBe(false);
    expect(canExportDocxInState(advStep3)).toBe(true);
    expect(canExportDocxInState(advStep4)).toBe(true);
    expect(canExportDocxInState(recoveryQuick)).toBe(false);

    expect(canExportPptxOrZipInState(uploading, 0)).toBe(false);
    expect(canExportPptxOrZipInState(quickStep5, 4)).toBe(false);
    expect(canExportPptxOrZipInState(quickDone, 4)).toBe(true);
    expect(canExportPptxOrZipInState(quickDone, 5)).toBe(false);
    expect(canExportPptxOrZipInState(advStep3, 7)).toBe(false);
    expect(canExportPptxOrZipInState(advStep4, 7)).toBe(true);
    expect(canExportPptxOrZipInState(advStep4, 8)).toBe(false);
    expect(canExportPptxOrZipInState(recoveryQuick, 4)).toBe(false);
  });

  it('enforces Quick Mode lock preconditions, step navigation (including read-only step 1 & Esc collapse), and finalization', () => {
    const initial = createInitialYearSessionState();

    // Cancelling transient Quick Step 1 preview before confirming leaves state in uploading
    const previewCancel = transitionYearSessionState(initial, { type: 'DISMISS_QUICK_WIZARD' });
    expect(previewCancel).toEqual({ ok: true, state: { status: 'uploading' } });

    // Preconditions: validMonthCount >= 1 and !hasPendingSourceOps
    const noMonths = transitionYearSessionState(initial, {
      type: 'CONFIRM_QUICK_LOCK',
      validMonthCount: 0,
      hasPendingSourceOps: false,
    });
    expect(noMonths.ok).toBe(false);
    if (!noMonths.ok) {
      expect(noMonths.error.startsWith('错误：')).toBe(true);
    }

    const pendingOps = transitionYearSessionState(initial, {
      type: 'CONFIRM_QUICK_LOCK',
      validMonthCount: 3,
      hasPendingSourceOps: true,
    });
    expect(pendingOps.ok).toBe(false);
    if (!pendingOps.ok) {
      expect(pendingOps.error.startsWith('错误：')).toBe(true);
    }

    // Confirm quick lock -> quickLocked step 2
    const locked = transitionYearSessionState(initial, {
      type: 'CONFIRM_QUICK_LOCK',
      validMonthCount: 3,
      hasPendingSourceOps: false,
    });
    expect(locked).toEqual({ ok: true, state: { status: 'quickLocked', step: 2 } });
    if (!locked.ok) throw new Error('expected lock to succeed');

    // Step back to Step 1 -> stays quickLocked (source strictly read-only)
    const backToStep1 = transitionYearSessionState(locked.state, {
      type: 'QUICK_GO_TO_STEP',
      targetStep: 1,
    });
    expect(backToStep1).toEqual({ ok: true, state: { status: 'quickLocked', step: 1 } });
    if (!backToStep1.ok) throw new Error('expected step 1');
    expect(isYearSourceEditable(backToStep1.state)).toBe(false);
    expect(isYearSourceLocked(backToStep1.state)).toBe(true);

    // Esc / collapse modal while quickLocked preserves saved step and locked status
    const collapsed = transitionYearSessionState(backToStep1.state, {
      type: 'DISMISS_QUICK_WIZARD',
    });
    expect(collapsed).toEqual({ ok: true, state: { status: 'quickLocked', step: 1 } });

    // Cannot finalize before step 5
    const prematureFinalize = transitionYearSessionState(locked.state, {
      type: 'FINALIZE_QUICK_RESULT',
      documentRevision: 1,
    });
    expect(prematureFinalize.ok).toBe(false);
    if (!prematureFinalize.ok) {
      expect(prematureFinalize.error.startsWith('错误：')).toBe(true);
    }

    // Navigate forward to step 5 and finalize
    const step5 = transitionYearSessionState(locked.state, {
      type: 'QUICK_GO_TO_STEP',
      targetStep: 5,
    });
    expect(step5).toEqual({ ok: true, state: { status: 'quickLocked', step: 5 } });
    if (!step5.ok) throw new Error('expected step 5');

    const finalized = transitionYearSessionState(step5.state, {
      type: 'FINALIZE_QUICK_RESULT',
      documentRevision: 3,
    });
    expect(finalized).toEqual({
      ok: true,
      state: { status: 'quickResult', finalizedRevision: 3 },
    });
    if (!finalized.ok) throw new Error('expected finalized');

    // QuickResult is read-only: cannot step back into wizard
    const stepFromResult = transitionYearSessionState(finalized.state, {
      type: 'QUICK_GO_TO_STEP',
      targetStep: 4,
    });
    expect(stepFromResult.ok).toBe(false);
    if (!stepFromResult.ok) {
      expect(stepFromResult.error.startsWith('错误：')).toBe(true);
    }
  });
});

describe('S02 Slice 2: Advanced Mode lifecycle, cross-track mutex, file-lock, recovery, and reset', () => {
  it('enforces Advanced Mode transitions 2 <-> 3 -> 4, rejects step 1 and unfinalized step 4, and strips finalizedRevision on rollback', () => {
    const uploading = createInitialYearSessionState();

    // Mutating files in uploading is allowed
    expect(
      transitionYearSessionState(uploading, { type: 'MUTATE_SOURCE_FILES', operation: 'upload' }),
    ).toEqual({ ok: true, state: { status: 'uploading' } });

    // Preconditions on CONFIRM_ADVANCED_LOCK
    const rejectedNoMonth = transitionYearSessionState(uploading, {
      type: 'CONFIRM_ADVANCED_LOCK',
      validMonthCount: 0,
    });
    expect(rejectedNoMonth.ok).toBe(false);
    if (!rejectedNoMonth.ok) expect(rejectedNoMonth.error.startsWith('错误：')).toBe(true);

    const rejectedPending = transitionYearSessionState(uploading, {
      type: 'CONFIRM_ADVANCED_LOCK',
      validMonthCount: 2,
      hasPendingSourceOps: true,
    });
    expect(rejectedPending.ok).toBe(false);
    if (!rejectedPending.ok) expect(rejectedPending.error.startsWith('错误：')).toBe(true);

    // Lock into Advanced Step 2
    const step2Res = transitionYearSessionState(uploading, {
      type: 'CONFIRM_ADVANCED_LOCK',
      validMonthCount: 6,
      hasPendingSourceOps: false,
    });
    expect(step2Res).toEqual({ ok: true, state: { status: 'advancedLocked', step: 2 } });
    if (!step2Res.ok) throw new Error('expected step 2');

    // Cannot step back to 1 or jump straight to 4
    const backTo1 = transitionYearSessionState(step2Res.state, {
      type: 'ADVANCED_GO_TO_STEP',
      targetStep: 1,
    });
    expect(backTo1.ok).toBe(false);
    if (!backTo1.ok) expect(backTo1.error.startsWith('错误：')).toBe(true);

    const jumpTo4 = transitionYearSessionState(step2Res.state, {
      type: 'ADVANCED_GO_TO_STEP',
      targetStep: 4,
    });
    expect(jumpTo4.ok).toBe(false);
    if (!jumpTo4.ok) expect(jumpTo4.error.startsWith('错误：')).toBe(true);

    // Cannot finalize Word directly from Step 2
    const prematureFinalize = transitionYearSessionState(step2Res.state, {
      type: 'FINALIZE_ADVANCED_WORD',
      documentRevision: 2,
    });
    expect(prematureFinalize.ok).toBe(false);
    if (!prematureFinalize.ok) expect(prematureFinalize.error.startsWith('错误：')).toBe(true);

    // Step 2 -> Step 3 -> Step 2 -> Step 3
    const step3Res = transitionYearSessionState(step2Res.state, {
      type: 'ADVANCED_GO_TO_STEP',
      targetStep: 3,
    });
    expect(step3Res).toEqual({ ok: true, state: { status: 'advancedLocked', step: 3 } });
    if (!step3Res.ok) throw new Error('expected step 3');
    expect(canExportDocxInState(step3Res.state)).toBe(true);
    expect(canExportPptxOrZipInState(step3Res.state, 2)).toBe(false);

    const backTo2 = transitionYearSessionState(step3Res.state, {
      type: 'ADVANCED_GO_TO_STEP',
      targetStep: 2,
    });
    expect(backTo2).toEqual({ ok: true, state: { status: 'advancedLocked', step: 2 } });

    // Finalize Word from Step 3 -> Step 4 with finalizedRevision = 5
    const step4Res = transitionYearSessionState(step3Res.state, {
      type: 'FINALIZE_ADVANCED_WORD',
      documentRevision: 5,
    });
    expect(step4Res).toEqual({
      ok: true,
      state: { status: 'advancedLocked', step: 4, finalizedRevision: 5 },
    });
    if (!step4Res.ok) throw new Error('expected step 4');
    expect(canExportPptxOrZipInState(step4Res.state, 5)).toBe(true);
    expect(validateExportInState(step4Res.state, 'pptx', 5)).toEqual({ ok: true });
    expect(validateExportInState(step4Res.state, 'zip', 5)).toEqual({ ok: true });
    // Bumping documentRevision disables PPTX/ZIP until re-finalized
    expect(canExportPptxOrZipInState(step4Res.state, 6)).toBe(false);
    const staleRevExport = validateExportInState(step4Res.state, 'pptx', 6);
    expect(staleRevExport.ok).toBe(false);
    if (!staleRevExport.ok) expect(staleRevExport.error.startsWith('错误：')).toBe(true);

    // Stepping back 4 -> 3 or 4 -> 2 strips finalizedRevision and disables PPTX/ZIP export
    const rollbackTo3 = transitionYearSessionState(step4Res.state, {
      type: 'ADVANCED_GO_TO_STEP',
      targetStep: 3,
    });
    expect(rollbackTo3).toEqual({ ok: true, state: { status: 'advancedLocked', step: 3 } });
    if (!rollbackTo3.ok) throw new Error('expected rollback to 3');
    expect('finalizedRevision' in rollbackTo3.state).toBe(false);
    expect(canExportPptxOrZipInState(rollbackTo3.state, 5)).toBe(false);

    const rollbackTo2 = transitionYearSessionState(step4Res.state, {
      type: 'ADVANCED_GO_TO_STEP',
      targetStep: 2,
    });
    expect(rollbackTo2).toEqual({ ok: true, state: { status: 'advancedLocked', step: 2 } });
    if (!rollbackTo2.ok) throw new Error('expected rollback to 2');
    expect('finalizedRevision' in rollbackTo2.state).toBe(false);
    expect(canExportDocxInState(rollbackTo2.state)).toBe(false);
  });

  it('S02: rejects cross-track transitions, post-lock file mutations, and recovery escapes in both lock submission orders', () => {
    // Simulated CAS store for same year across two tabs
    const runDualTabRace = (first: 'quick' | 'advanced') => {
      let committedState: YearSessionState = { status: 'uploading' };
      let committedRevision = 1;
      const committedManifestHash = 'manifest-sha256-fixed';

      const tryCommitLock = (expectedRevision: number, mode: 'quick' | 'advanced') => {
        if (committedRevision !== expectedRevision) {
          return { ok: false as const, error: '错误：并发版本冲突，另一标签页已完成锁定。' };
        }
        const cmd =
          mode === 'quick'
            ? ({ type: 'CONFIRM_QUICK_LOCK', validMonthCount: 5 } as const)
            : ({ type: 'CONFIRM_ADVANCED_LOCK', validMonthCount: 5 } as const);
        const res = transitionYearSessionState(committedState, cmd);
        if (!res.ok) return res;
        committedState = res.state;
        committedRevision += 1;
        return res;
      };

      const second = first === 'quick' ? 'advanced' : 'quick';
      const firstOutcome = tryCommitLock(1, first);
      const secondOutcome = tryCommitLock(1, second);

      expect(firstOutcome.ok).toBe(true);
      expect(secondOutcome.ok).toBe(false);
      expect(getYearTrackMode(committedState)).toBe(first);

      // Direct cross-track commands, Esc, step-back, and file mutations against committedState all fail to change mode or unlock files
      const crossLock = transitionYearSessionState(
        committedState,
        second === 'quick'
          ? { type: 'CONFIRM_QUICK_LOCK', validMonthCount: 5 }
          : { type: 'CONFIRM_ADVANCED_LOCK', validMonthCount: 5 },
      );
      expect(crossLock.ok).toBe(false);
      if (!crossLock.ok) expect(crossLock.error.startsWith('错误：')).toBe(true);

      const crossStep = transitionYearSessionState(
        committedState,
        second === 'quick'
          ? { type: 'QUICK_GO_TO_STEP', targetStep: 2 }
          : { type: 'ADVANCED_GO_TO_STEP', targetStep: 3 },
      );
      expect(crossStep.ok).toBe(false);
      if (!crossStep.ok) expect(crossStep.error.startsWith('错误：')).toBe(true);

      const mutateFiles = transitionYearSessionState(committedState, {
        type: 'MUTATE_SOURCE_FILES',
        operation: 'replace',
      });
      expect(mutateFiles.ok).toBe(false);
      if (!mutateFiles.ok) expect(mutateFiles.error.startsWith('错误：')).toBe(true);

      expect(getYearTrackMode(committedState)).toBe(first);
      expect(isYearSourceLocked(committedState)).toBe(true);
      expect(committedManifestHash).toBe('manifest-sha256-fixed');
    };

    runDualTabRace('quick');
    runDualTabRace('advanced');

    // Recovery locks out all mutations, step changes, and exports except RESET_YEAR
    const adv4: YearSessionState = { status: 'advancedLocked', step: 4, finalizedRevision: 3 };
    const enteredRecovery = transitionYearSessionState(adv4, {
      type: 'ENTER_RECOVERY',
      reason: '源表缺失第 3 月字节',
    });
    expect(enteredRecovery).toEqual({
      ok: true,
      state: {
        status: 'recoveryRequired',
        previousMode: 'advanced',
        reason: '源表缺失第 3 月字节',
      },
    });
    if (!enteredRecovery.ok) throw new Error('expected recovery');

    const blockedCommands = [
      { type: 'MUTATE_SOURCE_FILES', operation: 'upload' } as const,
      { type: 'CONFIRM_QUICK_LOCK', validMonthCount: 4 } as const,
      { type: 'CONFIRM_ADVANCED_LOCK', validMonthCount: 4 } as const,
      { type: 'QUICK_GO_TO_STEP', targetStep: 2 } as const,
      { type: 'ADVANCED_GO_TO_STEP', targetStep: 3 } as const,
      { type: 'FINALIZE_QUICK_RESULT', documentRevision: 4 } as const,
      { type: 'FINALIZE_ADVANCED_WORD', documentRevision: 4 } as const,
    ];
    for (const cmd of blockedCommands) {
      const r = transitionYearSessionState(enteredRecovery.state, cmd);
      expect(r.ok).toBe(false);
      if (!r.ok) expect(r.error.startsWith('错误：')).toBe(true);
    }

    const docxInRecovery = validateExportInState(enteredRecovery.state, 'docx', 3);
    expect(docxInRecovery.ok).toBe(false);
    if (!docxInRecovery.ok) expect(docxInRecovery.error.startsWith('错误：')).toBe(true);

    // Only RESET_YEAR returns recoveryRequired (and any locked state) back to uploading
    const resetRes = transitionYearSessionState(enteredRecovery.state, { type: 'RESET_YEAR' });
    expect(resetRes).toEqual({ ok: true, state: { status: 'uploading' } });
  });
});

describe('S06 Slice 3: Auth URL sanitizer, production probe requirement, and health probe gate policy', () => {
  it('sanitizes same-origin and trusted ITEINav auth URLs while blocking OWASP open-redirect vectors', () => {
    expect(sanitizeSameOriginAuthPath('/sign-in?redirect=%2Fannual%2F', '/sign-in')).toBe(
      '/sign-in?redirect=%2Fannual%2F',
    );
    expect(
      sanitizeSameOriginAuthPath(
        'https://nav.sensor-cloud.org/login?next=https%3A%2F%2Fannual.sensor-cloud.org%2F',
        '/sign-in',
      ),
    ).toBe('https://nav.sensor-cloud.org/login?next=https%3A%2F%2Fannual.sensor-cloud.org%2F');
    expect(
      sanitizeSameOriginAuthPath('https://nav.sensor-cloud.org/logout?from=annual', '/logout'),
    ).toBe('https://nav.sensor-cloud.org/logout?from=annual');

    const maliciousInputs: unknown[] = [
      '',
      null,
      undefined,
      123,
      '//evil.example/phish',
      '/\\evil.example/phish',
      '/annual\\..\\evil',
      '/sign-in\r\nSet-Cookie:x=1',
      ' /sign-in',
      'javascript:alert(1)',
      'http://nav.sensor-cloud.org/login',
      'https://evil.sensor-cloud.org/login',
      'https://user:pass@nav.sensor-cloud.org/login',
      'https://nav.sensor-cloud.org//evil.example',
      'https://nav.sensor-cloud.org/\\evil.example',
      'https://nav.sensor-cloud.org/path\\evil',
    ];
    for (const raw of maliciousInputs) {
      expect(sanitizeSameOriginAuthPath(raw, '/sign-in')).toBe('/sign-in');
      expect(sanitizeSameOriginAuthPath(raw, '/logout')).toBe('/logout');
    }
  });

  it('S06: forces Worker auth probe in production builds regardless of standalone/host flags', () => {
    // Production builds NEVER fall back to local-offline even if standalone flag is misconfigured
    expect(
      shouldRequireWorkerAuthProbe({
        isProdBuild: true,
        isCanvasStandalone: true,
        protocol: 'http:',
        hostname: 'localhost',
        pathname: '/',
        hasFetchMock: false,
      }),
    ).toBe(true);
    expect(shouldRequireWorkerAuthProbe({ isProdBuild: true })).toBe(true);

    // Non-prod dev mode respects explicit standalone offline flag and origin heuristics
    expect(
      shouldRequireWorkerAuthProbe({
        isProdBuild: false,
        isCanvasStandalone: true,
        protocol: 'https:',
        hostname: 'annual.sensor-cloud.org',
        pathname: '/annual/',
      }),
    ).toBe(false);
    expect(
      shouldRequireWorkerAuthProbe({
        isProdBuild: false,
        protocol: 'https:',
        hostname: 'annual.sensor-cloud.org',
        pathname: '/',
      }),
    ).toBe(true);
    expect(
      shouldRequireWorkerAuthProbe({
        isProdBuild: false,
        protocol: 'http:',
        hostname: 'localhost',
        pathname: '/annual/',
      }),
    ).toBe(true);
    expect(
      shouldRequireWorkerAuthProbe({
        isProdBuild: false,
        protocol: 'http:',
        hostname: 'localhost',
        pathname: '/',
        hasFetchMock: true,
      }),
    ).toBe(true);
    expect(
      shouldRequireWorkerAuthProbe({
        isProdBuild: false,
        protocol: 'http:',
        hostname: 'localhost',
        pathname: '/',
        hasFetchMock: false,
      }),
    ).toBe(false);
    expect(
      shouldRequireWorkerAuthProbe({
        isProdBuild: false,
        protocol: 'file:',
        hostname: 'annual.sensor-cloud.org',
        pathname: '/annual/',
      }),
    ).toBe(false);
  });

  it('S06: gates all cold-start failures without local-offline fallback and preserves session on mid-session transient outages', () => {
    // Cold-start 401 -> unauthorized
    expect(
      evaluateHealthProbeOutcome({
        hasAuthenticatedSession: false,
        httpStatus: 401,
        body: { auth: { loginUrl: 'https://nav.sensor-cloud.org/sign-in' } },
      }),
    ).toEqual({
      kind: 'gate',
      status: 'unauthorized',
      loginUrl: 'https://nav.sensor-cloud.org/sign-in',
      logoutUrl: '/logout',
    });

    // Cold-start 403 & account_disabled & forbidden_role
    expect(
      evaluateHealthProbeOutcome({
        hasAuthenticatedSession: false,
        httpStatus: 403,
        body: {},
      }),
    ).toMatchObject({ kind: 'gate', status: 'account_disabled' });
    expect(
      evaluateHealthProbeOutcome({
        hasAuthenticatedSession: false,
        httpStatus: 403,
        body: { viewer: { authenticated: false, code: 'forbidden_role' } },
      }),
    ).toMatchObject({ kind: 'gate', status: 'forbidden_role' });
    expect(
      evaluateHealthProbeOutcome({
        hasAuthenticatedSession: false,
        httpStatus: 200,
        body: { viewer: { authenticated: false, code: 'account_disabled' } },
      }),
    ).toMatchObject({ kind: 'gate', status: 'account_disabled' });

    // Cold-start 503, 500, 404, network error, invalid JSON, 200 missing viewer/subject, 200 identity_unavailable -> service_unavailable (ZERO local-offline)
    const coldStartUnavailableCases = [
      { hasAuthenticatedSession: false, httpStatus: 503, body: {} },
      { hasAuthenticatedSession: false, httpStatus: 500, invalidJson: true },
      { hasAuthenticatedSession: false, httpStatus: 404, body: {} },
      { hasAuthenticatedSession: false, networkError: true },
      { hasAuthenticatedSession: false, httpStatus: 200, invalidJson: true },
      { hasAuthenticatedSession: false, httpStatus: 200, body: {} },
      {
        hasAuthenticatedSession: false,
        httpStatus: 200,
        body: { viewer: { authenticated: true, subject: '   ' } },
      },
      {
        hasAuthenticatedSession: false,
        httpStatus: 200,
        body: { viewer: { authenticated: false, code: 'identity_unavailable' } },
      },
      {
        hasAuthenticatedSession: false,
        httpStatus: 200,
        body: { viewer: { authenticated: false, code: 'access_unavailable' } },
      },
    ] as const;

    for (const c of coldStartUnavailableCases) {
      const outcome = evaluateHealthProbeOutcome(c);
      expect(outcome).toMatchObject({
        kind: 'gate',
        status: 'service_unavailable',
      });
    }

    // Cold-start 200 valid viewer -> authenticated
    const coldAuth = evaluateHealthProbeOutcome({
      hasAuthenticatedSession: false,
      httpStatus: 200,
      body: {
        auth: {
          loginUrl: 'https://nav.sensor-cloud.org/sign-in',
          logoutUrl: 'https://evil.example/steal',
        },
        viewer: {
          authenticated: true,
          subject: 'user-alpha',
          name: '测试甲',
          role: 'staff',
        },
      },
    });
    expect(coldAuth.kind).toBe('authenticated');
    if (coldAuth.kind === 'authenticated') {
      expect(coldAuth.accountScope).not.toBe('local-offline');
      expect(coldAuth.accountScope.length).toBeGreaterThan(0);
      expect(coldAuth.viewer.subject).toBe('user-alpha');
      expect(coldAuth.loginUrl).toBe('https://nav.sensor-cloud.org/sign-in');
      expect(coldAuth.logoutUrl).toBe('/logout');
      expect(coldAuth.switchedAccount).toBe(false);
    }

    // Mid-session transient 503 / network error / identity_unavailable -> preserve_session
    const activeScope = coldAuth.kind === 'authenticated' ? coldAuth.accountScope : 'user-alpha';
    expect(
      evaluateHealthProbeOutcome({
        hasAuthenticatedSession: true,
        currentSubject: 'user-alpha',
        currentAccountScope: activeScope,
        httpStatus: 503,
        invalidJson: true,
      }),
    ).toMatchObject({ kind: 'preserve_session', reason: 'transient_outage' });

    expect(
      evaluateHealthProbeOutcome({
        hasAuthenticatedSession: true,
        currentSubject: 'user-alpha',
        currentAccountScope: activeScope,
        networkError: true,
      }),
    ).toMatchObject({ kind: 'preserve_session', reason: 'transient_outage' });

    expect(
      evaluateHealthProbeOutcome({
        hasAuthenticatedSession: true,
        currentSubject: 'user-alpha',
        currentAccountScope: activeScope,
        httpStatus: 200,
        body: { viewer: { authenticated: false, code: 'identity_unavailable' } },
      }),
    ).toMatchObject({ kind: 'preserve_session', reason: 'transient_outage' });

    // Mid-session 401 / 403 / explicit unauthenticated -> immediate gate
    expect(
      evaluateHealthProbeOutcome({
        hasAuthenticatedSession: true,
        currentSubject: 'user-alpha',
        currentAccountScope: activeScope,
        httpStatus: 401,
      }),
    ).toMatchObject({ kind: 'gate', status: 'unauthorized' });

    expect(
      evaluateHealthProbeOutcome({
        hasAuthenticatedSession: true,
        currentSubject: 'user-alpha',
        currentAccountScope: activeScope,
        httpStatus: 403,
        body: { error: { code: 'account_disabled' } },
      }),
    ).toMatchObject({ kind: 'gate', status: 'account_disabled' });

    // Mid-session different subject (or storedSessionSubject mismatch) -> authenticated with switchedAccount: true
    const switchedMidSession = evaluateHealthProbeOutcome({
      hasAuthenticatedSession: true,
      currentSubject: 'user-alpha',
      currentAccountScope: activeScope,
      storedSessionSubject: 'user-alpha',
      httpStatus: 200,
      body: {
        viewer: { authenticated: true, subject: 'user-beta', name: '测试乙' },
      },
    });
    expect(switchedMidSession).toMatchObject({
      kind: 'authenticated',
      switchedAccount: true,
    });

    const switchedFromStored = evaluateHealthProbeOutcome({
      hasAuthenticatedSession: false,
      storedSessionSubject: 'user-alpha',
      httpStatus: 200,
      body: {
        viewer: { authenticated: true, subject: 'user-beta' },
      },
    });
    expect(switchedFromStored).toMatchObject({
      kind: 'authenticated',
      switchedAccount: true,
    });
  });
});

describe('S07 Slice 4: SessionFenceController async isolation, year round-trip, and revision fences', () => {
  it('marks fences invalid before authentication and invalidates in-flight tasks across 2026 -> 2025 -> 2026 even with identical sessionEpoch', () => {
    const controller = new SessionFenceController({ initialYearKey: 'year:2026' });

    // Before auth: accountScope is null -> captured fence is immediately invalid and aborted
    const preAuthFence = controller.capture();
    expect(preAuthFence.snapshot.accountScope).toBeNull();
    expect(preAuthFence.signal.aborted).toBe(true);
    expect(preAuthFence.isValid()).toBe(false);
    expect(controller.validate(preAuthFence)).toBe(false);
    expect(controller.validate(preAuthFence.snapshot)).toBe(false);

    // Authenticate account
    controller.setAuthenticatedAccount({
      accountScope: 'acct:user-alpha',
      dbInstanceId: 'db-inst-001',
      yearKey: 'year:2026',
    });
    controller.syncPartitionMeta('year:2026', {
      sessionEpoch: 2,
      revision: 4,
      documentRevision: 3,
      optionsRevision: 1,
    });
    controller.syncPartitionMeta('year:2025', {
      sessionEpoch: 2,
      revision: 1,
      documentRevision: 1,
      optionsRevision: 0,
    });

    // Pre-auth fence must remain invalid after auth
    expect(preAuthFence.isValid()).toBe(false);

    // Capture upload/parse fence on year:2026 (sessionEpoch = 2)
    const upload2026Fence = controller.capture();
    expect(upload2026Fence.isValid()).toBe(true);
    expect(upload2026Fence.signal.aborted).toBe(false);

    // Switch 2026 -> 2025 -> 2026: both years have sessionEpoch = 2, yet old 2026 fence MUST fail & abort
    controller.switchYear('year:2025');
    expect(upload2026Fence.signal.aborted).toBe(true);
    expect(upload2026Fence.isValid()).toBe(false);

    controller.switchYear('year:2026');
    expect(controller.getState().activeYearKey).toBe('year:2026');
    expect(controller.getPartitionMeta('year:2026').sessionEpoch).toBe(2);
    expect(upload2026Fence.snapshot.yearKey).toBe('year:2026');
    expect(upload2026Fence.snapshot.sessionEpoch).toBe(2);
    expect(upload2026Fence.isValid()).toBe(false);
    expect(controller.validate(upload2026Fence.snapshot)).toBe(false);

    // Re-entering the same year also increments workspaceEpoch
    const sameYearFence = controller.capture();
    expect(sameYearFence.isValid()).toBe(true);
    controller.switchYear('year:2026');
    expect(sameYearFence.signal.aborted).toBe(true);
    expect(sameYearFence.isValid()).toBe(false);
  });

  it('S07: enforces documentRevision and optionsRevision against both live state and committed DB record, and invalidates on reset or account switch', () => {
    const controller = new SessionFenceController({ initialYearKey: 'year:2026' });
    controller.setAuthenticatedAccount({
      accountScope: 'acct:user-alpha',
      dbInstanceId: 'db-inst-001',
      yearKey: 'year:2026',
    });
    controller.syncPartitionMeta('year:2026', {
      sessionEpoch: 1,
      revision: 5,
      documentRevision: 3,
      optionsRevision: 2,
    });

    const docxFence = controller.capture({ requireDocumentRevision: true });
    const pptxFence = controller.capture({
      requireDocumentRevision: true,
      requireOptionsRevision: true,
    });
    const zipFence = controller.capture({
      requireDocumentRevision: true,
      requireOptionsRevision: true,
    });

    const matchingCommitted = {
      dbInstanceId: 'db-inst-001',
      sessionEpoch: 1,
      documentRevision: 3,
      optionsRevision: 2,
    };
    expect(controller.validate(docxFence, matchingCommitted)).toBe(true);
    expect(controller.validate(pptxFence, matchingCommitted)).toBe(true);
    expect(controller.validate(zipFence, matchingCommitted)).toBe(true);

    // Explicit null committedRecord (missing/purged DB record before download) fails validation
    expect(controller.validate(docxFence, null)).toBe(false);

    // PPT option change (density or motto) bumps optionsRevision -> invalidates old PPTX and ZIP, keeps DOCX valid
    controller.syncPartitionMeta('year:2026', {
      revision: 6,
      optionsRevision: 3,
    });
    const updatedOptionsCommitted = {
      dbInstanceId: 'db-inst-001',
      sessionEpoch: 1,
      documentRevision: 3,
      optionsRevision: 3,
    };
    expect(controller.validate(docxFence, updatedOptionsCommitted)).toBe(true);
    expect(controller.validate(pptxFence, updatedOptionsCommitted)).toBe(false);
    expect(controller.validate(zipFence, updatedOptionsCommitted)).toBe(false);

    // Even if live meta hadn't synced yet, committed DB mismatch alone blocks download
    const freshPptxFence = controller.capture({
      requireDocumentRevision: true,
      requireOptionsRevision: true,
    });
    expect(
      controller.validate(freshPptxFence, {
        dbInstanceId: 'db-inst-001',
        sessionEpoch: 1,
        documentRevision: 3,
        optionsRevision: 4,
      }),
    ).toBe(false);
    expect(
      controller.validate(freshPptxFence, {
        dbInstanceId: 'db-inst-001',
        sessionEpoch: 1,
        documentRevision: 4,
        optionsRevision: 3,
      }),
    ).toBe(false);

    // Word edit or re-finalization bumps documentRevision -> invalidates DOCX as well
    controller.syncPartitionMeta('year:2026', {
      revision: 7,
      documentRevision: 4,
    });
    expect(docxFence.isValid()).toBe(false);
    expect(freshPptxFence.isValid()).toBe(false);

    // RESET_YEAR bumps sessionEpoch, resets revisions, and aborts active year signal
    const beforeResetFence = controller.capture({ requireDocumentRevision: true });
    expect(beforeResetFence.isValid()).toBe(true);
    controller.recordPartitionReset('year:2026', 2);
    expect(beforeResetFence.signal.aborted).toBe(true);
    expect(beforeResetFence.isValid()).toBe(false);
    expect(controller.getPartitionMeta('year:2026')).toEqual({
      sessionEpoch: 2,
      revision: 0,
      documentRevision: 0,
      optionsRevision: 0,
    });

    // Account switch bumps sessionToken, aborts account & workspace signals, and retires old dbInstanceId
    const beforeSwitchFence = controller.capture();
    expect(beforeSwitchFence.isValid()).toBe(true);
    controller.setAuthenticatedAccount({
      accountScope: 'acct:user-beta',
      dbInstanceId: 'db-inst-002',
      yearKey: 'year:2026',
    });
    expect(beforeSwitchFence.signal.aborted).toBe(true);
    expect(beforeSwitchFence.isValid()).toBe(false);

    // Slow hydration year staging + null -> dbInstanceId binding + dbInstanceId -> null retirement
    const hydrating = new SessionFenceController({ initialYearKey: 'year:2026' });
    hydrating.setAuthenticatedAccount({
      accountScope: 'acct:user-gamma',
      dbInstanceId: null,
      yearKey: 'year:2026',
    });
    const preDbFence = hydrating.capture();
    expect(preDbFence.isValid()).toBe(true);
    hydrating.stagePendingHydrationYear('year:2024');
    const pendingYear = hydrating.consumePendingHydrationYear();
    expect(pendingYear).toBe('year:2024');
    expect(hydrating.consumePendingHydrationYear()).toBeNull();

    hydrating.setAuthenticatedAccount({
      accountScope: 'acct:user-gamma',
      dbInstanceId: 'db-gamma-01',
      yearKey: pendingYear ?? 'year:2026',
    });
    expect(preDbFence.isValid()).toBe(false);
    expect(hydrating.getState().activeYearKey).toBe('year:2024');

    const activeGammaFence = hydrating.capture();
    expect(activeGammaFence.isValid()).toBe(true);
    // Clearing dbInstanceId back to null must retire db-gamma-01 and abort activeGammaFence
    hydrating.setAuthenticatedAccount({
      accountScope: 'acct:user-gamma',
      dbInstanceId: null,
    });
    expect(activeGammaFence.signal.aborted).toBe(true);
    expect(activeGammaFence.isValid()).toBe(false);
    expect(() =>
      hydrating.setAuthenticatedAccount({
        accountScope: 'acct:user-gamma',
        dbInstanceId: 'db-gamma-01',
      }),
    ).toThrow(/错误：/);
  });
});

describe('S08 Slice 5: Two-tab logout lock, blocked DB purge, POST failure fallback, and visibility re-probe suppression', () => {
  it('S08: locks both tabs before DB purge, suppresses ACCOUNT_CLEARED when purge is blocked, falls back safely on POST failure, and blocks visibilitychange auto-unlock and old dbInstanceId reuse', async () => {
    const tabA = new SessionFenceController({ initialYearKey: 'year:2026' });
    const tabB = new SessionFenceController({ initialYearKey: 'year:2025' });

    tabA.setAuthenticatedAccount({
      accountScope: 'acct:user-alpha',
      dbInstanceId: 'db-shared-01',
      yearKey: 'year:2026',
    });
    tabB.setAuthenticatedAccount({
      accountScope: 'acct:user-alpha',
      dbInstanceId: 'db-shared-01',
      yearKey: 'year:2025',
    });

    const tabAPendingSave = tabA.capture();
    const tabBPendingSave = tabB.capture();
    expect(tabAPendingSave.isValid()).toBe(true);
    expect(tabBPendingSave.isValid()).toBe(true);

    const timeline: string[] = [];
    let navigatedUrl: string | null = null;

    // Case 1: Blocked DB deletion + POST /api/annual/logout network failure
    const blockedResult = await executeLogoutSequence({
      fenceController: tabA,
      fallbackLogoutUrl: 'https://evil.example/open-redirect',
      cancelPendingSaves: () => {
        timeline.push('tabA:cancelPendingSaves');
      },
      clearSessionIdentity: () => {
        timeline.push('tabA:clearSessionIdentity');
      },
      broadcastAccountLoggedOut: (scope) => {
        timeline.push(`broadcast:ACCOUNT_LOGGED_OUT:${scope}`);
        // Peer tab receives ACCOUNT_LOGGED_OUT synchronously before DB deletion completes
        const lockedPeer = tabB.handleRemoteAccountLoggedOut(scope);
        expect(lockedPeer).toBe(true);
        timeline.push('tabB:enteredLogoutLock');
      },
      purgeAccountDb: async () => {
        // At the moment DB purge runs, BOTH tabs must already be locked and in-flight saves invalidated
        expect(tabA.isLogoutLocked()).toBe(true);
        expect(tabB.isLogoutLocked()).toBe(true);
        expect(tabAPendingSave.signal.aborted).toBe(true);
        expect(tabBPendingSave.signal.aborted).toBe(true);
        expect(tabAPendingSave.isValid()).toBe(false);
        expect(tabBPendingSave.isValid()).toBe(false);
        timeline.push('tabA:purgeAccountDb:blocked');
        return { ok: false, status: 'blocked' as const };
      },
      broadcastAccountCleared: () => {
        timeline.push('broadcast:ACCOUNT_CLEARED');
      },
      postServerLogout: async () => {
        timeline.push('tabA:postServerLogout:failed');
        throw new Error('Network unreachable');
      },
      navigateTo: (url) => {
        navigatedUrl = url;
        timeline.push(`tabA:navigate:${url}`);
      },
    });

    expect(blockedResult).toEqual({
      previousAccountScope: 'acct:user-alpha',
      logoutLocked: true,
      purgeCompleted: false,
      finalLogoutUrl: '/logout',
    });
    expect(navigatedUrl).toBe('/logout');
    expect(timeline).toEqual([
      'tabA:cancelPendingSaves',
      'tabA:clearSessionIdentity',
      'broadcast:ACCOUNT_LOGGED_OUT:acct:user-alpha',
      'tabB:enteredLogoutLock',
      'tabA:purgeAccountDb:blocked',
      'tabA:postServerLogout:failed',
      'tabA:navigate:/logout',
    ]);
    // ACCOUNT_CLEARED was NEVER emitted when DB purge was blocked
    expect(timeline).not.toContain('broadcast:ACCOUNT_CLEARED');

    // visibilitychange MUST NOT auto-unlock either tab
    expect(tabA.canRunHealthProbe('visibilitychange')).toBe(false);
    expect(tabB.canRunHealthProbe('visibilitychange')).toBe(false);
    // Explicit manual re-check by user IS permitted
    expect(tabA.canRunHealthProbe('manual')).toBe(true);
    expect(tabB.canRunHealthProbe('manual')).toBe(true);

    // Stale tasks cannot commit or rebuild DB; retired dbInstanceId cannot be reused
    expect(tabA.capture().isValid()).toBe(false);
    expect(tabB.capture().isValid()).toBe(false);
    expect(() =>
      tabA.setAuthenticatedAccount({
        accountScope: 'acct:user-alpha',
        dbInstanceId: 'db-shared-01',
        yearKey: 'year:2026',
      }),
    ).toThrow(/错误：/);

    // Explicit manual re-login with a brand-new dbInstanceId unlocks cleanly, and clean logout emits ACCOUNT_CLEARED
    tabA.setAuthenticatedAccount({
      accountScope: 'acct:user-alpha',
      dbInstanceId: 'db-shared-02',
      yearKey: 'year:2026',
    });
    expect(tabA.isLogoutLocked()).toBe(false);
    expect(tabA.canRunHealthProbe('visibilitychange')).toBe(true);

    let clearedBroadcastScope: string | null = null;
    const cleanResult = await executeLogoutSequence({
      fenceController: tabA,
      fallbackLogoutUrl: '/logout',
      purgeAccountDb: async () => ({ ok: true, status: 'cleared' as const }),
      broadcastAccountCleared: (scope) => {
        clearedBroadcastScope = scope;
      },
      postServerLogout: async () => ({
        logoutUrl: 'https://nav.sensor-cloud.org/logout?client=annual',
      }),
    });
    expect(cleanResult.purgeCompleted).toBe(true);
    expect(clearedBroadcastScope).toBe('acct:user-alpha');
    expect(cleanResult.finalLogoutUrl).toBe('https://nav.sensor-cloud.org/logout?client=annual');
  });

  it('P1-8: allows same-account re-authentication with the same dbInstanceId after temporary 401 gate while keeping pre-gate fences invalid and still retiring dbInstanceId on real logout', () => {
    const controller = new SessionFenceController({ initialYearKey: 'year:2026' });
    controller.setAuthenticatedAccount({
      accountScope: 'acct:user-alpha',
      dbInstanceId: 'db-gate-reauth-01',
      yearKey: 'year:2026',
    });
    controller.syncPartitionMeta('year:2026', {
      sessionEpoch: 2,
      revision: 4,
      documentRevision: 3,
      optionsRevision: 1,
    });

    const preGateFence = controller.capture({
      requireDocumentRevision: true,
      requireOptionsRevision: true,
    });
    expect(preGateFence.isValid()).toBe(true);
    expect(preGateFence.signal.aborted).toBe(false);

    // Temporary 401 gate (DB NOT deleted): lockLogout = false
    controller.enterGateOrLogout({ lockLogout: false });
    expect(controller.isLogoutLocked()).toBe(false);
    expect(preGateFence.signal.aborted).toBe(true);
    expect(preGateFence.isValid()).toBe(false);
    expect(controller.validate(preGateFence.snapshot)).toBe(false);

    // Re-authenticating the same account with the exact same dbInstanceId must succeed
    expect(() =>
      controller.setAuthenticatedAccount({
        accountScope: 'acct:user-alpha',
        dbInstanceId: 'db-gate-reauth-01',
        yearKey: 'year:2026',
      }),
    ).not.toThrow();

    // Restore identical partition metadata to prove token/epoch/abort (not just missing meta) block pre-gate fences
    controller.syncPartitionMeta('year:2026', {
      sessionEpoch: 2,
      revision: 4,
      documentRevision: 3,
      optionsRevision: 1,
    });
    expect(preGateFence.signal.aborted).toBe(true);
    expect(preGateFence.isValid()).toBe(false);
    expect(controller.validate(preGateFence.snapshot)).toBe(false);

    const postReauthFence = controller.capture({
      requireDocumentRevision: true,
      requireOptionsRevision: true,
    });
    expect(postReauthFence.signal.aborted).toBe(false);
    expect(postReauthFence.isValid()).toBe(true);

    // Real logout via enterGateOrLogout({ lockLogout: true }) must still retire dbInstanceId
    controller.enterGateOrLogout({ lockLogout: true });
    expect(controller.isLogoutLocked()).toBe(true);
    expect(postReauthFence.signal.aborted).toBe(true);
    expect(postReauthFence.isValid()).toBe(false);
    expect(() =>
      controller.setAuthenticatedAccount({
        accountScope: 'acct:user-alpha',
        dbInstanceId: 'db-gate-reauth-01',
        yearKey: 'year:2026',
      }),
    ).toThrow(/错误：/);

    // Real logout via enterLogoutLock() must also retire the active dbInstanceId
    controller.setAuthenticatedAccount({
      accountScope: 'acct:user-alpha',
      dbInstanceId: 'db-gate-reauth-02',
      yearKey: 'year:2026',
    });
    controller.enterLogoutLock();
    expect(controller.isLogoutLocked()).toBe(true);
    expect(() =>
      controller.setAuthenticatedAccount({
        accountScope: 'acct:user-alpha',
        dbInstanceId: 'db-gate-reauth-02',
        yearKey: 'year:2026',
      }),
    ).toThrow(/错误：/);
  });
});

describe('S03 Slice 6: DirtyYearSyncTracker multi-tab concurrency, echo prevention, busy deferral, draft preservation, and reset dominance', () => {
  it('S03: filters self-echoes, wrong account/DB, invalid years, malformed messages, and stale/equal versions while preserving independent per-year writes', () => {
    const tabATracker = new DirtyYearSyncTracker();
    const tabBTracker = new DirtyYearSyncTracker();

    // Tab A writes year:2025 (rev 1) and Tab B writes year:2026 (rev 1) at the exact same timestamp
    tabATracker.markSynced('year:2025', 0, 1);
    tabBTracker.markSynced('year:2026', 0, 1);

    const baseCtxA = {
      currentAccountScope: 'acct:user-alpha',
      currentDbInstanceId: 'db-01',
      localTabId: 'tab-A',
      isBusy: false,
      hasUnsavedLocalDraftForYear: () => false,
    };
    const baseCtxB = {
      currentAccountScope: 'acct:user-alpha',
      currentDbInstanceId: 'db-01',
      localTabId: 'tab-B',
      isBusy: false,
      hasUnsavedLocalDraftForYear: () => false,
    };

    // Self-echo is dropped
    expect(
      tabATracker.evaluateIncomingPartitionEvent(
        {
          type: 'PARTITION_UPDATED',
          accountScope: 'acct:user-alpha',
          dbInstanceId: 'db-01',
          yearKey: 'year:2025',
          sessionEpoch: 0,
          revision: 1,
          updatedAt: 1700000000000,
          senderId: 'tab-A',
        },
        baseCtxA,
      ),
    ).toEqual({ action: 'ignore', reason: 'self_event' });

    // Cross-year updates at identical timestamp both reload cleanly without clobbering the other year
    expect(
      tabATracker.evaluateIncomingPartitionEvent(
        {
          type: 'PARTITION_UPDATED',
          accountScope: 'acct:user-alpha',
          dbInstanceId: 'db-01',
          yearKey: 'year:2026',
          sessionEpoch: 0,
          revision: 1,
          updatedAt: 1700000000000,
          senderId: 'tab-B',
        },
        baseCtxA,
      ),
    ).toEqual({ action: 'reload_now', yearKey: 'year:2026' });
    tabATracker.markSynced('year:2026', 0, 1);

    expect(
      tabBTracker.evaluateIncomingPartitionEvent(
        {
          type: 'PARTITION_UPDATED',
          accountScope: 'acct:user-alpha',
          dbInstanceId: 'db-01',
          yearKey: 'year:2025',
          sessionEpoch: 0,
          revision: 1,
          updatedAt: 1700000000000,
          senderId: 'tab-A',
        },
        baseCtxB,
      ),
    ).toEqual({ action: 'reload_now', yearKey: 'year:2025' });
    tabBTracker.markSynced('year:2025', 0, 1);

    // Out-of-order / duplicate equal or older broadcasts are ignored (preventing infinite echo loops)
    tabATracker.markSynced('year:2026', 0, 3);
    expect(
      tabATracker.evaluateIncomingPartitionEvent(
        {
          type: 'PARTITION_UPDATED',
          accountScope: 'acct:user-alpha',
          dbInstanceId: 'db-01',
          yearKey: 'year:2026',
          sessionEpoch: 0,
          revision: 3,
          senderId: 'tab-B',
        },
        baseCtxA,
      ),
    ).toEqual({ action: 'ignore', reason: 'stale_or_equal' });
    expect(
      tabATracker.evaluateIncomingPartitionEvent(
        {
          type: 'PARTITION_UPDATED',
          accountScope: 'acct:user-alpha',
          dbInstanceId: 'db-01',
          yearKey: 'year:2026',
          sessionEpoch: 0,
          revision: 2,
          senderId: 'tab-B',
        },
        baseCtxA,
      ),
    ).toEqual({ action: 'ignore', reason: 'stale_or_equal' });

    // Wrong account, mismatched dbInstanceId (and optional recheck), invalid year, and malformed payloads
    expect(
      tabATracker.evaluateIncomingPartitionEvent(
        {
          type: 'PARTITION_UPDATED',
          accountScope: 'acct:user-beta',
          dbInstanceId: 'db-01',
          yearKey: 'year:2026',
          sessionEpoch: 0,
          revision: 9,
          senderId: 'tab-B',
        },
        baseCtxA,
      ),
    ).toEqual({ action: 'ignore', reason: 'account_mismatch' });

    expect(
      tabATracker.evaluateIncomingPartitionEvent(
        {
          type: 'PARTITION_UPDATED',
          accountScope: 'acct:user-alpha',
          dbInstanceId: 'db-02',
          yearKey: 'year:2026',
          sessionEpoch: 0,
          revision: 9,
          senderId: 'tab-B',
        },
        baseCtxA,
      ),
    ).toEqual({ action: 'ignore', reason: 'db_instance_mismatch' });

    expect(
      tabATracker.evaluateIncomingPartitionEvent(
        {
          type: 'PARTITION_UPDATED',
          accountScope: 'acct:user-alpha',
          dbInstanceId: 'db-02',
          yearKey: 'year:2026',
          sessionEpoch: 0,
          revision: 9,
          senderId: 'tab-B',
        },
        { ...baseCtxA, allowDbInstanceRecheck: true },
      ),
    ).toEqual({
      action: 'recheck_db_instance',
      yearKey: 'year:2026',
      incomingDbInstanceId: 'db-02',
    });

    expect(
      tabATracker.evaluateIncomingPartitionEvent(
        {
          type: 'PARTITION_UPDATED',
          accountScope: 'acct:user-alpha',
          dbInstanceId: 'db-01',
          yearKey: 'year:2019',
          sessionEpoch: 0,
          revision: 9,
          senderId: 'tab-B',
        },
        baseCtxA,
      ),
    ).toEqual({ action: 'ignore', reason: 'invalid_year' });

    expect(tabATracker.evaluateIncomingPartitionEvent(null, baseCtxA)).toEqual({
      action: 'ignore',
      reason: 'malformed_event',
    });
  });

  it('S03: defers remote updates when busy or holding unsaved local draft, lets PARTITION_RESET win immediately, and converges when channel is missing/dropped', () => {
    const tracker = new DirtyYearSyncTracker();
    tracker.markSynced('year:2026', 0, 2);
    tracker.markSynced('year:2025', 0, 1);

    // 1. Busy tab defers update into dirtyYears without dropping it
    const busyDecision = tracker.evaluateIncomingPartitionEvent(
      {
        type: 'PARTITION_UPDATED',
        accountScope: 'acct:user-alpha',
        dbInstanceId: 'db-01',
        yearKey: 'year:2025',
        sessionEpoch: 0,
        revision: 3,
        senderId: 'tab-B',
      },
      {
        currentAccountScope: 'acct:user-alpha',
        currentDbInstanceId: 'db-01',
        localTabId: 'tab-A',
        isBusy: true,
        hasUnsavedLocalDraftForYear: () => false,
      },
    );
    expect(busyDecision).toEqual({
      action: 'defer_dirty',
      yearKey: 'year:2025',
      preserveLocalDraftForComparison: false,
    });

    // If local write (0, 2) finishes while remote (0, 3) is still ahead, year:2025 stays dirty until (0, 3) is synced
    tracker.markSynced('year:2025', 0, 2);
    expect(tracker.getDirtyYears()).toContain('year:2025');

    // 2. Unsaved local text draft on year:2026 defers with preserveLocalDraftForComparison: true even when idle
    const draftDecision = tracker.evaluateIncomingPartitionEvent(
      {
        type: 'PARTITION_UPDATED',
        accountScope: 'acct:user-alpha',
        dbInstanceId: 'db-01',
        yearKey: 'year:2026',
        sessionEpoch: 0,
        revision: 4,
        senderId: 'tab-B',
      },
      {
        currentAccountScope: 'acct:user-alpha',
        currentDbInstanceId: 'db-01',
        localTabId: 'tab-A',
        isBusy: false,
        hasUnsavedLocalDraftForYear: (yk) => yk === 'year:2026',
      },
    );
    expect(draftDecision).toEqual({
      action: 'defer_dirty',
      yearKey: 'year:2026',
      preserveLocalDraftForComparison: true,
    });

    // Consume dirty years when tab converges
    expect(tracker.consumeDirtyYears()).toEqual(['year:2025', 'year:2026']);
    expect(tracker.consumeDirtyYears()).toEqual([]);
    tracker.markSynced('year:2025', 0, 3);
    tracker.markSynced('year:2026', 0, 4);

    // 3. PARTITION_RESET with sessionEpoch > knownEpoch ALWAYS wins immediately even if busy AND holding unsaved local draft
    tracker.evaluateIncomingPartitionEvent(
      {
        type: 'PARTITION_UPDATED',
        accountScope: 'acct:user-alpha',
        dbInstanceId: 'db-01',
        yearKey: 'year:2026',
        sessionEpoch: 0,
        revision: 5,
        senderId: 'tab-B',
      },
      {
        currentAccountScope: 'acct:user-alpha',
        currentDbInstanceId: 'db-01',
        localTabId: 'tab-A',
        isBusy: true,
        hasUnsavedLocalDraftForYear: () => true,
      },
    );
    expect(tracker.getDirtyYears()).toEqual(['year:2026']);

    const resetDecision = tracker.evaluateIncomingPartitionEvent(
      {
        type: 'PARTITION_RESET',
        accountScope: 'acct:user-alpha',
        dbInstanceId: 'db-01',
        yearKey: 'year:2026',
        sessionEpoch: 1,
        revision: 0,
        senderId: 'tab-B',
      },
      {
        currentAccountScope: 'acct:user-alpha',
        currentDbInstanceId: 'db-01',
        localTabId: 'tab-A',
        isBusy: true,
        hasUnsavedLocalDraftForYear: () => true,
      },
    );
    expect(resetDecision).toEqual({ action: 'immediate_reset', yearKey: 'year:2026' });
    // Pre-reset dirty entry for year:2026 was cleared by immediate_reset
    expect(tracker.getDirtyYears()).toEqual([]);
    tracker.markSynced('year:2026', 1, 0);

    // Stale reset with equal or lower sessionEpoch is ignored
    expect(
      tracker.evaluateIncomingPartitionEvent(
        {
          type: 'PARTITION_RESET',
          accountScope: 'acct:user-alpha',
          dbInstanceId: 'db-01',
          yearKey: 'year:2026',
          sessionEpoch: 1,
          revision: 0,
          senderId: 'tab-B',
        },
        {
          currentAccountScope: 'acct:user-alpha',
          currentDbInstanceId: 'db-01',
          localTabId: 'tab-A',
          isBusy: false,
          hasUnsavedLocalDraftForYear: () => false,
        },
      ),
    ).toEqual({ action: 'ignore', reason: 'stale_or_equal' });

    // 4. Visibility restore / no-BroadcastChannel convergence via reconcileObservedVersions
    const reconActions = tracker.reconcileObservedVersions(
      {
        'year:2025': { sessionEpoch: 0, revision: 3 }, // unchanged -> ignored
        'year:2026': { sessionEpoch: 1, revision: 2 }, // missed update -> reload_now
        'year:2024': { sessionEpoch: 2, revision: 0 }, // missed reset -> immediate_reset
      },
      {
        isBusy: false,
        hasUnsavedLocalDraftForYear: () => false,
      },
    );
    expect(reconActions).toEqual([
      { action: 'immediate_reset', yearKey: 'year:2024' },
      { action: 'reload_now', yearKey: 'year:2026' },
    ]);

    // 5. Dropped/missed PARTITION_RESET followed by new-epoch writes (revision >= 1) MUST still trigger immediate_reset even when busy or holding unsaved draft
    const droppedResetUpdate = tracker.evaluateIncomingPartitionEvent(
      {
        type: 'PARTITION_UPDATED',
        accountScope: 'acct:user-alpha',
        dbInstanceId: 'db-01',
        yearKey: 'year:2026',
        sessionEpoch: 2,
        revision: 1,
        senderId: 'tab-B',
      },
      {
        currentAccountScope: 'acct:user-alpha',
        currentDbInstanceId: 'db-01',
        localTabId: 'tab-A',
        isBusy: true,
        hasUnsavedLocalDraftForYear: () => true,
      },
    );
    expect(droppedResetUpdate).toEqual({ action: 'immediate_reset', yearKey: 'year:2026' });

    const missedChannelResetAndUpload = tracker.reconcileObservedVersions(
      {
        'year:2025': { sessionEpoch: 1, revision: 2 },
      },
      {
        isBusy: true,
        hasUnsavedLocalDraftForYear: () => true,
      },
    );
    expect(missedChannelResetAndUpload).toEqual([
      { action: 'immediate_reset', yearKey: 'year:2025' },
    ]);
  });
});





