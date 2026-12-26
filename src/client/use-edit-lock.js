// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

/**
 * Shared cooperative edit-lease lock hook for Markdown and Draw.io viewers.
 *
 * Mirrors the OfficeView lock lifecycle:
 *  - Polls `/dsh-fast-office/lock?action=status` every 5s in preview mode so
 *    the user sees live availability ("其他人正在编辑，请稍后").
 *  - Acquires an exclusive lease before entering edit mode.
 *  - Heartbeats every 15s while editing and auto-saves + releases after 1 min
 *    with no real edit activity.
 *  - Releases cleanly on exit, target change, unmount, or page unload.
 */

import { useCallback, useEffect, useRef, useState } from 'react';
import {
  acquireDocumentLock,
  getDocumentLockStatus,
  heartbeatDocumentLock,
  releaseDocumentLock,
} from './sdk.js';

export const EDIT_IDLE_RELEASE_MS = 60000;
export const LOCK_HEARTBEAT_MS = 15000;
export const LOCK_POLL_MS = 5000;

export function isSaveErrorCode(err, code) {
  if (!err) return false;
  if (err.code === code) return true;
  if (typeof err.detail === 'string' && err.detail.includes(code)) return true;
  return false;
}

export function useEditLock({
  ctx,
  sessionId,
  path,
  cwd,
  enabled,
  isEditing,
  onIdleTimeout,
  onLockLost,
}) {
  const [lockInfo, setLockInfo] = useState(null);
  const clientIdRef = useRef(
    `fo-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`,
  );
  const lockOwnedRef = useRef(false);
  const hasEditActivityRef = useRef(false);
  const idleReleaseTimerRef = useRef(null);
  const heartbeatTimerRef = useRef(null);
  const mountedRef = useRef(true);
  const isEditingRef = useRef(isEditing);
  isEditingRef.current = isEditing;

  const ctxRef = useRef(ctx);
  ctxRef.current = ctx;
  const onIdleTimeoutRef = useRef(onIdleTimeout);
  onIdleTimeoutRef.current = onIdleTimeout;
  const onLockLostRef = useRef(onLockLost);
  onLockLostRef.current = onLockLost;

  useEffect(() => {
    mountedRef.current = true;
    return () => {
      mountedRef.current = false;
    };
  }, []);

  const stopTimers = useCallback(() => {
    if (idleReleaseTimerRef.current !== null) {
      clearTimeout(idleReleaseTimerRef.current);
      idleReleaseTimerRef.current = null;
    }
    if (heartbeatTimerRef.current !== null) {
      clearInterval(heartbeatTimerRef.current);
      heartbeatTimerRef.current = null;
    }
  }, []);

  const releaseLock = useCallback(
    (beacon = false) => {
      stopTimers();
      if (!lockOwnedRef.current || !enabled || !sessionId || !path) return;
      lockOwnedRef.current = false;
      void releaseDocumentLock(ctxRef.current, {
        sessionId,
        path,
        cwd: cwd || undefined,
        clientId: clientIdRef.current,
        beacon,
      });
    },
    [stopTimers, enabled, sessionId, path, cwd],
  );

  const scheduleIdleRelease = useCallback(() => {
    if (idleReleaseTimerRef.current !== null) {
      clearTimeout(idleReleaseTimerRef.current);
      idleReleaseTimerRef.current = null;
    }
    if (!enabled || !isEditingRef.current) return;
    idleReleaseTimerRef.current = setTimeout(() => {
      idleReleaseTimerRef.current = null;
      if (!mountedRef.current || !isEditingRef.current) return;
      void onIdleTimeoutRef.current?.();
    }, EDIT_IDLE_RELEASE_MS);
  }, [enabled]);

  const markActivity = useCallback(() => {
    hasEditActivityRef.current = true;
    scheduleIdleRelease();
  }, [scheduleIdleRelease]);

  const acquireLock = useCallback(async () => {
    if (!enabled || !sessionId || !path) {
      return { acquired: true, locked: false, owned: false };
    }
    const res = await acquireDocumentLock(ctxRef.current, {
      sessionId,
      path,
      cwd: cwd || undefined,
      clientId: clientIdRef.current,
    });
    if (!mountedRef.current) return null;
    if (!res) {
      // Older host without /lock route: degrade gracefully.
      return { acquired: true, locked: false, owned: false };
    }
    setLockInfo(res);
    if (res.acquired) {
      lockOwnedRef.current = true;
      hasEditActivityRef.current = false;
    }
    return res;
  }, [enabled, sessionId, path, cwd]);

  // Reset lock state when switching target document.
  const targetKey = `${sessionId || ''}\0${path || ''}\0${cwd || ''}`;
  const prevTargetKeyRef = useRef(targetKey);
  if (prevTargetKeyRef.current !== targetKey) {
    prevTargetKeyRef.current = targetKey;
    lockOwnedRef.current = false;
  }
  useEffect(() => {
    setLockInfo(null);
  }, [targetKey]);

  // Poll lock status while in preview mode.
  useEffect(() => {
    if (isEditing || !enabled || !sessionId || !path) return undefined;
    let cancelled = false;
    const poll = async () => {
      const res = await getDocumentLockStatus(ctxRef.current, {
        sessionId,
        path,
        cwd: cwd || undefined,
        clientId: clientIdRef.current,
      });
      if (!cancelled && mountedRef.current && res) {
        setLockInfo(res);
      }
    };
    void poll();
    const timer = setInterval(() => void poll(), LOCK_POLL_MS);
    return () => {
      cancelled = true;
      clearInterval(timer);
    };
  }, [isEditing, enabled, sessionId, path, cwd]);

  // Maintain heartbeat + 1-minute idle release while editing.
  useEffect(() => {
    if (!isEditing || !enabled || !sessionId || !path) {
      stopTimers();
      return undefined;
    }
    scheduleIdleRelease();
    heartbeatTimerRef.current = setInterval(async () => {
      if (!lockOwnedRef.current) return;
      const activity = hasEditActivityRef.current;
      hasEditActivityRef.current = false;
      const res = await heartbeatDocumentLock(ctxRef.current, {
        sessionId,
        path,
        cwd: cwd || undefined,
        clientId: clientIdRef.current,
        activity,
      });
      if (res && res.owned === false && mountedRef.current) {
        lockOwnedRef.current = false;
        stopTimers();
        setLockInfo(res);
        onLockLostRef.current?.(res);
      }
    }, LOCK_HEARTBEAT_MS);
    return () => {
      stopTimers();
    };
  }, [isEditing, enabled, sessionId, path, cwd, scheduleIdleRelease, stopTimers]);

  // Release lock cleanly on unload or unmount.
  useEffect(() => {
    const onUnload = () => releaseLock(true);
    if (typeof window !== 'undefined') {
      window.addEventListener('pagehide', onUnload);
      window.addEventListener('beforeunload', onUnload);
    }
    return () => {
      if (typeof window !== 'undefined') {
        window.removeEventListener('pagehide', onUnload);
        window.removeEventListener('beforeunload', onUnload);
      }
      releaseLock(true);
    };
  }, [releaseLock]);

  const lockedByOther = Boolean(lockInfo && lockInfo.locked && !lockInfo.owned);

  return {
    clientId: clientIdRef.current,
    lockInfo,
    lockedByOther,
    acquireLock,
    releaseLock,
    markActivity,
  };
}
