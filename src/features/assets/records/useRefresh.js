import { useCallback, useEffect, useRef, useState } from 'react';
import { useSharePointToken } from '../../../hooks/useRequests';
import { SHAREPOINT_SITE_URL } from '../useAssets';
import { PowerAppError } from './dataverse';
import { refreshRecords } from './refreshRecords';
import { useDataverseToken } from './useDataverseToken';

const IDLE = { phase: 'idle' };

/**
 * One refresh at a time, as something a dialog can draw.
 * `state.phase` is `idle`, `running`, `done` or `failed`.
 */
export function useRefresh({ onChanged }) {
  const getAppToken = useDataverseToken();
  const getToken = useSharePointToken();
  const [state, setState] = useState(IDLE);
  const running = useRef(null);

  // Leaving the page stops the copying between two records, as Stop does.
  useEffect(() => () => running.current?.abort(), []);

  const start = useCallback(async () => {
    if (running.current) return;
    const controller = new AbortController();
    running.current = controller;
    setState({ phase: 'running', step: { text: 'Starting' }, stopping: false });
    try {
      const summary = await refreshRecords({
        siteUrl: SHAREPOINT_SITE_URL,
        getAppToken,
        getToken,
        signal: controller.signal,
        onStep: (step) => setState((now) => ({ ...now, step })),
      });
      setState({ phase: 'done', summary });
    } catch (failure) {
      if (controller.signal.aborted) {
        setState({ phase: 'done', summary: { stopped: true, added: 0, updated: 0, unchanged: 0, marked: 0, held: 0, failures: [] } });
      } else {
        console.error('[In/Out records] Refresh failed:', failure);
        setState({
          phase: 'failed',
          message: failure instanceof PowerAppError
            ? failure.message
            : `The records could not be saved in the portal. ${failure.message ?? ''}`.trim(),
        });
      }
    } finally {
      running.current = null;
      onChanged();
    }
  }, [getAppToken, getToken, onChanged]);

  const stop = useCallback(() => {
    running.current?.abort();
    setState((now) => (now.phase === 'running' ? { ...now, stopping: true } : now));
  }, []);

  const close = useCallback(() => { if (!running.current) setState(IDLE); }, []);

  return { state, start, stop, close };
}
