import { useCallback, useEffect, useState } from 'react';
import { useIsAuthenticated } from '@azure/msal-react';
import { useSharePointToken } from '../../../hooks/useRequests';
import { SHAREPOINT_SITE_URL } from '../useAssets';
import { readRecords } from './readRecords';

const NOTHING = { records: [], refreshedAt: null, problems: [] };

/** The one read behind the In / Out records tab. */
export function useRecords() {
  const isAuthenticated = useIsAuthenticated();
  const getToken = useSharePointToken();
  const [data, setData] = useState(NOTHING);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');
  const [nonce, setNonce] = useState(0);
  const reload = useCallback(() => setNonce((n) => n + 1), []);

  useEffect(() => {
    if (!isAuthenticated) return undefined;
    let cancelled = false;
    (async () => {
      setLoading(true);
      setError('');
      try {
        const { accessToken } = await getToken();
        const read = await readRecords(SHAREPOINT_SITE_URL, accessToken);
        if (cancelled) return;
        setData(read);
        setError(read.problems.join(' '));
      } catch (failure) {
        if (!cancelled) setError(failure.message || 'The records could not be loaded');
      } finally {
        if (!cancelled) setLoading(false);
      }
    })();
    return () => { cancelled = true; };
  }, [isAuthenticated, getToken, nonce]);

  return { ...data, loading, error, reload };
}
