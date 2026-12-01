import { useCallback, useEffect, useState } from 'react';
import { useIsAuthenticated } from '@azure/msal-react';
import { useSharePointToken } from '../../hooks/useRequests';
import { readEstimates, saveEstimate } from './sharepoint/estimatesStore';

const SHAREPOINT_SITE_URL =
  import.meta.env.VITE_SHAREPOINT_SITE_URL || 'https://pmwgroupcom.sharepoint.com/sites/IThelpdesk';

/**
 * The "+ Estimate" numbers on Places. Until they load -- or if they cannot be
 * read -- Places shows the real machines only, and never waits on this read.
 */
export function useEstimates() {
  const isAuthenticated = useIsAuthenticated();
  const getToken = useSharePointToken();
  const [estimates, setEstimates] = useState([]);
  const [error, setError] = useState('');
  const [nonce, setNonce] = useState(0);
  const reload = useCallback(() => setNonce((n) => n + 1), []);

  useEffect(() => {
    if (!isAuthenticated) return undefined;
    let cancelled = false;
    (async () => {
      try {
        const tokenRes = await getToken();
        const rows = await readEstimates(SHAREPOINT_SITE_URL, tokenRes.accessToken);
        if (!cancelled) { setEstimates(rows); setError(''); }
      } catch {
        if (!cancelled) setError('The estimates could not be read, so Places shows listed machines only.');
      }
    })();
    return () => { cancelled = true; };
  }, [isAuthenticated, getToken, nonce]);

  /** Save one estimate (0 and 0 removes it), then read them all again. */
  const save = useCallback(async (estimate) => {
    const tokenRes = await getToken();
    await saveEstimate({
      siteUrl: SHAREPOINT_SITE_URL,
      token: tokenRes.accessToken,
      estimate,
      existing: estimates,
      setBy: tokenRes.account?.username ?? '',
    });
    reload();
  }, [getToken, estimates, reload]);

  return { estimates, error, reload, save };
}
