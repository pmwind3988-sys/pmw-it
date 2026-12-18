import { useCallback, useEffect, useState } from 'react';
import { useIsAuthenticated } from '@azure/msal-react';
import { useSharePointToken } from '../../hooks/useRequests';
import { readWarranties, saveWarranty } from './sharepoint/warrantyStore';

const SHAREPOINT_SITE_URL =
  import.meta.env.VITE_SHAREPOINT_SITE_URL || 'https://pmwgroupcom.sharepoint.com/sites/IThelpdesk';

/**
 * The warranties IT has recorded. Until they load, or if they cannot be read,
 * every machine reads "Not checked" and the device list never waits on this.
 */
export function useWarranties() {
  const isAuthenticated = useIsAuthenticated();
  const getToken = useSharePointToken();
  const [records, setRecords] = useState([]);
  const [error, setError] = useState('');
  const [nonce, setNonce] = useState(0);
  const reload = useCallback(() => setNonce((n) => n + 1), []);

  useEffect(() => {
    if (!isAuthenticated) return undefined;
    let cancelled = false;
    (async () => {
      try {
        const tokenRes = await getToken();
        const rows = await readWarranties(SHAREPOINT_SITE_URL, tokenRes.accessToken);
        if (!cancelled) { setRecords(rows); setError(''); }
      } catch {
        if (!cancelled) setError('The warranties could not be read, so every machine shows "Not checked".');
      }
    })();
    return () => { cancelled = true; };
  }, [isAuthenticated, getToken, nonce]);

  /** Save one machine's warranties (no entries and no note removes them), then read again. */
  const save = useCallback(async (device, record) => {
    const tokenRes = await getToken();
    await saveWarranty({
      siteUrl: SHAREPOINT_SITE_URL,
      token: tokenRes.accessToken,
      device,
      record,
      existing: records.find((r) => r.deviceId === device.id) ?? null,
      checkedBy: tokenRes.account?.username ?? '',
    });
    reload();
  }, [getToken, records, reload]);

  return { records, error, reload, save };
}
