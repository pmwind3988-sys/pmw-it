import { useCallback, useEffect, useState } from 'react';
import { useIsAuthenticated } from '@azure/msal-react';
import { useSharePointToken } from '../../hooks/useRequests';
import { readPrinters, removePrinter, savePrinters } from './sharepoint/printersStore';

const SHAREPOINT_SITE_URL =
  import.meta.env.VITE_SHAREPOINT_SITE_URL || 'https://pmwgroupcom.sharepoint.com/sites/IThelpdesk';

/** The printers under Devices. Read only when that view is open. */
export function usePrinters() {
  const isAuthenticated = useIsAuthenticated();
  const getToken = useSharePointToken();
  const [printers, setPrinters] = useState([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');

  const load = useCallback(async () => {
    const tokenRes = await getToken();
    return readPrinters(SHAREPOINT_SITE_URL, tokenRes.accessToken);
  }, [getToken]);

  /** Read again. Never throws: a list that did not open is shown as such. */
  const reload = useCallback(async () => {
    try {
      setPrinters(await load());
      setError('');
    } catch (failure) {
      setError(failure.message || 'Could not read the printers');
    }
  }, [load]);

  useEffect(() => {
    if (!isAuthenticated) return undefined;
    let cancelled = false;
    load()
      .then((rows) => { if (!cancelled) setPrinters(rows); })
      .catch((failure) => { if (!cancelled) setError(failure.message || 'Could not read the printers'); })
      .finally(() => { if (!cancelled) setLoading(false); });
    return () => { cancelled = true; };
  }, [isAuthenticated, load]);

  /** Returns the printers that would not save; the list is read again either way. */
  const save = useCallback(async (changed) => {
    const tokenRes = await getToken();
    try {
      return await savePrinters({ siteUrl: SHAREPOINT_SITE_URL, token: tokenRes.accessToken, printers: changed });
    } finally {
      await reload();
    }
  }, [getToken, reload]);

  const remove = useCallback(async (printer) => {
    const tokenRes = await getToken();
    await removePrinter({ siteUrl: SHAREPOINT_SITE_URL, token: tokenRes.accessToken, id: printer.id });
    await reload();
  }, [getToken, reload]);

  return { printers, loading, error, reload, save, remove };
}
