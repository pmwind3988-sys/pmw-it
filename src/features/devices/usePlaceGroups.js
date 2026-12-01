import { useCallback, useEffect, useState } from 'react';
import { useIsAuthenticated } from '@azure/msal-react';
import { useSharePointToken } from '../../hooks/useRequests';
import { readPlaceGroups, savePlaceGroups } from './sharepoint/placeGroupsStore';

const SHAREPOINT_SITE_URL =
  import.meta.env.VITE_SHAREPOINT_SITE_URL || 'https://pmwgroupcom.sharepoint.com/sites/IThelpdesk';

/** The custom groups for Places' Groups view, and saving them. None until someone makes one. */
export function usePlaceGroups() {
  const isAuthenticated = useIsAuthenticated();
  const getToken = useSharePointToken();
  const [groups, setGroups] = useState([]);
  const [loaded, setLoaded] = useState(false);
  const [error, setError] = useState('');

  useEffect(() => {
    if (!isAuthenticated) return undefined;
    let cancelled = false;
    (async () => {
      try {
        const tokenRes = await getToken();
        const saved = await readPlaceGroups({ siteUrl: SHAREPOINT_SITE_URL, token: tokenRes.accessToken });
        if (!cancelled) { setGroups(saved); setError(''); }
      } catch {
        if (!cancelled) setError('The Places groups could not be read.');
      } finally {
        if (!cancelled) setLoaded(true);
      }
    })();
    return () => { cancelled = true; };
  }, [isAuthenticated, getToken]);

  const save = useCallback(async (next) => {
    const tokenRes = await getToken();
    const saved = await savePlaceGroups({ siteUrl: SHAREPOINT_SITE_URL, token: tokenRes.accessToken, groups: next });
    setGroups(saved);
    return saved;
  }, [getToken]);

  return { groups, loaded, error, save };
}
