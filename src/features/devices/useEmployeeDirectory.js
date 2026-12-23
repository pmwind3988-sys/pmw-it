import { useCallback, useEffect, useState } from 'react';
import { useIsAuthenticated } from '@azure/msal-react';
import { useSharePointToken } from '../../hooks/useRequests';
import { readDirectory, saveEmployeeNo } from './sharepoint/employeeDirectoryStore';

/**
 * HR's directory, read live. `people` stays null until it arrives and if it
 * cannot be read, so a machine then says nothing rather than "Not in HR".
 * The device list never waits on this.
 */
export function useEmployeeDirectory() {
  const isAuthenticated = useIsAuthenticated();
  const getToken = useSharePointToken();
  const [people, setPeople] = useState(null);
  const [error, setError] = useState('');
  const [nonce, setNonce] = useState(0);
  const reload = useCallback(() => setNonce((n) => n + 1), []);

  useEffect(() => {
    if (!isAuthenticated) return undefined;
    let cancelled = false;
    (async () => {
      try {
        const tokenRes = await getToken();
        const directory = await readDirectory(tokenRes.accessToken);
        if (!cancelled) { setPeople(directory.people); setError(''); }
      } catch (failure) {
        if (!cancelled) { setPeople(null); setError(failure.message || 'HR’s directory could not be read.'); }
      }
    })();
    return () => { cancelled = true; };
  }, [isAuthenticated, getToken, nonce]);

  /** Changes HR's own record. The caller has already shown the warning. */
  const save = useCallback(async (change) => {
    const tokenRes = await getToken();
    try {
      return await saveEmployeeNo({ token: tokenRes.accessToken, ...change });
    } finally {
      reload();
    }
  }, [getToken, reload]);

  return { people, error, reload, save };
}
