import { useCallback, useEffect, useMemo, useState } from 'react';
import { useIsAuthenticated } from '@azure/msal-react';
import { useSharePointToken } from '../../hooks/useRequests';
import { readAllDevices } from './sharepoint/readDevices';
import { useStandards } from './useStandards';
import { regrade } from './derive/regrade';
import { useWarranties } from './useWarranties';
import { joinWarranties } from './warranty/warranty';
import { useEmployeeDirectory } from './useEmployeeDirectory';
import { joinEmployees } from './employee/employeeDirectory';

const SHAREPOINT_SITE_URL =
  import.meta.env.VITE_SHAREPOINT_SITE_URL || 'https://pmwgroupcom.sharepoint.com/sites/IThelpdesk';

/**
 * The one SharePoint read for this section. The register and the dashboard
 * both hang off it, so a figure on a card and the rows it opens cannot come
 * from two different fetches.
 */
export function useDevices() {
  const isAuthenticated = useIsAuthenticated();
  const getToken = useSharePointToken();

  const [devices, setDevices] = useState([]);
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
        const tokenRes = await getToken();
        const rows = await readAllDevices(SHAREPOINT_SITE_URL, tokenRes.accessToken);
        if (!cancelled) setDevices(rows);
      } catch (failure) {
        if (!cancelled) setError(failure.message || 'Could not load the device list');
      } finally {
        if (!cancelled) setLoading(false);
      }
    })();

    return () => { cancelled = true; };
  }, [isAuthenticated, getToken, nonce]);

  const standards = useStandards();
  // Graded on the way out with the standard in force: saving a standard
  // regrades every machine on the next render, with no re-scan.
  const graded = useMemo(() => regrade(devices, standards.standard), [devices, standards.standard]);

  // Warranties live in their own list; joined here so the List, its filters
  // and the machine page all read the same record.
  const warranties = useWarranties();
  const covered = useMemo(() => joinWarranties(graded, warranties.records), [graded, warranties.records]);

  // The owner's employee no., live from HR's directory by the Detected email.
  const directory = useEmployeeDirectory();
  const joined = useMemo(() => joinEmployees(covered, directory.people), [covered, directory.people]);

  const reloadWarranties = warranties.reload;
  const reloadDirectory = directory.reload;
  const reloadAll = useCallback(() => {
    reload();
    reloadWarranties();
    reloadDirectory();
  }, [reload, reloadWarranties, reloadDirectory]);

  return { devices: joined, loading, error, reload: reloadAll, standards, warranties, directory };
}
