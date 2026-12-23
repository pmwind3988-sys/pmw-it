import { useCallback, useMemo } from 'react';
import { useMsal } from '@azure/msal-react';
import { useSharePointToken } from '../../../hooks/useRequests';
import { SHAREPOINT_SITE_URL } from '../useAssets';
import { addOut, removeAddedOut } from './addedOut';

export function useAddedOut({ onChanged }) {
  const { instance } = useMsal();
  const getToken = useSharePointToken();

  const add = useCallback(async (record) => {
    const { accessToken: token } = await getToken();
    const account = instance.getActiveAccount();
    await addOut({
      siteUrl: SHAREPOINT_SITE_URL, token, record, addedBy: account?.name || account?.username || 'IT',
    });
    onChanged();
  }, [getToken, instance, onChanged]);

  const remove = useCallback(async (record) => {
    const { accessToken: token } = await getToken();
    await removeAddedOut({ siteUrl: SHAREPOINT_SITE_URL, token, record });
    onChanged();
  }, [getToken, onChanged]);

  return useMemo(() => ({ add, remove }), [add, remove]);
}
