import { useCallback } from 'react';
import { useMsal } from '@azure/msal-react';
import { withTimeout } from '../../../utils/timeout';
import { DATAVERSE_REQUEST, PowerAppError, explainTokenFailure } from './dataverse';

const TOKEN_TIMEOUT_MS = 30000;

/**
 * Permission to read the Power App, asked for only when Refresh is pressed.
 *
 * Deliberately NOT through `useSession().acquireToken`. That guard reads
 * "consent required" as a dead session and signs the person in again, and
 * until Azure is set up every press would throw them out of the page. Here a
 * refusal is a sentence in the Refresh dialog and nothing else.
 */
export function useDataverseToken() {
  const { instance } = useMsal();
  return useCallback(async () => {
    const account = instance.getActiveAccount() ?? instance.getAllAccounts()[0];
    try {
      const result = await withTimeout(
        instance.acquireTokenSilent({ ...DATAVERSE_REQUEST, account }),
        TOKEN_TIMEOUT_MS,
        'Timed out',
      );
      return result.accessToken;
    } catch (failure) {
      console.error('[In/Out records] No Power App access:', failure);
      throw new PowerAppError(explainTokenFailure(failure));
    }
  }, [instance]);
}
