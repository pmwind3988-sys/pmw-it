import { readLastUser } from '../utils/sessionKeys';

/**
 * `/asset-checklist`, the one address that is both a portal page and a public
 * form. A browser signed in to the portal gets the portal; anybody else gets
 * the form alone (`openForm.jsx`), which loads no sign-in, no menu and no other
 * page. `?form=1` shows the form to IT too, as a visitor sees it.
 *
 * This only picks what to draw. Every portal page still asks for a sign-in,
 * and SharePoint still checks every token.
 */
const asVisitor = new URLSearchParams(window.location.search).has('form');

if (readLastUser() && !asVisitor) import('../main.jsx');
else import('./openForm.jsx');
