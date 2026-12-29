import {createRoot} from 'react-dom/client';
import App from './App.tsx';
import './index.css';
import {isVietnamese, t} from './utils/i18n';
import {detectStandaloneMode, urlHasAppParam} from './utils/pwaUpdate';

if (isVietnamese) document.documentElement.lang = 'vi';
document.title = t('PDF Converter — Offline PDF & Document Converter');

if (detectStandaloneMode() && !urlHasAppParam(window.location.href)) {
  // A link to the plain website address, opened in an app window, must show the installed version.
  const appUrl = new URL(window.location.href);
  appUrl.searchParams.set('app', '1');
  window.location.replace(appUrl);
} else {
  createRoot(document.getElementById('root')!).render(<App />);
}
