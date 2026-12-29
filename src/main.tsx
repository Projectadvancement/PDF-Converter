import {createRoot} from 'react-dom/client';
import App from './App.tsx';
import './index.css';
import {isVietnamese, t} from './utils/i18n';

if (isVietnamese) document.documentElement.lang = 'vi';
document.title = t('PDF Converter — Offline PDF & Document Converter');

createRoot(document.getElementById('root')!).render(<App />);
