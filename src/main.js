import './page.css';
import './styles.css';
import { createRouter } from './pages/router.js';

const root = document.getElementById('root');
if (root) createRouter(root);
