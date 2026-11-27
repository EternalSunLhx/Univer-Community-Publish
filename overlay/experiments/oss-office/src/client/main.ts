import { Workbench } from './workbench.js';
import './style.css';

const app = document.querySelector<HTMLElement>('#app');
if (!app) throw new Error('Application mount point is missing.');
const workbench = new Workbench(app);
void workbench.start();
if (import.meta.hot) import.meta.hot.dispose(() => workbench.dispose());
