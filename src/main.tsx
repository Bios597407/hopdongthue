import { createRoot } from 'react-dom/client';
import { BrowserRouter } from 'react-router-dom';
import './base.css';
import './reset.css';
import { GlobalContextProviders } from './components/_globalContextProviders';
import Home from './pages/_index';

createRoot(document.getElementById('root')!).render(
  <BrowserRouter>
    <GlobalContextProviders><Home /></GlobalContextProviders>
  </BrowserRouter>
);
