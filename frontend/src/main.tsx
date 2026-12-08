
import React from 'react'
import ReactDOM from 'react-dom/client'
import { BrowserRouter } from 'react-router-dom'
import dayjs from 'dayjs'
import 'dayjs/locale/tr'
import updateLocale from 'dayjs/plugin/updateLocale'
import App from './App'
import { ErrorBoundary } from './ErrorBoundary'
import './styles/global.css'

dayjs.extend(updateLocale)
dayjs.updateLocale('tr', { weekStart: 1 })
dayjs.updateLocale('en', { weekStart: 1 })
dayjs.locale('tr')

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <ErrorBoundary>
      <BrowserRouter>
        <App />
      </BrowserRouter>
    </ErrorBoundary>
  </React.StrictMode>
)
