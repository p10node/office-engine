/** Fixture: DocxView on its own, as a host that builds its own UI has it (docs/api.md). */
import { createRoot } from 'react-dom/client'
import { DocxView, useDocument, useThemeRoot } from '../../src'
import '../../src/react/styles.css'

window.__events = []
const src = new URLSearchParams(location.search).get('file')!

function App() {
  const { client } = useDocument(src)
  const root = useThemeRoot()
  return client && <div className={root.className} style={{ ...root.style, height: 600 }}><DocxView client={client} /></div>
}
createRoot(document.getElementById('root')!).render(<App />)
