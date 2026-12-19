import { generationError } from './lib/generationError'
import { useState, useEffect, useCallback, useMemo } from 'react'
import { supabase } from './lib/supabaseClient'
import {
  API_URL,
  MASS_SECTIONS,
  SECTION_TO_CATEGORY,
  TEMPLATE_URL,
  buildSectionsPayload,
  formatMassDate,
} from './lib/massSections'
import {
  AlertIcon,
  CalendarIcon,
  CheckIcon,
  DownloadIcon,
  MusicIcon,
  PlusIcon,
} from './components/Icons'
import AddHymnModal from './components/AddHymnModal'
import SectionSelector from './components/SectionSelector'
import './styles/App.css'

export default function App() {
  const [hymns,            setHymns]            = useState([])
  const [hymnsLoading,     setHymnsLoading]     = useState(true)
  const [hymnsError,       setHymnsError]       = useState(null)
  const [showAddHymn,      setShowAddHymn]      = useState(false)
  const [downloading,      setDownloading]      = useState(false)
  const [statusMsg,        setStatusMsg]        = useState(null)
  const [templates,        setTemplates]        = useState([])
  const [selectedTemplate, setSelectedTemplate] = useState(null)
  const [churches,         setChurches]         = useState([])
  const [selectedChurch,   setSelectedChurch]   = useState(null)

  const [date, setDate] = useState(() => {
    const today = new Date()
    const diff  = today.getDay() === 0 ? 0 : 7 - today.getDay()
    const next  = new Date(today)
    next.setDate(today.getDate() + diff)
    return next.toISOString().split('T')[0]
  })

  const [selections, setSelections] = useState(() =>
    Object.fromEntries(MASS_SECTIONS.map(s => [s, { hymnId: '' }]))
  )

  const reloadHymns = useCallback(() => {
    setHymnsLoading(true)
    supabase
      .from('hymns')
      .select('id, name, categories, verse_count, chorus, verse_1, verse_2, verse_3, verse_4, verse_5')
      .order('name', { ascending: true })
      .then(({ data, error }) => {
        setHymnsLoading(false)
        if (error) { setHymnsError(`Could not load hymns: ${error.message}`); return }
        setHymns(data ?? [])
      })
  }, [])

  useEffect(() => { reloadHymns() }, [reloadHymns])

  useEffect(() => {
    supabase
      .from('churches')
      .select('id, name')
      .order('id', { ascending: true })
      .then(({ data }) => {
        if (data && data.length > 0) setChurches(data)
      })
  }, [])

  useEffect(() => {
    supabase
      .from('templates')
      .select('id, name, file_url, structure, formatting_mode, fixed_font_size, church_id')
      .order('id', { ascending: true })
      .then(({ data, error }) => {
        if (error) {
          console.error('[templates] Fetch error:', error.message)
          supabase
            .from('templates')
            .select('id, name, file_url, church_id')
            .order('id', { ascending: true })
            .then(({ data: d2 }) => {
              if (d2 && d2.length > 0) setTemplates(d2)
            })
          return
        }
        if (data && data.length > 0) setTemplates(data)
      })
  }, [])

  // Default to the church whose templates contain "Regular Sunday Mass"
  useEffect(() => {
    if (churches.length === 0 || templates.length === 0) return
    const regularTemplate = templates.find(t =>
      t.name.toLowerCase().includes('regular sunday mass')
    )
    if (regularTemplate?.church_id) {
      const defaultChurch = churches.find(c => c.id === regularTemplate.church_id) ?? churches[0]
      setSelectedChurch(defaultChurch)
    } else {
      setSelectedChurch(churches[0])
    }
  }, [churches, templates])

  // Update selected template whenever selected church changes
  useEffect(() => {
    if (!selectedChurch) return
    const churchTemplates = templates.filter(t => t.church_id === selectedChurch.id)
    if (churchTemplates.length === 0) return
    const def = churchTemplates.find(t =>
      t.name.toLowerCase().includes('regular sunday mass')
    ) ?? churchTemplates[0]
    setSelectedTemplate(def)
  }, [selectedChurch, templates])

  // Dynamic mode reads hymn slots from template.structure; legacy falls back to MASS_SECTIONS
  const activeSections = useMemo(() => {
    if (selectedTemplate?.structure) {
      return selectedTemplate.structure
        .filter(item => item.type === 'hymn')
        .map(item => ({
          label:      item.label,
          category:   item.category,
          isOptional: item.isOptional ?? false,
        }))
    }
    return MASS_SECTIONS.map(name => ({
      label:      name,
      category:   SECTION_TO_CATEGORY[name] ?? name.toLowerCase(),
      isOptional: name.endsWith('2') || name.endsWith('3') || name.endsWith('4'),
    }))
  }, [selectedTemplate])

  useEffect(() => {
    setSelections(
      Object.fromEntries(activeSections.map(s => [s.label, { hymnId: '', verseCount: 1 }]))
    )
  }, [selectedTemplate]) // eslint-disable-line react-hooks/exhaustive-deps

  const handleSelectionChange = useCallback((label, hymnId) => {
    setSelections(prev => ({ ...prev, [label]: { ...prev[label], hymnId, verseCount: 1 } }))
  }, [])

  const handleVerseCountChange = useCallback((label, count) => {
    setSelections(prev => ({ ...prev, [label]: { ...prev[label], verseCount: count } }))
  }, [])

  const isSectionVisible = (label) => {
    if (selectedTemplate?.structure) {
      const sec = activeSections.find(s => s.label === label)
      if (!sec?.isOptional) return true
      const idx  = activeSections.findIndex(s => s.label === label)
      const prev = idx > 0 ? activeSections[idx - 1] : null
      return prev ? !!selections[prev.label]?.hymnId : true
    }

    if (label === 'Entrance 2')    return !!selections['Entrance 1']?.hymnId
    if (label === 'Offertory 2')   return !!selections['Offertory 1']?.hymnId
    if (label === 'Communion 2')   return !!selections['Communion 1']?.hymnId
    if (label === 'Communion 3')   return !!selections['Communion 2']?.hymnId
    if (label === 'Communion 4')   return !!selections['Communion 3']?.hymnId
    if (label === 'Recessional 2') return !!selections['Recessional 1']?.hymnId
    return true
  }

  const visibleSections = activeSections.filter(sec => isSectionVisible(sec.label))

  const handleDownload = async () => {
    setStatusMsg(null)
    setDownloading(true)
    try {
      const response = await fetch(API_URL, {
        method:  'POST',
        headers: { 'Content-Type': 'application/json' },
        body:    JSON.stringify({
          template_url:    selectedTemplate?.file_url ?? TEMPLATE_URL,
          date:            formatMassDate(date),
          structure:       selectedTemplate?.structure       ?? null,
          formatting_mode: selectedTemplate?.formatting_mode ?? 'auto_fit',
          fixed_font_size: selectedTemplate?.fixed_font_size ?? 36,
          church_name:     selectedChurch?.name   ?? 'Unknown church',
          template_name:   selectedTemplate?.name ?? 'Unknown template',
          sections:        buildSectionsPayload(activeSections, selections, hymns),
        }),
      })
      if (!response.ok) throw await generationError(response)
      if (/text\/html|application\/json/i.test(response.headers.get('content-type'))) {
        throw new Error('The API returned a page or JSON instead of a PowerPoint file. Check the API route.')
      }
      const blob = await response.blob()
      const url  = URL.createObjectURL(blob)
      const a    = document.createElement('a')
      a.href = url; a.download = 'Mass_PPT.pptx'
      document.body.appendChild(a); a.click()
      document.body.removeChild(a); URL.revokeObjectURL(url)
      setStatusMsg({ type: 'success', text: 'Presentation generated successfully.' })
    } catch (err) {
      setStatusMsg({ type: 'error', text: `Generation failed: ${err.message}` })
    } finally {
      setDownloading(false)
    }
  }

  const canDownload = !downloading && !!date &&
    visibleSections.some(s => selections[s.label]?.hymnId !== '')

  const selectedCount = visibleSections.filter(s => selections[s.label]?.hymnId !== '').length

  return (
    <div className="app">
      <header className="header">
        <h1 className="header-title neon-white">Liturgo</h1>
      </header>

      <main className="main">
        {statusMsg && (
          <div className={`banner banner--${statusMsg.type}`}>
            {statusMsg.type === 'error' ? <AlertIcon /> : <CheckIcon />}
            <span>{statusMsg.text}</span>
          </div>
        )}

        {hymnsError && (
          <div className="banner banner--error">
            <AlertIcon />
            <span>{hymnsError}</span>
            <button
              type="button"
              onClick={() => { setHymnsError(null); reloadHymns() }}
              style={{
                marginLeft: 'auto',
                background: 'none',
                border: '1px solid var(--color-error)',
                color: 'var(--color-error)',
                borderRadius: '6px',
                padding: '4px 12px',
                cursor: 'pointer',
                fontSize: '12px',
                fontWeight: '600',
                whiteSpace: 'nowrap',
              }}
            >
              Try Again
            </button>
          </div>
        )}

        {churches.length > 0 && (
          <section className="card church-card" aria-label="Church selector">
            <div className="card-header">
              <span className="card-label">Select Church</span>
            </div>
            <div className="church-grid">
              {churches.map(c => (
                <button
                  key={c.id}
                  type="button"
                  className={`church-tile ${selectedChurch?.id === c.id ? 'church-tile--active' : ''}`}
                  onClick={() => setSelectedChurch(c)}
                >
                  {c.name}
                </button>
              ))}
            </div>
          </section>
        )}

        {selectedChurch && templates.filter(t => t.church_id === selectedChurch.id).length > 0 && (
          <section className="card template-card" aria-label="Template selector">
            <div className="card-header">
              <span className="card-label">Select Theme</span>
            </div>
            <div className="template-grid">
              {templates
                .filter(t => t.church_id === selectedChurch.id)
                .map(t => (
                  <button
                    key={t.id}
                    type="button"
                    className={`template-tile ${selectedTemplate?.id === t.id ? 'template-tile--active' : ''}`}
                    onClick={() => setSelectedTemplate(t)}
                  >
                    {t.name}
                  </button>
                ))}
            </div>
          </section>
        )}

        <section className="card" aria-label="Mass date">
          <div className="card-header">
            <CalendarIcon />
            <span className="card-label">Mass Date</span>
          </div>
          <div className="date-row">
            <label htmlFor="mass-date" className="date-label">
              Select the Sunday date for this Mass
            </label>
            <input
              id="mass-date"
              type="date"
              className="date-input"
              value={date}
              onChange={e => setDate(e.target.value)}
            />
          </div>
        </section>

        <section className="card" aria-label="Hymn selections">
          <div className="card-header">
            <MusicIcon />
            <span className="card-label">Hymn Selections</span>
            {selectedCount > 0 && (
              <span className="selection-badge">{selectedCount} of {visibleSections.length}</span>
            )}
            <button
              type="button"
              className="add-hymn-btn"
              onClick={() => setShowAddHymn(true)}
              title="Add a new hymn to the database"
            >
              <PlusIcon /> Add Hymn
            </button>
          </div>

          <div className="sections-list">
            {hymnsLoading
              ? Array.from({ length: 9 }).map((_, i) => (
                  <div key={i} className="skeleton-row">
                    <div className="skeleton skeleton--index" />
                    <div className="skeleton skeleton--select" />
                  </div>
                ))
              : visibleSections.map((sec, index) => (
                  <SectionSelector
                    key={sec.label}
                    index={index}
                    label={sec.label}
                    category={sec.category}
                    isOptional={sec.isOptional}
                    hymns={hymns}
                    hymnId={selections[sec.label]?.hymnId ?? ''}
                    verseCount={selections[sec.label]?.verseCount ?? 1}
                    onHymnChange={handleSelectionChange}
                    onVerseChange={handleVerseCountChange}
                  />
                ))
            }
          </div>
        </section>

        <div className="action-area">
          <button
            id="generate-ppt-btn"
            className="generate-btn"
            disabled={!canDownload}
            onClick={handleDownload}
          >
            {downloading ? (
              <>
                <span className="btn-spinner" />
                <span>Generating…</span>
              </>
            ) : (
              <>
                <DownloadIcon />
                <span>Generate Presentation</span>
              </>
            )}
          </button>
          {!canDownload && !downloading && (
            <p className="action-hint">Select a date and at least one hymn to continue</p>
          )}
        </div>
      </main>

      <footer className="footer">
        <span className="neon-violet">Made by Clive Dsilva</span>
      </footer>

      {showAddHymn && (
        <AddHymnModal
          onClose={() => setShowAddHymn(false)}
          onAdded={reloadHymns}
        />
      )}
    </div>
  )
}
