import { useState, useEffect, useRef } from 'react'
import { ChevronIcon, SearchIcon } from './Icons'

// Searchable dropdown replacing native <select>
export default function HymnCombobox({ id, hymns, value, onChange }) {
  const [open,       setOpen]       = useState(false)
  const [query,      setQuery]      = useState('')
  const [panelStyle, setPanelStyle] = useState({})
  const inputRef    = useRef(null)
  const triggerRef  = useRef(null)
  const wrapperRef  = useRef(null)
  // touchStartY tracks scroll vs tap — only select if finger moved < 8px
  const touchStartY = useRef(0)

  const selected = hymns.find(h => String(h.id) === String(value)) ?? null

  const filtered = query.trim()
    ? hymns.filter(h => h.name.toLowerCase().includes(query.toLowerCase()))
    : hymns

  useEffect(() => {
    const handler = (e) => {
      if (wrapperRef.current && !wrapperRef.current.contains(e.target)) {
        setOpen(false)
        setQuery('')
      }
    }
    document.addEventListener('mousedown', handler)
    document.addEventListener('touchstart', handler)
    return () => {
      document.removeEventListener('mousedown', handler)
      document.removeEventListener('touchstart', handler)
    }
  }, [open])

  const openDropdown = () => {
    const rect = triggerRef.current?.getBoundingClientRect()
    if (!rect) return

    const PANEL_H    = 270
    const GAP        = 4
    const spaceBelow = window.innerHeight - rect.bottom
    const openDown   = spaceBelow >= PANEL_H || spaceBelow >= rect.top

    setPanelStyle(
      openDown
        ? { top: rect.bottom + GAP, left: rect.left, width: rect.width }
        : { bottom: window.innerHeight - rect.top + GAP, left: rect.left, width: rect.width }
    )
    setOpen(true)
    setQuery('')
  }

  const selectHymn = (hymn) => {
    onChange(hymn ? String(hymn.id) : '')
    setOpen(false)
    setQuery('')
  }

  const panel = open && (
    <div
      id="combobox-portal"
      className="combobox-panel"
      role="listbox"
      style={{ position: 'fixed', zIndex: 9999, ...panelStyle }}
    >
      <div className="combobox-search-row">
        <span className="combobox-search-icon"><SearchIcon /></span>
        <input
          ref={inputRef}
          className="combobox-search-input"
          type="text"
          placeholder="Search hymns…"
          value={query}
          onChange={e => setQuery(e.target.value)}
          autoComplete="off"
          autoCorrect="off"
          autoCapitalize="off"
          spellCheck={false}
        />
      </div>

      <div className="combobox-list">
        <div
          className={`combobox-option combobox-option--clear ${!value ? 'combobox-option--active' : ''}`}
          role="option"
          aria-selected={!value}
          onMouseDown={() => selectHymn(null)}
          onTouchStart={(e) => { touchStartY.current = e.touches[0].clientY }}
          onTouchEnd={(e) => {
            if (Math.abs(e.changedTouches[0].clientY - touchStartY.current) < 8) {
              e.preventDefault()
              selectHymn(null)
            }
          }}
        >
          — None —
        </div>

        {filtered.length === 0
          ? <div className="combobox-empty">No hymns found</div>
          : filtered.map(h => (
              <div
                key={h.id}
                className={`combobox-option ${String(h.id) === String(value) ? 'combobox-option--active' : ''}`}
                role="option"
                aria-selected={String(h.id) === String(value)}
                onMouseDown={() => selectHymn(h)}
                onTouchStart={(e) => { touchStartY.current = e.touches[0].clientY }}
                onTouchEnd={(e) => {
                  if (Math.abs(e.changedTouches[0].clientY - touchStartY.current) < 8) {
                    e.preventDefault()
                    selectHymn(h)
                  }
                }}
              >
                {h.name}
              </div>
            ))
        }
      </div>
    </div>
  )

  return (
    <div ref={wrapperRef}>
      <div className="select-wrapper" ref={triggerRef}>
        <button
          type="button"
          id={id}
          className={`styled-select combobox-trigger-btn ${open ? 'combobox-trigger-btn--open' : ''}`}
          onClick={openDropdown}
          aria-haspopup="listbox"
          aria-expanded={open}
          style={{ textAlign: 'left', cursor: 'pointer' }}
        >
          <span className={selected ? '' : 'combobox-placeholder'}>
            {selected ? selected.name : '— Select hymn —'}
          </span>
        </button>
        <span className="select-chevron" style={{ pointerEvents: 'none' }}>
          <ChevronIcon />
        </span>
      </div>

      {panel}
    </div>
  )
}
