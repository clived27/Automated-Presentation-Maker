import { useState, useEffect } from 'react'
import { supabase } from '../lib/supabaseClient'
import { CATEGORY_OPTIONS } from '../lib/massSections'
import { AlertIcon, CheckIcon, ChevronIcon, CloseIcon, PlusIcon } from './Icons'

export default function AddHymnModal({ onClose, onAdded }) {
  const [name,         setName]         = useState('')
  const [category,     setCategory]     = useState('')
  const [chorus,       setChorus]       = useState('')
  const [chorusBefore, setChorusBefore] = useState(false)
  const [verses,       setVerses]       = useState(['', '', ''])
  const [saving,       setSaving]       = useState(false)
  const [error,        setError]        = useState(null)
  const [success,      setSuccess]      = useState(false)

  useEffect(() => {
    document.body.style.overflow = 'hidden'
    return () => { document.body.style.overflow = '' }
  }, [])

  useEffect(() => {
    const handler = (e) => { if (e.key === 'Escape') onClose() }
    window.addEventListener('keydown', handler)
    return () => window.removeEventListener('keydown', handler)
  }, [onClose])

  const updateVerse      = (idx, val) => setVerses(prev => prev.map((v, i) => i === idx ? val : v))
  const addVerseField    = () => setVerses(prev => [...prev, ''])
  const removeVerseField = (idx) => setVerses(prev => prev.filter((_, i) => i !== idx))

  const handleSave = async () => {
    setError(null)
    if (!name.trim()) { setError('Hymn name is required.'); return }
    if (!category)    { setError('Please select a category.'); return }

    const filledVerses = verses.map(v => v.trim())
    const verseCount   = filledVerses.filter(Boolean).length
    const chorusText   = chorus.trim()

    const payload = {
      name:        name.trim(),
      categories:  category,
      verse_count: verseCount,
    }

    if (!chorusBefore) {
      payload.chorus = chorusText
      filledVerses.forEach((v, i) => {
        if (i < 5) payload[`verse_${i + 1}`] = v || null
      })
    } else {
      payload.chorus = ''
      filledVerses.forEach((v, i) => {
        if (i < 5) {
          payload[`verse_${i + 1}`] = v ? `**${chorusText}**\n\n${v}` : null
        }
      })
    }

    setSaving(true)
    try {
      const { data, error: supaErr } = await supabase
        .from('hymns')
        .insert([payload])
        .select()
      if (supaErr) throw new Error(supaErr.message)
      if (!data || data.length === 0) throw new Error('Insert returned no data — check Supabase RLS / column constraints.')
      console.log('[AddHymn] Saved:', data[0])
      setSuccess(true)
      setTimeout(() => { onAdded(); onClose() }, 1200)
    } catch (err) {
      console.error('[AddHymn] Save failed:', err.message)
      setError(err.message)
    } finally {
      setSaving(false)
    }
  }

  return (
    <div className="modal-backdrop" onClick={(e) => { if (e.target === e.currentTarget) onClose() }}>
      <div className="modal" role="dialog" aria-modal="true" aria-label="Add new hymn">
        <div className="modal-header">
          <span className="modal-title">Add New Hymn</span>
          <button type="button" className="modal-close" onClick={onClose} aria-label="Close">
            <CloseIcon />
          </button>
        </div>

        <div className="modal-body">
          <div className="modal-field">
            <label className="modal-label">HYMN NAME</label>
            <input
              className="modal-input"
              type="text"
              placeholder="e.g. Here I Am Lord"
              value={name}
              onChange={e => setName(e.target.value)}
            />
          </div>

          <div className="modal-field">
            <label className="modal-label">CATEGORY</label>
            <div className="select-wrapper">
              <select
                className="styled-select"
                value={category}
                onChange={e => setCategory(e.target.value)}
              >
                <option value="">— Select category —</option>
                {CATEGORY_OPTIONS.map(c => (
                  <option key={c} value={c}>
                    {c.charAt(0).toUpperCase() + c.slice(1)}
                  </option>
                ))}
              </select>
              <span className="select-chevron"><ChevronIcon /></span>
            </div>
          </div>

          <div className="modal-field">
            <label className="modal-label">VERSES</label>
            {verses.map((v, i) => (
              <div key={i} className="modal-verse-row">
                <div className="modal-verse-header">
                  <span className="modal-verse-num">Verse {i + 1}</span>
                  {verses.length > 1 && (
                    <button
                      type="button"
                      className="modal-verse-remove"
                      onClick={() => removeVerseField(i)}
                      aria-label={`Remove verse ${i + 1}`}
                    >✕</button>
                  )}
                </div>
                <textarea
                  className="modal-textarea"
                  rows={4}
                  placeholder={`Type verse ${i + 1} lyrics here…`}
                  value={v}
                  onChange={e => updateVerse(i, e.target.value)}
                />
              </div>
            ))}
            {verses.length < 5 && (
              <button type="button" className="modal-add-verse" onClick={addVerseField}>
                <PlusIcon /> Add Verse
              </button>
            )}
          </div>

          <div className="modal-field">
            <label className="modal-label">IS THE CHORUS BEFORE A VERSE?</label>
            <p className="modal-helper">
              (Click Yes if it is sung before the verses, click No if sung after)
            </p>
            <div className="modal-toggle-row">
              <button
                type="button"
                className={`modal-toggle-btn ${!chorusBefore ? 'modal-toggle-btn--active' : ''}`}
                onClick={() => setChorusBefore(false)}
              >No</button>
              <button
                type="button"
                className={`modal-toggle-btn ${chorusBefore ? 'modal-toggle-btn--active' : ''}`}
                onClick={() => setChorusBefore(true)}
              >Yes</button>
            </div>
          </div>

          <div className="modal-field">
            <label className="modal-label">
              CHORUS <span className="modal-label-optional">(optional)</span>
            </label>
            <textarea
              className="modal-textarea"
              rows={4}
              placeholder="Type chorus lyrics here…"
              value={chorus}
              onChange={e => setChorus(e.target.value)}
            />
          </div>
        </div>

        <div className="modal-footer">
          {error   && <div className="modal-banner modal-banner--error"   style={{ marginBottom: '12px' }}><AlertIcon /><span>{error}</span></div>}
          {success && <div className="modal-banner modal-banner--success" style={{ marginBottom: '12px' }}><CheckIcon /><span>Hymn saved successfully!</span></div>}
          <button type="button" className="modal-cancel" onClick={onClose} disabled={saving}>
            Cancel
          </button>
          <button type="button" className="modal-save" onClick={handleSave} disabled={saving || success}>
            {saving ? <><span className="btn-spinner" /> Saving…</> : 'Save Hymn'}
          </button>
        </div>
      </div>
    </div>
  )
}
