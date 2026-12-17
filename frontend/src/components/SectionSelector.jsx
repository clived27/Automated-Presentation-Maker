import HymnCombobox from './HymnCombobox'
import { filterHymnsForSection } from '../lib/massSections'

// One row per Mass section (hymn picker + verse count selector)
export default function SectionSelector({
  index,
  label,
  category,
  isOptional,
  hymns,
  hymnId,
  verseCount,
  onHymnChange,
  onVerseChange,
}) {
  const filteredHymns = filterHymnsForSection(hymns, category)
  const selectedHymn = filteredHymns.find(h => String(h.id) === String(hymnId)) ?? null

  // Count how many verse fields actually have text — this is more reliable than
  // the `verse_count` column which can be 0 or null for older/imported hymns.
  const actualVerseCount = selectedHymn
    ? ['verse_1', 'verse_2', 'verse_3', 'verse_4', 'verse_5']
        .filter(k => (selectedHymn[k] ?? '').trim().length > 0).length
    : 0
  const maxVerses = Math.max(actualVerseCount, selectedHymn?.verse_count ?? 0, 1)

  const handleHymnChange = (newId) => onHymnChange(label, newId ?? '')

  return (
    <div className={`section-row ${hymnId ? 'section-row--active' : ''} ${isOptional ? 'section-row--optional' : ''}`}>
      <div className="section-meta">
        <span className="section-index">{String(index + 1).padStart(2, '0')}</span>
        <div style={{ display: 'flex', flexDirection: 'column', gap: '3px', marginTop: '-2px' }}>
          <span className="section-name">{label}</span>
          {isOptional && <span className="optional-badge">Optional</span>}
        </div>
      </div>

      <div className="section-right">
        <HymnCombobox
          id={`section-${index}`}
          hymns={filteredHymns}
          value={hymnId}
          onChange={handleHymnChange}
        />
        {hymnId && (
          <select
            className="verse-count-select"
            value={verseCount}
            onChange={e => onVerseChange(label, Number(e.target.value))}
            title="Number of verses to include"
          >
            {Array.from({ length: maxVerses }, (_, i) => i + 1).map(n => (
              <option key={n} value={n}>{n} {n === 1 ? 'verse' : 'verses'}</option>
            ))}
          </select>
        )}
      </div>
    </div>
  )
}
