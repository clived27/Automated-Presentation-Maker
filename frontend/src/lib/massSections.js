export const MASS_SECTIONS = [
  'Entrance 1',
  'Entrance 2',
  'Lord Have Mercy',
  'Gloria',
  'Acclamation',
  'Offertory 1',
  'Offertory 2',
  'Holy Holy',
  'Proclamation',
  'Communion 1',
  'Communion 2',
  'Communion 3',
  'Communion 4',
  'Recessional 1',
  'Recessional 2',
]

export const SECTION_TO_CATEGORY = {
  'Entrance 1':      'entrance',
  'Entrance 2':      'entrance',
  'Lord Have Mercy': 'lord have mercy',
  'Gloria':          'gloria',
  'Acclamation':     'acclamation',
  'Offertory 1':     'offertory',
  'Offertory 2':     'offertory',
  'Holy Holy':       'holy holy',
  'Proclamation':    'proclamation',
  'Communion 1':     'communion',
  'Communion 2':     'communion',
  'Communion 3':     'communion',
  'Communion 4':     'communion',
  'Recessional 1':   'recessional',
  'Recessional 2':   'recessional',
}

export const CATEGORY_OPTIONS = [
  'entrance', 'lord have mercy', 'gloria', 'acclamation',
  'offertory', 'holy holy', 'proclamation', 'communion', 'recessional',
]

export const TEMPLATE_URL =
  import.meta.env.VITE_TEMPLATE_URL ||
  'https://wvmxlnwfjtesbppojstu.supabase.co/storage/v1/object/public/templates/standard_template.pptx'

export const API_URL = import.meta.env.VITE_API_URL || '/api/generate-ppt'

// Sections that show ONLY hymns whose category matches exactly.
// Everything else (entrance, offertory, communion, recessional) shows ALL hymns
// because most hymns have a blank category and are general-purpose.
const CATEGORY_ONLY_SECTIONS = new Set([
  'lord have mercy',
  'gloria',
  'acclamation',
  'holy holy',
  'proclamation',
])

export function filterHymnsForSection(hymns, category) {
  const cat = category.toLowerCase()
  if (CATEGORY_ONLY_SECTIONS.has(cat)) {
    return hymns.filter(h => (h.categories ?? '').toLowerCase() === cat)
  }
  return hymns
}

export function buildSectionsPayload(activeSections, selections, hymns) {
  return activeSections.map(sec => {
    const sel    = selections[sec.label] ?? {}
    const hymnId = sel.hymnId ?? ''
    const count  = sel.verseCount ?? 1
    const hymn   = hymns.find(h => String(h.id) === String(hymnId))
    if (!hymn) return { name: sec.label, song: { title: '', lyrics: [] } }

    // Build interleaved verse -> chorus -> verse -> chorus sequence
    // Use the actual count of filled verse fields (not hymn.verse_count which can
    // be 0 or null for older/imported hymns), consistent with SectionSelector.
    const selectedLyrics = []
    const actualVerseCount = ['verse_1', 'verse_2', 'verse_3', 'verse_4', 'verse_5']
      .filter(k => (hymn[k] ?? '').trim().length > 0).length
    const totalVerses = Math.min(count, actualVerseCount)

    for (let v = 1; v <= totalVerses; v++) {
      const text = hymn[`verse_${v}`]
      if (text?.trim()) {
        selectedLyrics.push({ label: `Verse ${v}`, text: text.trim() })
        if (hymn.chorus?.trim()) {
          selectedLyrics.push({ label: 'Chorus', text: hymn.chorus.trim() })
        }
      }
    }

    return { name: sec.label, song: { title: hymn.name, lyrics: selectedLyrics } }
  })
}

export function formatMassDate(isoDate) {
  const d = new Date(isoDate + 'T00:00:00')
  return d.toLocaleDateString('en-GB', {
    weekday: 'long',
    day: 'numeric',
    month: 'long',
    year: 'numeric',
  })
}
