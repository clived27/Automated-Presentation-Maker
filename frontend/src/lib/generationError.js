export async function generationError(response) {
  const body = await response.text().catch(() => '')
  let detail
  try {
    const data = JSON.parse(body)
    detail = data?.error?.message || data?.error || data?.message
  } catch {
    // Vercel can return a plain-text error code instead of the API's JSON.
    detail = body.match(/\bFUNCTION_[A-Z_]+\b/)?.[0]
  }
  const reason = typeof detail === 'string' && detail.trim()
    ? detail.trim().split('\n')[0].slice(0, 240)
    : response.statusText || 'The presentation service returned an error.'
  return new Error(`HTTP ${response.status} — ${reason}`)
}
