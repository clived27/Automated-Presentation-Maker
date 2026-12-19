import assert from 'node:assert/strict'
import test from 'node:test'
import { generationError } from '../src/lib/generationError.js'

for (const [status, body, expected] of [
  [500, '', 'The presentation service returned an error.'],
  [504, 'Request failed\nFUNCTION_INVOCATION_TIMEOUT', 'FUNCTION_INVOCATION_TIMEOUT'],
  [502, '{"error":"Template unavailable"}', 'Template unavailable'],
  [404, '<html>Missing</html>', 'The presentation service returned an error.'],
]) {
  test(`reports HTTP ${status} with empty statusText`, async () => {
    const error = await generationError(new Response(body, { status }))
    assert.equal(error.message, `HTTP ${status} — ${expected}`)
  })
}
