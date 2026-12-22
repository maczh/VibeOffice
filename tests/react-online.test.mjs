import assert from 'node:assert/strict'
import test from 'node:test'

const shared = await import('@voffice/react-shared')

test('FileSession serializes writes and drops queued saves after replacement', async () => {
  const session = new shared.FileSession()
  const writes = []
  const first = Promise.withResolvers()
  const started = Promise.withResolvers()
  const save = name => session.save(null, name, async () => new Blob([name]), async blob => {
    if (name === 'old') {
      started.resolve()
      await first.promise
    }
    writes.push(await blob.text())
  })
  const old = save('old')
  await started.promise
  const latest = save('latest')
  await new Promise(setImmediate)
  first.resolve()
  assert.deepEqual(await Promise.all([old, latest]), [false, true])
  assert.deepEqual(writes, ['old', 'latest'])
  const blocked = Promise.withResolvers()
  const pending = session.save(null, 'A', async () => new Blob(), () => blocked.promise)
  await new Promise(setImmediate)
  const queued = save('A2')
  await new Promise(setImmediate)
  session.replace()
  blocked.resolve()
  assert.deepEqual(await Promise.all([pending, queued, save('B')]), [false, false, true])
  assert.deepEqual(writes, ['old', 'latest', 'B'])
})

test('GET-only presigned files save a local copy without writing the source', async () => {
  const session = new shared.FileSession()
  const saved = []
  const result = await session.save({ kind: 'presigned', url: 'https://files.test/read' }, 'copy', async () => new Blob(),
    (_, name) => { saved.push(name) }, error => assert.fail(error.message))
  assert.equal(result, true)
  assert.deepEqual(saved, ['copy'])
})

function response(body = '', init = {}) {
  return new Response(body, { status: 200, ...init })
}

test('HTTP source sends headers and derives a UTF-8 download name', async () => {
  const original = globalThis.fetch
  let request
  globalThis.fetch = async (...args) => {
    request = args
    return response('xlsx', { headers: { 'Content-Disposition': "attachment; filename*=UTF-8''Quarter%20%23.xlsx" } })
  }
  try {
    const file = await shared.fetchOnline({ kind: 'http', url: 'https://files.test/download', headers: { 'X-Trace': 'abc' } })
    assert.equal(await file.blob.text(), 'xlsx')
    assert.equal(file.name, 'Quarter #.xlsx')
    assert.equal(request[0], 'https://files.test/download')
    assert.deepEqual(request[1], { headers: { 'X-Trace': 'abc' } })
  } finally { globalThis.fetch = original }
})

test('WebDAV uses Basic authentication for GET and content type for PUT', async () => {
  const original = globalThis.fetch
  const requests = []
  globalThis.fetch = async (...args) => {
    requests.push(args)
    return response()
  }
  try {
    const source = { kind: 'webdav', url: 'https://dav.test/docs/Plan.docx', username: '用户', password: '秘密' }
    await shared.fetchOnline(source)
    await shared.saveOnline(source, new Blob(['doc'], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }), 'Plan.docx')
    assert.equal(requests[0][0], source.url)
    const expected = 'Basic ' + btoa(unescape(encodeURIComponent('用户:秘密')))
    assert.equal(requests[0][1].headers.Authorization, expected)
    assert.equal(requests[1][1].method, 'PUT')
    assert.equal(requests[1][1].headers.Authorization, expected)
    assert.equal(requests[1][1].headers['Content-Type'], 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
    assert.equal(await requests[1][1].body.text(), 'doc')
  } finally { globalThis.fetch = original }
})

test('presigned targets reject read-only saves and upload with PUT', async () => {
  const original = globalThis.fetch
  const requests = []
  globalThis.fetch = async (...args) => { requests.push(args); return response() }
  try {
    await assert.rejects(
      shared.saveOnline({ kind: 'presigned', url: 'https://files.test/read-only' }, new Blob(['x']), 'x.xlsx'),
      /read-only/,
    )
    await shared.saveOnline({ kind: 'presigned', url: 'https://files.test/get', putUrl: 'https://files.test/put' }, new Blob(['x'], { type: 'application/octet-stream' }), 'x.xlsx')
    assert.equal(requests[0][0], 'https://files.test/put')
    assert.equal(requests[0][1].method, 'PUT')
    assert.equal(await requests[0][1].body.text(), 'x')
  } finally { globalThis.fetch = original }
})

test('multipart POST includes custom fields and the original filename', async () => {
  const original = globalThis.fetch
  let request
  globalThis.fetch = async (...args) => { request = args; return response() }
  try {
    await shared.saveOnline({ kind: 'post', url: 'https://upload.test/files', field: 'document', fields: { folder: 'reports' }, headers: { 'X-Upload': 'yes' } }, new Blob(['x']), 'Report.xlsx')
    assert.equal(request[0], 'https://upload.test/files')
    assert.equal(request[1].method, 'POST')
    assert.equal(request[1].headers['X-Upload'], 'yes')
    assert.equal(request[1].body.get('folder'), 'reports')
    assert.equal(request[1].body.get('document').name, 'Report.xlsx')
    assert.equal(await request[1].body.get('document').text(), 'x')
  } finally { globalThis.fetch = original }
})

test('S3 requests are signed and preserve object and list paths', async () => {
  const original = globalThis.fetch
  const requests = []
  globalThis.fetch = async (...args) => {
    requests.push(args)
    if (requests.length === 3) return response('<ListBucketResult xmlns="http://s3.amazonaws.com/doc/2006-03-01/"><Contents><Key>reports/a.xlsx</Key><Size>12</Size><LastModified>today</LastModified></Contents><CommonPrefixes><Prefix>reports/old/</Prefix></CommonPrefixes></ListBucketResult>', { headers: { 'Content-Type': 'application/xml' } })
    return response('xlsx')
  }
  try {
    const source = { kind: 's3', endpoint: 'https://s3.test', bucket: 'office', key: 'reports/a.xlsx', region: 'eu-west-1', accessKeyId: 'AKID', secretAccessKey: 'secret', sessionToken: 'session', forcePathStyle: true }
    const file = await shared.fetchOnline(source)
    assert.equal(file.name, 'a.xlsx')
    await shared.saveOnline(source, new Blob(['saved']))
    const entries = await shared.listOnline(source, 'reports/')
    assert.equal(requests[0][0], 'https://s3.test/office/reports/a.xlsx')
    assert.equal(requests[0][1].method, 'GET')
    assert.match(requests[0][1].headers.Authorization, /^AWS4-HMAC-SHA256 Credential=AKID\//)
    assert.equal(requests[0][1].headers['x-amz-security-token'], 'session')
    assert.equal(requests[1][1].method, 'PUT')
    assert.equal(new TextDecoder().decode(requests[1][1].body), 'saved')
    assert.match(requests[2][0], /^https:\/\/s3\.test\/office\?/) 
    assert.match(requests[2][0], /list-type=2/)
    assert.deepEqual(entries, [
      { name: 'a.xlsx', href: 'reports/a.xlsx', isDir: false, size: 12, modified: 'today' },
      { name: 'old', href: 'reports/old/', isDir: true },
    ])
  } finally { globalThis.fetch = original }
})

test('online errors retain HTTP status for callers', async () => {
  const original = globalThis.fetch
  globalThis.fetch = async () => response('', { status: 503, statusText: 'Unavailable' })
  try {
    await assert.rejects(shared.fetchOnline({ kind: 'http', url: 'https://files.test/down' }), error => {
      assert.equal(error.status, 503)
      assert.match(error.message, /503 Unavailable/)
      return true
    })
  } finally { globalThis.fetch = original }
})
