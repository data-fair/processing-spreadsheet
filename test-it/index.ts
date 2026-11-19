import { strict as assert } from 'node:assert'
import { it, describe, before, after } from 'node:test'
import http from 'node:http'
import type { AddressInfo } from 'node:net'
import os from 'node:os'
import path from 'node:path'
import fs from 'fs-extra'
import Excel from 'exceljs'
import testUtils from '@data-fair/lib-processing-dev/tests-utils.js'
import * as xlsxPlugin from '../index.ts'

import processingConfigSchema from '../processing-config-schema.json' with { type: 'json' }

/**
 * Fully local: a single HTTP server both serves the source xlsx file and stands in for data-fair,
 * recording every dataset upload so the produced CSV can be checked.
 */
describe('Spreadsheet processing', () => {
  let server: http.Server
  let baseUrl: string
  let tmpDir: string
  let xlsx: Buffer
  const uploads: { url: string, body: string }[] = []
  const patches: { url: string, body: any }[] = []
  const missing = new Set<string>()
  let nextId = 1

  before(async () => {
    const workbook = new Excel.Workbook()
    workbook.addWorksheet('people').addRows([['name', 'age'], ['Alice', 30], ['Bob, Jr', 25]])
    workbook.addWorksheet('cities').addRows([['city'], ['Paris']])
    xlsx = Buffer.from(await workbook.xlsx.writeBuffer())

    server = http.createServer(async (req, res) => {
      if (req.method === 'GET' && req.url === '/sheets.xlsx') return res.end(xlsx)
      if (req.method === 'GET' && req.url?.startsWith('/api/v1/datasets/')) {
        if (missing.has(req.url.replace('/api/v1/datasets/', ''))) {
          res.statusCode = 404
          return res.end()
        }
        return res.end('{}')
      }
      if (req.method === 'PATCH' && req.url?.startsWith('/api/v1/datasets/')) {
        let body = ''
        for await (const chunk of req) body += chunk
        patches.push({ url: req.url, body: JSON.parse(body) })
        res.setHeader('content-type', 'application/json')
        return res.end('{}')
      }
      if (req.method === 'POST' && req.url?.startsWith('/api/v1/datasets')) {
        let body = ''
        for await (const chunk of req) body += chunk
        uploads.push({ url: req.url, body })
        res.setHeader('content-type', 'application/json')
        // an update answers with the dataset it targets, a creation with a new one
        const id = req.url === '/api/v1/datasets' ? `ds${nextId++}` : req.url.replace('/api/v1/datasets/', '').split('?')[0]
        return res.end(JSON.stringify({ id, href: `${baseUrl}/api/v1/datasets/${id}`, title: 'people' }))
      }
      res.statusCode = 404
      res.end()
    })
    await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
    baseUrl = `http://127.0.0.1:${(server.address() as AddressInfo).port}`
    tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'processing-spreadsheet-'))
  })

  after(async () => {
    server.close()
    await fs.remove(tmpDir)
  })

  const context = (processingConfig: any) => testUtils.context({ processingConfig, tmpDir }, { dataFairUrl: baseUrl, dataFairAPIKey: 'test' }, false)

  it('should expose a processing config schema for users', async () => {
    assert.equal(processingConfigSchema.type, 'object')
  })

  it('should list the sheets of a xlsx file', async () => {
    const ctx = context({ datasetMode: 'list', url: `${baseUrl}/sheets.xlsx` })
    await xlsxPlugin.run(ctx)
    assert.equal(ctx.processingConfig.datasetMode, 'create')
    assert.deepEqual(ctx.processingConfig.sheets.map((s: any) => [s.nb, s.name, s.lines]), [[1, 'people', 2], [2, 'cities', 1]])
  })

  it('should create a dataset from a sheet then update it', async () => {
    const ctx = context({
      datasetMode: 'create',
      url: `${baseUrl}/sheets.xlsx`,
      sheets: [{ add: true, nb: 1, name: 'people', lines: 2, titleEditable: 'people' }]
    })
    await xlsxPlugin.run(ctx)
    assert.equal(ctx.processingConfig.datasetMode, 'update')
    assert.equal(ctx.processingConfig.datasets[0].dataset.id, 'ds1')
    assert.equal(uploads.length, 1)
    assert.equal(uploads[0].url, '/api/v1/datasets')
    assert.ok(uploads[0].body.includes('name,age\nAlice,30\n"Bob, Jr",25\n'), uploads[0].body)

    await xlsxPlugin.run(ctx)
    assert.equal(uploads.length, 2)
    assert.equal(uploads[1].url, '/api/v1/datasets/ds1?draft=compatibleOrCancel')
  })

  const twoSheets = [
    { add: true, nb: 1, name: 'people', lines: 2, titleEditable: 'people' },
    { add: true, nb: 2, name: 'cities', lines: 1, titleEditable: 'cities' }
  ]

  it('groups several sheets under a metadata-only parent', async () => {
    uploads.length = 0
    const ctx = context({ datasetMode: 'create', url: `${baseUrl}/sheets.xlsx`, groupDatasets: true, sheets: twoSheets })
    await xlsxPlugin.run(ctx)

    assert.equal(uploads.length, 3)
    const parent = JSON.parse(uploads[0].body)
    assert.equal(parent.isMetaOnly, true)
    assert.equal(parent.title, 'sheets')
    const parentId = ctx.processingConfig.parentDataset.id
    for (const upload of uploads.slice(1)) {
      assert.ok(upload.body.includes(`{"type":"dataset","id":"${parentId}"}`), 'partOf is sent with each sheet')
    }
    assert.equal(ctx.processingConfig.datasets.length, 2)
    assert.equal(ctx.processingConfig.groupDatasets, true)
  })

  it('leaves a single sheet standalone', async () => {
    uploads.length = 0
    const ctx = context({ datasetMode: 'create', url: `${baseUrl}/sheets.xlsx`, groupDatasets: true, sheets: [twoSheets[0]] })
    await xlsxPlugin.run(ctx)
    assert.equal(uploads.length, 1)
    assert.ok(!uploads[0].body.includes('partOf'))
    assert.equal(ctx.processingConfig.parentDataset, undefined)
  })

  const updateConfig = (extra: any) => ({
    datasetMode: 'update',
    url: `${baseUrl}/sheets.xlsx`,
    datasets: [
      { dataset: { id: 'old1', title: 'people' }, sheet: { nb: 1, name: 'people' } },
      { dataset: { id: 'old2', title: 'cities' }, sheet: { nb: 2, name: 'cities' } }
    ],
    ...extra
  })

  it('attaches existing datasets when the checkbox is checked afterwards', async () => {
    uploads.length = 0
    patches.length = 0
    const ctx = context(updateConfig({ groupDatasets: true }))
    await xlsxPlugin.run(ctx)

    const parentId = ctx.processingConfig.parentDataset.id
    assert.equal(JSON.parse(uploads[0].body).isMetaOnly, true)
    assert.deepEqual(patches, [
      { url: '/api/v1/datasets/old1', body: { partOf: { type: 'dataset', id: parentId } } },
      { url: '/api/v1/datasets/old2', body: { partOf: { type: 'dataset', id: parentId } } }
    ])
    assert.deepEqual(uploads.slice(1).map(upload => upload.url), ['/api/v1/datasets/old1?draft=compatibleOrCancel', '/api/v1/datasets/old2?draft=compatibleOrCancel'])
  })

  it('replaces a parent dataset that was deleted', async () => {
    uploads.length = 0
    missing.add('gone')
    const ctx = context(updateConfig({ groupDatasets: true, parentDataset: { id: 'gone', title: 'gone' } }))
    await xlsxPlugin.run(ctx)
    assert.notEqual(ctx.processingConfig.parentDataset.id, 'gone')
    assert.equal(JSON.parse(uploads[0].body).isMetaOnly, true)
  })

  it('leaves a configuration saved before the checkbox as it is', async () => {
    uploads.length = 0
    patches.length = 0
    const ctx = context(updateConfig({}))
    await xlsxPlugin.run(ctx)
    assert.equal(patches.length, 0)
    assert.equal(uploads.length, 2)
    assert.equal(ctx.processingConfig.parentDataset, undefined)
  })
})
