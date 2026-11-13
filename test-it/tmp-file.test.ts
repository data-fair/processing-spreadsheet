import { strict as assert } from 'node:assert'
import { describe, it, after } from 'node:test'
import fs from 'fs-extra'
import os from 'node:os'
import path from 'node:path'
import Excel from 'exceljs'
import { safeLocalName, removeSymlinks, readSheetsStructure, createTmpFile } from '../lib/tmp-file.ts'

const tmpDirs: string[] = []
after(async () => {
  for (const dir of tmpDirs) await fs.remove(dir)
})

describe('tmp files', () => {
  it('builds local names without a directory part', () => {
    assert.equal(safeLocalName('Feuil1'), 'Feuil1')
    assert.equal(safeLocalName('../../other/run'), '.._.._other_run')
    assert.equal(path.dirname(path.join('/tmp/run', `${safeLocalName('..\\x/..')}.csv`)), '/tmp/run')
  })

  it('removes the symbolic links extracted from an archive', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'tmp-file-test-'))
    tmpDirs.push(dir)
    await fs.writeFile(path.join(dir, 'a.file'), 'a')
    await fs.symlink('/etc/hostname', path.join(dir, 'link.file'))
    await removeSymlinks(dir)
    assert.deepEqual(await fs.readdir(dir), ['a.file'])
  })
})

describe('sheets structure', () => {
  it('lists the worksheets in the workbook order with their non-empty rows', async () => {
    const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'tmp-file-test-'))
    tmpDirs.push(dir)
    const workbook = new Excel.Workbook()
    const people = workbook.addWorksheet('people')
    people.addRows([['name'], ['Alice']])
    people.getCell('C5').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } }
    workbook.addWorksheet('empty')
    workbook.addWorksheet('hidden', { state: 'hidden' }).addRows([['k'], [1], [2]])
    const file = path.join(dir, 'sheets.xlsx')
    await workbook.xlsx.writeFile(file)

    const log: any = { debug: async () => {}, info: async () => {} }
    assert.deepEqual(await readSheetsStructure(file, () => false, log), [
      { id: 1, name: 'people', rowCount: 2 },
      { id: 2, name: 'empty', rowCount: 0 },
      { id: 3, name: 'hidden', rowCount: 3 }
    ])

    await assert.rejects(() => createTmpFile(dir, file, 'missing', log, () => false), /Sheet "missing" could not be read/)
    assert.equal(await fs.pathExists(path.join(dir, 'missing.csv')), false)
  })
})
