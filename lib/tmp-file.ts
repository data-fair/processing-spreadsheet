import { once } from 'node:events'
import fs from 'fs-extra'
import path from 'path'
import Excel from 'exceljs'

import type { SpreadsheetProcessingContext } from './context.ts'

/**
 * Name of a local file built from a name read in the downloaded file (sheet or layer name):
 * no directory part, so that it stays in the tmp directory
 */
export const safeLocalName = (name: string) => name.replace(/[/\\]/g, '_')

/**
 * unzip restores the symbolic links of an archive: reading or writing one of
 * them would reach a file of the worker outside of the tmp directory.
 */
export const removeSymlinks = async (dir: string): Promise<void> => {
  for (const f of await fs.readdir(dir)) {
    if ((await fs.lstat(path.join(dir, f))).isSymbolicLink()) await fs.remove(path.join(dir, f))
  }
}

type NamedWorksheetReader = Excel.stream.xlsx.WorksheetReader & { id: number | string, name: string, destroy: () => void }

export type SheetStructure = { id: number, name: string, rowCount: number }

/**
 * Lists the worksheets of a xlsx file with their number of non-empty rows, in the order of
 * the workbook: the result of `workbook.worksheets` / `actualRowCount` on a fully loaded
 * workbook, whose model keeps every cell of every sheet in memory (only difference: the
 * stream reader reads an empty shared string as an empty cell).
 * The file is read as a stream. The exceljs stream reader fails on some files whose
 * workbook.xml comes after the sheets in the archive (it throws, or would miss sheets):
 * those are read with the full reader, as before.
 * @returns   undefined if the processing was stopped
 */
export const readSheetsStructure = async (tmpFile: string, isStopped: () => boolean, log: SpreadsheetProcessingContext['log']): Promise<SheetStructure[] | undefined> => {
  let sheets: SheetStructure[] | undefined | null
  try {
    sheets = await streamSheetsStructure(tmpFile, isStopped)
  } catch (err: any) {
    await log.debug('the stream reader failed to list the sheets', err?.message)
    sheets = null
  }
  if (sheets !== null) return sheets

  await log.info('Loading the whole workbook to list its sheets')
  const workbook = new Excel.Workbook()
  await workbook.xlsx.readFile(tmpFile)
  return workbook.worksheets.map(sheet => ({ id: sheet.id, name: sheet.name, rowCount: sheet.columnCount > 0 ? sheet.actualRowCount : 0 }))
}

/**
 * @returns   undefined if the processing was stopped, null if the stream reader missed a sheet
 */
const streamSheetsStructure = async (tmpFile: string, isStopped: () => boolean): Promise<SheetStructure[] | undefined | null> => {
  const workbookReader = new Excel.stream.xlsx.WorkbookReader(tmpFile, {})
  const sheets: SheetStructure[] = []
  for await (const worksheetReader of workbookReader) {
    const reader = worksheetReader as unknown as NamedWorksheetReader
    let rowCount = 0
    for await (const row of worksheetReader) {
      if (isStopped()) return
      if (row.hasValues) rowCount++
    }
    sheets.push({ id: Number(reader.id), name: reader.name, rowCount })
  }

  // every worksheet declared by the workbook must have been read, under its declared name
  const { model, workbookRels } = workbookReader as any as { model?: { sheets?: { id: number, name: string, rId: string }[] }, workbookRels?: { Id: string, Target: string }[] }
  if (!model?.sheets || !workbookRels) return null
  const declared = model.sheets.filter(sheet => workbookRels.find(rel => rel.Id === sheet.rId)?.Target.startsWith('worksheets/'))
  if (declared.length !== sheets.length) return null
  const ordered: SheetStructure[] = []
  for (const sheet of declared) {
    const read = sheets.find(s => s.id === sheet.id && s.name === sheet.name)
    if (!read) return null
    ordered.push(read)
  }
  return ordered
}

/**
 * Allows you to create a temporary .xlsx file from a sheet in the data file, to be sent to create a file dataset.
 * @param dir         Directory where to store the file
 * @param tmpFile     Name of the temporary file containing the original data (multi-sheeted xlsx)
 * @param sheetName   Name of the sheet to be extracted
 * @param log         Log system that is displayed on the user interface
 * @param isStopped   Function allowing the program to stop if requested
 * @returns   Name of the temporary CSV file created to send
 */
export const createTmpFile = async (dir : string, tmpFile : string, sheetName : string, log: SpreadsheetProcessingContext['log'], isStopped: () => boolean) => {
  const tmpFileCSV = path.join(dir, `${safeLocalName(sheetName)}.csv`)

  if (await fs.pathExists(tmpFileCSV)) return tmpFileCSV

  await log.info(`Writing the CSV file of sheet ${sheetName}`)
  if (isStopped()) return

  // Creating a stream for large files
  // styles are needed to recognise date cells, otherwise they come out as serial numbers
  const workbookReader = new Excel.stream.xlsx.WorkbookReader(tmpFile, { styles: 'cache' })
  const writeStream = fs.createWriteStream(tmpFileCSV, { encoding: 'utf-8' })

  // Retrieving the lines from the correct sheet
  let found = false
  for await (const worksheetReader of workbookReader) {
    // Try to fix a typing problem in ExcelJS
    const reader = worksheetReader as unknown as NamedWorksheetReader
    if (isStopped()) {
      writeStream.destroy()
      return
    }

    if (reader.name !== sheetName) {
      continue
    }
    found = true

    for await (const row of worksheetReader) {
      if (isStopped()) {
        writeStream.destroy()
        return
      }

      const line = (row.values as Excel.CellValue[])
        .slice(1) // row.values is indexed starting from 1, 0 is null
        .map(cell => formatCell(cell))
        .join(',')

      if (!writeStream.write(line + '\n')) await once(writeStream, 'drain')
    }

    // We only want to build one file for one layer, so we stop the program once the task is completed.
    break
  }

  if (isStopped()) {
    writeStream.destroy()
    return
  }

  // the exceljs stream reader can miss a sheet (see readSheetsStructure): never upload an empty file instead
  if (!found) {
    writeStream.destroy()
    await fs.remove(tmpFileCSV)
    throw new Error(`Sheet "${sheetName}" could not be read from the workbook`)
  }

  await new Promise<void>((resolve, reject) => {
    writeStream.end(resolve)
    writeStream.on('error', reject)
  })

  return tmpFileCSV
}

/**
 * Formats a cell value to be safely embedded in a CSV field.
 * Wraps the value in double quotes if it contains a comma, a double quote, or a line break,
 * and escapes any internal double quotes by doubling them (RFC 4180).
 *
 * @param cell  Cell value to format
 * @returns   CSV-safe string representation of the cell
 */
export const formatCell = (cell: Excel.CellValue): string => {
  if (cell === null || cell === undefined) return ''
  let str: string
  if (cell instanceof Date) {
    const iso = cell.toISOString()
    str = iso.endsWith('T00:00:00.000Z') ? iso.slice(0, 10) : iso
  } else if (typeof cell === 'object') {
    // formula, shared formula, rich text, hyperlink or error cells
    if ('result' in cell || 'formula' in cell || 'sharedFormula' in cell) return formatCell((cell as Excel.CellFormulaValue).result as Excel.CellValue)
    if ('richText' in cell) str = cell.richText.map(r => r.text).join('')
    else if ('text' in cell) return formatCell(cell.text as Excel.CellValue)
    else if ('error' in cell) str = cell.error
    else str = JSON.stringify(cell)
  } else {
    str = String(cell)
  }

  // Escape if the value contains a comma, a quotation mark, or a line break
  if (/[,"\r\n]/.test(str)) {
    return `"${str.replace(/"/g, '""')}"`
  }
  return str
}
