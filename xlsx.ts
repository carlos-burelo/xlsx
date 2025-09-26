import { XMLBuilder, XMLParser } from 'fast-xml-parser'
import { strToU8, unzipSync, zipSync } from 'fflate'

const BATCH_SIZE = 5000
const CHUNK_SIZE = 2500
const MAX_CACHE_SIZE = 10000

interface CellData {
  address: string
  value: string | number | boolean | null
  type: 's' | 'n' | 'b'
  styleId: number
  formula?: string
}

interface SheetData {
  name: string
  cells: Map<string, CellData>
  rowData: Map<number, CellData[]> | null
  rowCount: number
  colCount: number
  minRow: number
  maxRow: number
  minCol: number
  maxCol: number
}

export interface StyleInfo {
  bg?: string
  fg?: string
  bold?: boolean
}

interface FontData {
  name: string
  size: number
  bold?: boolean
  color?: string
}

interface FillData {
  type: string
  color?: string
}

interface BorderData { }

interface CellXfData {
  fontId: number
  fillId: number
  borderId: number
}

interface StylesData {
  fonts: FontData[]
  fills: FillData[]
  borders: BorderData[]
  cellXfs: CellXfData[]
  styleMap: Map<string, number>
  fontMap: Map<string, number>
  fillMap: Map<string, number>
}

interface ParsedAddress {
  col: string
  row: number
}

interface ParsedCellData {
  address: string
  type: string
  styleId: number
  value: string | null
  formula?: string
}

interface XmlElement {
  [key: string]: any
  '@_xmlns'?: string
  '@_version'?: string
  '@_encoding'?: string
  '@_standalone'?: string
}

type CellValue = string | number | boolean | Date | null | undefined

const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  processEntities: false,
  trimValues: false,
  parseTagValue: false
})

const builder = new XMLBuilder({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  format: false,
  suppressEmptyNode: true,
  processEntities: false
})

export class Excel {
  private sheets: Map<string, SheetData>
  private sharedStrings: string[]
  private stringMap: Map<string, number>
  private styles: StylesData
  private cellPool: CellData[]
  private xmlCache: Map<string, string>
  private escapeCache: Map<string, string>
  private columnCache: Map<string, number>
  private addressCache: Map<string, ParsedAddress>

  constructor() {
    this.sheets = new Map()
    this.sharedStrings = []
    this.stringMap = new Map()
    this.styles = this.initStyles()
    this.cellPool = []
    this.xmlCache = new Map()
    this.escapeCache = new Map()
    this.columnCache = new Map()
    this.addressCache = new Map()
  }

  private initStyles(): StylesData {
    const styleMap = new Map<string, number>()
    const defaultStyle: CellXfData = { fontId: 0, fillId: 0, borderId: 0 }
    styleMap.set('|||false', 0)

    return {
      fonts: [{ name: 'Calibri', size: 11 }],
      fills: [{ type: 'none' }, { type: 'gray125' }],
      borders: [{}],
      cellXfs: [defaultStyle],
      styleMap,
      fontMap: new Map(),
      fillMap: new Map()
    }
  }

  sheet(name: string = 'Sheet1'): SheetProxy {
    if (!this.sheets.has(name)) {
      this.sheets.set(name, {
        name,
        cells: new Map(),
        rowData: null,
        rowCount: 0,
        colCount: 0,
        minRow: Number.MAX_SAFE_INTEGER,
        maxRow: 0,
        minCol: Number.MAX_SAFE_INTEGER,
        maxCol: 0
      })
    }
    return new SheetProxy(this, this.sheets.get(name)!)
  }

  addString(str: CellValue): number {
    if (typeof str !== 'string') return this.addString(String(str))

    let id = this.stringMap.get(str)
    if (id !== undefined) return id

    id = this.sharedStrings.length
    this.sharedStrings.push(str)
    this.stringMap.set(str, id)
    return id
  }

  addStringsBatch(strings: CellValue[]): Map<string, number> {
    const uniqueStrings = [...new Set(strings)]
    const ids = new Map<string, number>()

    for (const str of uniqueStrings) {
      if (typeof str === 'string') {
        ids.set(str, this.addString(str))
      }
    }

    return ids
  }

  addStyle(style?: StyleInfo): number {
    if (!style || (!style.bg && !style.fg && !style.bold)) return 0

    const key = `${style.bg || ''}|${style.fg || ''}|${!!style.bold}`
    let styleId = this.styles.styleMap.get(key)
    if (styleId !== undefined) return styleId

    let fontId = 0
    let fillId = 0

    if (style.bold || style.fg) {
      fontId = this.addFont(style)
    }

    if (style.bg) {
      fillId = this.addFill(style.bg)
    }

    styleId = this.styles.cellXfs.length
    this.styles.cellXfs.push({ fontId, fillId, borderId: 0 })
    this.styles.styleMap.set(key, styleId)
    return styleId
  }

  private addFont(style: StyleInfo): number {
    const key = `${style.fg || '000000'}|${!!style.bold}`
    let fontId = this.styles.fontMap.get(key)
    if (fontId !== undefined) return fontId

    const font: FontData = {
      name: 'Calibri',
      size: 11,
      bold: !!style.bold,
      color: style.fg || '000000'
    }

    fontId = this.styles.fonts.length
    this.styles.fonts.push(font)
    this.styles.fontMap.set(key, fontId)
    return fontId
  }

  private addFill(bg: string): number {
    const color = bg.replace('#', '')
    let fillId = this.styles.fillMap.get(color)
    if (fillId !== undefined) return fillId

    fillId = this.styles.fills.length
    this.styles.fills.push({ type: 'solid', color })
    this.styles.fillMap.set(color, fillId)
    return fillId
  }

  parseAddress(addr: string): ParsedAddress {
    let cached = this.addressCache.get(addr)
    if (cached) return cached

    const match = addr.match(/^([A-Z]+)(\d+)$/)
    if (!match) throw new Error(`Invalid address: ${addr}`)

    cached = { col: match[1]!, row: parseInt(match[2]!) }

    if (this.addressCache.size < MAX_CACHE_SIZE) {
      this.addressCache.set(addr, cached)
    }

    return cached
  }

  columnToNumber(col: string): number {
    let cached = this.columnCache.get(col)
    if (cached !== undefined) return cached

    let result = 0
    for (let i = 0;i < col.length;i++) {
      result = result * 26 + col.charCodeAt(i) - 64
    }

    if (this.columnCache.size < MAX_CACHE_SIZE) {
      this.columnCache.set(col, result)
    }

    return result
  }

  numberToColumn(num: number): string {
    for (const [col, cachedNum] of this.columnCache) {
      if (cachedNum === num) return col
    }

    let result = ''
    let n = num
    while (n > 0) {
      n--
      result = String.fromCharCode(65 + n % 26) + result
      n = Math.floor(n / 26)
    }

    if (this.columnCache.size < MAX_CACHE_SIZE) {
      this.columnCache.set(result, num)
    }

    return result
  }

  dateToSerial(date: Date): number {
    return (date.getTime() - new Date(1900, 0, 1).getTime()) / 86400000 + 1
  }

  async save(): Promise<ArrayBuffer> {
    const start = performance.now()
    const files = await this.generateAllFiles()
    const buffer = this.zipFiles(files)
    return buffer
  }

  private async generateAllFiles(): Promise<Map<string, string>> {
    const files = new Map<string, string>()

    const promises: [string, () => string][] = [
      ['[Content_Types].xml', () => this.buildXml(this.contentTypesData())],
      ['_rels/.rels', () => this.buildXml(this.mainRelsData())],
      ['xl/workbook.xml', () => this.buildXml(this.workbookData())],
      ['xl/_rels/workbook.xml.rels', () => this.buildXml(this.workbookRelsData())],
      ['xl/sharedStrings.xml', () => this.generateSharedStrings()],
      ['xl/styles.xml', () => this.generateStyles()],
      ['docProps/core.xml', () => this.buildXml(this.corePropsData())],
      ['docProps/app.xml', () => this.buildXml(this.appPropsData())]
    ]

    for (const [name, generator] of promises) {
      files.set(name, generator())
    }

    let index = 1
    for (const sheet of this.sheets.values()) {
      files.set(`xl/worksheets/sheet${index}.xml`, this.generateWorksheet(sheet))
      index++
    }

    return files
  }

  private generateSharedStrings(): string {
    if (this.sharedStrings.length === 0) {
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"/>'
    }

    const chunks: string[] = []
    const chunkSize = CHUNK_SIZE * 2

    for (let i = 0;i < this.sharedStrings.length;i += chunkSize) {
      const batch = this.sharedStrings.slice(i, i + chunkSize)
      const batchParts: string[] = []

      for (const str of batch) {
        batchParts.push('<si><t>')
        batchParts.push(this.escapeXmlCached(str))
        batchParts.push('</t></si>')
      }

      chunks.push(batchParts.join(''))
    }

    const parts = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="',
      this.sharedStrings.length,
      '" uniqueCount="',
      this.sharedStrings.length,
      '">',
      ...chunks,
      '</sst>'
    ]

    return parts.join('')
  }

  private generateStyles(): string {
    const fontParts: string[] = []
    for (const f of this.styles.fonts) {
      const parts = ['<font>']
      if (f.bold) parts.push('<b/>')
      parts.push(`<sz val="${f.size}"/><name val="${f.name}"/>`)
      if (f.color) parts.push(`<color rgb="FF${f.color}"/>`)
      parts.push('</font>')
      fontParts.push(parts.join(''))
    }

    const fillParts: string[] = []
    for (const f of this.styles.fills) {
      if (f.type === 'solid') {
        fillParts.push(`<fill><patternFill patternType="solid"><fgColor rgb="FF${f.color}"/></patternFill></fill>`)
      } else {
        fillParts.push(`<fill><patternFill patternType="${f.type}"/></fill>`)
      }
    }

    const cellXfsParts: string[] = []
    for (const xf of this.styles.cellXfs) {
      const attrs = [`numFmtId="0" fontId="${xf.fontId}" fillId="${xf.fillId}" borderId="0" xfId="0"`]
      if (xf.fontId > 0) attrs.push('applyFont="1"')
      if (xf.fillId > 0) attrs.push('applyFill="1"')
      cellXfsParts.push(`<xf ${attrs.join(' ')}/>`)
    }

    const parts = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      `<fonts count="${this.styles.fonts.length}">`,
      ...fontParts,
      '</fonts>',
      `<fills count="${this.styles.fills.length}">`,
      ...fillParts,
      '</fills>',
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>',
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
      `<cellXfs count="${this.styles.cellXfs.length}">`,
      ...cellXfsParts,
      '</cellXfs>',
      '</styleSheet>'
    ]

    return parts.join('')
  }

  private generateWorksheet(sheet: SheetData): string {
    if (sheet.cells.size === 0) {
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>'
    }

    const rowMap = this.buildRowMap(sheet)
    const sortedRows = Array.from(rowMap.keys()).sort((a, b) => a - b)
    const rowParts: string[] = []

    for (let i = 0;i < sortedRows.length;i += BATCH_SIZE) {
      const batch = sortedRows.slice(i, i + BATCH_SIZE)
      const batchParts: string[] = []

      for (const rowNum of batch) {
        const cells = rowMap.get(rowNum)
        if (!cells || cells.length === 0) continue

        cells.sort((a, b) => {
          const colA = this.columnToNumber(this.parseAddress(a.address).col)
          const colB = this.columnToNumber(this.parseAddress(b.address).col)
          return colA - colB
        })

        const cellParts = ['<row r="', String(rowNum), '">']
        for (const cell of cells) {
          cellParts.push(this.generateCellXml(cell))
        }
        cellParts.push('</row>')
        batchParts.push(cellParts.join(''))
      }

      rowParts.push(batchParts.join(''))
    }

    const ref = `${this.numberToColumn(sheet.minCol)}${sheet.minRow}:${this.numberToColumn(sheet.maxCol)}${sheet.maxRow}`

    const parts = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      `<dimension ref="${ref}"/>`,
      '<sheetData>',
      ...rowParts,
      '</sheetData>',
      '</worksheet>'
    ]

    return parts.join('')
  }

  private buildRowMap(sheet: SheetData): Map<number, CellData[]> {
    if (sheet.rowData) return sheet.rowData

    const rowMap = new Map<number, CellData[]>()
    for (const cell of sheet.cells.values()) {
      const { row } = this.parseAddress(cell.address)
      if (!rowMap.has(row)) {
        rowMap.set(row, [])
      }
      rowMap.get(row)!.push(cell)
    }

    sheet.rowData = rowMap
    return rowMap
  }

  private generateCellXml(cell: CellData): string {
    const parts = ['<c r="', cell.address, '"']

    if (cell.type && cell.type !== 'n') {
      parts.push(' t="', cell.type, '"')
    }

    if (cell.styleId > 0) {
      parts.push(' s="', cell.styleId.toString(), '"')
    }

    parts.push('><v>')

    if (cell.value !== null && cell.value !== undefined) {
      parts.push(String(cell.value))
    }

    parts.push('</v></c>')
    return parts.join('')
  }

  private buildXml(data: XmlElement): string {
    return builder.build(data)
  }

  private escapeXmlCached(text: string): string {
    if (typeof text !== 'string') return String(text)

    let escaped = this.escapeCache.get(text)
    if (escaped !== undefined) return escaped

    escaped = text
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;')

    if (this.escapeCache.size < MAX_CACHE_SIZE) {
      this.escapeCache.set(text, escaped)
    }

    return escaped
  }

  private zipFiles(files: Map<string, string>): ArrayBuffer {
    const zipData: Record<string, Uint8Array> = {}
    for (const [name, content] of files) {
      zipData[name] = strToU8(content)
    }
    const compressed = zipSync(zipData, { level: 1 })
    return compressed.buffer.slice(compressed.byteOffset, compressed.byteOffset + compressed.byteLength) as ArrayBuffer
  }

  static async load(buffer: ArrayBuffer): Promise<Excel> {
    const start = performance.now()
    const excel = new Excel()
    await excel.parseBuffer(buffer)
    return excel
  }

  private async parseBuffer(buffer: ArrayBuffer): Promise<void> {
    const files = unzipSync(new Uint8Array(buffer))

    const promises: Promise<void>[] = []

    if (files['xl/sharedStrings.xml']) {
      promises.push(this.parseSharedStrings(files['xl/sharedStrings.xml']))
    }

    if (files['xl/workbook.xml']) {
      promises.push(this.parseWorkbook(files, files['xl/workbook.xml']))
    }

    await Promise.all(promises)
  }

  private async parseSharedStrings(xmlData: Uint8Array): Promise<void> {
    const xmlString = new TextDecoder().decode(xmlData)

    const matches = xmlString.matchAll(/<si><t>(.*?)<\/t><\/si>/g)
    for (const match of matches) {
      this.sharedStrings.push(this.unescapeXml(match[1]!))
    }
  }

  private async parseWorkbook(files: Record<string, Uint8Array>, xmlData: Uint8Array): Promise<void> {
    const data = parser.parse(new TextDecoder().decode(xmlData))
    const sheets = Array.isArray(data.workbook.sheets.sheet)
      ? data.workbook.sheets.sheet
      : [data.workbook.sheets.sheet]

    const sheetPromises: Promise<void>[] = []
    sheets.forEach((sheetInfo: any, index: number) => {
      if (files[`xl/worksheets/sheet${index + 1}.xml`]) {
        sheetPromises.push(
          this.parseSheet(
            sheetInfo['@_name'],
            files[`xl/worksheets/sheet${index + 1}.xml`] as Uint8Array
          )
        )
      }
    })

    await Promise.all(sheetPromises)
  }

  private async parseSheet(name: string, xmlData: Uint8Array): Promise<void> {
    const sheet = this.sheet(name).sheet
    const xmlString = new TextDecoder().decode(xmlData)

    const cellRegex = /<c[^>]*r="([A-Z]+\d+)"[^>]*(?:t="([^"]*)")?[^>]*(?:s="(\d+)")?[^>]*>(.*?)<\/c>/g

    let match: RegExpExecArray | null
    const cellBatch: ParsedCellData[] = []

    while ((match = cellRegex.exec(xmlString)) !== null) {
      const [, address, type = 'n', styleId = '0', cellContent] = match

      const valueMatch = cellContent?.match(/<v>(.*?)<\/v>/)
      const value = valueMatch ? valueMatch[1] : null

      const formulaMatch = cellContent?.match(/<f[^>]*>(.*?)<\/f>/)
      const formula = formulaMatch ? formulaMatch[1] : null

      if (value !== null || formula !== null) {
        cellBatch.push({
          address: address!,
          type,
          styleId: parseInt(styleId),
          value: value || '',
          formula: formula || ''
        })
      }

      if (cellBatch.length >= BATCH_SIZE) {
        this.processCellBatch(sheet, cellBatch)
        cellBatch.length = 0
      }
    }

    if (cellBatch.length > 0) {
      this.processCellBatch(sheet, cellBatch)
    }
  }

  private processCellBatch(sheet: SheetData, cellBatch: ParsedCellData[]): void {
    for (const cell of cellBatch) {
      let value: string | number | boolean = cell.value || ''
      const type = cell.type

      if (type === 's' && typeof value === 'string') {
        const index = parseInt(value)
        value = this.sharedStrings[index] || ''
      } else if (type === 'b') {
        value = value === '1'
      } else if (type === 'n') {
        value = parseFloat(value as string)
      }

      const cellData: CellData = {
        address: cell.address,
        value,
        type: type === 's' ? 's' : type as 's' | 'n' | 'b',
        styleId: cell.styleId
      }

      if (cell.formula) {
        cellData.formula = this.unescapeXml(cell.formula)
      }

      sheet.cells.set(cell.address, cellData)
    }
  }

  private unescapeXml(text: string): string {
    return text
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&amp;/g, '&')
  }

  private contentTypesData(): XmlElement {
    return {
      '?xml': { '@_version': '1.0', '@_encoding': 'UTF-8', '@_standalone': 'yes' },
      Types: {
        '@_xmlns': 'http://schemas.openxmlformats.org/package/2006/content-types',
        Default: [
          { '@_Extension': 'rels', '@_ContentType': 'application/vnd.openxmlformats-package.relationships+xml' },
          { '@_Extension': 'xml', '@_ContentType': 'application/xml' }
        ],
        Override: [
          { '@_PartName': '/xl/workbook.xml', '@_ContentType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml' },
          { '@_PartName': '/xl/sharedStrings.xml', '@_ContentType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml' },
          { '@_PartName': '/xl/styles.xml', '@_ContentType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml' },
          { '@_PartName': '/docProps/core.xml', '@_ContentType': 'application/vnd.openxmlformats-package.core-properties+xml' },
          { '@_PartName': '/docProps/app.xml', '@_ContentType': 'application/vnd.openxmlformats-officedocument.extended-properties+xml' },
          ...Array.from(this.sheets.keys()).map((_, i) => ({
            '@_PartName': `/xl/worksheets/sheet${i + 1}.xml`,
            '@_ContentType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
          }))
        ]
      }
    }
  }

  private mainRelsData(): XmlElement {
    return {
      '?xml': { '@_version': '1.0', '@_encoding': 'UTF-8', '@_standalone': 'yes' },
      Relationships: {
        '@_xmlns': 'http://schemas.openxmlformats.org/package/2006/relationships',
        Relationship: [
          { '@_Id': 'rId1', '@_Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument', '@_Target': 'xl/workbook.xml' },
          { '@_Id': 'rId2', '@_Type': 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', '@_Target': 'docProps/core.xml' },
          { '@_Id': 'rId3', '@_Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties', '@_Target': 'docProps/app.xml' }
        ]
      }
    }
  }

  private workbookData(): XmlElement {
    return {
      '?xml': { '@_version': '1.0', '@_encoding': 'UTF-8', '@_standalone': 'yes' },
      workbook: {
        '@_xmlns': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
        '@_xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        sheets: {
          sheet: Array.from(this.sheets.keys()).map((name, i) => ({
            '@_name': name,
            '@_sheetId': i + 1,
            '@_r:id': `rId${i + 3}`
          }))
        }
      }
    }
  }

  private workbookRelsData(): XmlElement {
    return {
      '?xml': { '@_version': '1.0', '@_encoding': 'UTF-8', '@_standalone': 'yes' },
      Relationships: {
        '@_xmlns': 'http://schemas.openxmlformats.org/package/2006/relationships',
        Relationship: [
          { '@_Id': 'rId1', '@_Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings', '@_Target': 'sharedStrings.xml' },
          { '@_Id': 'rId2', '@_Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', '@_Target': 'styles.xml' },
          ...Array.from(this.sheets.keys()).map((_, i) => ({
            '@_Id': `rId${i + 3}`,
            '@_Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
            '@_Target': `worksheets/sheet${i + 1}.xml`
          }))
        ]
      }
    }
  }

  private corePropsData(): XmlElement {
    const now = new Date().toISOString()
    return {
      '?xml': { '@_version': '1.0', '@_encoding': 'UTF-8', '@_standalone': 'yes' },
      'cp:coreProperties': {
        '@_xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
        '@_xmlns:dc': 'http://purl.org/dc/elements/1.1/',
        '@_xmlns:dcterms': 'http://purl.org/dc/terms/',
        '@_xmlns:xsi': 'http://www.w3.org/2001/XMLSchema-instance',
        'dc:creator': 'excel-performance',
        'dcterms:created': { '@_xsi:type': 'dcterms:W3CDTF', '#text': now },
        'dcterms:modified': { '@_xsi:type': 'dcterms:W3CDTF', '#text': now }
      }
    }
  }

  private appPropsData(): XmlElement {
    return {
      '?xml': { '@_version': '1.0', '@_encoding': 'UTF-8', '@_standalone': 'yes' },
      Properties: {
        '@_xmlns': 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
        Application: 'excel-performance',
        AppVersion: '1.0'
      }
    }
  }
}

export class SheetProxy {
  public sheet: SheetData

  constructor(private excel: Excel, sheet: SheetData) {
    this.sheet = sheet
  }

  cell(address: string): CellData | null
  cell(address: string, value: CellValue, style?: StyleInfo): SheetProxy
  cell(address: string, value?: CellValue, style?: StyleInfo): CellData | null | SheetProxy {
    if (arguments.length === 1) {
      return this.sheet.cells.get(address) || null
    }

    this.setCell(address, value, style)
    return this
  }

  private setCell(address: string, value: CellValue, style?: StyleInfo): void {
    const { row, col } = this.excel.parseAddress(address)
    const rowNum = row
    const colNum = this.excel.columnToNumber(col)

    this.sheet.minRow = Math.min(this.sheet.minRow, rowNum)
    this.sheet.maxRow = Math.max(this.sheet.maxRow, rowNum)
    this.sheet.minCol = Math.min(this.sheet.minCol, colNum)
    this.sheet.maxCol = Math.max(this.sheet.maxCol, colNum)

    let cellValue: string | number | boolean | null = value as string | number | boolean | null
    let cellType: 's' | 'n' | 'b' = 'n'
    let styleId = 0

    if (typeof value === 'string') {
      cellValue = this.excel.addString(value)
      cellType = 's'
    } else if (typeof value === 'boolean') {
      cellValue = value ? 1 : 0
      cellType = 'b'
    } else if (value instanceof Date) {
      cellValue = this.excel.dateToSerial(value)
      cellType = 'n'
    }

    if (style) {
      styleId = this.excel.addStyle(style)
    }

    const cell: CellData = {
      address,
      value: cellValue,
      type: cellType,
      styleId
    }

    this.sheet.cells.set(address, cell)
    this.sheet.rowData = null
  }

  range(startAddr: string, endAddr: string): CellValue[][]
  range(startAddr: string, endAddr: string, values: CellValue[][], style?: StyleInfo): SheetProxy
  range(startAddr: string, endAddr: string, values?: CellValue[][], style?: StyleInfo): CellValue[][] | SheetProxy {
    const start = this.excel.parseAddress(startAddr)
    const end = this.excel.parseAddress(endAddr)

    if (!values) {
      const result: CellValue[][] = []
      for (let r = start.row;r <= end.row;r++) {
        const row: CellValue[] = []
        for (let c = this.excel.columnToNumber(start.col);c <= this.excel.columnToNumber(end.col);c++) {
          const addr = this.excel.numberToColumn(c) + r
          const cell = this.cell(addr)
          row.push(cell ? cell.value : null)
        }
        result.push(row)
      }
      return result
    }

    const stringsBatch: CellValue[] = []
    values.forEach(row => {
      row.forEach(val => {
        if (typeof val === 'string') stringsBatch.push(val)
      })
    })

    // const stringIds = this.excel.addStringsBatch(stringsBatch)

    for (let r = 0;r < values.length && start.row + r <= end.row;r++) {
      for (let c = 0;c < values[r]!.length && this.excel.columnToNumber(start.col) + c <= this.excel.columnToNumber(end.col);c++) {
        const addr = this.excel.numberToColumn(this.excel.columnToNumber(start.col) + c) + (start.row + r)
        this.cell(addr, values[r]![c], style)
      }
    }

    return this
  }

  bulkSet(data: CellValue[][], startAddr: string = 'A1', style?: StyleInfo): SheetProxy {
    if (!Array.isArray(data) || data.length === 0) return this

    const start = this.excel.parseAddress(startAddr)
    const styleId = style ? this.excel.addStyle(style) : 0

    const stringsBatch: CellValue[] = []
    data.forEach(row => {
      row.forEach(val => {
        if (typeof val === 'string') stringsBatch.push(val)
      })
    })

    const stringIds = this.excel.addStringsBatch(stringsBatch)

    let minRow = Number.MAX_SAFE_INTEGER
    let maxRow = 0
    let minCol = Number.MAX_SAFE_INTEGER
    let maxCol = 0

    data.forEach((row, r) => {
      const rowNum = start.row + r
      row.forEach((val, c) => {
        const colNum = this.excel.columnToNumber(start.col) + c
        const addr = this.excel.numberToColumn(colNum) + rowNum

        let cellValue: string | number | boolean | null = val as string | number | boolean | null
        let cellType: 's' | 'n' | 'b' = 'n'

        if (typeof val === 'string') {
          cellValue = stringIds.get(val) ?? this.excel.addString(val)
          cellType = 's'
        } else if (typeof val === 'boolean') {
          cellValue = val ? 1 : 0
          cellType = 'b'
        } else if (val instanceof Date) {
          cellValue = this.excel.dateToSerial(val)
        }

        const cell: CellData = {
          address: addr,
          value: cellValue,
          type: cellType,
          styleId
        }

        this.sheet.cells.set(addr, cell)

        minRow = Math.min(minRow, rowNum)
        maxRow = Math.max(maxRow, rowNum)
        minCol = Math.min(minCol, colNum)
        maxCol = Math.max(maxCol, colNum)
      })
    })

    this.sheet.minRow = Math.min(this.sheet.minRow, minRow)
    this.sheet.maxRow = Math.max(this.sheet.maxRow, maxRow)
    this.sheet.minCol = Math.min(this.sheet.minCol, minCol)
    this.sheet.maxCol = Math.max(this.sheet.maxCol, maxCol)

    this.sheet.rowData = null

    return this
  }
}

export default Excel