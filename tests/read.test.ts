import { readFile } from 'fs/promises'
import { Excel } from '../xlsx.js'

interface BigDataRow {
  id: string
  code: string
  description: string
  category: string
  price: number
  stock: number
  location: string
  status: string
  lastUpdated: string
  notes: string
}

interface CategoryStats {
  category: string
  count: number
  totalValue: number
  avgPrice: number
  outOfStock: number
}

interface LocationStats {
  location: string
  totalItems: number
  totalValue: number
  inStock: number
  outOfStock: number
}

async function readHighVolumeFile(): Promise<void> {
  console.log('=== READING HIGH VOLUME FILE ===')

  try {
    const buffer = await readFile('high-volume-optimized.xlsx')
    console.log(`File size: ${(buffer.byteLength / 1024 / 1024).toFixed(2)} MB`)

    const startRead = performance.now()
    const excel = await Excel.load(buffer.buffer as ArrayBuffer)
    console.log(`File loaded in ${(performance.now() - startRead).toFixed(0)}ms`)

    const sheet = excel.sheet('BigData')
    console.log(`Total cells: ${sheet.sheet.cells.size}`)

    await basicDataInspection(sheet)
    await performanceAnalysis(sheet)
    await dataAggregation(sheet)
    await conditionalDataExtraction(sheet)
    await memoryEfficientReading(sheet)

  } catch (error) {
    const err = error as Error
    console.error('Error reading file:', err.message)
    console.log('Run test-optimized.ts first to generate the high-volume file')
  }
}

async function basicDataInspection(sheet: any): Promise<void> {
  console.log('\n--- BASIC DATA INSPECTION ---')

  const headers: string[] = []
  for (let col = 1;col <= 10;col++) {
    const cell = sheet.cell(`${sheet.excel.numberToColumn(col)}1`)
    if (cell) {
      headers.push(cell.value as string)
    }
  }
  console.log('Headers:', headers)

  console.log('\nSample rows:')
  for (let row = 2;row <= 6;row++) {
    const rowData: Record<string, any> = {}
    for (let col = 1;col <= headers.length;col++) {
      const colLetter = sheet.excel.numberToColumn(col)
      const cell = sheet.cell(`${colLetter}${row}`)
      if (cell) {
        rowData[headers[col - 1]] = cell.value
      }
    }
    console.log(`Row ${row}:`, rowData)
  }

  let totalRows = 0
  let lastRow = 1
  for (const [address] of sheet.sheet.cells) {
    const { row } = sheet.excel.parseAddress(address)
    lastRow = Math.max(lastRow, row)
  }
  totalRows = lastRow - 1
  console.log(`Total data rows: ${totalRows}`)
}

async function performanceAnalysis(sheet: any): Promise<void> {
  console.log('\n--- PERFORMANCE ANALYSIS ---')

  const start = performance.now()
  let cellCount = 0
  let stringCells = 0
  let numberCells = 0
  let dateCells = 0

  for (const [address, cell] of sheet.sheet.cells) {
    cellCount++

    switch (cell.type) {
      case 's':
        stringCells++
        break
      case 'n':
        numberCells++
        break
      case 'b':
        break
      default:
        if (typeof cell.value === 'string' && cell.value.includes('/')) {
          dateCells++
        }
    }

    if (cellCount % 10000 === 0) {
      console.log(`Processed ${cellCount} cells...`)
    }
  }

  console.log(`Analysis completed in ${(performance.now() - start).toFixed(0)}ms`)
  console.log(`Total cells processed: ${cellCount}`)
  console.log(`String cells: ${stringCells}`)
  console.log(`Number cells: ${numberCells}`)
  console.log(`Date cells: ${dateCells}`)
}

async function dataAggregation(sheet: any): Promise<void> {
  console.log('\n--- DATA AGGREGATION ---')

  const start = performance.now()
  const categoryStats = new Map<string, CategoryStats>()
  const locationStats = new Map<string, LocationStats>()

  let processedRows = 0
  for (let row = 2;row <= 10001;row++) {
    const categoryCell = sheet.cell(`D${row}`)
    const priceCell = sheet.cell(`E${row}`)
    const locationCell = sheet.cell(`G${row}`)
    const statusCell = sheet.cell(`H${row}`)

    if (!categoryCell || !priceCell || !locationCell || !statusCell) continue

    const category = categoryCell.value as string
    const price = priceCell.value as number
    const location = locationCell.value as string
    const status = statusCell.value as string

    if (!categoryStats.has(category)) {
      categoryStats.set(category, {
        category,
        count: 0,
        totalValue: 0,
        avgPrice: 0,
        outOfStock: 0
      })
    }

    if (!locationStats.has(location)) {
      locationStats.set(location, {
        location,
        totalItems: 0,
        totalValue: 0,
        inStock: 0,
        outOfStock: 0
      })
    }

    const catStat = categoryStats.get(category)!
    const locStat = locationStats.get(location)!

    catStat.count++
    catStat.totalValue += price
    catStat.avgPrice = catStat.totalValue / catStat.count

    locStat.totalItems++
    locStat.totalValue += price

    if (status === 'Out of Stock') {
      catStat.outOfStock++
      locStat.outOfStock++
    } else {
      locStat.inStock++
    }

    processedRows++
    if (processedRows % 2000 === 0) {
      console.log(`Aggregated ${processedRows} rows...`)
    }
  }

  console.log(`Aggregation completed in ${(performance.now() - start).toFixed(0)}ms`)

  console.log('\nCategory Statistics:')
  for (const [category, stats] of categoryStats) {
    console.log(`${category}: ${stats.count} items, Avg Price: $${stats.avgPrice.toFixed(2)}, Out of Stock: ${stats.outOfStock}`)
  }

  console.log('\nLocation Statistics:')
  for (const [location, stats] of locationStats) {
    console.log(`${location}: ${stats.totalItems} items, Total Value: $${stats.totalValue.toFixed(2)}, Stock Ratio: ${(stats.inStock / stats.totalItems * 100).toFixed(1)}%`)
  }
}

async function conditionalDataExtraction(sheet: any): Promise<void> {
  console.log('\n--- CONDITIONAL DATA EXTRACTION ---')

  const start = performance.now()
  const expensiveItems: BigDataRow[] = []
  const outOfStockItems: BigDataRow[] = []
  const lowStockItems: BigDataRow[] = []

  for (let row = 2;row <= 10001;row++) {
    const rowData = extractRowData(sheet, row)
    if (!rowData) continue

    if (rowData.price > 400) {
      expensiveItems.push(rowData)
    }

    if (rowData.status === 'Out of Stock') {
      outOfStockItems.push(rowData)
    }

    if (rowData.stock < 10 && rowData.status === 'In Stock') {
      lowStockItems.push(rowData)
    }

    if (expensiveItems.length >= 100 && outOfStockItems.length >= 100 && lowStockItems.length >= 100) {
      break
    }
  }

  console.log(`Extraction completed in ${(performance.now() - start).toFixed(0)}ms`)

  console.log(`\nExpensive items (>$400): ${expensiveItems.length}`)
  console.log('Top 3 expensive items:')
  expensiveItems.slice(0, 3).forEach(item => {
    console.log(`  ${item.id}: ${item.description} - $${item.price}`)
  })

  console.log(`\nOut of stock items: ${outOfStockItems.length}`)
  console.log('Sample out of stock items:')
  outOfStockItems.slice(0, 3).forEach(item => {
    console.log(`  ${item.id}: ${item.description} - ${item.category}`)
  })

  console.log(`\nLow stock items (<10): ${lowStockItems.length}`)
  console.log('Critical low stock items:')
  lowStockItems.slice(0, 3).forEach(item => {
    console.log(`  ${item.id}: ${item.description} - Stock: ${item.stock}`)
  })
}

function extractRowData(sheet: any, row: number): BigDataRow | null {
  const columns = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J']
  const values: (string | number)[] = []

  for (const col of columns) {
    const cell = sheet.cell(`${col}${row}`)
    values.push(cell ? cell.value as string | number : '')
  }

  if (!values[0]) return null

  return {
    id: values[0] as string,
    code: values[1] as string,
    description: values[2] as string,
    category: values[3] as string,
    price: values[4] as number,
    stock: values[5] as number,
    location: values[6] as string,
    status: values[7] as string,
    lastUpdated: values[8] as string,
    notes: values[9] as string
  }
}

async function memoryEfficientReading(sheet: any): Promise<void> {
  console.log('\n--- MEMORY EFFICIENT READING ---')

  const start = performance.now()
  let processedInBatches = 0
  const batchSize = 1000

  const results = {
    totalValue: 0,
    itemCount: 0,
    categories: new Set<string>(),
    locations: new Set<string>()
  }

  for (let startRow = 2;startRow <= 10001;startRow += batchSize) {
    const endRow = Math.min(startRow + batchSize - 1, 10001)

    for (let row = startRow;row <= endRow;row++) {
      const priceCell = sheet.cell(`E${row}`)
      const categoryCell = sheet.cell(`D${row}`)
      const locationCell = sheet.cell(`G${row}`)

      if (priceCell && categoryCell && locationCell) {
        results.totalValue += priceCell.value as number
        results.itemCount++
        results.categories.add(categoryCell.value as string)
        results.locations.add(locationCell.value as string)
      }
    }

    processedInBatches += (endRow - startRow + 1)
    if (processedInBatches % 2000 === 0) {
      console.log(`Batch processed: ${processedInBatches} rows`)
    }
  }

  console.log(`Memory efficient reading completed in ${(performance.now() - start).toFixed(0)}ms`)
  console.log(`Total items: ${results.itemCount}`)
  console.log(`Total inventory value: $${results.totalValue.toFixed(2)}`)
  console.log(`Average item value: $${(results.totalValue / results.itemCount).toFixed(2)}`)
  console.log(`Unique categories: ${results.categories.size}`)
  console.log(`Unique locations: ${results.locations.size}`)
}

async function searchSpecificData(sheet: any): Promise<void> {
  console.log('\n--- SEARCH SPECIFIC DATA ---')

  const start = performance.now()
  const searchResults: BigDataRow[] = []

  const targetCategory = 'Electronics'
  const minPrice = 300
  const targetLocation = 'Warehouse A'

  for (let row = 2;row <= 10001;row++) {
    const categoryCell = sheet.cell(`D${row}`)
    const priceCell = sheet.cell(`E${row}`)
    const locationCell = sheet.cell(`G${row}`)

    if (categoryCell?.value === targetCategory &&
      priceCell?.value as number >= minPrice &&
      locationCell?.value === targetLocation) {

      const rowData = extractRowData(sheet, row)
      if (rowData) {
        searchResults.push(rowData)
      }
    }

    if (searchResults.length >= 20) break
  }

  console.log(`Search completed in ${(performance.now() - start).toFixed(0)}ms`)
  console.log(`Found ${searchResults.length} ${targetCategory} items >= $${minPrice} in ${targetLocation}`)

  searchResults.slice(0, 5).forEach(item => {
    console.log(`  ${item.code}: $${item.price} - ${item.status}`)
  })
}

async function demonstrateReadingCapabilities(): Promise<void> {
  console.log('📊 HIGH VOLUME EXCEL READING DEMONSTRATION')
  console.log('==========================================')

  console.log('\n🔍 CAPABILITIES DEMONSTRATED:')
  console.log('✅ Large file reading (10K+ rows)')
  console.log('✅ Performance monitoring')
  console.log('✅ Data aggregation and statistics')
  console.log('✅ Conditional data extraction')
  console.log('✅ Memory efficient batch processing')
  console.log('✅ Specific data searching')
  console.log('✅ Type-safe data handling')

  await readHighVolumeFile()

  console.log('\n💡 USAGE PATTERNS:')
  console.log('```typescript')
  console.log('// Load large Excel file')
  console.log('const excel = await Excel.load(buffer)')
  console.log('const sheet = excel.sheet("BigData")')
  console.log('')
  console.log('// Process data efficiently')
  console.log('for (let row = 2; row <= totalRows; row++) {')
  console.log('  const cell = sheet.cell(`A${row}`)')
  console.log('  if (cell) processData(cell.value)')
  console.log('}')
  console.log('')
  console.log('// Extract structured data')
  console.log('const rowData = extractRowData(sheet, rowNumber)')
  console.log('```')
}

demonstrateReadingCapabilities()