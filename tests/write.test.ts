import { writeFile } from 'fs/promises'
import { Excel, StyleInfo } from '../xlsx.js'

type StatusType = 'success' | 'warning' | 'info'
type ProductStatus = 'Active' | 'Inactive'


async function basicTest(): Promise<void> {
  console.log('=== BASIC FUNCTIONALITY TEST ===')
  const start = performance.now()

  const excel = new Excel()
  const sheet = excel.sheet('Sales')

  sheet.cell('A1', 'Product', {
    bold: true,
    bg: 'DDDDDD'
  }).cell('B1', 'Price', {
    bold: true,
    bg: 'DDDDDD'
  }).cell('C1', 'Status', {
    bold: true,
    bg: 'DDDDDD'
  }).cell('A2', 'Laptop', {
    fg: '0066CC'
  }).cell('B2', 999.99).cell('C2', 'Available', {
    bg: 'CCFFCC'
  })

  const buffer = await excel.save()
  await writeFile('basic-test-optimized.xlsx', new Uint8Array(buffer))

  const loaded = await Excel.load(buffer)
  console.log('A1:', loaded.sheet('Sales').cell('A1')?.value)
  console.log('B2:', loaded.sheet('Sales').cell('B2')?.value)
  console.log('C2:', loaded.sheet('Sales').cell('C2')?.value)

  console.log(`Basic test completed in ${(performance.now() - start).toFixed(0)}ms\n`)
}

async function mediumVolumeTest(): Promise<void> {
  console.log('=== MEDIUM VOLUME TEST (10K cells) ===')
  const start = performance.now()

  const excel = new Excel()
  const sheet = excel.sheet('Data')

  sheet.cell('A1', 'ID', {
    bold: true,
    bg: '4472C4',
    fg: 'FFFFFF'
  }).cell('B1', 'Name', {
    bold: true,
    bg: '4472C4',
    fg: 'FFFFFF'
  }).cell('C1', 'Value', {
    bold: true,
    bg: '4472C4',
    fg: 'FFFFFF'
  }).cell('D1', 'Status', {
    bold: true,
    bg: '4472C4',
    fg: 'FFFFFF'
  }).cell('E1', 'Date', {
    bold: true,
    bg: '4472C4',
    fg: 'FFFFFF'
  })

  console.log(`Headers set in ${(performance.now() - start).toFixed(0)}ms`)

  const data: (string | number | Date)[][] = []
  for (let i = 0;i < 2000;i++) {
    data.push([
      i + 1,
      `Product ${i + 1}`,
      Math.round(Math.random() * 1000 * 100) / 100,
      Math.random() > 0.3 ? 'Active' : 'Inactive',
      new Date(2024, Math.floor(Math.random() * 12), Math.floor(Math.random() * 28) + 1)
    ])
  }

  const dataStart = performance.now()
  sheet.bulkSet(data, 'A2')
  console.log(`Data bulk set (${data.length * data[0].length} cells) in ${(performance.now() - dataStart).toFixed(0)}ms`)

  const styleStart = performance.now()
  for (let i = 0;i < data.length;i++) {
    const row = i + 2
    const status = data[i][3] as ProductStatus
    const value = data[i][2] as number

    if (status === 'Inactive') {
      sheet.cell(`D${row}`, status, {
        bg: 'FFCCCC',
        fg: 'CC0000'
      })
    } else {
      sheet.cell(`D${row}`, status, {
        bg: 'CCFFCC',
        fg: '006100'
      })
    }

    if (value > 500) {
      sheet.cell(`C${row}`, value, {
        bold: true,
        fg: '0066CC'
      })
    }
  }

  console.log(`Conditional styling applied in ${(performance.now() - styleStart).toFixed(0)}ms`)

  const buffer = await excel.save()
  await writeFile('medium-volume-optimized.xlsx', new Uint8Array(buffer))

  console.log(`Medium volume test completed in ${(performance.now() - start).toFixed(0)}ms`)
  console.log(`File size: ${(buffer.byteLength / 1024 / 1024).toFixed(2)} MB\n`)
}

async function highVolumeTest(): Promise<void> {
  console.log('=== HIGH VOLUME TEST (100K cells) ===')
  const start = performance.now()

  const excel = new Excel()
  const sheet = excel.sheet('BigData')

  const headers = ['ID', 'Code', 'Description', 'Category', 'Price', 'Stock', 'Location', 'Status', 'Last Updated', 'Notes']
  headers.forEach((header, i) => {
    const col = excel.numberToColumn(i + 1)
    sheet.cell(`${col}1`, header, {
      bold: true,
      bg: '1f4e79',
      fg: 'FFFFFF'
    })
  })

  console.log(`Headers set in ${(performance.now() - start).toFixed(0)}ms`)

  const totalRows = 10000
  const chunkSize = 5000
  let processed = 0

  const categories = ['Electronics', 'Clothing', 'Books', 'Home', 'Sports']
  const locations = ['Warehouse A', 'Warehouse B', 'Store 1', 'Store 2']

  const dataStart = performance.now()
  for (let chunk = 0;chunk < Math.ceil(totalRows / chunkSize);chunk++) {
    const chunkData: (string | number | Date)[][] = []
    const chunkStart = chunk * chunkSize
    const chunkEnd = Math.min(chunkStart + chunkSize, totalRows)

    for (let i = chunkStart;i < chunkEnd;i++) {
      chunkData.push([
        `ID-${String(i + 1).padStart(6, '0')}`,
        `PRD${String(i + 1).padStart(4, '0')}`,
        `Product Description ${i + 1}`,
        categories[i % 5],
        Math.round(Math.random() * 500 * 100) / 100,
        Math.floor(Math.random() * 100),
        locations[i % 4],
        Math.random() > 0.2 ? 'In Stock' : 'Out of Stock',
        new Date(2024, Math.floor(Math.random() * 12), Math.floor(Math.random() * 28) + 1),
        i % 10 === 0 ? `Special note for item ${i + 1}` : ''
      ])
      processed++
    }

    sheet.bulkSet(chunkData, `A${chunkStart + 2}`)

    if (chunk % 2 === 0) {
      console.log(`Processed ${processed}/${totalRows} rows (${(processed / totalRows * 100).toFixed(1)}%)`)
    }
  }

  console.log(`Big data generation completed in ${(performance.now() - dataStart).toFixed(0)}ms`)

  const styleStart = performance.now()
  const batchSize = 1000
  for (let i = 2;i <= totalRows + 1;i += batchSize) {
    const batchEnd = Math.min(i + batchSize - 1, totalRows + 1)

    for (let row = i;row <= batchEnd;row++) {
      const statusCell = sheet.cell(`H${row}`)
      if (statusCell?.value === 'Out of Stock') {
        sheet.cell(`H${row}`, 'Out of Stock', {
          bg: 'FFCCCC',
          fg: 'CC0000',
          bold: true
        })
      }

      if (row % 2 === 0) {
        const alternateStyle = { bg: 'F8F9FA' }
        for (const col of ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J']) {
          const cell = sheet.cell(`${col}${row}`)
          if (cell) {
            sheet.cell(`${col}${row}`, cell.value, alternateStyle)
          }
        }
      }
    }
  }

  console.log(`Conditional styling completed in ${(performance.now() - styleStart).toFixed(0)}ms`)

  const saveStart = performance.now()
  const buffer = await excel.save()
  console.log(`Save completed in ${(performance.now() - saveStart).toFixed(0)}ms`)

  await writeFile('high-volume-optimized.xlsx', new Uint8Array(buffer))

  console.log(`High volume test completed in ${(performance.now() - start).toFixed(0)}ms`)
  console.log(`File size: ${(buffer.byteLength / 1024 / 1024).toFixed(2)} MB`)

  console.log('Testing read performance...')
  const readStart = performance.now()
  const loaded = await Excel.load(buffer)
  console.log(`Read completed in ${(performance.now() - readStart).toFixed(0)}ms`)

  console.log('Sample data verification:')
  console.log('A2:', loaded.sheet('BigData').cell('A2')?.value)
  console.log('E100:', loaded.sheet('BigData').cell('E100')?.value)
  console.log('H500:', loaded.sheet('BigData').cell('H500')?.value)
  console.log()
}

async function methodComparisonTest(): Promise<void> {
  console.log('=== METHOD COMPARISON TEST ===')

  const testData: (string | number | boolean)[][] = []
  for (let i = 0;i < 1000;i++) {
    testData.push([`Item ${i}`, Math.random() * 100, i % 2 === 0])
  }

  console.log('Method 1: Individual cell operations')
  const start1 = performance.now()
  const excel1 = new Excel()
  const sheet1 = excel1.sheet('Individual')
  testData.forEach((row, i) => {
    sheet1.cell(`A${i + 1}`, row[0]).cell(`B${i + 1}`, row[1]).cell(`C${i + 1}`, row[2])
  })
  await excel1.save()
  console.log(`Individual cells: ${(performance.now() - start1).toFixed(0)}ms`)

  console.log('Method 2: Bulk operations')
  const start2 = performance.now()
  const excel2 = new Excel()
  const sheet2 = excel2.sheet('Bulk')
  sheet2.bulkSet(testData, 'A1')
  await excel2.save()
  console.log(`Bulk operations: ${(performance.now() - start2).toFixed(0)}ms`)

  console.log('Method 3: Range operations')
  const start3 = performance.now()
  const excel3 = new Excel()
  const sheet3 = excel3.sheet('Range')
  sheet3.range('A1', `C${testData.length}`, testData)
  await excel3.save()
  console.log(`Range operations: ${(performance.now() - start3).toFixed(0)}ms`)
  console.log()
}

async function advancedDashboard(): Promise<void> {
  console.log('=== ADVANCED DASHBOARD ===')
  const start = performance.now()

  const excel = new Excel()
  const sheet = excel.sheet('Executive Dashboard')

  sheet.cell('A1', 'Q4 2024 Executive Dashboard', {
    bold: true,
    fg: 'FFFFFF',
    bg: '1f4e79'
  })

  const kpis: [string, string, StatusType, string][] = [
    ['Revenue', '$2.5M', 'success', '+15%'],
    ['Expenses', '$1.8M', 'warning', '+8%'],
    ['Profit', '$700K', 'success', '+28%'],
    ['Customers', '12.5K', 'info', '+12%']
  ]

  sheet.cell('A3', 'Key Performance Indicators', {
    bold: true,
    bg: 'E7E6E6'
  })

  kpis.forEach((kpi, i) => {
    const row = i + 5
    const [metric, value, status, change] = kpi

    let valueStyle: StyleInfo = { bold: true }
    let changeStyle: StyleInfo = { bold: true }

    if (status === 'success') {
      valueStyle = { ...valueStyle, bg: 'C6EFCE', fg: '006100' }
      changeStyle = { ...changeStyle, fg: '006100' }
    } else if (status === 'warning') {
      valueStyle = { ...valueStyle, bg: 'FFEB9C', fg: '9C5700' }
      changeStyle = { ...changeStyle, fg: '9C5700' }
    } else if (status === 'info') {
      valueStyle = { ...valueStyle, bg: 'BDD7EE', fg: '0F5132' }
      changeStyle = { ...changeStyle, fg: '0F5132' }
    }

    sheet.cell(`A${row}`, metric, { bold: true })
      .cell(`B${row}`, value, valueStyle)
      .cell(`C${row}`, change, changeStyle)
  })

  sheet.cell('A10', 'Regional Sales Data', {
    bold: true,
    bg: 'E7E6E6'
  })

  const salesData: (string | number)[][] = [
    ['Region', 'Q3 Sales', 'Q4 Sales', 'Growth %', 'Status'],
    ['North America', 850000, 920000, '8.2%', 'Excellent'],
    ['Europe', 650000, 680000, '4.6%', 'Good'],
    ['Asia Pacific', 420000, 580000, '38.1%', 'Excellent'],
    ['Latin America', 280000, 290000, '3.6%', 'Fair'],
    ['Middle East', 150000, 180000, '20.0%', 'Good']
  ]

  salesData[0].forEach((header, i) => {
    const col = excel.numberToColumn(i + 1)
    sheet.cell(`${col}12`, header, {
      bold: true,
      bg: '4472C4',
      fg: 'FFFFFF'
    })
  })

  for (let i = 1;i < salesData.length;i++) {
    const row = i + 12
    const [region, q3, q4, growth, status] = salesData[i]

    sheet.cell(`A${row}`, region)
    sheet.cell(`B${row}`, q3)
    sheet.cell(`C${row}`, q4)
    sheet.cell(`D${row}`, growth, { bold: true })

    let statusStyle: StyleInfo = { bold: true }
    if (status === 'Excellent') {
      statusStyle = { ...statusStyle, bg: 'C6EFCE', fg: '006100' }
    } else if (status === 'Good') {
      statusStyle = { ...statusStyle, bg: 'BDD7EE', fg: '0F5132' }
    } else if (status === 'Fair') {
      statusStyle = { ...statusStyle, bg: 'FFEB9C', fg: '9C5700' }
    }

    sheet.cell(`E${row}`, status, statusStyle)
  }

  const buffer = await excel.save()
  await writeFile('executive-dashboard-optimized.xlsx', new Uint8Array(buffer))

  console.log(`Advanced dashboard completed in ${(performance.now() - start).toFixed(0)}ms`)
  console.log(`File size: ${(buffer.byteLength / 1024).toFixed(0)} KB\n`)
}

async function memoryUsageTest(): Promise<void> {
  console.log('=== MEMORY USAGE TEST ===')
  const start = performance.now()

  if (typeof process !== 'undefined' && process.memoryUsage) {
    const initialMemory = process.memoryUsage()
    console.log(`Initial memory: ${(initialMemory.heapUsed / 1024 / 1024).toFixed(2)} MB`)

    const excel = new Excel()
    const sheet = excel.sheet('MemoryTest')

    const testSize = 50000
    const data: (string | number)[][] = []
    for (let i = 0;i < testSize;i++) {
      data.push([`Test ${i}`, Math.random() * 1000, i % 100])
    }

    const memoryAfterData = process.memoryUsage()
    console.log(`Memory after data generation: ${(memoryAfterData.heapUsed / 1024 / 1024).toFixed(2)} MB`)

    sheet.bulkSet(data, 'A1')

    const memoryAfterBulkSet = process.memoryUsage()
    console.log(`Memory after bulk set: ${(memoryAfterBulkSet.heapUsed / 1024 / 1024).toFixed(2)} MB`)

    await excel.save()

    const memoryAfterSave = process.memoryUsage()
    console.log(`Memory after save: ${(memoryAfterSave.heapUsed / 1024 / 1024).toFixed(2)} MB`)

    console.log(`Memory test completed in ${(performance.now() - start).toFixed(0)}ms\n`)
  } else {
    console.log('Memory usage monitoring not available\n')
  }
}

async function runAllTests(): Promise<void> {
  const totalStart = performance.now()

  try {
    await basicTest()
    await methodComparisonTest()
    await mediumVolumeTest()
    await memoryUsageTest()
    await highVolumeTest()
    await advancedDashboard()

    console.log('=== PERFORMANCE SUMMARY ===')
    console.log(`Total execution time: ${(performance.now() - totalStart).toFixed(0)}ms`)
    console.log('All optimized tests completed successfully!')
    console.log('\nGenerated optimized files:')
    console.log('- basic-test-optimized.xlsx')
    console.log('- medium-volume-optimized.xlsx')
    console.log('- high-volume-optimized.xlsx')
    console.log('- executive-dashboard-optimized.xlsx')
  } catch (error) {
    const err = error as Error
    console.error('Test failed:', err.message)
    console.error(err.stack)
  }
}

runAllTests()