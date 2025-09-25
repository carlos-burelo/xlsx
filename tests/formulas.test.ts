import { readFile, writeFile } from 'fs/promises'
import { Excel } from '../xlsx.js'

interface CellInfo {
  value: string | number | boolean | null
  formula?: string
  type: 's' | 'n' | 'b'
}

async function createFormulaTestFile(): Promise<ArrayBuffer> {
  console.log('=== CREATING TEST FILE WITH FORMULAS ===')
  const excel = new Excel()
  const sheet = excel.sheet('FormulaTest')

  sheet.cell('A1', 'Values', {
    bold: true
  })
  sheet.cell('A2', 100)
  sheet.cell('A3', 200)
  sheet.cell('A4', 300)
  sheet.cell('B1', 'Formulas', {
    bold: true
  })

  const buffer = await excel.save()
  await writeFile('formula-test-base.xlsx', new Uint8Array(buffer))
  console.log('Base file created: formula-test-base.xlsx')
  return buffer
}

async function testFormulaReading(): Promise<void> {
  console.log('\n=== TESTING FORMULA READING ===')

  try {
    let buffer: Buffer

    try {
      buffer = await readFile('test-with-formulas.xlsx')
      console.log('Found existing Excel file with formulas')
    } catch (error) {
      console.log('No existing formula file found, creating test file...')
      buffer = Buffer.from(await createFormulaTestFile())
    }

    const start = performance.now()
    const excel = await Excel.load(buffer.buffer as ArrayBuffer)
    console.log(`File loaded in ${(performance.now() - start).toFixed(0)}ms`)

    const sheet = excel.sheet('FormulaTest') || excel.sheet('Sheet1')

    console.log('\n--- CELL ANALYSIS ---')
    for (let row = 1;row <= 5;row++) {
      for (const col of ['A', 'B', 'C', 'D']) {
        const cell = sheet.cell(`${col}${row}`)
        if (cell) {
          const cellInfo: CellInfo = {
            value: cell.value,
            formula: cell.formula || undefined,
            type: cell.type
          }
          console.log(`${col}${row}:`, {
            value: cellInfo.value,
            formula: cellInfo.formula || 'none',
            type: cellInfo.type
          })
        }
      }
    }

    console.log('\n--- FORMULA DETECTION ---')
    let formulaCount = 0
    let valueCount = 0

    for (const [address, cell] of sheet.sheet.cells) {
      if (cell.formula) {
        formulaCount++
        console.log(`${address}: Formula="${cell.formula}" Value="${cell.value}"`)
      }
      if (cell.value !== null && cell.value !== undefined && cell.value !== '') {
        valueCount++
      }
    }

    console.log(`\nSummary:`)
    console.log(`- Cells with formulas: ${formulaCount}`)
    console.log(`- Cells with values: ${valueCount}`)
    console.log(`- Total cells: ${sheet.sheet.cells.size}`)

    if (formulaCount === 0) {
      console.log('\n🔍 NOTE: To test formula reading completely:')
      console.log('1. Open formula-test-base.xlsx in Excel')
      console.log('2. Add some formulas (like =A2+A3 in B2)')
      console.log('3. Save as test-with-formulas.xlsx')
      console.log('4. Run this test again')
    }
  } catch (error) {
    const err = error as Error
    console.error('Error testing formula reading:', err.message)
  }
}

async function demonstrateFormulaSupport(): Promise<void> {
  console.log('🧮 EXCEL FORMULA SUPPORT DEMONSTRATION')
  console.log('=====================================\n')

  console.log('📖 READING CAPABILITIES:')
  console.log('✅ Cells with calculated values (from formulas)')
  console.log('✅ Cells with formulas + calculated values')
  console.log('✅ Cells with only formulas (no calculated value)')
  console.log('✅ Access to both formula text and calculated result')

  console.log('\n📝 WRITING CAPABILITIES:')
  console.log('⚠️  Currently writes calculated values only')
  console.log('💡 Formula writing can be added if needed')

  console.log('\n📋 CELL DATA STRUCTURE:')
  console.log('```javascript')
  console.log('const cell = sheet.cell("B2")')
  console.log('console.log(cell.value)    // Calculated result: 300')
  console.log('console.log(cell.formula)  // Formula text: "A2+A3"')
  console.log('console.log(cell.type)     // Type: "n" (number)')
  console.log('```')

  await testFormulaReading()

  console.log('\n✨ USAGE EXAMPLES:')
  console.log('```javascript')
  console.log('// Read Excel file with formulas')
  console.log('const excel = await Excel.load(buffer)')
  console.log('const sheet = excel.sheet("Sheet1")')
  console.log('')
  console.log('// Get cell with formula')
  console.log('const cell = sheet.cell("C1")')
  console.log('if (cell.formula) {')
  console.log('  console.log(`Formula: ${cell.formula}`)')
  console.log('  console.log(`Result: ${cell.value}`)')
  console.log('} else {')
  console.log('  console.log(`Static value: ${cell.value}`)')
  console.log('}')
  console.log('')
  console.log('// Find all cells with formulas')
  console.log('for (const [addr, cell] of sheet.sheet.cells) {')
  console.log('  if (cell.formula) {')
  console.log('    console.log(`${addr}: ${cell.formula} = ${cell.value}`)')
  console.log('  }')
  console.log('}')
  console.log('```')
}

demonstrateFormulaSupport()