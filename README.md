# @coatl/xlsx

A modern, high-performance TypeScript XLSX library with minimal dependencies and optimal bundle size.

## 🚀 Features

- ✅ **Lightweight**: Only 2 dependencies (`fast-xml-parser` & `fflate`)
- ✅ **High Performance**: Optimized for speed and memory efficiency
- ✅ **TypeScript Native**: Full type safety and IntelliSense support
- ✅ **Modern ESM**: ES modules with Node.js 18+ support
- ✅ **Excel Compatible**: Reads and writes standard .xlsx files
- ✅ **Rich Formatting**: Support for fonts, colors, bold, and more
- ✅ **Formula Reading**: Parse and read Excel formulas
- ✅ **Bulk Operations**: Efficient handling of large datasets

## 📦 Installation

```bash
npm install @coatl/xlsx
```

## 🔥 Quick Start

### Creating Excel Files

```typescript
import { Excel } from '@coatl/xlsx'

// Create a new Excel workbook
const excel = new Excel()
const sheet = excel.sheet('Sales Report')

// Add headers with styling
sheet.cell('A1', 'Product', { bold: true, color: '#2563eb' })
sheet.cell('B1', 'Revenue', { bold: true, color: '#2563eb' })
sheet.cell('C1', 'Growth', { bold: true, color: '#2563eb' })

// Add data
sheet.cell('A2', 'Widget A')
sheet.cell('B2', 1500)
sheet.cell('C2', 0.15) // 15% growth

sheet.cell('A3', 'Widget B')
sheet.cell('B3', 2300)
sheet.cell('C3', -0.05) // -5% growth

// Save to buffer
const buffer = await excel.save()

// Save to file (Node.js)
import { writeFileSync } from 'fs'
writeFileSync('sales-report.xlsx', buffer)
```

### Reading Excel Files

```typescript
import { Excel } from '@coatl/xlsx'
import { readFileSync } from 'fs'

// Load from file
const buffer = readFileSync('sales-report.xlsx')
const excel = await Excel.load(buffer)

// Read data
const sheet = excel.sheet('Sales Report')
const product = sheet.cell('A2')?.value // 'Widget A'
const revenue = sheet.cell('B2')?.value // 1500
const growth = sheet.cell('C2')?.value  // 0.15

console.log(`${product}: $${revenue} (${growth * 100}% growth)`)
```

### Bulk Operations

```typescript
const excel = new Excel()
const sheet = excel.sheet('Large Dataset')

// Efficient bulk data insertion
const data = [
  ['Name', 'Age', 'City'],
  ['John Doe', 30, 'New York'],
  ['Jane Smith', 25, 'Los Angeles'],
  // ... thousands of rows
]

data.forEach((row, rowIndex) => {
  row.forEach((value, colIndex) => {
    const cellRef = Excel.cellReference(rowIndex + 1, colIndex + 1)
    sheet.cell(cellRef, value)
  })
})
```

### Working with Formulas

```typescript
// Reading formulas (when loading existing files)
const excel = await Excel.load(buffer)
const sheet = excel.sheet('Calculations')

const cell = sheet.cell('C1')
console.log(cell?.formula) // "=A1+B1"
console.log(cell?.value)   // Calculated result
```

## 📖 API Reference

### Excel Class

#### Constructor
```typescript
new Excel()
```

#### Methods
- `sheet(name: string): Sheet` - Get or create a worksheet
- `save(): Promise<Uint8Array>` - Export as Excel buffer
- `static load(buffer: Uint8Array): Promise<Excel>` - Load from buffer
- `static cellReference(row: number, col: number): string` - Convert to A1 notation

### Sheet Class

#### Methods
- `cell(ref: string): Cell | undefined` - Get cell by reference (e.g., 'A1')
- `cell(ref: string, value: any, style?: CellStyle): void` - Set cell value and style

### Cell Interface

```typescript
interface Cell {
  value: string | number | boolean
  formula?: string
  style?: CellStyle
}
```

### CellStyle Interface

```typescript
interface CellStyle {
  bold?: boolean
  color?: string      // Hex color (e.g., '#ff0000')
  font?: string       // Font name
  fontSize?: number   // Font size in points
}
```

## 🎯 Use Cases

### Financial Reports
```typescript
const excel = new Excel()
const sheet = excel.sheet('Q4 Report')

// Headers
sheet.cell('A1', 'Quarter', { bold: true })
sheet.cell('B1', 'Revenue', { bold: true })
sheet.cell('C1', 'Profit', { bold: true })

// Data with formatting
sheet.cell('A2', 'Q4 2024')
sheet.cell('B2', 125000, { color: '#16a34a' }) // Green for revenue
sheet.cell('C2', 25000, { color: '#16a34a' })  // Green for profit
```

### Data Export from Database
```typescript
// Example with database results
const users = await db.query('SELECT * FROM users')
const excel = new Excel()
const sheet = excel.sheet('Users')

// Headers
const headers = Object.keys(users[0])
headers.forEach((header, index) => {
  const ref = Excel.cellReference(1, index + 1)
  sheet.cell(ref, header, { bold: true })
})

// Data rows
users.forEach((user, rowIndex) => {
  headers.forEach((header, colIndex) => {
    const ref = Excel.cellReference(rowIndex + 2, colIndex + 1)
    sheet.cell(ref, user[header])
  })
})
```

## 🏗️ Architecture

This library is designed with:
- **Zero-copy operations** where possible
- **Streaming XML parsing** for memory efficiency
- **Minimal object creation** during read operations
- **Optimized ZIP handling** with fflate

## 🔧 Browser Support

Works in all modern browsers that support:
- ES2020+ features
- Uint8Array and ArrayBuffer
- Async/await

For Node.js: Requires version 18.0.0 or higher.

## 🤝 Contributing

Issues and pull requests are welcome! Please ensure:
1. TypeScript compilation passes (`npm run build`)
2. Tests pass (`npm test`)
3. Follow existing code style

## 📝 License

MIT License - see LICENSE file for details.

## 🔗 Related

- [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser) - XML parsing
- [fflate](https://github.com/101arrowz/fflate) - ZIP compression

---

**Made with ❤️ and TypeScript**