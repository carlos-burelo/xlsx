interface CellData {
    address: string;
    value: string | number | boolean | null;
    type: 's' | 'n' | 'b';
    styleId: number;
    formula?: string;
}
interface SheetData {
    name: string;
    cells: Map<string, CellData>;
    rowData: Map<number, CellData[]> | null;
    rowCount: number;
    colCount: number;
    minRow: number;
    maxRow: number;
    minCol: number;
    maxCol: number;
}
export interface StyleInfo {
    bg?: string;
    fg?: string;
    bold?: boolean;
}
interface ParsedAddress {
    col: string;
    row: number;
}
type CellValue = string | number | boolean | Date | null | undefined;
export declare class Excel {
    private sheets;
    private sharedStrings;
    private stringMap;
    private styles;
    private cellPool;
    private xmlCache;
    private escapeCache;
    private columnCache;
    private addressCache;
    constructor();
    private initStyles;
    sheet(name?: string): SheetProxy;
    addString(str: CellValue): number;
    addStringsBatch(strings: CellValue[]): Map<string, number>;
    addStyle(style?: StyleInfo): number;
    private addFont;
    private addFill;
    parseAddress(addr: string): ParsedAddress;
    columnToNumber(col: string): number;
    numberToColumn(num: number): string;
    dateToSerial(date: Date): number;
    save(): Promise<ArrayBuffer>;
    private generateAllFiles;
    private generateSharedStrings;
    private generateStyles;
    private generateWorksheet;
    private buildRowMap;
    private generateCellXml;
    private buildXml;
    private escapeXmlCached;
    private zipFiles;
    static load(buffer: ArrayBuffer): Promise<Excel>;
    private parseBuffer;
    private parseSharedStrings;
    private parseWorkbook;
    private parseSheet;
    private processCellBatch;
    private unescapeXml;
    private contentTypesData;
    private mainRelsData;
    private workbookData;
    private workbookRelsData;
    private corePropsData;
    private appPropsData;
}
export declare class SheetProxy {
    private excel;
    sheet: SheetData;
    constructor(excel: Excel, sheet: SheetData);
    cell(address: string): CellData | null;
    cell(address: string, value: CellValue, style?: StyleInfo): SheetProxy;
    private setCell;
    range(startAddr: string, endAddr: string): CellValue[][];
    range(startAddr: string, endAddr: string, values: CellValue[][], style?: StyleInfo): SheetProxy;
    bulkSet(data: CellValue[][], startAddr?: string, style?: StyleInfo): SheetProxy;
}
export default Excel;
