import { ElectronAPI } from '@electron-toolkit/preload'

declare global {
  type MetadataFileInfo = {
    path: string
    name: string
    extension: string
    sizeBytes: number
    createdAt: string
    modifiedAt: string
  }

  type MetadataSheetSummary = {
    name: string
    rows: number
    columns: number
    completeness: number
    missingCells: number
    duplicateHeaders: number
    hiddenColumns: number
    formulas: number
    errors: number
  }

  type MetadataExtractionResult = {
    kind: 'csv' | 'excel'
    extractedAt: string
    file: MetadataFileInfo
    summary: {
      rows: number
      columns: number
      sheets: number
      completeness: number
      missingCells: number
      duplicateHeaders: number
      issues: number
      sheetSummaries: MetadataSheetSummary[]
    }
    payload: unknown
  }

  type MetadataApi = {
    chooseMetadataFile: () => Promise<MetadataExtractionResult | null>
    extractMetadataFile: (filePath: string) => Promise<MetadataExtractionResult>
    getPathForFile: (file: File) => string
  }

  interface Window {
    electron: ElectronAPI
    api: MetadataApi
  }
}
