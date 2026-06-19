import { useMemo, useState, type CSSProperties, type DragEvent, type ReactElement } from 'react'

type AppStatus = 'idle' | 'loading' | 'ready' | 'error'
type AppTab = 'overview' | 'columns' | 'samples' | 'issues' | 'json'

type ColumnPayload = {
  key?: string
  header?: string
  type?: string
  hints?: string[]
  completeness?: number
  missing?: number
  unique?: number | null
  topValues?: Array<{ value: unknown; count: number }>
  examples?: unknown[]
}

type SheetPayload = {
  file?: string
  sheetName?: string
  tableName?: string
  dataRowCount?: number
  header?: unknown
  columns?: ColumnPayload[]
  dataSchema?: unknown
  sampleRows?: Array<{ rowNumber?: number; values?: Record<string, unknown> }>
  issues?: Record<string, unknown>
}

const TABS: Array<{ id: AppTab; label: string }> = [
  { id: 'overview', label: 'Overview' },
  { id: 'columns', label: 'Columns' },
  { id: 'samples', label: 'Samples' },
  { id: 'issues', label: 'Issues' },
  { id: 'json', label: 'JSON' }
]

const SUPPORTED_FILE_PATTERN = /\.(csv|tsv|xlsx|xlsm)$/i

function App(): ReactElement {
  const [status, setStatus] = useState<AppStatus>('idle')
  const [result, setResult] = useState<MetadataExtractionResult | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [activeSheet, setActiveSheet] = useState(0)
  const [activeTab, setActiveTab] = useState<AppTab>('overview')
  const [isDragging, setIsDragging] = useState(false)
  const [copied, setCopied] = useState(false)

  const sheets = useMemo(() => getSheetPayloads(result?.payload), [result])
  const safeSheetIndex = Math.min(activeSheet, Math.max(0, sheets.length - 1))
  const activeSheetPayload = sheets[safeSheetIndex]
  const activeSheetSummary = result?.summary.sheetSummaries[safeSheetIndex]
  const jsonText = useMemo(() => (result ? JSON.stringify(result.payload, null, 2) : ''), [result])

  async function chooseFile(): Promise<void> {
    setStatus('loading')
    setError(null)

    try {
      const nextResult = await window.api.chooseMetadataFile()

      if (nextResult === null) {
        setStatus(result ? 'ready' : 'idle')
        return
      }

      showResult(nextResult)
    } catch (nextError) {
      showError(nextError)
    }
  }

  async function extractFilePath(filePath: string): Promise<void> {
    setStatus('loading')
    setError(null)

    try {
      showResult(await window.api.extractMetadataFile(filePath))
    } catch (nextError) {
      showError(nextError)
    }
  }

  async function extractDroppedFiles(files: FileList): Promise<void> {
    const file = files.item(0)

    if (!file) {
      return
    }

    if (!SUPPORTED_FILE_PATTERN.test(file.name)) {
      showError(new Error('Choose a CSV, TSV, XLSX, or XLSM file.'))
      return
    }

    const filePath = window.api.getPathForFile(file)

    if (!filePath) {
      showError(new Error('This file does not expose a local path. Use Choose file.'))
      return
    }

    await extractFilePath(filePath)
  }

  function showResult(nextResult: MetadataExtractionResult): void {
    setResult(nextResult)
    setActiveSheet(0)
    setActiveTab('overview')
    setStatus('ready')
  }

  function showError(nextError: unknown): void {
    setError(nextError instanceof Error ? nextError.message : String(nextError))
    setStatus('error')
  }

  function handleDragOver(event: DragEvent<HTMLElement>): void {
    event.preventDefault()
    event.dataTransfer.dropEffect = 'copy'
    setIsDragging(true)
  }

  function handleDrop(event: DragEvent<HTMLElement>): void {
    event.preventDefault()
    setIsDragging(false)
    void extractDroppedFiles(event.dataTransfer.files)
  }

  async function copyJson(): Promise<void> {
    if (!jsonText) {
      return
    }

    await navigator.clipboard.writeText(jsonText)
    setCopied(true)
    window.setTimeout(() => setCopied(false), 1500)
  }

  function downloadJson(): void {
    if (!result || !jsonText) {
      return
    }

    const blob = new Blob([jsonText], { type: 'application/json' })
    const url = URL.createObjectURL(blob)
    const anchor = document.createElement('a')

    anchor.href = url
    anchor.download = `${stripExtension(result.file.name)}.metadata.json`
    anchor.click()
    URL.revokeObjectURL(url)
  }

  return (
    <main
      className={`app-shell ${isDragging ? 'is-dragging' : ''}`}
      onDragLeave={() => setIsDragging(false)}
      onDragOver={handleDragOver}
      onDrop={handleDrop}
    >
      <aside className="sidebar" aria-label="Metadata controls">
        <div className="brand">
          <div className="brand-mark" aria-hidden="true">
            <span />
            <span />
            <span />
          </div>
          <div>
            <p className="eyebrow">Metadata Studio</p>
            <h1>Sheet Intelligence</h1>
          </div>
        </div>

        <button className="drop-target" type="button" onClick={chooseFile}>
          <span className="drop-icon" aria-hidden="true" />
          <span className="drop-title">
            {status === 'loading' ? 'Extracting metadata' : 'Upload CSV or Excel'}
          </span>
          <span className="drop-subtitle">
            {result ? result.file.name : 'CSV, TSV, XLSX, and XLSM'}
          </span>
        </button>

        <button className="primary-action" type="button" onClick={chooseFile}>
          <span className="button-icon button-icon-upload" aria-hidden="true" />
          Choose file
        </button>

        {result ? (
          <section className="file-panel" aria-label="Selected file">
            <p className="eyebrow">Current file</p>
            <h2>{result.file.name}</h2>
            <dl className="file-facts">
              <div>
                <dt>Format</dt>
                <dd>{result.kind.toUpperCase()}</dd>
              </div>
              <div>
                <dt>Size</dt>
                <dd>{formatBytes(result.file.sizeBytes)}</dd>
              </div>
              <div>
                <dt>Extracted</dt>
                <dd>{formatDateTime(result.extractedAt)}</dd>
              </div>
            </dl>
          </section>
        ) : null}

        {result && sheets.length > 1 ? (
          <section className="sheet-switcher" aria-label="Workbook sheets">
            <p className="eyebrow">Sheets</p>
            <div className="sheet-list">
              {sheets.map((sheet, index) => (
                <button
                  className={index === safeSheetIndex ? 'is-active' : ''}
                  key={`${sheet.sheetName ?? sheet.tableName ?? 'sheet'}-${index}`}
                  type="button"
                  onClick={() => setActiveSheet(index)}
                >
                  <span>{sheet.sheetName ?? sheet.tableName ?? `Sheet ${index + 1}`}</span>
                  <small>{formatNumber(sheet.dataRowCount ?? 0)} rows</small>
                </button>
              ))}
            </div>
          </section>
        ) : null}
      </aside>

      <section className="workspace" aria-live="polite">
        {status === 'idle' ? (
          <EmptyState onChooseFile={chooseFile} />
        ) : status === 'loading' ? (
          <LoadingState fileName={result?.file.name} />
        ) : status === 'error' ? (
          <ErrorState message={error} onChooseFile={chooseFile} />
        ) : result && activeSheetPayload ? (
          <>
            <header className="workspace-header">
              <div>
                <p className="eyebrow">{result.kind === 'excel' ? 'Workbook' : 'Table'}</p>
                <h2>
                  {activeSheetPayload.sheetName ?? activeSheetPayload.tableName ?? result.file.name}
                </h2>
              </div>
              <div className="toolbar">
                <button className="ghost-action" type="button" onClick={copyJson}>
                  <span className="button-icon button-icon-copy" aria-hidden="true" />
                  {copied ? 'Copied' : 'Copy JSON'}
                </button>
                <button className="ghost-action" type="button" onClick={downloadJson}>
                  <span className="button-icon button-icon-download" aria-hidden="true" />
                  Download
                </button>
              </div>
            </header>

            <nav className="tabs" aria-label="Metadata views">
              {TABS.map((tab) => (
                <button
                  className={activeTab === tab.id ? 'is-active' : ''}
                  key={tab.id}
                  type="button"
                  onClick={() => setActiveTab(tab.id)}
                >
                  {tab.label}
                </button>
              ))}
            </nav>

            <div className="tab-surface">
              {activeTab === 'overview' ? (
                <OverviewPanel
                  result={result}
                  sheet={activeSheetPayload}
                  sheetSummary={activeSheetSummary}
                />
              ) : null}
              {activeTab === 'columns' ? <ColumnsPanel sheet={activeSheetPayload} /> : null}
              {activeTab === 'samples' ? <SamplesPanel sheet={activeSheetPayload} /> : null}
              {activeTab === 'issues' ? <IssuesPanel sheet={activeSheetPayload} /> : null}
              {activeTab === 'json' ? (
                <JsonPanel jsonText={jsonText} onCopy={copyJson} copied={copied} />
              ) : null}
            </div>
          </>
        ) : null}
      </section>
    </main>
  )
}

function EmptyState({ onChooseFile }: { onChooseFile: () => void }): ReactElement {
  return (
    <section className="empty-state">
      <div className="empty-visual" aria-hidden="true">
        <span />
        <span />
        <span />
      </div>
      <p className="eyebrow">Ready</p>
      <h2>Extract spreadsheet metadata into clean JSON.</h2>
      <p>
        Profile headers, inferred types, missing cells, sample rows, and JSON Schema from CSV or
        Excel files.
      </p>
      <button className="primary-action" type="button" onClick={onChooseFile}>
        <span className="button-icon button-icon-upload" aria-hidden="true" />
        Choose file
      </button>
    </section>
  )
}

function LoadingState({ fileName }: { fileName?: string }): ReactElement {
  return (
    <section className="loading-state">
      <div className="loader" aria-hidden="true" />
      <p className="eyebrow">Extracting</p>
      <h2>{fileName ? fileName : 'Reading file metadata'}</h2>
      <p>Scanning rows, profiling columns, collecting issues, and building JSON.</p>
    </section>
  )
}

function ErrorState({
  message,
  onChooseFile
}: {
  message: string | null
  onChooseFile: () => void
}): ReactElement {
  return (
    <section className="error-state">
      <div className="status-symbol" aria-hidden="true" />
      <p className="eyebrow">Extraction stopped</p>
      <h2>{message ?? 'Unable to extract metadata.'}</h2>
      <button className="primary-action" type="button" onClick={onChooseFile}>
        <span className="button-icon button-icon-upload" aria-hidden="true" />
        Choose another file
      </button>
    </section>
  )
}

function OverviewPanel({
  result,
  sheet,
  sheetSummary
}: {
  result: MetadataExtractionResult
  sheet: SheetPayload
  sheetSummary?: MetadataSheetSummary
}): ReactElement {
  const columns = sheet.columns ?? []
  const typeStats = getTypeStats(columns)
  const summary = sheetSummary ?? result.summary.sheetSummaries[0]

  return (
    <section className="overview-grid">
      <div className="metric-card accent-teal">
        <span>Rows</span>
        <strong>{formatNumber(summary?.rows ?? result.summary.rows)}</strong>
      </div>
      <div className="metric-card accent-coral">
        <span>Columns</span>
        <strong>{formatNumber(summary?.columns ?? result.summary.columns)}</strong>
      </div>
      <div className="metric-card accent-gold">
        <span>Completeness</span>
        <strong>{formatPercent(summary?.completeness ?? result.summary.completeness)}</strong>
      </div>
      <div className="metric-card accent-ink">
        <span>Missing cells</span>
        <strong>{formatNumber(summary?.missingCells ?? result.summary.missingCells)}</strong>
      </div>

      <section className="profile-panel">
        <div className="panel-heading">
          <div>
            <p className="eyebrow">Column types</p>
            <h3>Inferred profile</h3>
          </div>
          <span>{formatNumber(columns.length)} fields</span>
        </div>
        <div className="type-bars">
          {typeStats.length > 0 ? (
            typeStats.map((entry, index) => (
              <div className="type-row" key={entry.type}>
                <span>{entry.type}</span>
                <div className="type-track">
                  <span
                    className={`type-fill color-${(index % 5) + 1}`}
                    style={{ '--bar-size': `${entry.percent}%` } as CSSProperties}
                  />
                </div>
                <strong>{entry.count}</strong>
              </div>
            ))
          ) : (
            <p className="muted">No columns were detected.</p>
          )}
        </div>
      </section>

      <section className="profile-panel schema-panel">
        <div className="panel-heading">
          <div>
            <p className="eyebrow">JSON Schema</p>
            <h3>{getSchemaTitle(sheet.dataSchema)}</h3>
          </div>
          <span>{formatNumber(getSchemaPropertyCount(sheet.dataSchema))} properties</span>
        </div>
        <pre>{JSON.stringify(sheet.dataSchema, null, 2)}</pre>
      </section>
    </section>
  )
}

function ColumnsPanel({ sheet }: { sheet: SheetPayload }): ReactElement {
  const columns = sheet.columns ?? []

  return (
    <section className="data-panel">
      <div className="panel-heading">
        <div>
          <p className="eyebrow">Columns</p>
          <h3>{formatNumber(columns.length)} profiled fields</h3>
        </div>
      </div>
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Key</th>
              <th>Header</th>
              <th>Type</th>
              <th>Completeness</th>
              <th>Missing</th>
              <th>Unique</th>
              <th>Hints</th>
              <th>Examples</th>
            </tr>
          </thead>
          <tbody>
            {columns.map((column, index) => (
              <tr key={`${column.key ?? 'column'}-${index}`}>
                <td>
                  <code>{column.key ?? `Column${index + 1}`}</code>
                </td>
                <td>{column.header || 'Blank header'}</td>
                <td>
                  <span className="type-pill">{column.type ?? 'unknown'}</span>
                </td>
                <td>
                  <div className="completeness-cell">
                    <span
                      className="mini-meter"
                      style={
                        {
                          '--bar-size': `${Math.round((column.completeness ?? 0) * 100)}%`
                        } as CSSProperties
                      }
                    />
                    {formatPercent(column.completeness ?? 0)}
                  </div>
                </td>
                <td>{formatNumber(column.missing ?? 0)}</td>
                <td>{column.unique === null ? 'Approx.' : formatNumber(column.unique ?? 0)}</td>
                <td>
                  <ChipList values={column.hints ?? []} emptyLabel="None" />
                </td>
                <td>{formatListPreview(column.examples ?? [])}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  )
}

function SamplesPanel({ sheet }: { sheet: SheetPayload }): ReactElement {
  const rows = sheet.sampleRows ?? []
  const columns = (sheet.columns ?? []).map((column, index) => column.key ?? `Column${index + 1}`)

  return (
    <section className="data-panel">
      <div className="panel-heading">
        <div>
          <p className="eyebrow">Samples</p>
          <h3>{formatNumber(rows.length)} edge rows</h3>
        </div>
      </div>
      <div className="table-wrap sample-table">
        <table>
          <thead>
            <tr>
              <th>Row</th>
              {columns.map((column) => (
                <th key={column}>{column}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rows.map((row, index) => (
              <tr key={`${row.rowNumber ?? 'row'}-${index}`}>
                <td>{row.rowNumber ?? index + 1}</td>
                {columns.map((column) => (
                  <td key={column}>{formatCellValue(row.values?.[column])}</td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  )
}

function IssuesPanel({ sheet }: { sheet: SheetPayload }): ReactElement {
  const groups = Object.entries(sheet.issues ?? {}).map(([label, value]) => ({
    label,
    value,
    count: Array.isArray(value) ? value.length : value ? 1 : 0
  }))
  const activeGroups = groups.filter((group) => group.count > 0)

  if (activeGroups.length === 0) {
    return (
      <section className="quiet-state">
        <p className="eyebrow">Issues</p>
        <h3>No metadata issues were reported for this sheet.</h3>
      </section>
    )
  }

  return (
    <section className="issue-grid">
      {activeGroups.map((group) => (
        <article className="issue-card" key={group.label}>
          <div className="panel-heading">
            <div>
              <p className="eyebrow">{humanizeKey(group.label)}</p>
              <h3>{formatNumber(group.count)} found</h3>
            </div>
          </div>
          <pre>{JSON.stringify(limitIssueValue(group.value), null, 2)}</pre>
        </article>
      ))}
    </section>
  )
}

function JsonPanel({
  jsonText,
  copied,
  onCopy
}: {
  jsonText: string
  copied: boolean
  onCopy: () => void
}): ReactElement {
  return (
    <section className="json-panel">
      <div className="panel-heading">
        <div>
          <p className="eyebrow">Raw payload</p>
          <h3>Script-compatible JSON</h3>
        </div>
        <button className="ghost-action" type="button" onClick={onCopy}>
          <span className="button-icon button-icon-copy" aria-hidden="true" />
          {copied ? 'Copied' : 'Copy JSON'}
        </button>
      </div>
      <pre>{jsonText}</pre>
    </section>
  )
}

function ChipList({ values, emptyLabel }: { values: string[]; emptyLabel: string }): ReactElement {
  if (values.length === 0) {
    return <span className="muted">{emptyLabel}</span>
  }

  return (
    <span className="chips">
      {values.map((value) => (
        <span className="chip" key={value}>
          {value}
        </span>
      ))}
    </span>
  )
}

function getSheetPayloads(payload: unknown): SheetPayload[] {
  if (!payload) {
    return []
  }

  return Array.isArray(payload) ? (payload as SheetPayload[]) : [payload as SheetPayload]
}

function getTypeStats(columns: ColumnPayload[]): Array<{
  type: string
  count: number
  percent: number
}> {
  const counts = columns.reduce<Record<string, number>>((accumulator, column) => {
    const type = column.type ?? 'unknown'

    accumulator[type] = (accumulator[type] ?? 0) + 1
    return accumulator
  }, {})

  return Object.entries(counts)
    .map(([type, count]) => ({
      type,
      count,
      percent: columns.length === 0 ? 0 : Math.max(4, (count / columns.length) * 100)
    }))
    .sort((left, right) => right.count - left.count)
}

function getSchemaTitle(schema: unknown): string {
  if (schema && typeof schema === 'object' && 'title' in schema) {
    return String((schema as { title?: unknown }).title ?? 'Row schema')
  }

  return 'Row schema'
}

function getSchemaPropertyCount(schema: unknown): number {
  if (!schema || typeof schema !== 'object' || !('properties' in schema)) {
    return 0
  }

  const properties = (schema as { properties?: unknown }).properties

  return properties && typeof properties === 'object' ? Object.keys(properties).length : 0
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) {
    return `${bytes} B`
  }

  const units = ['KB', 'MB', 'GB']
  let value = bytes / 1024
  let unitIndex = 0

  while (value >= 1024 && unitIndex < units.length - 1) {
    value /= 1024
    unitIndex += 1
  }

  return `${value.toFixed(value >= 10 ? 1 : 2)} ${units[unitIndex]}`
}

function formatNumber(value: number): string {
  return new Intl.NumberFormat().format(value)
}

function formatPercent(value: number): string {
  return `${Math.round(value * 100)}%`
}

function formatDateTime(value: string): string {
  return new Intl.DateTimeFormat(undefined, {
    month: 'short',
    day: 'numeric',
    hour: 'numeric',
    minute: '2-digit'
  }).format(new Date(value))
}

function formatListPreview(values: unknown[]): string {
  if (values.length === 0) {
    return 'None'
  }

  return values.slice(0, 3).map(formatCellValue).join(', ')
}

function formatCellValue(value: unknown): string {
  if (value === null || value === undefined || value === '') {
    return 'Blank'
  }

  if (typeof value === 'object') {
    return JSON.stringify(value)
  }

  return String(value)
}

function limitIssueValue(value: unknown): unknown {
  if (Array.isArray(value)) {
    return value.slice(0, 25)
  }

  return value
}

function humanizeKey(value: string): string {
  return value
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .replace(/[_-]+/g, ' ')
    .replace(/\b\w/g, (letter) => letter.toUpperCase())
}

function stripExtension(fileName: string): string {
  return fileName.replace(/\.[^.]+$/, '')
}

export default App
