import { ChangeEvent, useEffect, useMemo, useState } from 'react'
import ExcelJS from 'exceljs'
import './App.css'

type TableData = {
  headers: string[]
  rows: string[][]
  sheetName: string
}

type WorkbookVersion = {
  id: string
  name: string
  fileName: string
  savedAt: string
  sheets: TableData[]
  blobName?: string
  blobUrl?: string
}

const STORAGE_KEY = 'excel-demo-workbook-versions'

const formatCell = (value: ExcelJS.CellValue | undefined): string => {
  if (value === undefined || value === null) return ''
  if (value instanceof Date) return value.toLocaleDateString()
  if (typeof value === 'object') {
    if ('text' in value && typeof value.text === 'string') {
      return value.text
    }
    if ('richText' in value && Array.isArray(value.richText)) {
      return value.richText.map((segment) => segment.text).join('')
    }
    if ('result' in value && value.result !== undefined && value.result !== null) {
      return String(value.result)
    }
  }
  return String(value)
}

const buildWorkbookFromSheets = (sheets: TableData[]) => {
  const workbook = new ExcelJS.Workbook()
  sheets.forEach((sheet, index) => {
    const name = sheet.sheetName?.trim() || `Sheet${index + 1}`
    const worksheet = workbook.addWorksheet(name)
    if (sheet.headers.length > 0) {
      worksheet.addRow(sheet.headers)
    }
    sheet.rows.forEach((row) => {
      worksheet.addRow(row)
    })
  })
  return workbook
}

function App() {
  const [sheets, setSheets] = useState<TableData[]>([])
  const [activeSheetIndex, setActiveSheetIndex] = useState(0)
  const [fileName, setFileName] = useState('')
  const [loading, setLoading] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [versions, setVersions] = useState<WorkbookVersion[]>([])
  const [selectedVersionId, setSelectedVersionId] = useState('')
  const [versionName, setVersionName] = useState('')
  const [currentBlob, setCurrentBlob] = useState<{ blobName: string; url: string } | null>(null)

  useEffect(() => {
    try {
      const raw = localStorage.getItem(STORAGE_KEY)
      if (!raw) return
      const parsed = JSON.parse(raw) as WorkbookVersion[]
      if (Array.isArray(parsed)) {
        setVersions(parsed)
      }
    } catch {
      // ignore corrupted storage
    }
  }, [])

  const persistVersions = (next: WorkbookVersion[]) => {
    setVersions(next)
    localStorage.setItem(STORAGE_KEY, JSON.stringify(next))
  }

  const reset = () => {
    setSheets([])
    setActiveSheetIndex(0)
    setFileName('')
    setError(null)
    setSelectedVersionId('')
    setCurrentBlob(null)
  }

  const handleFileChange = async (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    event.target.value = ''
    if (!file) return

    setLoading(true)
    setError(null)

    try {
      // First upload original file to backend so it can be stored in Azure Blob
      const formData = new FormData()
      formData.append('file', file)

      const uploadResponse = await fetch('/api/upload', {
        method: 'POST',
        body: formData,
      })

      if (!uploadResponse.ok) {
        throw new Error('Failed to upload file to storage.')
      }

      const uploadResult: { blobName: string; url: string } = await uploadResponse.json()
      setCurrentBlob({ blobName: uploadResult.blobName, url: uploadResult.url })

      const arrayBuffer = await file.arrayBuffer()
      const workbook = new ExcelJS.Workbook()
      await workbook.xlsx.load(arrayBuffer)

      if (workbook.worksheets.length === 0) {
        throw new Error('No worksheet found in this workbook.')
      }

      const parsedSheets: TableData[] = workbook.worksheets.map((worksheet) => {
        let maxColumns = 0
        worksheet.eachRow({ includeEmpty: true }, (row) => {
          maxColumns = Math.max(maxColumns, row.cellCount)
        })

        const rows: string[][] = []
        worksheet.eachRow({ includeEmpty: true }, (row) => {
          const values: string[] = []
          for (let col = 1; col <= maxColumns; col += 1) {
            values.push(formatCell(row.getCell(col).value))
          }
          rows.push(values)
        })

        const headers = rows[0] ?? []
        const body = rows.slice(1)

        return {
          headers,
          rows: body,
          sheetName: worksheet.name,
        }
      })

      setSheets(parsedSheets)
      setActiveSheetIndex(0)
      setFileName(file.name)
      setSelectedVersionId('')
      setVersionName('')
      // Keep currentBlob so versions can reference the stored file
    } catch (err) {
      reset()
      setError(err instanceof Error ? err.message : 'Unable to read this workbook.')
    } finally {
      setLoading(false)
    }
  }

  const activeSheet = sheets[activeSheetIndex] ?? null

  const tableSummary = useMemo(() => {
    if (!activeSheet) return null
    const rows = activeSheet.rows.length
    const cols = activeSheet.headers.length || (activeSheet.rows[0]?.length ?? 0)
    return `${rows} row${rows === 1 ? '' : 's'} • ${cols} column${cols === 1 ? '' : 's'}`
  }, [activeSheet])

  const cloneSheets = () =>
    sheets.map((sheet) => ({
      sheetName: sheet.sheetName,
      headers: [...sheet.headers],
      rows: sheet.rows.map((row) => [...row]),
    }))

  const getId = () => {
    if (typeof crypto !== 'undefined' && 'randomUUID' in crypto) {
      return crypto.randomUUID()
    }
    return `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`
  }

  const handleSaveVersion = async () => {
    if (!activeSheet || sheets.length === 0) return
    const name = versionName.trim() || `Version ${versions.length + 1}`

    // Build a fresh Excel workbook from the current sheet data
    const workbook = buildWorkbookFromSheets(cloneSheets())
    const buffer = await workbook.xlsx.writeBuffer()

    const timestamp = new Date().toISOString().replace(/[:.]/g, '-')
    const safeName = name.replace(/[^a-zA-Z0-9_.-]/g, '_') || 'version'
    const versionFileName = `${timestamp}-${safeName}.xlsx`

    const formData = new FormData()
    formData.append(
      'file',
      new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      versionFileName,
    )

    let versionBlobName: string | undefined
    let versionBlobUrl: string | undefined

    try {
      const response = await fetch('/api/upload', {
        method: 'POST',
        body: formData,
      })
      if (!response.ok) {
        throw new Error('Failed to upload version file.')
      }
      const uploaded: { blobName: string; url: string } = await response.json()
      versionBlobName = uploaded.blobName
      versionBlobUrl = uploaded.url
    } catch (err) {
      // If upload fails, we still keep the local JSON version, but without blob info
      // eslint-disable-next-line no-console
      console.error('Failed to upload version workbook', err)
    }

    const snapshot: WorkbookVersion = {
      id: getId(),
      name,
      fileName: fileName || 'Uploaded workbook',
      savedAt: new Date().toISOString(),
      sheets: cloneSheets(),
      blobName: versionBlobName ?? currentBlob?.blobName,
      blobUrl: versionBlobUrl ?? currentBlob?.url,
    }
    const next = [snapshot, ...versions]
    persistVersions(next)
    setSelectedVersionId(snapshot.id)
    setVersionName('')
  }

  const handleSelectVersion = (event: ChangeEvent<HTMLSelectElement>) => {
    const id = event.target.value
    setSelectedVersionId(id)
    if (!id) return
    const version = versions.find((entry) => entry.id === id)
    if (!version) return
    setSheets(version.sheets.map((sheet) => ({
      sheetName: sheet.sheetName,
      headers: [...sheet.headers],
      rows: sheet.rows.map((row) => [...row]),
    })))
    setActiveSheetIndex(0)
    setFileName(version.fileName)
    setError(null)
    setVersionName('')
  }

  const updateSheet = (updater: (sheet: TableData) => TableData) => {
    setSheets((prev) =>
      prev.map((sheet, index) => {
        if (index !== activeSheetIndex) return sheet
        const next = updater(sheet)
        return next
      }),
    )
  }

  const handleHeaderChange = (colIndex: number, value: string) => {
    updateSheet((sheet) => {
      const headers = sheet.headers.map((cell, idx) => (idx === colIndex ? value : cell))
      return {
        ...sheet,
        headers,
      }
    })
  }

  const handleCellChange = (rowIndex: number, colIndex: number, value: string) => {
    updateSheet((sheet) => {
      const rows = sheet.rows.map((row, rIdx) =>
        rIdx === rowIndex
          ? row.map((cell, cIdx) => (cIdx === colIndex ? value : cell))
          : row,
      )
      return {
        ...sheet,
        rows,
      }
    })
  }

  return (
    <main className="app">
      <header className="hero">
        <div>
          <h1>Excel preview</h1>
          <p>Upload a workbook to render the first worksheet right in your browser.</p>
        </div>
        <label className="file-input">
          <span>{loading ? 'Reading workbook…' : 'Choose an Excel file'}</span>
          <input
            type="file"
            accept=".xlsx,.xlsm"
            onChange={handleFileChange}
            disabled={loading}
          />
        </label>
      </header>

      <section className="status">
        {error && <span className="status-chip error">{error}</span>}
        {!error && loading && <span className="status-chip info">Processing file…</span>}
        {!error && !loading && activeSheet && (
          <span className="status-chip success">
            Loaded {fileName} • Sheet “{activeSheet.sheetName}” • {tableSummary}
          </span>
        )}
        {!error && !loading && !activeSheet && (
          <span className="status-chip muted">
            Supported formats: .xlsx, .xlsm • Data is processed entirely in your browser.
          </span>
        )}
      </section>

      <section className="version-panel">
        <div className="version-actions">
          <input
            type="text"
            placeholder="Name this version"
            value={versionName}
            onChange={(event) => setVersionName(event.target.value)}
            disabled={!activeSheet || loading}
          />
          <button
            type="button"
            className="version-save"
            onClick={handleSaveVersion}
            disabled={!activeSheet || loading}
          >
            Save version
          </button>
        </div>
        <div className="version-select">
          <label htmlFor="version-picker">Load saved version</label>
          <select
            id="version-picker"
            value={selectedVersionId}
            onChange={handleSelectVersion}
            disabled={versions.length === 0 || loading}
          >
            <option value="">Choose…</option>
            {versions.map((version) => (
              <option key={version.id} value={version.id}>
                {version.name} • {new Date(version.savedAt).toLocaleString()}
              </option>
            ))}
          </select>
        </div>
      </section>

      {sheets.length > 1 && (
        <nav className="sheet-tabs">
          {sheets.map((sheet, index) => (
            <button
              key={sheet.sheetName}
              className={`sheet-tab${index === activeSheetIndex ? ' active' : ''}`}
              type="button"
              onClick={() => setActiveSheetIndex(index)}
            >
              {sheet.sheetName}
            </button>
          ))}
        </nav>
      )}

      {activeSheet && (
        <section className="table-wrapper">
          <table>
            <thead>
              <tr>
                {activeSheet.headers.map((cell, index) => (
                  <th key={`header-${index}`}>
                    <input
                      className="cell-input header"
                      value={cell}
                      placeholder={`Column ${index + 1}`}
                      onChange={(event) => handleHeaderChange(index, event.target.value)}
                    />
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {activeSheet.rows.map((row, rowIndex) => (
                <tr key={`row-${rowIndex}`}>
                  {row.map((cell, cellIndex) => (
                    <td key={`cell-${rowIndex}-${cellIndex}`}>
                      <input
                        className="cell-input"
                        value={cell}
                        onChange={(event) =>
                          handleCellChange(rowIndex, cellIndex, event.target.value)
                        }
                      />
                    </td>
                  ))}
                </tr>
              ))}
              {activeSheet.rows.length === 0 && (
                <tr>
                  <td colSpan={activeSheet.headers.length || 1} className="empty-state">
                    The sheet is empty.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </section>
      )}
    </main>
  )
}

export default App
