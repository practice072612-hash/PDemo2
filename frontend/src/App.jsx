import { useEffect, useMemo, useState } from 'react'

const API_URL = '/api/convert'

export default function App() {
  const [file, setFile] = useState(null)
  const [loading, setLoading] = useState(false)
  const [preview, setPreview] = useState('')
  const [message, setMessage] = useState('')
  const [error, setError] = useState('')
  const [downloadUrl, setDownloadUrl] = useState('')

  const fileLabel = useMemo(() => {
    if (!file) return 'No file selected'
    return file.name
  }, [file])

  useEffect(() => {
    document.title = 'Deloitte JD Converter'
  }, [])

  async function handleSubmit(event) {
    event.preventDefault()

    if (!file) {
      setError('Choose a PDF or DOCX file first.')
      return
    }

    setLoading(true)
    setError('')
    setMessage('')
    setPreview('')
    setDownloadUrl('')

    try {
      const formData = new FormData()
      formData.append('file', file)

      const response = await fetch(API_URL, {
        method: 'POST',
        body: formData,
      })

      const contentType = response.headers.get('content-type') || ''
      const data = contentType.includes('application/json')
        ? await response.json()
        : { success: false, error: await response.text() }

      if (!response.ok || !data.success) {
        throw new Error(data.error || 'Conversion failed.')
      }

      setPreview(data.preview || '')
      setMessage(data.message || 'JD generated successfully.')
      setDownloadUrl(data.download_url || '/download')
      window.alert(data.message || 'JD generated successfully and saved to your Downloads folder.')
    } catch (err) {
      setError(err.message || 'Something went wrong.')
    } finally {
      setLoading(false)
    }
  }

  function handleCopy() {
    if (!preview) return
    navigator.clipboard.writeText(preview)
    window.alert('Preview copied to clipboard.')
  }

  return (
    <div className="shell">
      <div className="ambient ambient-left" />
      <div className="ambient ambient-right" />

      <main className="app-grid">
        <section className="hero-panel">
          <div className="eyebrow">Deloitte JD Converter</div>
          <h1>Convert client JDs into Deloitte LinkedIn format.</h1>
          <p>
            Upload a client job description and the backend will rewrite it, format the
            final document, and save the DOCX in your Downloads folder.
          </p>

          <div className="stats-row">
            <div className="stat-card">
              <span className="stat-label">Input</span>
              <strong>PDF / DOCX</strong>
            </div>
            <div className="stat-card">
              <span className="stat-label">Output</span>
              <strong>LinkedIn JD + DOCX</strong>
            </div>
          </div>
        </section>

        <section className="workspace-panel">
          <div className="panel-header">
            <div>
              <div className="panel-kicker">Backend connected</div>
              <h2>Upload and convert</h2>
            </div>
            <span className="status-pill">{loading ? 'Working' : 'Ready'}</span>
          </div>

          <form className="upload-form" onSubmit={handleSubmit}>
            <label className="dropzone">
              <input
                type="file"
                accept=".pdf,.docx"
                onChange={(event) => setFile(event.target.files?.[0] || null)}
              />
              <span className="drop-title">Drop JD here or click to browse</span>
              <span className="drop-subtitle">Supported formats: PDF and DOCX</span>
              <span className="file-chip">{fileLabel}</span>
            </label>

            <button className="primary-button" type="submit" disabled={loading}>
              {loading ? 'Converting...' : 'Generate Deloitte JD'}
            </button>
          </form>

          {error ? <div className="feedback feedback-error">{error}</div> : null}
          {message ? <div className="feedback feedback-success">{message}</div> : null}

          {preview ? (
            <div className="result-card">
              <div className="result-header">
                <h3>Generated Output</h3>
                <div className="result-actions">
                  <button type="button" className="ghost-button" onClick={handleCopy}>
                    Copy
                  </button>
                  <a className="ghost-button" href={downloadUrl}>
                    Download DOCX
                  </a>
                </div>
              </div>
              <pre className="preview-box">{preview}</pre>
            </div>
          ) : null}
        </section>
      </main>
    </div>
  )
}
