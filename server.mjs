import express from 'express'
import cors from 'cors'
import multer from 'multer'
import { BlobServiceClient } from '@azure/storage-blob'

const app = express()
const port = process.env.PORT || 3001

app.use(cors())

const upload = multer({ storage: multer.memoryStorage() })

const connectionString = process.env.AZURE_STORAGE_CONNECTION_STRING
const containerName = process.env.AZURE_STORAGE_CONTAINER || 'excel'

if (!connectionString) {
  // eslint-disable-next-line no-console
  console.warn(
    'AZURE_STORAGE_CONNECTION_STRING is not set. Upload API will fail until it is configured.',
  )
}

const getBlobServiceClient = () => {
  if (!connectionString) {
    throw new Error('AZURE_STORAGE_CONNECTION_STRING is not configured on the server.')
  }
  return BlobServiceClient.fromConnectionString(connectionString)
}

app.post('/api/upload', upload.single('file'), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: 'No file uploaded.' })
    }

    const blobServiceClient = getBlobServiceClient()
    const containerClient = blobServiceClient.getContainerClient(containerName)
    await containerClient.createIfNotExists()

    const timestamp = new Date().toISOString().replace(/[:.]/g, '-')
    const safeName = req.file.originalname.replace(/[^a-zA-Z0-9_.-]/g, '_')
    const blobName = `${timestamp}-${safeName}`

    const blockBlobClient = containerClient.getBlockBlobClient(blobName)

    await blockBlobClient.uploadData(req.file.buffer, {
      blobHTTPHeaders: { blobContentType: req.file.mimetype },
    })

    return res.json({
      blobName,
      url: blockBlobClient.url,
      contentType: req.file.mimetype,
      size: req.file.size,
    })
  } catch (error) {
    // eslint-disable-next-line no-console
    console.error('Upload failed', error)
    return res.status(500).json({ error: 'Failed to upload file.' })
  }
})

app.listen(port, () => {
  // eslint-disable-next-line no-console
  console.log(`Upload API listening on http://localhost:${port}`)
})


