import 'dotenv/config';
import express from 'express';
import ExcelJS from 'exceljs';
import SftpClient from 'ssh2-sftp-client';

const app = express();
app.use(express.json());

// 1. Build the Excel file in memory (no local temp file created)
async function createAniExcelBuffer(ani, notes) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('ANI Data');

  worksheet.columns = [
    { header: 'ANI (Caller ID)', key: 'ani', width: 20 },
    { header: 'Notes', key: 'notes', width: 35 },
    { header: 'Timestamp', key: 'timestamp', width: 25 }
  ];

  worksheet.addRow({
    ani,
    notes: notes || 'Automated ANI Export',
    timestamp: new Date().toISOString()
  });

  return await workbook.xlsx.writeBuffer();
}

// 2. Connect to SFTP and upload the buffer
async function uploadBufferToSftp(buffer, remoteFilename) {
  const sftp = new SftpClient();
  const remoteDir = process.env.SFTP_REMOTE_DIR || '/';
  const remotePath = remoteDir === '/' 
    ? `/${remoteFilename}` 
    : `${remoteDir.replace(/\/$/, '')}/${remoteFilename}`;

  try {
    await sftp.connect({
      host: process.env.SFTP_HOST,
      port: Number(process.env.SFTP_PORT) || 22,
      username: process.env.SFTP_USER,
      password: process.env.SFTP_PASS,
      readyTimeout: 10000
    });

    await sftp.put(Buffer.from(buffer), remotePath);
    return remotePath;
  } finally {
    await sftp.end();
  }
}

// 3. POST Endpoint
app.post('/send-ani', async (req, res) => {
  const { ani, notes } = req.body;

  if (!ani) {
    return res.status(400).json({ error: '"ani" is required in the request body.' });
  }

  try {
    const excelBuffer = await createAniExcelBuffer(ani, notes);
    const cleanAni = String(ani).replace(/[^a-zA-Z0-9]/g, '');
    const filename = `ANI_${cleanAni}_${Date.now()}.xlsx`;

    const uploadedPath = await uploadBufferToSftp(excelBuffer, filename);

    res.json({
      status: 'success',
      message: 'Excel file uploaded to SFTP successfully',
      remotePath: uploadedPath
    });
  } catch (error) {
    console.error('SFTP Upload Error:', error);
    res.status(500).json({ status: 'error', message: error.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Server running locally at http://localhost:${PORT}`);
});
