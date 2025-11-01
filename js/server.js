const express = require('express');
const ExcelJS = require('exceljs');
const bodyParser = require('body-parser');

const app = express();
const PORT = 3000;

// Middleware to parse JSON
app.use(bodyParser.json());

// In-memory storage for visitor data (replace with a database like MongoDB for production)
let visitorData = [];

// Endpoint to receive visitor data (POST from client)
app.post('/collect-data', (req, res) => {
  const data = req.body; // Expect JSON like { userAgent: '...', ip: '...', ... }
  visitorData.push(data);
  console.log('Data collected:', data);
  res.status(200).send('Data received');
});

// Endpoint to export data to Excel (GET to download file)
app.get('/export-excel', async (req, res) => {
  if (visitorData.length === 0) {
    return res.status(400).send('No data to export');
  }

  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Visitor Data');

  // Add headers
  worksheet.columns = [
    { header: 'User Agent', key: 'userAgent' },
    { header: 'Language', key: 'language' },
    { header: 'Platform', key: 'platform' },
    { header: 'Cookies Enabled', key: 'cookieEnabled' },
    { header: 'Screen Width', key: 'screenWidth' },
    { header: 'Screen Height', key: 'screenHeight' },
    { header: 'Timezone', key: 'timezone' },
    { header: 'Timestamp', key: 'timestamp' },
    { header: 'IP', key: 'ip' },
    { header: 'Latitude', key: 'latitude' },
    { header: 'Longitude', key: 'longitude' }
  ];

  // Add rows
  visitorData.forEach(data => worksheet.addRow(data));

  // Set response headers for file download
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', 'attachment; filename=visitor_data.xlsx');

  // Write to response
  await workbook.xlsx.write(res);
  res.end();
});

// Start server
app.listen(PORT, () => {
  console.log(`Server running on http://localhost:${PORT}`);
});
