const express = require('express');
const bodyParser = require('body-parser');
const cors = require('cors');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const app = express();
app.use(cors());
app.use(bodyParser.json());

// Use a safe local path (not OneDrive)
const FILE_PATH = path.join(__dirname, 'feedback.xlsx');

/**
 * Function: Save a feedback entry to Excel
 */
function saveFeedbackToExcel(data) {
  try {
    let workbook, worksheet;

    if (fs.existsSync(FILE_PATH)) {
      console.log('📄 Existing Excel file found. Reading...');
      workbook = XLSX.readFile(FILE_PATH);
      worksheet = workbook.Sheets[workbook.SheetNames[0]];

      // Convert existing data + append new entry
      const existingData = XLSX.utils.sheet_to_json(worksheet);
      existingData.push(data);

      const newSheet = XLSX.utils.json_to_sheet(existingData);
      workbook.Sheets[workbook.SheetNames[0]] = newSheet;
    } else {
      console.log('🆕 Creating new Excel file...');
      workbook = XLSX.utils.book_new();
      worksheet = XLSX.utils.json_to_sheet([data]);
      XLSX.utils.book_append_sheet(workbook, worksheet, 'Feedback');
    }

    XLSX.writeFile(workbook, FILE_PATH);
    console.log(`✅ Feedback saved successfully to ${FILE_PATH}`);
  } catch (error) {
    console.error('❌ Failed to save feedback:', error.message);
  }
}

/**
 * API endpoint: Submit feedback
 */
app.post('/api/feedback', (req, res) => {
  const { name, department, rating, comments } = req.body;

  if (!name || !department || !rating) {
    return res.status(400).json({ message: 'Missing required fields' });
  }

  const feedback = {
    Name: name,
    Department: department,
    Rating: rating,
    Comments: comments || '',
    Date: new Date().toLocaleString(),
  };

  saveFeedbackToExcel(feedback);

  res.json({ message: '✅ Feedback submitted successfully!' });
});

// Start the server
const PORT = 5000;
app.listen(PORT, () =>
  console.log(`🚀 Server running on http://localhost:${PORT}`)
);
