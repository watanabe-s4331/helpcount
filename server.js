const express = require('express');
const fs = require('fs');
const path = require('path');
const cors = require('cors');
const bodyParser = require('body-parser');
const Excel = require('exceljs');

const app = express();
const PORT = process.env.PORT || 8080;
const DATA_DIR = path.join(__dirname, 'data');
const FILE_PATH = path.join(DATA_DIR, 'survey.xlsx');
const SHEET_NAME = 'responses';

const labels = [
  "1. 有休休暇","2. 家族変更","3. 交通費変更","4. 口座変更",
  "5. 証明書","6. 労災","7. 再入社","8. 社会保険",
  "9. アルバイト","10. JOBPAY","11. 健康診断","12. 確定拠出年金",
  "13. 勤怠関連","14. 休職関連","15. 発注関連","16. 申請関連",
  "17. その他"
];

app.use(cors());
app.use(bodyParser.json({ limit: '1mb' }));

async function ensureWorkbook() {
  if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
  const workbook = new Excel.Workbook();

  if (fs.existsSync(FILE_PATH)) {
    await workbook.xlsx.readFile(FILE_PATH);
  }

  let sheet = workbook.getWorksheet(SHEET_NAME);

  if (!sheet) {
  	sheet = workbook.addWorksheet(SHEET_NAME);
  	sheet.addRow(['timestamp', ...labels, 'その他の詳細']);
  }


  return { workbook, sheet };
}

app.post('/submit', async (req, res) => {
  try {
    const data = req.body || {};
    const { workbook, sheet } = await ensureWorkbook();

    // 1行分のデータを配列で作る
    const row = [ new Date().toISOString() ];
	for (let i = 1; i <= 17; i++) {
  		row.push(data[`q${i}`] ?? 0);
	}
	row.push(data.otherDetail || "");
	sheet.addRow(row);


    await workbook.xlsx.writeFile(FILE_PATH);
    res.json({ ok: true });
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: 'failed to save' });
  }
});

app.get('/summary', async (req, res) => {
  try {
    const { workbook, sheet } = await ensureWorkbook();

    // データ行（2行目以降）
    const rows = sheet.getRows(2, sheet.rowCount - 1);
    if (!rows || rows.length === 0) return res.json({ total: 0 });

    const counts = {};
    labels.forEach(l => counts[l] = 0);

    rows.forEach(r => {
      // timestamp = 1列目
      // q1〜q17 = 2列目〜18列目
      for (let i = 0; i < labels.length; i++) {
        const val = r.getCell(i + 2).value;
        counts[labels[i]] += (typeof val === 'number' ? val : 0);
      }
      // その他の詳細 = 19列目（集計しない）
    });

    res.json({ total: rows.length, counts });
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: 'failed to summarize' });
  }
});

app.listen(PORT, () => console.log(`Server running at http://localhost:${PORT}`));

// Excelファイルをダウンロード
app.get('/download', (req, res) => {
  const filePath = path.resolve(FILE_PATH);
  console.log("Sending file:", filePath);

  if (!fs.existsSync(filePath)) {
    return res.status(404).send('survey.xlsx not found');
  }

  res.setHeader('Content-Disposition', 'attachment; filename="survey.xlsx"');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.sendFile(filePath, (err) => {
    if (err) {
      console.error("SendFile error:", err);
      res.status(500).send('Failed to send file');
    } else {
      console.log("File sent successfully!");
    }
  });
});
