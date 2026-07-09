const express = require('express');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  ImageRun, AlignmentType, WidthType, BorderStyle, ShadingType,
  VerticalAlign, TabStopType, TabStopPosition, HeadingLevel,
  PageOrientation
} = require('docx');

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

app.use(express.static(path.join(__dirname)));
app.use(express.json());

// Border helpers
const thinBorder = { style: BorderStyle.SINGLE, size: 4, color: '000000' };
const borders = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

// Page content width: A4 = 11906 DXA, margins 720 each side => 11906 - 1440 = 10466
const PAGE_W = 10466;

function cell(children, opts = {}) {
  return new TableCell({
    borders: opts.borders || borders,
    width: opts.width ? { size: opts.width, type: WidthType.DXA } : undefined,
    verticalAlign: opts.vAlign || VerticalAlign.CENTER,
    shading: opts.shading,
    rowSpan: opts.rowSpan,
    columnSpan: opts.colSpan,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children,
  });
}

function para(text, opts = {}) {
  return new Paragraph({
    alignment: opts.align || AlignmentType.LEFT,
    spacing: { before: opts.spaceBefore || 0, after: opts.spaceAfter || 0 },
    children: [new TextRun({
      text: text || '',
      bold: opts.bold || false,
      size: opts.size || 20,
      font: opts.font || 'MS Mincho',
    })],
  });
}

function labelCell(text, width) {
  return cell([para(text, { size: 18 })], { width, shading: { fill: 'F2F2F2', type: ShadingType.CLEAR } });
}

function labelCellCenter(text, width) {
  return cell([para(text, { size: 18, align: AlignmentType.CENTER })], { width, shading: { fill: 'F2F2F2', type: ShadingType.CLEAR } });
}

function valueCell(text, width, bold) {
  return cell([para(text, { size: bold ? 24 : 20, bold: bold || false })], { width });
}

app.post('/generate', upload.single('photo'), async (req, res) => {
  try {
    const d = req.body;
    const today = new Date();
    const dateStr = `${today.getFullYear()}年${today.getMonth() + 1}月${today.getDate()}日現在`;

    // Calculate age
    const birthYear = parseInt(d.birthYear) || 0;
    const birthMonth = parseInt(d.birthMonth) || 0;
    const birthDay = parseInt(d.birthDay) || 0;
    let age = today.getFullYear() - birthYear;
    if (today.getMonth() + 1 < birthMonth || (today.getMonth() + 1 === birthMonth && today.getDate() < birthDay)) age--;
    const birthStr = birthYear ? `${birthYear}年${birthMonth}月${birthDay}日生　（満${age}歳）` : '';

    // Photo
    let photoRun = null;
    if (req.file) {
      const ext = req.file.mimetype.includes('png') ? 'png' : 'jpg';
      photoRun = new ImageRun({
        type: ext,
        data: req.file.buffer,
        transformation: { width: 90, height: 120 },
        altText: { title: 'Photo', description: 'Photo', name: 'Photo' },
      });
    }

    // Photo cell (rowSpan 3 for name/furigana/birth rows)
    const photoCell = new TableCell({
      borders,
      width: { size: 1400, type: WidthType.DXA },
      rowSpan: 3,
      verticalAlign: VerticalAlign.CENTER,
      margins: { top: 60, bottom: 60, left: 100, right: 100 },
      children: [new Paragraph({
        alignment: AlignmentType.CENTER,
        children: photoRun ? [photoRun] : [new TextRun({ text: '写真貼付', size: 18, font: 'MS Mincho' })],
      })],
    });

    // Gender/birth cell (rowSpan for birth row)
    const genderLabel = cell([para('性別', { size: 16, align: AlignmentType.CENTER })],
      { width: 700, shading: { fill: 'F2F2F2', type: ShadingType.CLEAR }, rowSpan: 1 });
    const genderValue = cell([para(d.gender || '男', { size: 20, bold: true, align: AlignmentType.CENTER })],
      { width: 700 });

    // Education rows
    const eduRows = [];
    const eduEntries = parseEntries(d, 'edu');
    if (eduEntries.length === 0) eduEntries.push({ year: '', month: '', desc: '' });

    // Header row for edu/work
    eduRows.push(new TableRow({
      children: [
        cell([para('年', { size: 18, align: AlignmentType.CENTER })],
          { width: 900, shading: { fill: 'F2F2F2', type: ShadingType.CLEAR } }),
        cell([para('月', { size: 18, align: AlignmentType.CENTER })],
          { width: 700, shading: { fill: 'F2F2F2', type: ShadingType.CLEAR } }),
        cell([para('学　歴　・　職　歴', { size: 18, align: AlignmentType.CENTER })],
          { width: PAGE_W - 1600 }),
      ]
    }));
    // 学歴 subheader
    eduRows.push(new TableRow({
      children: [
        cell([para('', { size: 18 })], { width: 900 }),
        cell([para('', { size: 18 })], { width: 700 }),
        cell([para('学　歴', { size: 20, bold: true, align: AlignmentType.CENTER })],
          { width: PAGE_W - 1600 }),
      ]
    }));
    eduEntries.forEach(e => {
      eduRows.push(new TableRow({
        children: [
          cell([para(e.year, { align: AlignmentType.CENTER })], { width: 900 }),
          cell([para(e.month, { align: AlignmentType.CENTER })], { width: 700 }),
          cell([para(e.desc)], { width: PAGE_W - 1600 }),
        ]
      }));
    });

    // Work history rows
    const workEntries = parseEntries(d, 'work');
    if (workEntries.length > 0) {
      eduRows.push(new TableRow({
        children: [
          cell([para('', { size: 18 })], { width: 900 }),
          cell([para('', { size: 18 })], { width: 700 }),
          cell([para('職　歴', { size: 20, bold: true, align: AlignmentType.CENTER })],
            { width: PAGE_W - 1600 }),
        ]
      }));
      workEntries.forEach(e => {
        eduRows.push(new TableRow({
          children: [
            cell([para(e.year, { align: AlignmentType.CENTER })], { width: 900 }),
            cell([para(e.month, { align: AlignmentType.CENTER })], { width: 700 }),
            cell([para(e.desc)], { width: PAGE_W - 1600 }),
          ]
        }));
      });
    }

    // Add empty rows to pad
    for (let i = eduRows.length; i < 10; i++) {
      eduRows.push(new TableRow({
        height: { value: 400, rule: 'atLeast' },
        children: [
          cell([para('')], { width: 900 }),
          cell([para('')], { width: 700 }),
          cell([para('')], { width: PAGE_W - 1600 }),
        ]
      }));
    }

    // License rows
    const licEntries = parseEntries(d, 'lic');
    if (licEntries.length === 0) licEntries.push({ year: '', month: '', desc: '' });
    const licRows = [
      new TableRow({
        children: [
          labelCellCenter('年', 900),
          labelCellCenter('月', 700),
          cell([para('免　許　・　資　格', { size: 18, align: AlignmentType.CENTER })],
            { width: PAGE_W - 1600, shading: { fill: 'F2F2F2', type: ShadingType.CLEAR } }),
        ]
      })
    ];
    licEntries.forEach(e => {
      licRows.push(new TableRow({
        children: [
          cell([para(e.year, { align: AlignmentType.CENTER })], { width: 900 }),
          cell([para(e.month, { align: AlignmentType.CENTER })], { width: 700 }),
          cell([para(e.desc)], { width: PAGE_W - 1600 }),
        ]
      }));
    });
    for (let i = licRows.length; i < 7; i++) {
      licRows.push(new TableRow({
        height: { value: 400, rule: 'atLeast' },
        children: [
          cell([para('')], { width: 900 }),
          cell([para('')], { width: 700 }),
          cell([para('')], { width: PAGE_W - 1600 }),
        ]
      }));
    }
    // 以上
    licRows.push(new TableRow({
      children: [
        cell([para('')], { width: 900 }),
        cell([para('')], { width: 700 }),
        cell([para('以　上', { size: 18, align: AlignmentType.RIGHT })],
          { width: PAGE_W - 1600 }),
      ]
    }));

    // PR text paragraphs
    const prText = d.pr || '';
    const prParagraphs = prText.split('\n').map(line =>
      new Paragraph({ children: [new TextRun({ text: line, size: 20, font: 'MS Mincho' })], spacing: { before: 0, after: 80 } })
    );

    // Personal wish text
    const wishText = d.wish || '';
    const wishParagraphs = wishText.split('\n').map(line =>
      new Paragraph({ children: [new TextRun({ text: line, size: 20, font: 'MS Mincho' })], spacing: { before: 0, after: 80 } })
    );

    const doc = new Document({
      styles: {
        default: {
          document: { run: { font: 'MS Mincho', size: 20 } }
        }
      },
      sections: [{
        properties: {
          page: {
            size: { width: 16838, height: 11906 }, // A4 landscape
            margin: { top: 720, right: 720, bottom: 720, left: 720 },
          }
        },
        children: [
          // Title row: 履歴書 + date
          new Paragraph({
            children: [
              new TextRun({ text: '履　歴　書', bold: true, size: 48, font: 'MS Mincho' }),
              new TextRun({ text: '\t' + dateStr, size: 20, font: 'MS Mincho' }),
            ],
            tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
            spacing: { before: 0, after: 200 },
          }),

          // Personal info table
          new Table({
            width: { size: PAGE_W, type: WidthType.DXA },
            columnWidths: [1200, PAGE_W - 1200 - 1400, 700, 700, 1400],
            rows: [
              // Row 1: ふりがな + name furigana + photo (rowspan 3)
              new TableRow({
                children: [
                  labelCell('ふりがな', 1200),
                  new TableCell({
                    borders,
                    width: { size: PAGE_W - 1200 - 1400 - 700 - 700, type: WidthType.DXA },
                    columnSpan: 3,
                    margins: { top: 60, bottom: 60, left: 100, right: 100 },
                    children: [para(d.furiganaName || '', { size: 18 })],
                  }),
                  photoCell,
                ]
              }),
              // Row 2: 氏名
              new TableRow({
                height: { value: 600, rule: 'atLeast' },
                children: [
                  labelCell('氏　名', 1200),
                  new TableCell({
                    borders,
                    width: { size: PAGE_W - 1200 - 1400 - 700 - 700, type: WidthType.DXA },
                    columnSpan: 3,
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 60, bottom: 60, left: 100, right: 100 },
                    children: [para(d.name || '', { size: 28, bold: true })],
                  }),
                ]
              }),
              // Row 3: 生年月日 + 性別
              new TableRow({
                height: { value: 600, rule: 'atLeast' },
                children: [
                  labelCell('生年月日', 1200),
                  valueCell(birthStr, PAGE_W - 1200 - 1400 - 700 - 700, false),
                  labelCellCenter('性別', 700),
                  cell([para(d.gender || '男', { bold: true, align: AlignmentType.CENTER })], { width: 700 }),
                ]
              }),
              // Row 4: ふりがな (address)
              new TableRow({
                children: [
                  labelCell('ふりがな', 1200),
                  new TableCell({
                    borders,
                    width: { size: PAGE_W - 1200 - 1400, type: WidthType.DXA },
                    columnSpan: 3,
                    margins: { top: 60, bottom: 60, left: 100, right: 100 },
                    children: [para(d.furiganaAddr || '', { size: 18 })],
                  }),
                  // No photo cell (already spanned)
                ]
              }),
              // Row 5: 現住所 + 電話
              new TableRow({
                height: { value: 900, rule: 'atLeast' },
                children: [
                  labelCell('現住所', 1200),
                  new TableCell({
                    borders,
                    width: { size: PAGE_W - 1200 - 1400 - 1800, type: WidthType.DXA },
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 60, bottom: 60, left: 100, right: 100 },
                    children: [
                      para(d.postalCode ? `〒${d.postalCode}` : '', { size: 18 }),
                      para(d.address || '', { size: 20 }),
                    ],
                  }),
                  new TableCell({
                    borders,
                    width: { size: 1800, type: WidthType.DXA },
                    columnSpan: 3,
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 60, bottom: 60, left: 100, right: 100 },
                    children: [
                      para('電話', { size: 16 }),
                      para(d.phone || '', { size: 20 }),
                    ],
                  }),
                ]
              }),
              // Row 6: E-mail
              new TableRow({
                children: [
                  labelCell('E-mail', 1200),
                  new TableCell({
                    borders,
                    columnSpan: 4,
                    width: { size: PAGE_W - 1200, type: WidthType.DXA },
                    margins: { top: 60, bottom: 60, left: 100, right: 100 },
                    children: [para(d.email || '', { size: 20 })],
                  }),
                ]
              }),
              // Row 7: ふりがな (contact)
              new TableRow({
                children: [
                  labelCell('ふりがな', 1200),
                  new TableCell({
                    borders,
                    columnSpan: 4,
                    width: { size: PAGE_W - 1200, type: WidthType.DXA },
                    margins: { top: 60, bottom: 60, left: 100, right: 100 },
                    children: [para(d.furiganaContact || '', { size: 18 })],
                  }),
                ]
              }),
              // Row 8: 連絡先 + 電話
              new TableRow({
                height: { value: 600, rule: 'atLeast' },
                children: [
                  labelCell('連絡先', 1200),
                  new TableCell({
                    borders,
                    width: { size: PAGE_W - 1200 - 1800, type: WidthType.DXA },
                    columnSpan: 2,
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 60, bottom: 60, left: 100, right: 100 },
                    children: [para(d.contactAddr || '同上（現住所に同じ）', { size: 20 })],
                  }),
                  new TableCell({
                    borders,
                    width: { size: 1800, type: WidthType.DXA },
                    columnSpan: 2,
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 60, bottom: 60, left: 100, right: 100 },
                    children: [
                      para('電話', { size: 16 }),
                      para(d.contactPhone || '同上', { size: 20 }),
                    ],
                  }),
                ]
              }),
            ]
          }),

          new Paragraph({ children: [new TextRun('')], spacing: { before: 100, after: 0 } }),

          // Education / Work table
          new Table({
            width: { size: PAGE_W, type: WidthType.DXA },
            columnWidths: [900, 700, PAGE_W - 1600],
            rows: eduRows,
          }),

          new Paragraph({ children: [new TextRun('')], spacing: { before: 100, after: 0 } }),

          // License table
          new Table({
            width: { size: PAGE_W, type: WidthType.DXA },
            columnWidths: [900, 700, PAGE_W - 1600],
            rows: licRows,
          }),

          new Paragraph({ children: [new TextRun('')], spacing: { before: 100, after: 0 } }),

          // PR box
          new Table({
            width: { size: PAGE_W, type: WidthType.DXA },
            columnWidths: [PAGE_W],
            rows: [
              new TableRow({
                children: [cell(
                  [para('志望の動機、自己PR、趣味・特技など', { size: 16 }), ...prParagraphs],
                  { width: PAGE_W }
                )]
              })
            ]
          }),

          new Paragraph({ children: [new TextRun('')], spacing: { before: 100, after: 0 } }),

          // Wish box
          new Table({
            width: { size: PAGE_W, type: WidthType.DXA },
            columnWidths: [PAGE_W],
            rows: [
              new TableRow({
                children: [cell(
                  [para('本人希望記入欄（特に給料・職種・勤務時間・勤務地・その他についての希望などがあれば記入）', { size: 16 }), ...wishParagraphs],
                  { width: PAGE_W }
                )]
              })
            ]
          }),

          new Paragraph({ children: [new TextRun('')], spacing: { before: 100, after: 0 } }),

          // Commute / family table
          new Table({
            width: { size: PAGE_W, type: WidthType.DXA },
            columnWidths: [2000, 2800, 2400, 3266],
            rows: [
              new TableRow({
                children: [
                  labelCell('通勤時間', 2000),
                  labelCell('扶養家族数（配偶者を除く）', 2800),
                  labelCell('配偶者', 2400),
                  labelCell('配偶者の扶養義務', 3266),
                ]
              }),
              new TableRow({
                height: { value: 500, rule: 'atLeast' },
                children: [
                  cell([para(`約　${d.commuteH || ''}　時間　${d.commuteM || ''}　分`, { align: AlignmentType.CENTER })], { width: 2000 }),
                  cell([para(`${d.dependents || '0'}　人`, { align: AlignmentType.CENTER })], { width: 2800 }),
                  cell([para(d.spouse || '無', { bold: true, align: AlignmentType.CENTER })], { width: 2400 }),
                  cell([para(d.spouseDep || '無', { bold: true, align: AlignmentType.CENTER })], { width: 3266 }),
                ]
              }),
              new TableRow({
                children: [
                  labelCell('最寄り駅', 2000),
                  new TableCell({
                    borders,
                    columnSpan: 3,
                    width: { size: PAGE_W - 2000, type: WidthType.DXA },
                    margins: { top: 60, bottom: 60, left: 100, right: 100 },
                    children: [para(`${d.stationLine || ''}線　${d.stationName || ''}駅`)],
                  }),
                ]
              }),
            ]
          }),
        ]
      }]
    });

    const buffer = await Packer.toBuffer(doc);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', 'attachment; filename="rirekisho.docx"');
    res.send(buffer);

  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
});

function parseEntries(d, prefix) {
  const entries = [];
  let i = 0;
  while (d[`${prefix}_year_${i}`] !== undefined) {
    const year = d[`${prefix}_year_${i}`];
    const month = d[`${prefix}_month_${i}`];
    const desc = d[`${prefix}_desc_${i}`];
    if (year || month || desc) entries.push({ year, month, desc });
    i++;
  }
  return entries;
}

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`CV Builder running at http://localhost:${PORT}`));
