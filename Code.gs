function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('প্রত্যয়নপত্র জেনারেটর (A4 Landscape)')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getInitialData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let schoolSheet = ss.getSheetByName('School_Info');
  let studentSheet = ss.getSheetByName('Students');

  // শিট না থাকলে স্বয়ংক্রিয়ভাবে তৈরি করবে
  if (!schoolSheet) {
    schoolSheet = ss.insertSheet('School_Info');
    schoolSheet.appendRow(['তথ্য', 'মান']);
    schoolSheet.appendRows([
      ['বিদ্যালয়ের নাম', '১১ নং পশ্চিম নেকাঠী সরকারি প্রাথমিক বিদ্যালয়'],
      ['উপজেলা', 'রাজাপুর'],
      ['জেলা', 'ঝালকাঠি'],
      ['প্রতিষ্ঠার সাল', '১৯৪৩ খ্রি.'],
      ['বিদ্যালয় কোড', '91503040111'],
      ['প্রধান শিক্ষকের মোবাইল', '01781331131']
    ]);
  }

  if (!studentSheet) {
    studentSheet = ss.insertSheet('Students');
    studentSheet.appendRow([
      'শিক্ষার্থীর নাম', 'পিতার নাম', 'মাতার নাম', 'ঠিকানা',
      'শ্রেণি', 'রোল', 'অধ্যয়নরত সাল', 'ক্রমিক নং'
    ]);
    studentSheet.appendRow([
      'মোঃ রাফিউল ইসলাম', 'মোঃ করিম ইসলাম', 'মোছাঃ জরিনা বেগম',
      'পশ্চিম নেকাঠী, রাজাপুর, ঝালকাঠি', '৫ম', '০১', '২০২৬', '01'
    ]);
  }

  const schoolRows = schoolSheet.getDataRange().getValues();
  const schoolMap = {};
  for (let i = 1; i < schoolRows.length; i++) {
    if (schoolRows[i][0]) {
      schoolMap[schoolRows[i][0].toString().trim()] = schoolRows[i][1] || '';
    }
  }

  const studentRows = studentSheet.getDataRange().getValues();
  const students = [];
  for (let i = 1; i < studentRows.length; i++) {
    const r = studentRows[i];
    if (r[0] || r[1]) {
      students.push({
        name: r[0] || '',
        father: r[1] || '',
        mother: r[2] || '',
        address: r[3] || '',
        className: r[4] || '',
        roll: r[5] || '',
        year: r[6] || '২০২৬',
        serial: r[7] || String(i).padStart(2, '0')
      });
    }
  }

  return {
    school: {
      name: schoolMap['বিদ্যালয়ের নাম'] || '',
      upazila: schoolMap['উপজেলা'] || '',
      district: schoolMap['জেলা'] || '',
      established: schoolMap['প্রতিষ্ঠার সাল'] || '',
      code: schoolMap['বিদ্যালয় কোড'] || '',
      mobile: schoolMap['প্রধান শিক্ষকের মোবাইল'] || ''
    },
    students: students
  };
}

// HTML থেকে তৈরি হওয়া প্রত্যয়নপত্রগুলোকে A4 Landscape PDF এ রূপান্তর করে Drive এ সেভ করবে
function generateLandscapePdf(htmlContent, fileName) {
  const fullHtml = `
    <!DOCTYPE html>
    <html>
    <head>
      <meta charset="UTF-8">
      <style>
        @page {
          size: A4 landscape;
          margin: 0;
        }
        body {
          margin: 0;
          padding: 0;
          font-family: 'Kalpurush', 'SolaimanLipi', 'Noto Sans Bengali', Arial, sans-serif;
          background: #ffffff;
        }
        .page-break {
          page-break-after: always;
          break-after: page;
        }
        .page-break:last-child {
          page-break-after: auto;
          break-after: auto;
        }
      </style>
    </head>
    <body>
      ${htmlContent}
    </body>
    </html>
  `;

  const blob = Utilities.newBlob(fullHtml, 'text/html', 'certificate.html');
  // A4 Landscape: width = 842pt (11.69in), height = 595pt (8.27in)
  const pdfBlob = blob.getAs('application/pdf').setName((fileName || 'Prottoyon_Potro') + '.pdf');

  const folderName = 'প্রত্যয়নপত্র PDF সমূহ';
  const folders = DriveApp.getFoldersByName(folderName);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

  const file = folder.createFile(pdfBlob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return {
    url: file.getUrl(),
    downloadUrl: 'https://drive.google.com/uc?export=download&id=' + file.getId(),
    name: file.getName()
  };
}
