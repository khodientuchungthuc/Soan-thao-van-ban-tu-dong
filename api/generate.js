'use strict';

/**
 * API tạo văn bản Word/PDF cho hệ thống soạn thảo văn bản tự động.
 * Đặt tệp tại: api/generate.js
 * Dependencies: docx, pdfkit
 * PDF cần fonts/TimesNewRoman.ttf và fonts/TimesNewRoman-Bold.ttf
 */

const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  BorderStyle,
  VerticalAlign
} = require('docx');
const PDFDocument = require('pdfkit');
const fs = require('fs');
const path = require('path');

const FONT_PATH = path.join(process.cwd(), 'fonts', 'TimesNewRoman.ttf');
const FONT_BOLD_PATH = path.join(process.cwd(), 'fonts', 'TimesNewRoman-Bold.ttf');
const clean = value => String(value == null ? '' : value).trim();
const pronoun = data => data.type === 'many' ? 'Chúng tôi' : 'Tôi';

function send(res, status, body) {
  return res.status(status).json(body);
}

function validatePerson(person, label) {
  if (!person || !clean(person.name) || !/^\d{12}$/.test(clean(person.cccd)) ||
      !/^\d{2}\/\d{2}\/\d{4}$/.test(clean(person.dob)) || !clean(person.address)) {
    throw new Error(`${label}: cần đủ họ tên, CCCD 12 số, ngày sinh dd/mm/yyyy và nơi cư trú.`);
  }
}

function validateIdentityPerson(person, label) {
  if (!person || !clean(person.name) || !clean(person.idNo) ||
      !/^\d{2}\/\d{2}\/\d{4}$/.test(clean(person.dob)) || !clean(person.address)) {
    throw new Error(`${label}: cần đủ họ tên, số CCCD/Hộ chiếu hoặc số định danh, ngày sinh dd/mm/yyyy và nơi cư trú.`);
  }
}

function validate(data) {
  if (!data || !['authorization', 'statement', 'consent'].includes(data.documentType)) {
    throw new Error('Loại giấy tờ không hợp lệ.');
  }

  if (data.documentType === 'consent') {
    if (!['one', 'many'].includes(data.type)) throw new Error('Hình thức người đồng ý không hợp lệ.');
    const consentors = data.consentors;
    if (!Array.isArray(consentors) ||
        (data.type === 'one' ? consentors.length !== 1 : consentors.length < 2 || consentors.length > 20)) {
      throw new Error('Số lượng người đồng ý không phù hợp.');
    }
    consentors.forEach((person, index) => validateIdentityPerson(person, `Người đồng ý ${index + 1}`));
    validateIdentityPerson(data.child, 'Trẻ được đồng ý cho đi du lịch');
    if (!['relative', 'alone'].includes(data.consentMode)) throw new Error('Hình thức đi du lịch không hợp lệ.');
    if (data.consentMode === 'relative') validateIdentityPerson(data.companion, 'Người thân đi cùng');
    if (!clean(data.departure) || !clean(data.destination) || !clean(data.travelStart) || !clean(data.travelEnd)) {
      throw new Error('Cần nhập nơi đi, nơi đến, ngày đi và ngày về.');
    }
    return;
  }

  if (!['one', 'many'].includes(data.type)) throw new Error('Hình thức văn bản không hợp lệ.');
  const people = data.documentType === 'authorization' ? data.authorizers : data.people;
  if (!Array.isArray(people)) throw new Error('Thiếu danh sách người lập văn bản.');
  if (data.type === 'one' && people.length !== 1) throw new Error('Hình thức một người phải có đúng 01 người.');
  if (data.type === 'many' && (people.length < 2 || people.length > 20)) {
    throw new Error('Hình thức nhiều người yêu cầu từ 02 đến 20 người.');
  }
  people.forEach((person, index) => validatePerson(person, `Người lập văn bản ${index + 1}`));

  if (data.documentType === 'authorization') {
    validatePerson(data.representative, 'Người được ủy quyền');
    if (!clean(data.content) || !clean(data.duration)) throw new Error('Cần nhập nội dung và thời hạn ủy quyền.');
  } else if (!clean(data.statement)) {
    throw new Error('Chưa nhập nội dung tường trình.');
  }
}

function codeNow() {
  const parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Ho_Chi_Minh', year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23'
  }).formatToParts(new Date()).reduce((result, item) => {
    result[item.type] = item.value;
    return result;
  }, {});
  return `VB-${parts.year}${parts.month}${parts.day}-${parts.hour}${parts.minute}${parts.second}`;
}

function dateLine(value) {
  const raw = clean(value);
  const match = raw.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  return match
    ? `TP. Hồ Chí Minh, ngày ${match[1]} tháng ${match[2]} năm ${match[3]}`
    : 'TP. Hồ Chí Minh, ngày…..tháng…..năm…..';
}

function para(text, options = {}) {
  return new Paragraph({
    alignment: options.align || AlignmentType.LEFT,
    spacing: { before: options.before || 0, after: options.after == null ? 100 : options.after, line: 300 },
    children: [new TextRun({
      text: String(text == null ? '' : text),
      bold: !!options.bold,
      italics: !!options.italics,
      size: options.size || 24,
      font: 'Times New Roman'
    })]
  });
}

const noBorders = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' }
};

function signatureCell(title, names) {
  return new TableCell({
    width: { size: 50, type: WidthType.PERCENTAGE },
    verticalAlign: VerticalAlign.TOP,
    borders: noBorders,
    margins: { top: 100, bottom: 100, left: 100, right: 100 },
    children: [
      para(title, { align: AlignmentType.CENTER, bold: true, size: 22 }),
      para('(Ký và ghi rõ họ tên)', { align: AlignmentType.CENTER, italics: true, size: 20 }),
      para(' ', { after: 1600 }),
      para(names, { align: AlignmentType.CENTER, size: 21 })
    ]
  });
}

function statementSignatureCell(title, names, date) {
  return new TableCell({
    width: { size: 50, type: WidthType.PERCENTAGE },
    verticalAlign: VerticalAlign.TOP,
    borders: noBorders,
    margins: { top: 80, bottom: 80, left: 80, right: 80 },
    children: [
      para(date, { align: AlignmentType.CENTER, italics: true, size: 20, after: 100 }),
      para(title, { align: AlignmentType.CENTER, bold: true, size: 22, after: 80 }),
      para('(Ký và ghi rõ họ tên)', { align: AlignmentType.CENTER, italics: true, size: 20 }),
      para(' ', { after: 1500 }),
      para(names, { align: AlignmentType.CENTER, size: 21 })
    ]
  });
}

const authCommit = 'Tôi cam kết ủy quyền không có thù lao, không có nghĩa vụ bồi thường của bên được ủy quyền và không liên quan đến việc chuyển quyền sở hữu tài sản, quyền sử dụng bất động sản; cam kết nội dung ủy quyền là đúng sự thật và tự chịu trách nhiệm trước pháp luật, không khiếu nại, tranh chấp về sau.';
const statementCommit = 'Tôi cam kết nội dung tường trình trên là đúng sự thật và tự chịu trách nhiệm trước pháp luật về các nội dung đã kê khai. Tôi cam kết không tranh chấp, khiếu nại gì về sau.';

function buildConsentContent(data) {
  const p = pronoun(data);
  const children = [
    para('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', { align: AlignmentType.CENTER, bold: true, size: 26, after: 30 }),
    para('Độc lập - Tự do - Hạnh phúc', { align: AlignmentType.CENTER, bold: true, size: 24, after: 30 }),
    para('____________________________', { align: AlignmentType.CENTER, after: 220 }),
    para('GIẤY ĐỒNG Ý', { align: AlignmentType.CENTER, bold: true, size: 32, after: 80 }),
    para(data.consentMode === 'relative' ? '(Cho trẻ dưới 18 tuổi đi du lịch cùng người thân)' : '(Cho trẻ dưới 18 tuổi đi du lịch)', { align: AlignmentType.CENTER, italics: true, after: 250 }),
    para(`${p} gồm:`)
  ];

  data.consentors.forEach((person, index) => {
    children.push(
      para(`${index + 1}. Họ và tên: ${clean(person.name)}`, { bold: true, before: 60 }),
      para(`Ngày tháng năm sinh: ${clean(person.dob)}`),
      para(`CCCD/Hộ chiếu: ${clean(person.idNo)}`),
      para(`Nơi cư trú: ${clean(person.address)}`, { after: 140 })
    );
  });

  children.push(para(`${p} đồng ý cho ${data.consentMode === 'relative' ? 'ông/bà có tên sau' : `con ${p.toLowerCase()} là cháu`}:`, { bold: true, before: 100 }));
  if (data.consentMode === 'relative') {
    const companion = data.companion;
    children.push(
      para(`Họ và tên: ${clean(companion.name)}`),
      para(`Ngày tháng năm sinh: ${clean(companion.dob)}`),
      para(`CCCD/Hộ chiếu: ${clean(companion.idNo)}`),
      para(`Nơi cư trú: ${clean(companion.address)}`, { after: 120 }),
      para(`Được dẫn con ${p.toLowerCase()} là cháu:`, { bold: true, before: 80 })
    );
  }

  const child = data.child;
  children.push(
    para(`Họ và tên: ${clean(child.name)}`),
    para(`Ngày tháng năm sinh: ${clean(child.dob)}`),
    para(`CCCD/Số định danh cá nhân: ${clean(child.idNo)}`),
    para(`Nơi cư trú: ${clean(child.address)}`, { after: 160 }),
    para(`Được ${data.consentMode === 'relative' ? 'dẫn đi' : 'đi'} du lịch từ ${clean(data.departure)} đến ${clean(data.destination)}, từ ngày ${clean(data.travelStart)} đến ngày ${clean(data.travelEnd)} trên chuyến bay ${clean(data.flight) || '(theo thông tin chuyến bay, nếu có)'} mà không có sự giám sát của ${p.toLowerCase()}.`, { after: 180 }),
    para(`${p} cam kết nội dung trên là đúng sự thật và tự chịu trách nhiệm trước pháp luật về các nội dung đã kê khai, không tranh chấp, khiếu nại gì về sau.`, { after: 220 }),
    para(`TP. Hồ Chí Minh, ngày ${clean(data.date) || '...../...../........'}`, { align: AlignmentType.RIGHT, before: 120 }),
    para('NGƯỜI VIẾT ĐƠN', { align: AlignmentType.RIGHT, bold: true, before: 80 }),
    para('(Ký và ghi rõ họ tên)', { align: AlignmentType.RIGHT, italics: true, after: 1500 })
  );
  data.consentors.forEach(person => children.push(para(clean(person.name), { align: AlignmentType.RIGHT })));
  return children;
}

function buildContent(data) {
  if (data.documentType === 'consent') return buildConsentContent(data);

  const isAuthorization = data.documentType === 'authorization';
  const people = isAuthorization ? data.authorizers : data.people;
  const p = pronoun(data);
  const children = [
    para('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', { align: AlignmentType.CENTER, bold: true, size: 26, after: 30 }),
    para('Độc lập - Tự do - Hạnh phúc', { align: AlignmentType.CENTER, bold: true, size: 24, after: 30 }),
    para('____________________________', { align: AlignmentType.CENTER, after: 220 }),
    para(isAuthorization ? 'GIẤY ỦY QUYỀN' : 'ĐƠN TƯỜNG TRÌNH VÀ CAM KẾT', { align: AlignmentType.CENTER, bold: true, size: 32, after: 250 })
  ];

  if (isAuthorization) {
    children.push(para(`Hôm nay, ngày ${clean(data.date) || '...../...../........'}, ${p.toLowerCase()} ${data.type === 'many' ? 'gồm:' : 'là:'}`));
  } else if (data.type === 'many') {
    children.push(para('Chúng tôi gồm:', { bold: true }));
  }

  if (data.type === 'many') {
    people.forEach((person, index) => {
      children.push(
        para(isAuthorization ? `${index + 1}. Họ và tên: ${clean(person.name)}` : `${index + 1}/ Họ và tên: ${clean(person.name)}`, { bold: true, before: 70 }),
        para(`Ngày tháng năm sinh: ${clean(person.dob)}`),
        para(`CCCD: ${clean(person.cccd)}`),
        para(`Nơi cư trú: ${clean(person.address)}`, { after: 180 })
      );
    });
  } else {
    const person = people[0];
    children.push(
      para(isAuthorization ? `Họ và tên: ${clean(person.name)}` : `Tôi tên: ${clean(person.name)}`),
      para(`Ngày tháng năm sinh: ${clean(person.dob)}`),
      para(`CCCD: ${clean(person.cccd)}`),
      para(`Nơi cư trú: ${clean(person.address)}`)
    );
  }

  if (isAuthorization) {
    const representative = data.representative;
    children.push(
      para(data.type === 'many' ? 'Chúng tôi ủy quyền cho ông/bà có tên sau:' : 'Tôi ủy quyền cho ông/bà có tên sau:', { bold: true, before: 150 }),
      para(`Họ và tên: ${clean(representative.name)}`),
      para(`CCCD: ${clean(representative.cccd)}`),
      para(`Ngày tháng năm sinh: ${clean(representative.dob)}`),
      para(`Nơi cư trú: ${clean(representative.address)}`),
      para('NỘI DUNG ỦY QUYỀN', { bold: true, before: 150 }),
      para(clean(data.content)),
      para('THỜI HẠN ỦY QUYỀN', { bold: true, before: 120 }),
      para(clean(data.duration)),
      para(authCommit.replace(/^Tôi/, p), { before: 150, after: 250 })
    );
    children.push(new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      columnWidths: [4500, 4500],
      rows: [new TableRow({ cantSplit: true, children: [
        signatureCell('NGƯỜI ỦY QUYỀN', people.map(person => clean(person.name)).join('\n')),
        signatureCell('NGƯỜI ĐƯỢC ỦY QUYỀN', clean(representative.name))
      ] })]
    }));
  } else {
    children.push(
      para(data.type === 'many' ? 'Chúng tôi xin tường trình sự việc sau:' : 'Tôi xin tường trình sự việc sau:', { bold: true, before: 160 }),
      para(clean(data.statement), { after: 180 }),
      para(statementCommit.replaceAll('Tôi', p), { before: 150, after: 250 })
    );
    const names = people.map(person => clean(person.name)).join('\n');
    children.push(new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      columnWidths: [4500, 4500],
      rows: [new TableRow({ cantSplit: true, children: [
        statementSignatureCell('Người được ủy quyền', data.type === 'many' ? names : '', dateLine(data.date)),
        statementSignatureCell('Người tường trình', names, dateLine(data.date))
      ] })]
    }));
  }

  return children;
}

async function createDocx(data) {
  const document = new Document({
    creator: 'Hệ thống soạn thảo văn bản',
    title: data.documentType,
    styles: {
      default: {
        document: { run: { font: 'Times New Roman', size: 24 }, paragraph: { spacing: { line: 300, after: 100 } } }
      }
    },
    sections: [{
      properties: { page: { margin: { top: 850, right: 850, bottom: 850, left: 1000 } } },
      children: buildContent(data)
    }]
  });
  return Packer.toBuffer(document);
}

function createPdf(data) {
  return new Promise((resolve, reject) => {
    const doc = new PDFDocument({
      size: 'A4',
      margins: { top: 55, bottom: 55, left: 65, right: 55 },
      bufferPages: true
    });
    const chunks = [];
    doc.on('data', chunk => chunks.push(chunk));
    doc.on('end', () => resolve(Buffer.concat(chunks)));
    doc.on('error', reject);

    if (!fs.existsSync(FONT_PATH) || !fs.existsSync(FONT_BOLD_PATH)) {
      doc.destroy(new Error('Thiếu font Times New Roman. Vui lòng đặt TimesNewRoman.ttf và TimesNewRoman-Bold.ttf trong thư mục fonts.'));
      return;
    }
    doc.registerFont('VN', FONT_PATH);
    doc.registerFont('VN-Bold', FONT_BOLD_PATH);

    const width = doc.page.width - doc.page.margins.left - doc.page.margins.right;
    const x0 = doc.page.margins.left;
    const col = width / 2;
    const center = (text, font = 'VN', size = 12) => {
      doc.font(font).fontSize(size).text(text, { align: 'center', width });
      doc.moveDown(0.3);
    };
    const left = (text, bold = false, after = 0.25) => {
      doc.font(bold ? 'VN-Bold' : 'VN').fontSize(11).text(text, { width, lineGap: 3 });
      doc.moveDown(after);
    };

    const p = pronoun(data);
    const isAuthorization = data.documentType === 'authorization';

    if (data.documentType === 'consent') {
      const centerConsent = (text, font = 'VN', size = 11) => {
        doc.font(font).fontSize(size).text(text, { align: 'center', width });
        doc.moveDown(0.25);
      };
      const leftConsent = (text, bold = false, after = 0.2) => {
        doc.font(bold ? 'VN-Bold' : 'VN').fontSize(10.5).text(text, { width, lineGap: 2 });
        doc.moveDown(after);
      };
      centerConsent('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', 'VN-Bold', 13);
      centerConsent('Độc lập - Tự do - Hạnh phúc', 'VN-Bold', 12);
      centerConsent('____________________________', 'VN', 10);
      centerConsent('GIẤY ĐỒNG Ý', 'VN-Bold', 16);
      centerConsent(data.consentMode === 'relative' ? '(Cho trẻ dưới 18 tuổi đi du lịch cùng người thân)' : '(Cho trẻ dưới 18 tuổi đi du lịch)', 'VN', 10);
      leftConsent(`${p} gồm:`, true, 0.25);
      data.consentors.forEach((person, index) => {
        leftConsent(`${index + 1}. Họ và tên: ${clean(person.name)}`, true, 0.12);
        leftConsent(`Ngày tháng năm sinh: ${clean(person.dob)}`, false, 0.12);
        leftConsent(`CCCD/Hộ chiếu: ${clean(person.idNo)}`, false, 0.12);
        leftConsent(`Nơi cư trú: ${clean(person.address)}`, false, 0.25);
      });
      leftConsent(`${p} đồng ý cho ${data.consentMode === 'relative' ? 'ông/bà có tên sau:' : `con ${p.toLowerCase()} là cháu:`}`, true, 0.2);
      if (data.consentMode === 'relative') {
        const companion = data.companion;
        leftConsent(`Họ và tên: ${clean(companion.name)}`);
        leftConsent(`Ngày tháng năm sinh: ${clean(companion.dob)}`);
        leftConsent(`CCCD/Hộ chiếu: ${clean(companion.idNo)}`);
        leftConsent(`Nơi cư trú: ${clean(companion.address)}`, false, 0.25);
        leftConsent(`Được dẫn con ${p.toLowerCase()} là cháu:`, true, 0.15);
      }
      const child = data.child;
      leftConsent(`Họ và tên: ${clean(child.name)}`);
      leftConsent(`Ngày tháng năm sinh: ${clean(child.dob)}`);
      leftConsent(`CCCD/Số định danh cá nhân: ${clean(child.idNo)}`);
      leftConsent(`Nơi cư trú: ${clean(child.address)}`, false, 0.25);
      leftConsent(`Được ${data.consentMode === 'relative' ? 'dẫn đi' : 'đi'} du lịch từ ${clean(data.departure)} đến ${clean(data.destination)}, từ ngày ${clean(data.travelStart)} đến ngày ${clean(data.travelEnd)} trên chuyến bay ${clean(data.flight) || '(theo thông tin chuyến bay, nếu có)'} mà không có sự giám sát của ${p.toLowerCase()}.`, false, 0.25);
      leftConsent(`${p} cam kết nội dung trên là đúng sự thật và tự chịu trách nhiệm trước pháp luật về các nội dung đã kê khai, không tranh chấp, khiếu nại gì về sau.`, false, 0.45);
      doc.moveDown(0.2);
      doc.font('VN').fontSize(10.5).text(`TP. Hồ Chí Minh, ngày ${clean(data.date) || '...../...../........'}`, { width, align: 'right' });
      doc.moveDown(0.2);
      doc.font('VN-Bold').fontSize(10.5).text('NGƯỜI VIẾT ĐƠN', { width, align: 'right' });
      doc.font('VN').fontSize(9).text('(Ký và ghi rõ họ tên)', { width, align: 'right' });
      doc.moveDown(4);
      data.consentors.forEach(person => doc.font('VN').fontSize(10.5).text(clean(person.name), { width, align: 'right' }));
      doc.end();
      return;
    }

    center('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', 'VN-Bold', 13);
    center('Độc lập - Tự do - Hạnh phúc', 'VN-Bold', 12);
    center('____________________________', 'VN', 10);
    center(isAuthorization ? 'GIẤY ỦY QUYỀN' : 'ĐƠN TƯỜNG TRÌNH VÀ CAM KẾT', 'VN-Bold', 16);

    const people = isAuthorization ? data.authorizers : data.people;
    if (isAuthorization) {
      left(`Hôm nay, ngày ${clean(data.date) || '...../...../........'}, ${p.toLowerCase()} ${data.type === 'many' ? 'gồm:' : 'là:'}`);
    } else if (data.type === 'many') {
      left('Chúng tôi gồm:', true);
    }

    people.forEach((person, index) => {
      const nameLine = data.type === 'many'
        ? (isAuthorization ? `${index + 1}. Họ và tên: ${clean(person.name)}` : `${index + 1}/ Họ và tên: ${clean(person.name)}`)
        : (isAuthorization ? `Họ và tên: ${clean(person.name)}` : `Tôi tên: ${clean(person.name)}`);
      left(nameLine, data.type === 'many', 0.15);
      left(`Ngày tháng năm sinh: ${clean(person.dob)}`, false, 0.15);
      left(`CCCD: ${clean(person.cccd)}`, false, 0.15);
      left(`Nơi cư trú: ${clean(person.address)}`, false, 0.35);
    });

    if (isAuthorization) {
      left(data.type === 'many' ? 'Chúng tôi ủy quyền cho ông/bà có tên sau:' : 'Tôi ủy quyền cho ông/bà có tên sau:', true, 0.25);
      const representative = data.representative;
      left(`Họ và tên: ${clean(representative.name)}`, false, 0.15);
      left(`Số CCCD: ${clean(representative.cccd)}`, false, 0.15);
      left(`Ngày sinh: ${clean(representative.dob)}`, false, 0.15);
      left(`Nơi cư trú: ${clean(representative.address)}`, false, 0.35);
      left('NỘI DUNG ỦY QUYỀN', true);
      left(clean(data.content), false, 0.35);
      left('THỜI HẠN ỦY QUYỀN', true);
      left(clean(data.duration), false, 0.4);
      left(authCommit.replace(/^Tôi/, p), false, 0.6);

      const y = doc.y;
      doc.font('VN-Bold').fontSize(10).text(data.type === 'many' ? 'NHỮNG NGƯỜI ỦY QUYỀN' : 'NGƯỜI ỦY QUYỀN', x0, y, { width: col, align: 'center' });
      doc.text('NGƯỜI ĐƯỢC ỦY QUYỀN', x0 + col, y, { width: col, align: 'center' });
      doc.font('VN').fontSize(9).text('(Ký và ghi rõ họ tên)', x0, y + 16, { width: col, align: 'center' });
      doc.text('(Ký và ghi rõ họ tên)', x0 + col, y + 16, { width: col, align: 'center' });
      const namesY = y + 125;
      doc.text(people.map(person => clean(person.name)).join('\n'), x0 + 5, namesY, { width: col - 10, align: 'center' });
      doc.text(clean(representative.name), x0 + col + 5, namesY, { width: col - 10, align: 'center' });
    } else {
      left(data.type === 'many' ? 'Chúng tôi xin tường trình sự việc sau:' : 'Tôi xin tường trình sự việc sau:', true, 0.2);
      left(clean(data.statement), false, 0.35);
      left(statementCommit.replaceAll('Tôi', p), false, 0.5);

      const y = doc.y;
      const date = dateLine(data.date);
      doc.font('VN').fontSize(9).text(date, x0, y, { width: col, align: 'center' });
      doc.text(date, x0 + col, y, { width: col, align: 'center' });
      doc.font('VN-Bold').fontSize(10).text('Người được ủy quyền', x0, y + 18, { width: col, align: 'center' });
      doc.text('Người tường trình', x0 + col, y + 18, { width: col, align: 'center' });
      doc.font('VN').fontSize(9).text('(Ký và ghi rõ họ tên)', x0, y + 35, { width: col, align: 'center' });
      doc.text('(Ký và ghi rõ họ tên)', x0 + col, y + 35, { width: col, align: 'center' });
      const namesY = y + 125;
      if (data.type === 'many') {
        doc.font('VN').fontSize(10).text(people.map(person => clean(person.name)).join('\n'), x0 + 5, namesY, { width: col - 10, align: 'center' });
      }
      doc.font('VN').fontSize(10).text(people.map(person => clean(person.name)).join('\n'), x0 + col + 5, namesY, { width: col - 10, align: 'center' });
    }

    doc.end();
  });
}

module.exports = async function handler(req, res) {
  if (req.method !== 'POST') {
    return send(res, 405, { error: 'Chỉ hỗ trợ phương thức POST.' });
  }

  try {
    const data = req.body || {};
    validate(data);
    const code = codeNow();
    const [wordBuffer, pdfBuffer] = await Promise.all([createDocx(data), createPdf(data)]);
    return send(res, 200, {
      code,
      wordBase64: wordBuffer.toString('base64'),
      pdfBase64: pdfBuffer.toString('base64')
    });
  } catch (error) {
    console.error('Lỗi tạo văn bản:', error);
    return send(res, 400, { error: error.message || 'Không thể tạo văn bản.' });
  }
};
