const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, AlignmentType, BorderStyle, VerticalAlign } = require("docx");
const PDFDocument = require("pdfkit");
const { google } = require("googleapis");
const { Readable } = require("stream");
const fs = require("fs");
const path = require("path");

const FONT_PATH = path.join(process.cwd(), "fonts", "NotoSans-Regular.ttf");
const FONT_BOLD_PATH = path.join(process.cwd(), "fonts", "NotoSans-Bold.ttf");

function send(res, status, body) {
  res.status(status).json(body);
}
function clean(value) {
  return String(value == null ? "" : value).trim();
}
function validatePerson(p, label) {
  if (!p || !clean(p.name) || !/^\d{12}$/.test(clean(p.cccd)) ||
      !/^\d{2}\/\d{2}\/\d{4}$/.test(clean(p.dob)) || !clean(p.address)) {
    throw new Error(`${label}: cần đủ họ tên, CCCD 12 số, ngày sinh dd/mm/yyyy và nơi cư trú.`);
  }
}
function validate(data) {
  if (!data || !["one", "many"].includes(data.type)) throw new Error("Hình thức ủy quyền không hợp lệ.");
  if (!Array.isArray(data.authorizers)) throw new Error("Danh sách người ủy quyền không hợp lệ.");
  const count = data.authorizers.length;
  if (data.type === "one" && count !== 1) throw new Error("Hình thức một người phải có đúng 1 người ủy quyền.");
  if (data.type === "many" && (count < 2 || count > 20)) throw new Error("Hình thức nhiều người yêu cầu từ 2 đến 20 người ủy quyền.");
  data.authorizers.forEach((p, i) => validatePerson(p, `Người ủy quyền ${i + 1}`));
  validatePerson(data.representative, "Người được ủy quyền");
  if (!clean(data.content)) throw new Error("Chưa nhập nội dung ủy quyền.");
  if (!clean(data.duration)) throw new Error("Chưa nhập thời hạn ủy quyền.");
}
function codeNow() {
  const d = new Date();
  const parts = new Intl.DateTimeFormat("en-CA", {
    timeZone: "Asia/Ho_Chi_Minh", year: "numeric", month: "2-digit",
    day: "2-digit", hour: "2-digit", minute: "2-digit", second: "2-digit",
    hourCycle: "h23"
  }).formatToParts(d).reduce((a, p) => (a[p.type] = p.value, a), {});
  return `UQ-${parts.year}${parts.month}${parts.day}-${parts.hour}${parts.minute}${parts.second}`;
}
function p(text, opts = {}) {
  return new Paragraph({
    alignment: opts.align || AlignmentType.LEFT,
    spacing: { before: opts.before || 0, after: opts.after == null ? 100 : opts.after, line: 300 },
    children: [new TextRun({
      text: String(text),
      bold: !!opts.bold,
      size: opts.size || 24,
      font: "Times New Roman"
    })]
  });
}
function signatureCell(title, instruction, names) {
  const borderNone = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  return new TableCell({
    width: { size: 50, type: WidthType.PERCENTAGE },
    verticalAlign: VerticalAlign.TOP,
    borders: { top: borderNone, bottom: borderNone, left: borderNone, right: borderNone },
    margins: { top: 100, bottom: 100, left: 100, right: 100 },
    children: [
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: title, bold: true, size: 22, font: "Times New Roman" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: instruction, italics: true, size: 20, font: "Times New Roman" })] }),
      p(" ", {after: 1800}),
      ...String(names).split("\n").map(name => new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: name, size: 21, font: "Times New Roman" })]
      }))
    ]
  });
}
async function createDocx(data, code) {
  const authorizerLines = [];
  if (data.type === "many") {
    data.authorizers.forEach((x, i) => {
      authorizerLines.push(p(`Người ủy quyền ${i + 1}:`, {bold:true, before:80}));
      authorizerLines.push(p(`Họ và tên: ${clean(x.name)}`));
      authorizerLines.push(p(`Số CCCD: ${clean(x.cccd)}`));
      authorizerLines.push(p(`Ngày sinh: ${clean(x.dob)}`));
      authorizerLines.push(p(`Nơi cư trú: ${clean(x.address)}`));
    });
  } else {
    const x = data.authorizers[0];
    authorizerLines.push(p(`Họ và tên: ${clean(x.name)}`));
    authorizerLines.push(p(`Số CCCD: ${clean(x.cccd)}`));
    authorizerLines.push(p(`Ngày sinh: ${clean(x.dob)}`));
    authorizerLines.push(p(`Nơi cư trú: ${clean(x.address)}`));
  }
  const rep = data.representative;
  const signatureTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    columnWidths: [4500, 4500],
    rows: [new TableRow({
      cantSplit: true,
      children: [
        signatureCell("NGƯỜI ỦY QUYỀN", "(Ký và ghi rõ họ tên)", data.authorizers.map(x => clean(x.name)).join("\n")),
        signatureCell("NGƯỜI ĐƯỢC ỦY QUYỀN", "(Ký và ghi rõ họ tên)", clean(rep.name))
      ]
    })]
  });
  const doc = new Document({
    creator: "Hệ thống soạn thảo văn bản ủy quyền",
    title: `Giấy ủy quyền ${code}`,
    styles: { default: { document: { run: { font: "Times New Roman", size: 24 }, paragraph: { spacing: { line: 300, after: 100 } } } } },
    sections: [{
      properties: { page: { margin: { top: 850, right: 850, bottom: 850, left: 1000 } } },
      children: [
        p("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", {align:AlignmentType.CENTER, bold:true, size:26, after:30}),
        p("Độc lập - Tự do - Hạnh phúc", {align:AlignmentType.CENTER, bold:true, size:24, after:30}),
        p("____________________________", {align:AlignmentType.CENTER, after:220}),
        p("GIẤY ỦY QUYỀN", {align:AlignmentType.CENTER, bold:true, size:32, after:250}),
        p(`Hôm nay, ngày ${clean(data.date) || "...../...../........"}, chúng tôi gồm có:`, {after:180}),
        p("I. BÊN ỦY QUYỀN", {bold:true, before:100}),
        ...authorizerLines,
        p("II. BÊN ĐƯỢC ỦY QUYỀN", {bold:true, before:160}),
        p(`Họ và tên: ${clean(rep.name)}`),
        p(`Số CCCD: ${clean(rep.cccd)}`),
        p(`Ngày sinh: ${clean(rep.dob)}`),
        p(`Nơi cư trú: ${clean(rep.address)}`),
        p("III. NỘI DUNG ỦY QUYỀN", {bold:true, before:160}),
        p(clean(data.content), {after:180}),
        p("IV. THỜI HẠN ỦY QUYỀN", {bold:true, before:100}),
        p(clean(data.duration), {after:180}),
        p("Các bên xác nhận thông tin nêu trên là đúng và ký tên dưới đây.", {after:250}),
        signatureTable
      ]
    }]
  });
  return Packer.toBuffer(doc);
}
async function createPdf(data, code) {
  return new Promise((resolve, reject) => {
    const doc = new PDFDocument({ size:"A4", margins:{top:55,bottom:55,left:65,right:55}, bufferPages:true });
    const chunks = [];
    doc.on("data", c => chunks.push(c));
    doc.on("end", () => resolve(Buffer.concat(chunks)));
    doc.on("error", reject);
    const regular = fs.existsSync(FONT_PATH) ? FONT_PATH : "Helvetica";
    const bold = fs.existsSync(FONT_BOLD_PATH) ? FONT_BOLD_PATH : regular;
    doc.registerFont("VN", regular);
    doc.registerFont("VN-Bold", bold);
    const width = doc.page.width - doc.page.margins.left - doc.page.margins.right;
    const center = (text, font="VN", size=12, after=5) => {
      doc.font(font).fontSize(size).text(text, {align:"center", width});
      doc.moveDown(after / 12);
    };
    const left = (text, boldText=false, after=4) => {
      doc.font(boldText ? "VN-Bold" : "VN").fontSize(11).text(text, {width, lineGap:3});
      doc.moveDown(after / 12);
    };
    center("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "VN-Bold", 13, 2);
    center("Độc lập - Tự do - Hạnh phúc", "VN-Bold", 12, 2);
    center("____________________________", "VN", 10, 12);
    center("GIẤY ỦY QUYỀN", "VN-Bold", 16, 14);
    left(`Hôm nay, ngày ${clean(data.date) || "...../...../........"}, chúng tôi gồm có:`, false, 8);
    left("I. BÊN ỦY QUYỀN", true, 5);
    data.authorizers.forEach((x,i) => {
      if (data.type === "many") left(`Người ủy quyền ${i+1}:`, true, 2);
      left(`Họ và tên: ${clean(x.name)}`, false, 2);
      left(`Số CCCD: ${clean(x.cccd)}`, false, 2);
      left(`Ngày sinh: ${clean(x.dob)}`, false, 2);
      left(`Nơi cư trú: ${clean(x.address)}`, false, 7);
    });
    const r = data.representative;
    left("II. BÊN ĐƯỢC ỦY QUYỀN", true, 5);
    left(`Họ và tên: ${clean(r.name)}`, false, 2);
    left(`Số CCCD: ${clean(r.cccd)}`, false, 2);
    left(`Ngày sinh: ${clean(r.dob)}`, false, 2);
    left(`Nơi cư trú: ${clean(r.address)}`, false, 7);
    left("III. NỘI DUNG ỦY QUYỀN", true, 4);
    left(clean(data.content), false, 7);
    left("IV. THỜI HẠN ỦY QUYỀN", true, 4);
    left(clean(data.duration), false, 8);
    left("Các bên xác nhận thông tin nêu trên là đúng và ký tên dưới đây.", false, 16);

    // Hai khu vực chữ ký được đặt cạnh nhau trong cùng một hàng.
    const colW = width / 2;
    let y = doc.y;
    if (y + 145 > doc.page.height - doc.page.margins.bottom) {
      doc.addPage();
      y = doc.y;
    }
    doc.font("VN-Bold").fontSize(10).text("NGƯỜI ỦY QUYỀN", doc.page.margins.left, y, {width:colW, align:"center"});
    doc.font("VN-Bold").fontSize(10).text("NGƯỜI ĐƯỢC ỦY QUYỀN", doc.page.margins.left+colW, y, {width:colW, align:"center"});
    const y2 = y + 18;
    doc.font("VN").fontSize(9).text("(Ký và ghi rõ họ tên)", doc.page.margins.left, y2, {width:colW, align:"center"});
    doc.text("(Ký và ghi rõ họ tên)", doc.page.margins.left+colW, y2, {width:colW, align:"center"});
    const y3 = y + 112;
    doc.font("VN").fontSize(9).text(data.authorizers.map(x=>clean(x.name)).join("\n"), doc.page.margins.left+8, y3, {width:colW-16, align:"center"});
    doc.text(clean(r.name), doc.page.margins.left+colW+8, y3, {width:colW-16, align:"center"});
    doc.end();
  });
}
async function googleSave(data, code, docxBuffer, pdfBuffer) {
  const raw = process.env.GOOGLE_SERVICE_ACCOUNT_JSON;
  const folderId = process.env.GOOGLE_DRIVE_FOLDER_ID;
  const sheetId = process.env.GOOGLE_SHEET_ID;
  if (!raw || !folderId) return {saved:false};
  let credentials;
  try { credentials = JSON.parse(raw); }
  catch { throw new Error("GOOGLE_SERVICE_ACCOUNT_JSON không phải JSON hợp lệ."); }
  const auth = new google.auth.GoogleAuth({
    credentials,
    scopes: ["https://www.googleapis.com/auth/drive", "https://www.googleapis.com/auth/spreadsheets"]
  });
  const drive = google.drive({version:"v3", auth});
  const upload = async (name, mimeType, buffer) => {
    const response = await drive.files.create({
      requestBody: {name, mimeType, parents:[folderId]},
      media: {mimeType, body: Readable.from(buffer)},
      fields: "id, webViewLink"
    });
    return response.data;
  };
  const [word, pdf] = await Promise.all([
    upload(`${code}.docx`, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", docxBuffer),
    upload(`${code}.pdf`, "application/pdf", pdfBuffer)
  ]);
  if (sheetId) {
    const sheets = google.sheets({version:"v4", auth});
    await sheets.spreadsheets.values.append({
      spreadsheetId: sheetId,
      range: "LichSu!A:G",
      valueInputOption: "USER_ENTERED",
      requestBody: {values:[[
        new Date().toISOString(), code,
        data.type === "many" ? "Nhiều người cho một người" : "Một người cho một người",
        data.authorizers.length, clean(data.representative.name),
        word.id, pdf.id
      ]]}
    });
  }
  return {saved:true, folderUrl:`https://drive.google.com/drive/folders/${folderId}`, wordId:word.id, pdfId:pdf.id};
}
module.exports = async (req, res) => {
  if (req.method !== "POST") return send(res, 405, {error:"Chỉ hỗ trợ phương thức POST."});
  const expected = process.env.APP_PASSWORD;
  if (!expected) return send(res, 503, {error:"Chưa cấu hình APP_PASSWORD trong Vercel Environment Variables."});
  if (req.headers["x-app-password"] !== expected) return send(res, 401, {error:"Mật khẩu truy cập không đúng."});
  try {
    const data = req.body || {};
    validate(data);
    const code = codeNow();
    const [wordBuffer, pdfBuffer] = await Promise.all([createDocx(data, code), createPdf(data, code)]);
    let saved = {saved:false};
    try { saved = await googleSave(data, code, wordBuffer, pdfBuffer); }
    catch (e) { console.error("Google save error:", e); throw new Error("Tạo file thành công nhưng không lưu được Google Drive/Sheets: " + e.message); }
    return send(res, 200, {
      code,
      wordBase64: wordBuffer.toString("base64"),
      pdfBase64: pdfBuffer.toString("base64"),
      savedToDrive: saved.saved,
      driveFolderUrl: saved.folderUrl || null
    });
  } catch (e) {
    console.error(e);
    return send(res, 400, {error:e.message || "Không thể tạo văn bản."});
  }
};
