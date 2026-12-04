
/************************************************************
 * HỆ THỐNG SOẠN THẢO VĂN BẢN ỦY QUYỀN TỰ ĐỘNG
 * Google Apps Script + Google Docs + Google Sheets
 ************************************************************/

const CONFIG = {
  APP_NAME: "WEB SOẠN THẢO VĂN BẢN ỦY QUYỀN",
  TIMEZONE: "Asia/Ho_Chi_Minh",
  FOLDER_NAME: "VAN_BAN_UY_QUYEN",
  SHEET_NAME: "LICH_SU_VAN_BAN"
};

/**
 * Khởi tạo hệ thống lần đầu.
 * Chạy hàm setupSystem() bằng tài khoản quản trị.
 */
function setupSystem() {
  const props = PropertiesService.getScriptProperties();

  // Tạo thư mục lưu văn bản
  let folderId = props.getProperty("FOLDER_ID");

  if (!folderId || !DriveApp.getFolderById(folderId)) {
    const folder = DriveApp.createFolder(CONFIG.FOLDER_NAME);
    folderId = folder.getId();
    props.setProperty("FOLDER_ID", folderId);
  }

  // Tạo Google Sheets lưu lịch sử
  let sheetId = props.getProperty("SHEET_ID");

  if (!sheetId) {
    const ss = SpreadsheetApp.create("QUAN_LY_VAN_BAN_UY_QUYEN");
    sheetId = ss.getId();
    props.setProperty("SHEET_ID", sheetId);

    const sh = ss.getSheets()[0];
    sh.setName(CONFIG.SHEET_NAME);
    sh.appendRow([
      "Thời gian tạo",
      "Mã văn bản",
      "Hình thức ủy quyền",
      "Số người ủy quyền",
      "Người được ủy quyền",
      "File Google Docs",
      "File Word",
      "File PDF"
    ]);
    sh.setFrozenRows(1);
  }

  // Tạo hai mẫu Google Docs
  createTemplatesIfNeeded_();

  Logger.log("ĐÃ KHỞI TẠO HỆ THỐNG");
  Logger.log("Thư mục: " + folderId);
  Logger.log("Google Sheets: " + sheetId);
  Logger.log("Mẫu nhiều người: " +
    props.getProperty("TEMPLATE_MANY"));
  Logger.log("Mẫu một người: " +
    props.getProperty("TEMPLATE_ONE"));
}

/**
 * Tạo mẫu Google Docs tự động.
 */
function createTemplatesIfNeeded_() {
  const props = PropertiesService.getScriptProperties();

  if (!props.getProperty("TEMPLATE_ONE")) {
    const id = createTemplate_("one");
    props.setProperty("TEMPLATE_ONE", id);
  }

  if (!props.getProperty("TEMPLATE_MANY")) {
    const id = createTemplate_("many");
    props.setProperty("TEMPLATE_MANY", id);
  }
}

/**
 * Tạo nội dung mẫu.
 */
function createTemplate_(type) {
  const isMany = type === "many";

  const doc = DocumentApp.create(
    isMany
      ? "MAU_UY_QUYEN_NHIEU_NGUOI"
      : "MAU_UY_QUYEN_MOT_NGUOI"
  );

  const body = doc.getBody();
  body.clear();

  body.setMarginTop(55);
  body.setMarginBottom(55);
  body.setMarginLeft(65);
  body.setMarginRight(55);

  const p1 = body.appendParagraph(
    "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"
  );
  p1.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  p1.editAsText().setBold(true).setFontSize(13);

  const p2 = body.appendParagraph(
    "Độc lập - Tự do - Hạnh phúc"
  );
  p2.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  p2.editAsText().setBold(true).setFontSize(13);

  const p3 = body.appendParagraph(
    "____________________________"
  );
  p3.setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  body.appendParagraph("");

  const title = body.appendParagraph("GIẤY ỦY QUYỀN");
  title.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  title.editAsText().setBold(true).setFontSize(16);

  body.appendParagraph("");
  body.appendParagraph(
    "Hôm nay, ngày {{NGAY_LAP}}, chúng tôi gồm có:"
  ).editAsText().setFontSize(12);

  body.appendParagraph("");

  const h1 = body.appendParagraph("I. BÊN ỦY QUYỀN");
  h1.editAsText().setBold(true).setFontSize(12);

  if (isMany) {
    body.appendParagraph(
      "{{DANH_SACH_UY_QUYEN}}"
    ).editAsText().setFontSize(12);
  } else {
    body.appendParagraph(
      "Họ và tên: {{TEN_UY_QUYEN}}"
    );
    body.appendParagraph(
      "Số CCCD: {{CCCD_UY_QUYEN}}"
    );
    body.appendParagraph(
      "Ngày sinh: {{NGAYSINH_UY_QUYEN}}"
    );
    body.appendParagraph(
      "Nơi cư trú: {{NOICUTRU_UY_QUYEN}}"
    );
  }

  body.appendParagraph("");

  const h2 = body.appendParagraph(
    "II. BÊN ĐƯỢC ỦY QUYỀN"
  );
  h2.editAsText().setBold(true).setFontSize(12);

  body.appendParagraph(
    "Họ và tên: {{TEN_DUOC_UY_QUYEN}}"
  );
  body.appendParagraph(
    "Số CCCD: {{CCCD_DUOC_UY_QUYEN}}"
  );
  body.appendParagraph(
    "Ngày sinh: {{NGAYSINH_DUOC_UY_QUYEN}}"
  );
  body.appendParagraph(
    "Nơi cư trú: {{NOICUTRU_DUOC_UY_QUYEN}}"
  );

  body.appendParagraph("");

  const h3 = body.appendParagraph(
    "III. NỘI DUNG ỦY QUYỀN"
  );
  h3.editAsText().setBold(true).setFontSize(12);

  body.appendParagraph(
    "{{NOI_DUNG_UY_QUYEN}}"
  );

  body.appendParagraph("");

  const h4 = body.appendParagraph(
    "IV. THỜI HẠN ỦY QUYỀN"
  );
  h4.editAsText().setBold(true).setFontSize(12);

  body.appendParagraph(
    "{{THOI_HAN_UY_QUYEN}}"
  );

  body.appendParagraph("");
  body.appendParagraph(
    "Các bên xác nhận những thông tin trên là đúng "
    + "và cùng ký tên dưới đây."
  );

  body.appendParagraph("");
  body.appendParagraph("");

  // BẢNG CHỮ KÝ: LUÔN CÓ HAI Ô NGANG NHAU
  const table = body.appendTable([
    ["NGƯỜI ỦY QUYỀN", "NGƯỜI ĐƯỢC ỦY QUYỀN"],
    [
      "(Ký và ghi rõ họ tên)\n\n\n{{CHU_KY_UY_QUYEN}}",
      "(Ký và ghi rõ họ tên)\n\n\n{{CHU_KY_DUOC_UY_QUYEN}}"
    ]
  ]);

  table.setBorderWidth(0);

  for (let r = 0; r < 2; r++) {
    for (let c = 0; c < 2; c++) {
      const cell = table.getCell(r, c);
      cell.setPaddingTop(5);
      cell.setPaddingBottom(5);
      cell.setPaddingLeft(5);
      cell.setPaddingRight(5);

      cell.getChild(0)
        .asParagraph()
        .setAlignment(
          DocumentApp.HorizontalAlignment.CENTER
        );

      cell.editAsText().setFontSize(11);

      if (r === 0) {
        cell.editAsText().setBold(true);
      }
    }
  }

  body.editAsText().setFontFamily("Times New Roman");
  doc.saveAndClose();

  return doc.getId();
}

/**
 * Giao diện trang web.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile("index")
    .setTitle(CONFIG.APP_NAME)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Lấy dữ liệu khởi tạo cho giao diện.
 */
function getAppInfo() {
  return {
    appName: CONFIG.APP_NAME,
    today: Utilities.formatDate(
      new Date(),
      CONFIG.TIMEZONE,
      "dd/MM/yyyy"
    )
  };
}

/**
 * Kiểm tra dữ liệu đầu vào.
 */
function validateData_(data) {
  if (!data || !["one", "many"].includes(data.type)) {
    throw new Error("Hình thức ủy quyền không hợp lệ.");
  }

  if (!Array.isArray(data.authorizers)) {
    throw new Error("Danh sách người ủy quyền không hợp lệ.");
  }

  const minCount = data.type === "many" ? 2 : 1;

  if (data.authorizers.length < minCount) {
    throw new Error(
      "Số lượng người ủy quyền chưa phù hợp."
    );
  }

  if (data.type === "one" &&
      data.authorizers.length !== 1) {
    throw new Error(
      "Hình thức một người chỉ được có một người ủy quyền."
    );
  }

  if (data.authorizers.length > 20) {
    throw new Error(
      "Tối đa 20 người ủy quyền trong một văn bản."
    );
  }

  data.authorizers.forEach(function(person, index) {
    validatePerson_(person, "Người ủy quyền " + (index + 1));
  });

  validatePerson_(data.representative, "Người được ủy quyền");

  if (!String(data.content || "").trim()) {
    throw new Error("Vui lòng nhập nội dung ủy quyền.");
  }

  if (!String(data.duration || "").trim()) {
    throw new Error("Vui lòng nhập thời hạn ủy quyền.");
  }
}

function validatePerson_(p, label) {
  if (!p) throw new Error(label + " chưa có dữ liệu.");

  const fields = [
    ["name", "Họ và tên"],
    ["cccd", "Số CCCD"],
    ["dob", "Ngày sinh"],
    ["address", "Nơi cư trú"]
  ];

  fields.forEach(function(field) {
    if (!String(p[field[0]] || "").trim()) {
      throw new Error(
        label + ": Vui lòng nhập " + field[1] + "."
      );
    }
  });

  if (!/^\d{12}$/.test(String(p.cccd).trim())) {
    throw new Error(
      label + ": Số CCCD phải gồm 12 chữ số."
    );
  }

  if (!/^\d{2}\/\d{2}\/\d{4}$/.test(
    String(p.dob).trim()
  )) {
    throw new Error(
      label + ": Ngày sinh phải có dạng dd/mm/yyyy."
    );
  }
}

/**
 * Tạo văn bản hoàn chỉnh.
 */
function createAuthorization(data) {
  validateData_(data);

  const props = PropertiesService.getScriptProperties();

  const templateId = props.getProperty(
    data.type === "many"
      ? "TEMPLATE_MANY"
      : "TEMPLATE_ONE"
  );

  const folderId = props.getProperty("FOLDER_ID");

  if (!templateId || !folderId) {
    throw new Error(
      "Hệ thống chưa được khởi tạo. Hãy chạy setupSystem()."
    );
  }

  const folder = DriveApp.getFolderById(folderId);

  const code = "UQ-" +
    Utilities.formatDate(
      new Date(),
      CONFIG.TIMEZONE,
      "yyyyMMdd-HHmmss"
    );

  const fileName = "GIAY_UY_QUYEN_" + code;

  // Sao chép mẫu gốc
  const docFile = DriveApp.getFileById(templateId)
    .makeCopy(fileName, folder);

  const doc = DocumentApp.openById(docFile.getId());
  const body = doc.getBody();

  const representative = data.representative;
  const authors = data.authorizers;

  const replacements = {
    "{{NGAY_LAP}}": data.date || Utilities.formatDate(
      new Date(), CONFIG.TIMEZONE, "dd/MM/yyyy"
    ),
    "{{TEN_DUOC_UY_QUYEN}}": representative.name,
    "{{CCCD_DUOC_UY_QUYEN}}": representative.cccd,
    "{{NGAYSINH_DUOC_UY_QUYEN}}": representative.dob,
    "{{NOICUTRU_DUOC_UY_QUYEN}}": representative.address,
    "{{NOI_DUNG_UY_QUYEN}}": data.content,
    "{{THOI_HAN_UY_QUYEN}}": data.duration,
    "{{CHU_KY_UY_QUYEN}}": authors.map(
      p => p.name
    ).join("\n\n"),
    "{{CHU_KY_DUOC_UY_QUYEN}}": representative.name
  };

  if (data.type === "many") {
    const list = authors.map(function(p, i) {
      return (
        "Người ủy quyền " + (i + 1) + ":\n" +
        "Họ và tên: " + p.name + "\n" +
        "Số CCCD: " + p.cccd + "\n" +
        "Ngày sinh: " + p.dob + "\n" +
        "Nơi cư trú: " + p.address
      );
    }).join("\n\n");

    replacements["{{DANH_SACH_UY_QUYEN}}"] = list;
  } else {
    const p = authors[0];

    replacements["{{TEN_UY_QUYEN}}"] = p.name;
    replacements["{{CCCD_UY_QUYEN}}"] = p.cccd;
    replacements["{{NGAYSINH_UY_QUYEN}}"] = p.dob;
    replacements["{{NOICUTRU_UY_QUYEN}}"] = p.address;
  }

  Object.keys(replacements).forEach(function(key) {
    body.replaceText(
      escapeRegex_(key),
      safeReplacement_(replacements[key])
    );
  });

  doc.saveAndClose();

  // Xuất PDF
  const pdfBlob = DriveApp.getFileById(docFile.getId())
    .getAs(MimeType.PDF)
    .setName(fileName + ".pdf");

  const pdfFile = folder.createFile(pdfBlob);

  // Xuất Word DOCX
  const wordBlob = DriveApp.getFileById(docFile.getId())
    .getAs(
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    .setName(fileName + ".docx");

  const wordFile = folder.createFile(wordBlob);

  // Ghi lịch sử, không lưu CCCD hoặc địa chỉ vào bảng lịch sử
  saveHistory_({
    code: code,
    type: data.type === "many"
      ? "Nhiều người ủy quyền cho một người"
      : "Một người ủy quyền cho một người",
    count: authors.length,
    representative: representative.name,
    docUrl: docFile.getUrl(),
    wordUrl: wordFile.getUrl(),
    pdfUrl: pdfFile.getUrl()
  });

  return {
    success: true,
    code: code,
    docUrl: docFile.getUrl(),
    wordUrl: wordFile.getUrl(),
    pdfUrl: pdfFile.getUrl()
  };
}

/**
 * Lưu lịch sử tạo văn bản.
 */
function saveHistory_(item) {
  const sheetId = PropertiesService
    .getScriptProperties()
    .getProperty("SHEET_ID");

  const sh = SpreadsheetApp.openById(sheetId)
    .getSheetByName(CONFIG.SHEET_NAME);

  sh.appendRow([
    new Date(),
    item.code,
    item.type,
    item.count,
    item.representative,
    item.docUrl,
    item.wordUrl,
    item.pdfUrl
  ]);
}

/**
 * Tránh lỗi khi thay thế văn bản.
 */
function escapeRegex_(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function safeReplacement_(value) {
  return String(value == null ? "" : value)
    .replace(/\$/g, "$$$$");
}
