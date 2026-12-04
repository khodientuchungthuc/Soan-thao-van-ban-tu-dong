const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, AlignmentType, BorderStyle, VerticalAlign } = require("docx");
const PDFDocument = require("pdfkit");
const { google } = require("googleapis");
const { Readable } = require("stream");
const fs = require("fs");
const path = require("path");

const FONT_PATH = path.join(process.cwd(), "fonts", "NotoSans-Regular.ttf");
const FONT_BOLD_PATH = path.join(process.cwd(), "fonts", "NotoSans-Bold.ttf");

function send(res, status, body) { res.status(status).json(body); }
function clean(value) { return String(value == null ? "" : value).trim(); }
function validatePerson(p, label) {
  if (!p || !clean(p.name) || !/^\d{12}$/.test(clean(p.cccd)) ||
      !/^\d{2}\/\d{2}\/\d{4}$/.test(clean(p.dob)) || !clean(p.address)) {
    throw new Error(`${label}: cần đủ họ tên, CCCD 12 số, ngày sinh dd/mm/yyyy và nơi cư trú.`);
  }
}
function validate(data) {
  if (!data || !["authorization", "statement", "commitment"].includes(data.documentType)) {
    throw new Error("Loại giấy tờ không hợp lệ.");
  }
  if (data.documentType === "authorization") {
    if (!["one", "many"].includes(data.type) || !Array.isArray(data.authorizers)) throw new Error("Hình thức ủy quyền không hợp lệ.");
    const n = data.authorizers.length;
    if (data.type === "one" && n !== 1) throw new Error("Hình thức một người phải có đúng 1 người ủy quyền.");
    if (data.type === "many" && (n < 2 || n > 20)) throw new Error("Hình thức nhiều người yêu cầu từ 2 đến 20 người ủy quyền.");
    data.authorizers.forEach((x,i) => validatePerson(x, `Người ủy quyền ${i+1}`));
    validatePerson(data.representative, "Người được ủy quyền");
    if (!clean(data.content) || !clean(data.duration)) throw new Error("Cần nhập nội dung và thời hạn ủy quyền.");
  } else {
    validatePerson(data.person, "Người làm đơn");
    if (data.documentType === "statement" && !clean(data.statement)) throw new Error("Chưa nhập nội dung tường trình.");
    if (data.documentType === "commitment" && !clean(data.commitment)) throw new Error("Chưa nhập nội dung cam kết.");
  }
}
function codeNow() {
  const d = new Date();
  const a = new Intl.DateTimeFormat("en-CA", {timeZone:"Asia/Ho_Chi_Minh",year:"numeric",month:"2-digit",day:"2-digit",hour:"2-digit",minute:"2-digit",second:"2-digit",hourCycle:"h23"}).formatToParts(d).reduce((o,x)=>(o[x.type]=x.value,o),{});
  return `VB-${a.year}${a.month}${a.day}-${a.hour}${a.minute}${a.second}`;
}
function para(text, opts={}) {
  return new Paragraph({
    alignment: opts.align || AlignmentType.LEFT,
    spacing: {before:opts.before||0,after:opts.after==null?100:opts.after,line:300},
    children:[new TextRun({text:String(text),bold:!!opts.bold,italics:!!opts.italics,size:opts.size||24,font:"Times New Roman"})]
  });
}
function signatureCell(title, names) {
  const no = {style:BorderStyle.NONE,size:0,color:"FFFFFF"};
  return new TableCell({
    width:{size:50,type:WidthType.PERCENTAGE},verticalAlign:VerticalAlign.TOP,
    borders:{top:no,bottom:no,left:no,right:no},margins:{top:100,bottom:100,left:100,right:100},
    children:[
      new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:title,bold:true,size:22,font:"Times New Roman"})]}),
      new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:"(Ký và ghi rõ họ tên)",italics:true,size:20,font:"Times New Roman"})]}),
      para(" ",{after:1600}),
      new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:names,size:21,font:"Times New Roman"})]})
    ]
  });
}
function buildContent(data, code) {
  const children = [
    para("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",{align:AlignmentType.CENTER,bold:true,size:26,after:30}),
    para("Độc lập - Tự do - Hạnh phúc",{align:AlignmentType.CENTER,bold:true,size:24,after:30}),
    para("____________________________",{align:AlignmentType.CENTER,after:220}),
    para(data.documentType==="authorization"?"GIẤY ỦY QUYỀN":data.documentType==="statement"?"ĐƠN TƯỜNG TRÌNH":"BẢN CAM KẾT",{align:AlignmentType.CENTER,bold:true,size:32,after:250})
  ];
  if (data.documentType === "authorization") {
    children.push(para(`Hôm nay, ngày ${clean(data.date)||"...../...../........"}, chúng tôi gồm có:`));
    children.push(para("I. BÊN ỦY QUYỀN",{bold:true,before:100}));
    data.authorizers.forEach((x,i)=>{
      if(data.type==="many") children.push(para(`Người ủy quyền ${i+1}:`,{bold:true,before:70}));
      children.push(para(`Họ và tên: ${clean(x.name)}`),para(`Số CCCD: ${clean(x.cccd)}`),para(`Ngày sinh: ${clean(x.dob)}`),para(`Nơi cư trú: ${clean(x.address)}`));
    });
    const r=data.representative;
    children.push(para("II. BÊN ĐƯỢC ỦY QUYỀN",{bold:true,before:150}));
    children.push(para(`Họ và tên: ${clean(r.name)}`),para(`Số CCCD: ${clean(r.cccd)}`),para(`Ngày sinh: ${clean(r.dob)}`),para(`Nơi cư trú: ${clean(r.address)}`));
    children.push(para("III. NỘI DUNG ỦY QUYỀN",{bold:true,before:150}),para(clean(data.content)));
    children.push(para("IV. THỜI HẠN ỦY QUYỀN",{bold:true,before:120}),para(clean(data.duration)));
    children.push(para("Các bên xác nhận thông tin nêu trên là đúng và ký tên dưới đây.",{after:250}));
    children.push(new Table({width:{size:100,type:WidthType.PERCENTAGE},columnWidths:[4500,4500],rows:[new TableRow({cantSplit:true,children:[
      signatureCell("NGƯỜI ỦY QUYỀN",data.authorizers.map(x=>clean(x.name)).join("\n")),
      signatureCell("NGƯỜI ĐƯỢC ỦY QUYỀN",clean(r.name))
    ]})]}));
  } else {
    const x=data.person;
    children.push(para(`Hôm nay, ngày ${clean(data.date)||"...../...../........"}, tôi làm văn bản này với thông tin như sau:`,{after:150}));
    children.push(para(`Tôi là: ${clean(x.name)}`),para(`CCCD: ${clean(x.cccd)}`),para(`Ngày tháng năm sinh: ${clean(x.dob)}`),para(`Nơi cư trú: ${clean(x.address)}`));
    if(data.documentType==="statement") {
      children.push(para("NAY TÔI LÀM ĐƠN NÀY TƯỜNG TRÌNH VỀ SỰ VIỆC SAU:",{bold:true,before:160}));
      children.push(para(clean(data.statement),{after:160}));
      if(clean(data.commitment)) {
        children.push(para("NỘI DUNG CAM KẾT",{bold:true,before:130}));
        children.push(para(clean(data.commitment)));
      }
    } else {
      children.push(para("NỘI DUNG CAM KẾT:",{bold:true,before:160}));
      children.push(para(clean(data.commitment),{after:180}));
    }
    children.push(para("Tôi xin cam đoan những nội dung trình bày trên là đúng sự thật và chịu trách nhiệm về nội dung đã khai.",{before:120,after:250}));
    children.push(para("NGƯỜI LÀM ĐƠN / NGƯỜI CAM KẾT",{align:AlignmentType.CENTER,bold:true,after:20}));
    children.push(para("(Ký và ghi rõ họ tên)",{align:AlignmentType.CENTER,italics:true,after:1600}));
    children.push(para(clean(x.name),{align:AlignmentType.CENTER}));
  }
  return children;
}
async function createDocx(data, code) {
  const doc=new Document({
    creator:"Hệ thống soạn thảo văn bản",
    title:`${data.documentType}-${code}`,
    styles:{default:{document:{run:{font:"Times New Roman",size:24},paragraph:{spacing:{line:300,after:100}}}}},
    sections:[{properties:{page:{margin:{top:850,right:850,bottom:850,left:1000}}},children:buildContent(data,code)}]
  });
  return Packer.toBuffer(doc);
}
async function createPdf(data, code) {
  return new Promise((resolve,reject)=>{
    const doc=new PDFDocument({size:"A4",margins:{top:55,bottom:55,left:65,right:55},bufferPages:true});
    const chunks=[];doc.on("data",c=>chunks.push(c));doc.on("end",()=>resolve(Buffer.concat(chunks)));doc.on("error",reject);
    const regular=fs.existsSync(FONT_PATH)?FONT_PATH:"Helvetica";
    const bold=fs.existsSync(FONT_BOLD_PATH)?FONT_BOLD_PATH:regular;
    doc.registerFont("VN",regular);doc.registerFont("VN-Bold",bold);
    const width=doc.page.width-doc.page.margins.left-doc.page.margins.right;
    const center=(t,f="VN",s=12)=>{doc.font(f).fontSize(s).text(t,{align:"center",width});doc.moveDown(.3);};
    const left=(t,b=false,after=.25)=>{doc.font(b?"VN-Bold":"VN").fontSize(11).text(t,{width,lineGap:3});doc.moveDown(after);};
    center("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM","VN-Bold",13);
    center("Độc lập - Tự do - Hạnh phúc","VN-Bold",12);
    center("____________________________","VN",10);doc.moveDown(.6);
    const title=data.documentType==="authorization"?"GIẤY ỦY QUYỀN":data.documentType==="statement"?"ĐƠN TƯỜNG TRÌNH":"BẢN CAM KẾT";
    center(title,"VN-Bold",16);doc.moveDown(.5);
    if(data.documentType==="authorization"){
      left(`Hôm nay, ngày ${clean(data.date)||"...../...../........"}, chúng tôi gồm có:`);
      left("I. BÊN ỦY QUYỀN",true);
      data.authorizers.forEach((x,i)=>{
        if(data.type==="many")left(`Người ủy quyền ${i+1}:`,true,.15);
        left(`Họ và tên: ${clean(x.name)}`,false,.15);left(`Số CCCD: ${clean(x.cccd)}`,false,.15);
        left(`Ngày sinh: ${clean(x.dob)}`,false,.15);left(`Nơi cư trú: ${clean(x.address)}`,false,.35);
      });
      const r=data.representative;left("II. BÊN ĐƯỢC ỦY QUYỀN",true);
      left(`Họ và tên: ${clean(r.name)}`,false,.15);left(`Số CCCD: ${clean(r.cccd)}`,false,.15);
      left(`Ngày sinh: ${clean(r.dob)}`,false,.15);left(`Nơi cư trú: ${clean(r.address)}`,false,.35);
      left("III. NỘI DUNG ỦY QUYỀN",true);left(clean(data.content),false,.35);
      left("IV. THỜI HẠN ỦY QUYỀN",true);left(clean(data.duration),false,.5);
      left("Các bên xác nhận thông tin nêu trên là đúng và ký tên dưới đây.",false,.8);
      const y=doc.y,col=width/2,x0=doc.page.margins.left;
      doc.font("VN-Bold").fontSize(10).text("NGƯỜI ỦY QUYỀN",x0,y,{width:col,align:"center"});
      doc.text("NGƯỜI ĐƯỢC ỦY QUYỀN",x0+col,y,{width:col,align:"center"});
      doc.font("VN").fontSize(9).text("(Ký và ghi rõ họ tên)",x0,y+16,{width:col,align:"center"});
      doc.text("(Ký và ghi rõ họ tên)",x0+col,y+16,{width:col,align:"center"});
      const namesY=y+125;
      doc.text(data.authorizers.map(x=>clean(x.name)).join("\n"),x0+5,namesY,{width:col-10,align:"center"});
      doc.text(clean(r.name),x0+col+5,namesY,{width:col-10,align:"center"});
    } else {
      const x=data.person;
      left(`Hôm nay, ngày ${clean(data.date)||"...../...../........"}, tôi làm văn bản này với thông tin như sau:`);
      left(`Tôi là: ${clean(x.name)}`,false,.15);left(`CCCD: ${clean(x.cccd)}`,false,.15);
      left(`Ngày tháng năm sinh: ${clean(x.dob)}`,false,.15);left(`Nơi cư trú: ${clean(x.address)}`,false,.45);
      if(data.documentType==="statement"){
        left("NAY TÔI LÀM ĐƠN NÀY TƯỜNG TRÌNH VỀ SỰ VIỆC SAU:",true);
        left(clean(data.statement),false,.4);
        if(clean(data.commitment)){left("NỘI DUNG CAM KẾT",true);left(clean(data.commitment));}
      }else{left("NỘI DUNG CAM KẾT:",true);left(clean(data.commitment),false,.5);}
      left("Tôi xin cam đoan những nội dung trình bày trên là đúng sự thật và chịu trách nhiệm về nội dung đã khai.",false,.8);
      center("NGƯỜI LÀM ĐƠN / NGƯỜI CAM KẾT","VN-Bold",11);
      center("(Ký và ghi rõ họ tên)","VN",9);
      doc.moveDown(5);center(clean(x.name),"VN",11);
    }
    doc.end();
  });
}
async function googleSave(data, code, docxBuffer, pdfBuffer) {
  const raw=process.env.GOOGLE_SERVICE_ACCOUNT_JSON,folderId=process.env.GOOGLE_DRIVE_FOLDER_ID,sheetId=process.env.GOOGLE_SHEET_ID;
  if(!raw||!folderId)return {saved:false};
  const credentials=JSON.parse(raw);
  const auth=new google.auth.GoogleAuth({credentials,scopes:["https://www.googleapis.com/auth/drive","https://www.googleapis.com/auth/spreadsheets"]});
  const drive=google.drive({version:"v3",auth});
  const upload=async(name,mimeType,buffer)=> (await drive.files.create({
    requestBody:{name,mimeType,parents:[folderId]},media:{mimeType,body:Readable.from(buffer)},fields:"id"
  })).data;
  const [word,pdf]=await Promise.all([
    upload(`${code}.docx`,"application/vnd.openxmlformats-officedocument.wordprocessingml.document",docxBuffer),
    upload(`${code}.pdf`,"application/pdf",pdfBuffer)
  ]);
  if(sheetId){
    const sheets=google.sheets({version:"v4",auth});
    await sheets.spreadsheets.values.append({spreadsheetId:sheetId,range:"LichSu!A:G",valueInputOption:"USER_ENTERED",
      requestBody:{values:[[new Date().toISOString(),code,data.documentType,data.authorizers?.length||1,
        data.documentType==="authorization"?clean(data.representative.name):clean(data.person.name),word.id,pdf.id]]}});
  }
  return {saved:true,folderUrl:`https://drive.google.com/drive/folders/${folderId}`};
}
module.exports=async(req,res)=>{
  if(req.method!=="POST")return send(res,405,{error:"Chỉ hỗ trợ phương thức POST."});
  try{
    const data=req.body||{};validate(data);
    const code=codeNow();
    const [wordBuffer,pdfBuffer]=await Promise.all([createDocx(data,code),createPdf(data,code)]);
    let saved={saved:false};
    try{saved=await googleSave(data,code,wordBuffer,pdfBuffer);}
    catch(e){console.error("Google save error:",e);return send(res,500,{error:"Đã tạo nội dung nhưng không lưu được Google Drive/Sheets: "+e.message});}
    return send(res,200,{code,wordBase64:wordBuffer.toString("base64"),pdfBase64:pdfBuffer.toString("base64"),
      savedToDrive:saved.saved,driveFolderUrl:saved.folderUrl||null});
  }catch(e){console.error(e);return send(res,400,{error:e.message||"Không thể tạo văn bản."});}
};
