const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, BorderStyle, VerticalAlign } = require("docx");
const PDFDocument = require("pdfkit");
const { google } = require("googleapis");
const { Readable } = require("stream");
const fs = require("fs");
const path = require("path");
const FONT_PATH = path.join(process.cwd(), "fonts", "NotoSans-Regular.ttf");
const FONT_BOLD_PATH = path.join(process.cwd(), "fonts", "NotoSans-Bold.ttf");
const clean = v => String(v == null ? "" : v).trim();
const pronoun = data => data.type === "many" ? "Chúng tôi" : "Tôi";
function send(res,status,body){res.status(status).json(body);}
function validatePerson(p,label){
 if(!p||!clean(p.name)||!/^\d{12}$/.test(clean(p.cccd))||!/^\d{2}\/\d{2}\/\d{4}$/.test(clean(p.dob))||!clean(p.address))
  throw new Error(`${label}: cần đủ họ tên, CCCD 12 số, ngày sinh dd/mm/yyyy và nơi cư trú.`);
}
function validate(d){
 if(!d||!["authorization","statement"].includes(d.documentType))throw new Error("Loại giấy tờ không hợp lệ.");
 if(!["one","many"].includes(d.type))throw new Error("Hình thức văn bản không hợp lệ.");
 const people=d.documentType==="authorization"?d.authorizers:d.people;
 if(!Array.isArray(people))throw new Error("Thiếu danh sách người lập văn bản.");
 const n=people.length;
 if(d.type==="one"&&n!==1)throw new Error("Hình thức một người phải có đúng 01 người.");
 if(d.type==="many"&&(n<2||n>20))throw new Error("Hình thức nhiều người yêu cầu từ 02 đến 20 người.");
 people.forEach((p,i)=>validatePerson(p,`Người lập văn bản ${i+1}`));
 if(d.documentType==="authorization"){
  validatePerson(d.representative,"Người được ủy quyền");
  if(!clean(d.content)||!clean(d.duration))throw new Error("Cần nhập nội dung và thời hạn ủy quyền.");
 }else if(!clean(d.statement))throw new Error("Chưa nhập nội dung tường trình.");
}
function codeNow(){
 const a=new Intl.DateTimeFormat("en-CA",{timeZone:"Asia/Ho_Chi_Minh",year:"numeric",month:"2-digit",day:"2-digit",hour:"2-digit",minute:"2-digit",second:"2-digit",hourCycle:"h23"}).formatToParts(new Date()).reduce((o,x)=>(o[x.type]=x.value,o),{});
 return `VB-${a.year}${a.month}${a.day}-${a.hour}${a.minute}${a.second}`;
}
function para(text,o={}){return new Paragraph({alignment:o.align||AlignmentType.LEFT,spacing:{before:o.before||0,after:o.after==null?100:o.after,line:300},children:[new TextRun({text:String(text),bold:!!o.bold,italics:!!o.italics,size:o.size||24,font:"Times New Roman"})]});}
function signatureCell(title,names){
 const no={style:BorderStyle.NONE,size:0,color:"FFFFFF"};
 return new TableCell({width:{size:50,type:WidthType.PERCENTAGE},verticalAlign:VerticalAlign.TOP,borders:{top:no,bottom:no,left:no,right:no},margins:{top:100,bottom:100,left:100,right:100},children:[
 new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:title,bold:true,size:22,font:"Times New Roman"})]}),
 new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:"(Ký và ghi rõ họ tên)",italics:true,size:20,font:"Times New Roman"})]}),
 para(" ",{after:1600}),new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({text:names,size:21,font:"Times New Roman"})]})
 ]});
}
const authCommit="Tôi cam kết ủy quyền không có thù lao, không có nghĩa vụ bồi thường của bên được ủy quyền và không liên quan đến việc chuyển quyền sở hữu tài sản, quyền sử dụng bất động sản. Tôi cam kết nội dung ủy quyền là đúng sự thật và tự chịu trách nhiệm trước pháp luật, không khiếu nại, tranh chấp về sau.";
const statementCommit="Tôi cam kết nội dung tường trình trên là đúng sự thật và tự chịu trách nhiệm trước pháp luật về các nội dung đã kê khai. Tôi cam kết không tranh chấp, khiếu nại gì về sau.";
function buildContent(d){
 const p=pronoun(d), people=d.documentType==="authorization"?d.authorizers:d.people;
 const auth=d.documentType==="authorization";
 const children=[
 para("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",{align:AlignmentType.CENTER,bold:true,size:26,after:30}),
 para("Độc lập - Tự do - Hạnh phúc",{align:AlignmentType.CENTER,bold:true,size:24,after:30}),
 para("____________________________",{align:AlignmentType.CENTER,after:220}),
 para(auth?"GIẤY ỦY QUYỀN":"ĐƠN TƯỜNG TRÌNH VÀ CAM KẾT",{align:AlignmentType.CENTER,bold:true,size:32,after:250})
 ];
 children.push(para(`Hôm nay, ngày ${clean(d.date)||"...../...../........"}, ${p.toLowerCase()} gồm:`));
 children.push(para(auth?"I. BÊN ỦY QUYỀN":"THÔNG TIN NGƯỜI TƯỜNG TRÌNH",{bold:true,before:100}));
 people.forEach((x,i)=>{
  if(d.type==="many")children.push(para(`Người ${auth?"ủy quyền":"tường trình"} ${i+1}:`,{bold:true,before:70}));
  children.push(para(`Họ và tên: ${clean(x.name)}`),para(`Số CCCD: ${clean(x.cccd)}`),para(`Ngày sinh: ${clean(x.dob)}`),para(`Nơi cư trú: ${clean(x.address)}`));
 });
 if(auth){
  const r=d.representative;
  children.push(para("II. BÊN ĐƯỢC ỦY QUYỀN",{bold:true,before:150}));
  children.push(para(`Họ và tên: ${clean(r.name)}`),para(`Số CCCD: ${clean(r.cccd)}`),para(`Ngày sinh: ${clean(r.dob)}`),para(`Nơi cư trú: ${clean(r.address)}`));
  children.push(para("III. NỘI DUNG ỦY QUYỀN",{bold:true,before:150}),para(clean(d.content)));
  children.push(para("IV. THỜI HẠN ỦY QUYỀN",{bold:true,before:120}),para(clean(d.duration)));
  children.push(para(authCommit.replace(/^Tôi/,p),{before:150,after:250}));
  children.push(new Table({width:{size:100,type:WidthType.PERCENTAGE},columnWidths:[4500,4500],rows:[new TableRow({cantSplit:true,children:[
   signatureCell(d.type==="many"?"NHỮNG NGƯỜI ỦY QUYỀN":"NGƯỜI ỦY QUYỀN",people.map(x=>clean(x.name)).join("\n")),
   signatureCell("NGƯỜI ĐƯỢC ỦY QUYỀN",clean(r.name))
  ]})]}));
 }else{
  children.push(para("NỘI DUNG TƯỜNG TRÌNH",{bold:true,before:160}),para(clean(d.statement),{after:180}));
  children.push(para(statementCommit.replace(/^Tôi/,p),{before:150,after:250}));
  children.push(para(d.type==="many"?"NHỮNG NGƯỜI TƯỜNG TRÌNH":"NGƯỜI TƯỜNG TRÌNH",{align:AlignmentType.CENTER,bold:true,after:20}));
  children.push(para("(Ký và ghi rõ họ tên)",{align:AlignmentType.CENTER,italics:true,after:1600}));
  people.forEach(x=>children.push(para(clean(x.name),{align:AlignmentType.CENTER})));
 }
 return children;
}
async function createDocx(d){const doc=new Document({creator:"Hệ thống soạn thảo văn bản",title:d.documentType,styles:{default:{document:{run:{font:"Times New Roman",size:24},paragraph:{spacing:{line:300,after:100}}}}},sections:[{properties:{page:{margin:{top:850,right:850,bottom:850,left:1000}}},children:buildContent(d)}]});return Packer.toBuffer(doc);}
async function createPdf(d){
 return new Promise((resolve,reject)=>{
  const doc=new PDFDocument({size:"A4",margins:{top:55,bottom:55,left:65,right:55},bufferPages:true}),chunks=[];
  doc.on("data",c=>chunks.push(c));doc.on("end",()=>resolve(Buffer.concat(chunks)));doc.on("error",reject);
  const regular=fs.existsSync(FONT_PATH)?FONT_PATH:"Helvetica",bold=fs.existsSync(FONT_BOLD_PATH)?FONT_BOLD_PATH:regular;
  doc.registerFont("VN",regular);doc.registerFont("VN-Bold",bold);
  const width=doc.page.width-doc.page.margins.left-doc.page.margins.right;
  const center=(t,f="VN",s=12)=>{doc.font(f).fontSize(s).text(t,{align:"center",width});doc.moveDown(.3);};
  const left=(t,b=false,after=.25)=>{doc.font(b?"VN-Bold":"VN").fontSize(11).text(t,{width,lineGap:3});doc.moveDown(after);};
  const p=pronoun(d),auth=d.documentType==="authorization",people=auth?d.authorizers:d.people;
  center("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM","VN-Bold",13);center("Độc lập - Tự do - Hạnh phúc","VN-Bold",12);center("____________________________","VN",10);
  center(auth?"GIẤY ỦY QUYỀN":"ĐƠN TƯỜNG TRÌNH VÀ CAM KẾT","VN-Bold",16);
  left(`Hôm nay, ngày ${clean(d.date)||"...../...../........"}, ${p.toLowerCase()} gồm:`);
  left(auth?"I. BÊN ỦY QUYỀN":"THÔNG TIN NGƯỜI TƯỜNG TRÌNH",true);
  people.forEach((x,i)=>{if(d.type==="many")left(`Người ${auth?"ủy quyền":"tường trình"} ${i+1}:`,true,.15);left(`Họ và tên: ${clean(x.name)}`,false,.15);left(`Số CCCD: ${clean(x.cccd)}`,false,.15);left(`Ngày sinh: ${clean(x.dob)}`,false,.15);left(`Nơi cư trú: ${clean(x.address)}`,false,.35);});
  if(auth){
   const r=d.representative;left("II. BÊN ĐƯỢC ỦY QUYỀN",true);
   left(`Họ và tên: ${clean(r.name)}`,false,.15);left(`Số CCCD: ${clean(r.cccd)}`,false,.15);left(`Ngày sinh: ${clean(r.dob)}`,false,.15);left(`Nơi cư trú: ${clean(r.address)}`,false,.35);
   left("III. NỘI DUNG ỦY QUYỀN",true);left(clean(d.content),false,.35);left("IV. THỜI HẠN ỦY QUYỀN",true);left(clean(d.duration),false,.4);
   left(authCommit.replace(/^Tôi/,p),false,.6);
   const y=doc.y,col=width/2,x0=doc.page.margins.left;
   doc.font("VN-Bold").fontSize(10).text(d.type==="many"?"NHỮNG NGƯỜI ỦY QUYỀN":"NGƯỜI ỦY QUYỀN",x0,y,{width:col,align:"center"});
   doc.text("NGƯỜI ĐƯỢC ỦY QUYỀN",x0+col,y,{width:col,align:"center"});
   doc.font("VN").fontSize(9).text("(Ký và ghi rõ họ tên)",x0,y+16,{width:col,align:"center"});doc.text("(Ký và ghi rõ họ tên)",x0+col,y+16,{width:col,align:"center"});
   const namesY=y+125;doc.text(people.map(x=>clean(x.name)).join("\n"),x0+5,namesY,{width:col-10,align:"center"});doc.text(clean(r.name),x0+col+5,namesY,{width:col-10,align:"center"});
  }else{
   left("NỘI DUNG TƯỜNG TRÌNH",true);left(clean(d.statement),false,.5);left(statementCommit.replace(/^Tôi/,p),false,.7);
   center(d.type==="many"?"NHỮNG NGƯỜI TƯỜNG TRÌNH":"NGƯỜI TƯỜNG TRÌNH","VN-Bold",11);center("(Ký và ghi rõ họ tên)","VN",9);doc.moveDown(4);
   people.forEach(x=>center(clean(x.name),"VN",11));
  }
  doc.end();
 });
}
async function googleSave(d,code,docxBuffer,pdfBuffer){
 const raw=process.env.GOOGLE_SERVICE_ACCOUNT_JSON,folderId=process.env.GOOGLE_DRIVE_FOLDER_ID,sheetId=process.env.GOOGLE_SHEET_ID;
 if(!raw||!folderId)return {saved:false};
 const credentials=JSON.parse(raw),auth=new google.auth.GoogleAuth({credentials,scopes:["https://www.googleapis.com/auth/drive","https://www.googleapis.com/auth/spreadsheets"]});
 const drive=google.drive({version:"v3",auth});
 const upload=async(name,mimeType,buffer)=>(await drive.files.create({requestBody:{name,mimeType,parents:[folderId]},media:{mimeType,body:Readable.from(buffer)},fields:"id"})).data;
 const [word,pdf]=await Promise.all([upload(`${code}.docx`,"application/vnd.openxmlformats-officedocument.wordprocessingml.document",docxBuffer),upload(`${code}.pdf`,"application/pdf",pdfBuffer)]);
 if(sheetId){const sheets=google.sheets({version:"v4",auth});await sheets.spreadsheets.values.append({spreadsheetId:sheetId,range:"LichSu!A:G",valueInputOption:"USER_ENTERED",requestBody:{values:[[new Date().toISOString(),code,d.documentType,(d.documentType==="authorization"?d.authorizers:d.people).length,d.documentType==="authorization"?clean(d.representative.name):(d.people||[]).map(x=>clean(x.name)).join(", "),word.id,pdf.id]]}});}
 return {saved:true,folderUrl:`https://drive.google.com/drive/folders/${folderId}`};
}
module.exports=async(req,res)=>{
 if(req.method!=="POST")return send(res,405,{error:"Chỉ hỗ trợ phương thức POST."});
 try{
  const data=req.body||{};validate(data);const code=codeNow();
  const [wordBuffer,pdfBuffer]=await Promise.all([createDocx(data),createPdf(data)]);
  let saved={saved:false};
  try{saved=await googleSave(data,code,wordBuffer,pdfBuffer);}catch(e){console.error("Google save error:",e);return send(res,500,{error:"Đã tạo nội dung nhưng không lưu được Google Drive/Sheets: "+e.message});}
  return send(res,200,{code,wordBase64:wordBuffer.toString("base64"),pdfBase64:pdfBuffer.toString("base64"),savedToDrive:saved.saved,driveFolderUrl:saved.folderUrl||null});
 }catch(e){console.error(e);return send(res,400,{error:e.message||"Không thể tạo văn bản."});}
};
⋮⋮⋮⋮⋮⋮⋮⋮
