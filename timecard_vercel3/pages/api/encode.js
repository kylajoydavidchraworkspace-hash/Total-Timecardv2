import formidable from 'formidable';
import ExcelJS from "exceljs";
export const config = { api: { bodyParser:false } };

function parse(req){
  return new Promise((resolve,reject)=>{
    const form = formidable({multiples:false});
    form.parse(req,(err,fields,files)=>{
      if(err) reject(err);
      else resolve({fields,files});
    });
  });
}

function excelToDate(v){
  if(!v) return null;
  if(v instanceof Date) return v;
  if(typeof v === "number") return new Date((v - 25569) * 86400 * 1000);
  if(typeof v === "string") return new Date(v);
  if(v.text) return new Date(v.text);
  return null;
}

function pickPunches(a){
  const n=a.length;
  if(n>=4) return [a[0],a[1],a[2],a[3]];
  if(n===3) return [a[0],a[1],null,a[2]];
  if(n===2) return [a[0],null,null,a[1]];
  if(n===1) return [a[0],null,null,null];
  return [null,null,null,null];
}

function timeStr(d){
  if(!d) return "";
  return d.toTimeString().split(" ")[0];
}

export default async function handler(req,res){
  try{
    const {files}=await parse(req);
    const txn=files.transaction;
    const tpl=files.template;
    if(!txn||!tpl) return res.status(400).send("Missing files");

    const wbTxn=new ExcelJS.Workbook();
    await wbTxn.xlsx.readFile(txn.filepath);
    const sh=wbTxn.worksheets[0];

    let headers={};
    sh.getRow(1).eachCell((c,i)=>headers[String(c.value).toLowerCase()]=i);

    const idCol=headers["employee id"]||headers["id"]||headers["emp id"];
    const tsCol=headers["timestamp"];
    const dateCol=headers["date"];
    const timeCol=headers["time"];
    const nameCol=headers["employee name"];

    const lookup={};
    const names={};

    sh.eachRow((row,rn)=>{
      if(rn===1) return;
      const emp=row.getCell(idCol).value;
      if(!emp) return;
      const empId=String(emp).trim();

      let dt=null;
      if(tsCol) dt=excelToDate(row.getCell(tsCol).value);
      else{
        const d=excelToDate(row.getCell(dateCol).value);
        const t=excelToDate(row.getCell(timeCol).value);
        if(d&&t) dt=new Date(d.getFullYear(),d.getMonth(),d.getDate(),t.getHours(),t.getMinutes(),t.getSeconds());
        else dt=d;
      }
      if(!dt) return;

      const key=empId+"|"+dt.toISOString().slice(0,10);
      lookup[key]=lookup[key]||[];
      lookup[key].push(dt);

      if(nameCol){
        const nm=row.getCell(nameCol).value;
        if(nm) names[empId]=String(nm);
      }
    });

    Object.keys(lookup).forEach(k=>lookup[k].sort((a,b)=>a-b));

    const wbTpl=new ExcelJS.Workbook();
    await wbTpl.xlsx.readFile(tpl.filepath);
    const s2=wbTpl.worksheets[0];

    let th={};
    s2.getRow(1).eachCell((c,i)=>th[String(c.value).toLowerCase()]=i);

    const cEmp=th["employee id"];
    const cFirst=th["first name"];
    const cDate=th["date"];
    const cWday=th["weekday"];
    const cIn=th["clock in"];
    const cLO=th["lunch out"];
    const cLI=th["lunch in"];
    const cOut=th["clock out"];

    s2.eachRow((row,rn)=>{
      if(rn===1) return;
      const emp=row.getCell(cEmp).value;
      const d=excelToDate(row.getCell(cDate).value);
      if(!emp||!d) return;
      const empId=String(emp).trim();
      const key=empId+"|"+d.toISOString().slice(0,10);
      const arr=lookup[key]||[];
      const [inn,lout,lin,outt]=pickPunches(arr);

      if(cFirst){
        const full=names[empId]||"";
        row.getCell(cFirst).value=full?full.split(" ")[0]:"";
      }
      if(cWday) row.getCell(cWday).value=d.toLocaleDateString("en-US",{weekday:"long"});

      if(cIn) row.getCell(cIn).value=timeStr(inn);
      if(cLO) row.getCell(cLO).value=timeStr(lout);
      if(cLI) row.getCell(cLI).value=timeStr(lin);
      if(cOut) row.getCell(cOut).value=timeStr(outt);
    });

    const buf=await wbTpl.xlsx.writeBuffer();
    res.setHeader("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    res.setHeader("Content-Disposition","attachment; filename=Total_Timecard_encoded.xlsx");
    res.send(Buffer.from(buf));
  }catch(e){
    console.error(e);
    res.status(500).send("Error");
  }
}
