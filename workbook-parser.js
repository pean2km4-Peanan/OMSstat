(function(root,factory){
  const api=factory(root);
  if(typeof module==="object"&&module.exports)module.exports=api;
  else root.OMSWorkbookParser=api;
})(typeof globalThis!=="undefined"?globalThis:this,function(root){
"use strict";
const window=root;
const XLSX=root.XLSX;
function normHeader(v){return String(v==null?"":v).toLowerCase().replace(/[\s_.:：\/()（）-]/g,"").replace(/\u200b/g,"")}
const LOW_ALIASES={year:["ปีพ.ศ.","พ.ศ.","ปีที่รายงาน","ปี","reportyear","year"],date:["วันที่ที่รับแจ้งไฟฟ้าดับ","วันที่รับแจ้งไฟฟ้าดับ","วันที่เกิดเหตุ","วันที่ไฟดับ","วันที่/เวลาไฟดับ","วันที่","date"],time:["เวลาที่รับแจ้งไฟดับ","เวลาเกิดเหตุ","เวลาไฟดับ","เวลา","time"],office:["การไฟฟ้ารับผิดชอบ","การไฟฟ้า","กฟฟ.","สำนักงาน","หน่วยงาน","office"],area:["พื้นที่จุดเกิดเหตุ","พื้นที่/อุปกรณ์","พื้นที่เกิดเหตุ","สถานที่จุดเกิดเหตุ","พื้นที่","สถานที่/อุปกรณ์","อุปกรณ์","area"],weather:["สภาพอากาศ","อากาศ","weather"],minutes:["ระยะเวลาที่ไฟดับ","รวมเวลาที่ไฟดับ","รวมเวลาไฟดับ","ระยะเวลาดับ","ระยะเวลา","นาที","minutes"],cause:["สาเหตุไฟดับ","สาเหตุ","cause"],repair:["รายละเอียดการแก้ไข","วิธีแก้ไข","การแก้ไข","repair"],id:["เลขใบสั่ง","เลขที่ใบสั่ง","หมายเลขใบสั่ง","รหัสรายการ","รหัสเหตุการณ์","รหัส","ลำดับ","no","id"]};
const HIGH_ALIASES={id:["หมายเลขเหตุการณ์","เลขที่เหตุการณ์","id"],outageDate:["วันที่/เวลาไฟดับ","วันที่เวลาไฟดับ","วันเวลาไฟดับ","วันที่เกิดเหตุ"],time:["เวลา"],minutes:["รวมเวลาไฟดับขั้นสุดท้าย(นาที)","รวมเวลาไฟดับขั้นสุดท้าย","ระยะเวลาไฟดับ(นาที)","ระยะเวลาไฟดับ","minutes"],equipment:["รหัสอุปกรณ์ที่ทำงาน","อุปกรณ์ที่ทำงาน","รหัสอุปกรณ์"],feeder:["ฟีดเดอร์","feeder"],status:["สถานะ"],phase:["เฟส"],cause:["สาเหตุย่อย","สาเหตุ"],certainty:["ทราบสาเหตุ"],office:["กฟฟ.รับผิดชอบ","การไฟฟ้ารับผิดชอบ","การไฟฟ้า"],weather:["สภาพอากาศ"],impacted:["ผชฟ.ถูกกระทบ(ราย)","ผู้ใช้ไฟถูกกระทบ(ราย)","ผู้ใช้ไฟที่ได้รับผลกระทบ"],place:["สถานที่จุดเกิดเหตุ"],repair:["รายละเอียดการแก้ไข"],load:["ค่าโหลด(mw)"],eventType:["ประเภทเหตุการณ์"]};
function mapHeaders(row,aliases){const norm=row.map(normHeader),out={};for(const [key,alts] of Object.entries(aliases)){const needles=alts.map(normHeader);let i=norm.findIndex(x=>x&&needles.includes(x));if(i<0&&key!=="id")i=norm.findIndex(x=>x&&needles.some(n=>n.length>=4&&x.includes(n)));if(i>=0)out[key]=i}return out}
function readSheetRows(wb,kind){let best=null;for(const name of wb.SheetNames){const ws=wb.Sheets[name],rows=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:"",blankrows:false});for(let i=0;i<Math.min(rows.length,25);i++){const m=mapHeaders(rows[i],kind==="low"?LOW_ALIASES:HIGH_ALIASES),score=Object.keys(m).length;if(!best||score>best.score)best={name,rows,map:m,headerRow:i,score}}}if(!best||best.score<(kind==="low"?3:4)){const name=wb.SheetNames.find(n=>wb.Sheets[n]);if(!name)throw new Error("ไม่พบชีตข้อมูลในไฟล์");best={name,rows:XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,raw:true,defval:"",blankrows:false}),map:{},headerRow:-1,score:0}}return best}
function cell(row,map,key,fallback){const i=map[key];return i==null?"":(row[i]??"")}
function valueText(v){if(v==null)return"";if(v instanceof Date&&!isNaN(v))return[v.getFullYear(),String(v.getMonth()+1).padStart(2,"0"),String(v.getDate()).padStart(2,"0")].join("-");return String(v).trim()}
function beYear(y){let n=Number(y);if(!Number.isFinite(n))return"";if(n>=2400)return String(Math.round(n));if(n>=1900)return String(Math.round(n+543));if(n>=40)return String(Math.round(n+2500));if(n>0)return String(Math.round(n+2000+543));return""}
const THAI_MONTHS = {
  "มค":1,"มกราคม":1,"กพ":2,"กุมภาพันธ์":2,"มีค":3,"มีนาคม":3,
  "เมย":4,"เมษายน":4,"พค":5,"พฤษภาคม":5,"มิย":6,"มิถุนายน":6,
  "กค":7,"กรกฎาคม":7,"สค":8,"สิงหาคม":8,"กย":9,"กันยายน":9,
  "ตค":10,"ตุลาคม":10,"พย":11,"พฤศจิกายน":11,"ธค":12,"ธันวาคม":12
};
function parseDateValue(v,yearHint){
  let y,m,d;
  if(v instanceof Date&&!isNaN(v)){
    y=v.getFullYear();m=v.getMonth()+1;d=v.getDate();
  }else if(typeof v==="number"&&window.XLSX?.SSF?.parse_date_code){
    const p=XLSX.SSF.parse_date_code(v);if(p){y=p.y;m=p.m;d=p.d}
  }else{
    const s=valueText(v).replace(/[๐-๙]/g,ch=>String(ch.charCodeAt(0)-0x0e50));
    let z=s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
    if(z){y=+z[1];m=+z[2];d=+z[3]}
    else{
      z=s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})/);
      if(z){d=+z[1];m=+z[2];y=+z[3];if(m>12&&d<=12){const day=m;m=d;d=day}}
      else{
        z=s.match(/^(\d{1,2})[\s/\-]+([ก-๙.]+)[\s/\-]+(\d{2,4})(?=$|\s|T)/);
        if(z){d=+z[1];m=THAI_MONTHS[z[2].replace(/\./g,"")];y=+z[3]}
      }
    }
  }
  if(!y||!m||!d)return{iso:"",year:beYear(yearHint)};
  if(y<100)y=y>=40?y+2500:y+2000;
  if(y>=2400)y-=543;
  if(y<1000||y+543>9999)return{iso:"",year:beYear(yearHint)};
  const dt=new Date(Date.UTC(y,m-1,d));
  if(dt.getUTCFullYear()!==y||dt.getUTCMonth()+1!==m||dt.getUTCDate()!==d)return{iso:"",year:beYear(yearHint)};
  return{iso:[y,String(m).padStart(2,"0"),String(d).padStart(2,"0")].join("-"),year:beYear(yearHint)||String(y+543)};
}
function timeText(v,fallback){let x=v;if(x==null||x==="")x=fallback;if(x instanceof Date&&!isNaN(x))return String(x.getHours()).padStart(2,"0")+":"+String(x.getMinutes()).padStart(2,"0");if(typeof x==="number"&&x>=0&&x<1){const mins=Math.round(x*1440);return String(Math.floor(mins/60)%24).padStart(2,"0")+":"+String(mins%60).padStart(2,"0")}const s=valueText(x);const m=s.match(/(?:T|\s)(\d{1,2}:\d{2})(?::\d{2})?$/)||s.match(/^(\d{1,2}:\d{2})(?::\d{2})?$/);if(!m)return "";const [hours,minutes]=m[1].split(":").map(Number);return hours<24&&minutes<60?m[1].padStart(5,"0"):""}
function numberValue(v){if(v==null||v==="")return null;if(typeof v==="number")return Number.isFinite(v)?v:null;const s=String(v).replace(/,/g,"").trim();const m=s.match(/^(\d+):(\d{1,2})(?::(\d{1,2}))?$/);if(m)return Number(m[1])*60+Number(m[2])+Number(m[3]||0)/60;const n=Number(s);if(Number.isFinite(n))return n;const h=s.match(/(\d+(?:\.\d+)?)\s*ชั่วโมง/),mi=s.match(/(\d+(?:\.\d+)?)\s*นาที/);return h||mi?Number(h?.[1]||0)*60+Number(mi?.[1]||0):null}
function cleanCell(v){return valueText(v).replace(/\s+/g," ").trim()}
function parseLowWorkbook(wb){const chosen=readSheetRows(wb,"low");if(chosen.map.date==null||chosen.map.office==null)return[];const map=chosen.map,rows=chosen.rows,indices=Object.keys(map).length?map:{year:0,date:1,time:2,office:3,area:4,weather:5,minutes:6,cause:7,repair:8,id:9},out=[];for(let i=chosen.headerRow+1;i<rows.length;i++){const r=rows[i];if(!r||!r.some(v=>cleanCell(v)))continue;const rawDate=cell(r,indices,"date",1),d=parseDateValue(rawDate,cell(r,indices,"year",0));if(!d.iso)continue;const rec={id:cleanCell(cell(r,indices,"id",9))||"lv-"+encodeURIComponent(chosen.name)+"-"+d.iso+"-"+i,source:"แรงต่ำ",reportYear:d.year||beYear(cell(r,indices,"year",0)),date:d.iso,time:timeText(cell(r,indices,"time",2),rawDate),office:cleanCell(cell(r,indices,"office",3)),area:cleanCell(cell(r,indices,"area",4)),feeder:"",status:"",phase:"",cause:cleanCell(cell(r,indices,"cause",7)),causeCertainty:"",weather:cleanCell(cell(r,indices,"weather",5)),impacted:null,place:"",repair:cleanCell(cell(r,indices,"repair",8)),minutes:numberValue(cell(r,indices,"minutes",6)),load:null,eventType:"ไฟฟ้าขัดข้อง"};out.push(rec)}return out}
function parseHighWorkbook(wb){const chosen=readSheetRows(wb,"high"),map=chosen.map,rows=chosen.rows,indices=Object.keys(map).length?map:{id:0,outageDate:2,time:3,minutes:6,equipment:7,feeder:8,status:9,phase:10,cause:11,certainty:12,office:13,weather:14,impacted:15,place:16,repair:17,load:18,eventType:19},out=[];for(let i=chosen.headerRow+1;i<rows.length;i++){const r=rows[i];if(!r||!r.some(v=>cleanCell(v)))continue;const id=cleanCell(cell(r,indices,"id",0)),kind=cleanCell(cell(r,indices,"eventType",19));if(/^(รวม|total)$/i.test(id)||/^(รวม|total)$/i.test(kind))continue;const rawDate=cell(r,indices,"outageDate",2),d=parseDateValue(rawDate,"");if(!d.iso)continue;out.push({id:id||"hv-"+encodeURIComponent(chosen.name)+"-"+d.iso+"-"+i,source:"แรงสูง",reportYear:d.year,date:d.iso,time:timeText(cell(r,indices,"time",3),rawDate),office:cleanCell(cell(r,indices,"office",13)),area:cleanCell(cell(r,indices,"equipment",7)),feeder:cleanCell(cell(r,indices,"feeder",8)),status:cleanCell(cell(r,indices,"status",9)),phase:cleanCell(cell(r,indices,"phase",10)),cause:cleanCell(cell(r,indices,"cause",11)),causeCertainty:cleanCell(cell(r,indices,"certainty",12)),weather:cleanCell(cell(r,indices,"weather",14)),impacted:numberValue(cell(r,indices,"impacted",15)),place:cleanCell(cell(r,indices,"place",16)),repair:cleanCell(cell(r,indices,"repair",17)),minutes:numberValue(cell(r,indices,"minutes",6)),load:numberValue(cell(r,indices,"load",18)),eventType:kind||"ไฟฟ้าขัดข้อง"})}return out}
async function parseWorkbookFile(file,kind){const wb=XLSX.read(await file.arrayBuffer(),{type:"array",cellDates:true});let records=[];for(const name of wb.SheetNames){const one={SheetNames:[name],Sheets:{[name]:wb.Sheets[name]}};try{records=records.concat(kind==="low"?parseLowWorkbook(one):parseHighWorkbook(one))}catch(e){if(wb.SheetNames.length===1)throw e}}const dedup=new Map();for(const r of records){const key=String(r.source)+"|"+String(r.reportYear||"")+"|"+String(r.id||"");dedup.set(key,r)}return[...dedup.values()]}

async function parseFile(file,kind){
 if(kind!=="low"&&kind!=="high")throw new Error("ประเภทไฟล์ไม่ถูกต้อง");
 if(!file||typeof file.arrayBuffer!=="function")throw new Error("กรุณาเลือกไฟล์ Excel");
 if(!XLSX)throw new Error("โหลดตัวอ่านไฟล์ Excel ไม่สำเร็จ กรุณารีเฟรชหน้า");
 return parseWorkbookFile(file,kind);
}
return Object.freeze({parseFile,parseLowWorkbook,parseHighWorkbook,parseDateValue,numberValue});
});
