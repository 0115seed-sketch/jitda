import http from 'node:http';
import { mkdir, readFile, readdir, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { deflateRawSync } from 'node:zlib';

const root = path.dirname(fileURLToPath(import.meta.url));
const port = Number(process.env.PORT || 3000);
const previewMode = process.argv.includes('--preview');
const host = previewMode ? '0.0.0.0' : '127.0.0.1';
const workspaceRoot = path.resolve(process.env.LOCAL_WORKSPACE_DIR || root);
const materialsRoot = path.join(workspaceRoot, '수행자료');
const criteriaRoot = path.join(workspaceRoot, '평가기준');
const metadataRoot = path.join(workspaceRoot, '.local-review-data');
const reviewsPath = path.join(metadataRoot, 'reviews.json');
const gradesPath = path.join(metadataRoot, 'grades.json');
const mappingsPath = path.join(metadataRoot, 'file-student-mappings.json');
const criteriaLinksPath = path.join(metadataRoot, 'assessment-criteria-links.json');
let runtimeAiKey = process.env.UPSTAGE_API_KEY || '';
const maxFileBytes = 100 * 1024 * 1024;
const maxRequestBytes = maxFileBytes + 1024 * 1024;
const analysisRequests = new Map();
const extensions = new Set(['pdf','hwp','hwpx','doc','docx','xls','xlsx','ppt','pptx','txt','md','csv','tsv','png','jpg','jpeg','webp','gif','bmp','tif','tiff','heic','mp4','mov','webm','avi','m4v','mp3','wav','m4a']);
const mimeTypes = { '.html':'text/html; charset=utf-8','.css':'text/css; charset=utf-8','.js':'text/javascript; charset=utf-8','.mjs':'text/javascript; charset=utf-8','.json':'application/json; charset=utf-8','.pdf':'application/pdf' };

function sendJson(res, status, value) {
  res.writeHead(status, { 'content-type':'application/json; charset=utf-8', 'cache-control':'no-store' });
  res.end(JSON.stringify(value));
}

function isLoopbackRequest(req) {
  const host=String(req.headers.host||'').split(':')[0].replace(/^\[|\]$/g,'').toLowerCase();
  if(!['localhost','127.0.0.1','::1'].includes(host))return false;
  if(req.headers.origin){
    try{const origin=new URL(req.headers.origin);if(!['localhost','127.0.0.1','::1'].includes(origin.hostname.toLowerCase()))return false}
    catch{return false}
  }
  return true;
}

async function configureAiKey(req,res) {
  if(previewMode||!isLoopbackRequest(req))return sendJson(res,403,{error:'API 키는 본인 컴퓨터에서 로컬 실행할 때만 설정할 수 있습니다.'});
  if(req.method==='DELETE'){
    runtimeAiKey='';
    return sendJson(res,200,{ok:true,aiConfigured:false});
  }
  if(req.method!=='POST')return sendJson(res,405,{error:'지원하지 않는 요청입니다.'});
  const body=await readJson(req);
  const key=typeof body.apiKey==='string'?body.apiKey.trim():'';
  if(!key)return sendJson(res,400,{error:'Upstage API 키를 입력해 주세요.'});
  if(key.length>4096||/[\r\n\0]/.test(key))return sendJson(res,400,{error:'API 키 형식이 올바르지 않습니다.'});
  runtimeAiKey=key;
  sendJson(res,200,{ok:true,aiConfigured:true,storage:'memory-only'});
}

function crc32(bytes) {
  let crc=0xffffffff;
  for(const byte of bytes){crc^=byte;for(let bit=0;bit<8;bit++)crc=(crc>>>1)^((crc&1)?0xedb88320:0)}
  return (crc^0xffffffff)>>>0;
}

function makeZip(entries) {
  const localParts=[];const centralParts=[];let offset=0;
  for(const [name,contents] of entries){
    const filename=Buffer.from(name,'utf8');const raw=Buffer.from(contents,'utf8');const compressed=deflateRawSync(raw);const checksum=crc32(raw);
    const local=Buffer.alloc(30);local.writeUInt32LE(0x04034b50,0);local.writeUInt16LE(20,4);local.writeUInt16LE(0x0800,6);local.writeUInt16LE(8,8);local.writeUInt32LE(checksum,14);local.writeUInt32LE(compressed.length,18);local.writeUInt32LE(raw.length,22);local.writeUInt16LE(filename.length,26);
    localParts.push(local,filename,compressed);
    const central=Buffer.alloc(46);central.writeUInt32LE(0x02014b50,0);central.writeUInt16LE(20,4);central.writeUInt16LE(20,6);central.writeUInt16LE(0x0800,8);central.writeUInt16LE(8,10);central.writeUInt32LE(checksum,16);central.writeUInt32LE(compressed.length,20);central.writeUInt32LE(raw.length,24);central.writeUInt16LE(filename.length,28);central.writeUInt32LE(offset,42);
    centralParts.push(central,filename);offset+=local.length+filename.length+compressed.length;
  }
  const centralDirectory=Buffer.concat(centralParts);const centralOffset=offset;const end=Buffer.alloc(22);end.writeUInt32LE(0x06054b50,0);end.writeUInt16LE(entries.length,8);end.writeUInt16LE(entries.length,10);end.writeUInt32LE(centralDirectory.length,12);end.writeUInt32LE(centralOffset,16);
  return Buffer.concat([...localParts,centralDirectory,end]);
}

function xmlEscape(value) { return String(value??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;'); }

function excelColumn(index) { let value=index+1;let label='';while(value){const remainder=(value-1)%26;label=String.fromCharCode(65+remainder)+label;value=Math.floor((value-1)/26)}return label; }

function buildGradeWorkbook(assessment) {
  const rows=[['반','학번','이름','채점 완료 파일 수','제출 파일 수','수행평가 점수(100점 만점)'],...assessment.students.map(student=>[student.className,student.studentId,student.name,student.gradedFiles||0,student.totalFiles||0,student.score==null?'':student.score])];
  const sheetRows=rows.map((row,rowIndex)=>`<row r="${rowIndex+1}">${row.map((value,columnIndex)=>{const ref=`${excelColumn(columnIndex)}${rowIndex+1}`;if(typeof value==='number')return`<c r="${ref}" t="n"><v>${value}</v></c>`;return`<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xmlEscape(value)}</t></is></c>`}).join('')}</row>`).join('');
  const sheet=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData>${sheetRows}</sheetData><autoFilter ref="A1:F${rows.length}"/></worksheet>`;
  const book=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${xmlEscape(assessment.name).slice(0,31)}" sheetId="1" r:id="rId1"/></sheets></workbook>`;
  const entries=[
    ['[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'],
    ['_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml',book],
    ['xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'],
    ['xl/worksheets/sheet1.xml',sheet],
  ];
  return makeZip(entries);
}

async function readRequest(req, maximum = maxRequestBytes) {
  const chunks=[]; let size=0;
  for await (const chunk of req) {
    size+=chunk.length;
    if (size>maximum) throw Object.assign(new Error('요청 파일이 너무 큽니다.'),{status:413});
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

async function readJson(req) {
  try { return JSON.parse((await readRequest(req, 2*1024*1024)).toString('utf8')); }
  catch (error) { if (error.status) throw error; throw Object.assign(new Error('요청 내용을 읽지 못했어요.'),{status:400}); }
}

async function readReviews() {
  try { const value=JSON.parse(await readFile(reviewsPath,'utf8')); return value&&typeof value==='object'&&!Array.isArray(value)?value:{}; }
  catch (error) { if(error.code==='ENOENT')return{}; throw error; }
}

async function saveReviews(reviews) {
  await mkdir(metadataRoot,{recursive:true,mode:0o700});
  await writeFile(reviewsPath,JSON.stringify(reviews,null,2),{mode:0o600});
}

async function readGrades() {
  try { const value=JSON.parse(await readFile(gradesPath,'utf8')); return value&&typeof value==='object'&&!Array.isArray(value)?value:{}; }
  catch(error) { if(error.code==='ENOENT')return{}; throw error; }
}

async function readMappings() {
  try { const value=JSON.parse(await readFile(mappingsPath,'utf8')); return value&&typeof value==='object'&&!Array.isArray(value)?value:{}; }
  catch(error) { if(error.code==='ENOENT')return{}; throw error; }
}

async function readCriteriaLinks() {
  try { const value=JSON.parse(await readFile(criteriaLinksPath,'utf8')); return value&&typeof value==='object'&&!Array.isArray(value)?value:{}; }
  catch(error) { if(error.code==='ENOENT')return{}; throw error; }
}

async function saveCriteriaLinks(links) {
  await mkdir(metadataRoot,{recursive:true,mode:0o700});
  await writeFile(criteriaLinksPath,JSON.stringify(links,null,2),{mode:0o600});
}

async function saveMappings(mappings) {
  await mkdir(metadataRoot,{recursive:true,mode:0o700});
  await writeFile(mappingsPath,JSON.stringify(mappings,null,2),{mode:0o600});
}

async function saveGrades(grades) {
  await mkdir(metadataRoot,{recursive:true,mode:0o700});
  await writeFile(gradesPath,JSON.stringify(grades,null,2),{mode:0o600});
}

function parseDelimited(text) {
  if(!text.includes(',')&&!text.includes('\t'))return text.split(/\r?\n/).map(line=>line.trim()).filter(Boolean).map(line=>line.split(/\s+/));
  const rows=[]; let row=[],cell='',quoted=false;
  const delimiter=text.includes('\t')&&!text.split(/\r?\n/,1)[0].includes(',')?'\t':',';
  for(let i=0;i<text.length;i++){
    const char=text[i];
    if(char==='"'){
      if(quoted&&text[i+1]==='"'){cell+='"';i++}else quoted=!quoted;
    }else if(char===delimiter&&!quoted){row.push(cell.trim());cell=''}
    else if((char==='\n'||char==='\r')&&!quoted){if(char==='\r'&&text[i+1]==='\n')i++;row.push(cell.trim());if(row.some(value=>value!==''))rows.push(row);row=[];cell=''}
    else cell+=char;
  }
  row.push(cell.trim());if(row.some(value=>value!==''))rows.push(row);
  return rows;
}

function normalizeClassName(value,studentId='') {
  const raw=String(value||'').trim();
  const match=raw.match(/^(\d+)\s*학년\s*(\d+)\s*반$/)||raw.match(/^(\d+)\s*[-–—/_]\s*(\d+)$/);
  if(match)return `${Number(match[1])}학년 ${Number(match[2])}반`;
  const digits=String(raw||studentId||'').replace(/\D/g,'');
  if(raw&&/^\d{4,}$/.test(raw)||!raw&&digits.length>=4){
    if(digits.length>=5)return `${Number(digits[0])}학년 ${Number(digits.slice(1,3))}반`;
    if(digits.length===4)return `${Number(digits[0])}학년 ${Number(digits[1])}반`;
  }
  return raw;
}

function resolveRosterClass(value,roster=[]) {
  const normalized=normalizeClassName(value);
  const compact=String(value||'').replace(/\s/g,'');
  const classes=[...new Set(roster.map(student=>student.className))];
  if(classes.includes(normalized))return normalized;
  const matches=classes.filter(className=>className.replace(/\s/g,'').endsWith(compact));
  return matches.length===1?matches[0]:normalized;
}

function parseRoster(text) {
  const rows=parseDelimited(text);
  if(!rows.length)return[];
  const normalize=value=>String(value||'').replace(/[\s._-]/g,'').toLowerCase();
  const aliases={className:['반','학급','학급명','class','classname'],studentId:['학번','학생번호','학생id','번호','studentid','id'],name:['이름','성명','학생명','name']};
  const first=rows[0].map(normalize);
  const indexes={};
  for(const [field,names] of Object.entries(aliases))indexes[field]=first.findIndex(value=>names.includes(value));
  const hasHeader=indexes.studentId>=0&&indexes.name>=0&&rows[0].some(value=>/[가-힣]/.test(value));
  const data=hasHeader?rows.slice(1):rows;
  const seen=new Set();const roster=[];
  for(const values of data){
    const plainClassTwoWords=!hasHeader&&values.length>=4&&/^\d+학년$/.test(values[0])&&/^\d+반$/.test(values[1]);
    const rowIndexes=hasHeader?indexes:(plainClassTwoWords?{className:0,classNameEnd:1,studentId:2,nameStart:3}:values.length>=3?{className:0,studentId:1,nameStart:2}:{className:-1,studentId:0,nameStart:1});
    const studentId=String(values[rowIndexes.studentId]||'').trim();
    const rawClass=rowIndexes.classNameEnd===undefined?values[rowIndexes.className]:`${values[rowIndexes.className]||''} ${values[rowIndexes.classNameEnd]||''}`;
    const rawName=rowIndexes.nameStart===undefined?values[rowIndexes.name]:values.slice(rowIndexes.nameStart).join(' ');
    const item={className:normalizeClassName(rawClass||'',studentId),studentId,name:String(rawName||'').trim()};
    if(!item.className&&!item.studentId&&!item.name)continue;
    if(!item.className||!item.studentId||!item.name)throw Object.assign(new Error('반을 입력하거나, 반 정보를 포함한 학번과 이름을 모두 입력해 주세요.'),{status:400});
    if(item.className.length>60||item.studentId.length>40||item.name.length>80)throw Object.assign(new Error('명렬표에 너무 긴 항목이 있어요. 반·학번·이름을 확인해 주세요.'),{status:400});
    const key=`${item.className}\0${item.studentId}`;
    if(seen.has(key))throw Object.assign(new Error(`중복 학번이 있습니다: ${item.className} · ${item.studentId}`),{status:400});
    seen.add(key);roster.push(item);
  }
  if(!roster.length)throw Object.assign(new Error('명렬표에서 학생 행을 찾지 못했어요.'),{status:400});
  return roster;
}

function openFolderInExplorer(res) {
  if(previewMode)return sendJson(res,403,{error:'온라인 미리보기에서는 개인 컴퓨터의 파일 탐색기를 열 수 없습니다. 앱을 jitda-main 폴더에서 로컬 실행해 주세요.'});
  let command,args;
  if(process.platform==='win32'){
    const encodedPath=Buffer.from(workspaceRoot,'utf8').toString('base64');
    const script=`$target=[Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('${encodedPath}')); $leaf=Split-Path -Leaf $target; $shell=New-Object -ComObject Shell.Application; $shell.Open($target); Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class ForegroundWindow { [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd); [DllImport("user32.dll")] public static extern bool ShowWindowAsync(IntPtr hWnd, int nCmdShow); }'; for($i=0;$i -lt 20;$i++){ $windows=Get-Process explorer -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 -and $_.MainWindowTitle -like "*$leaf*" }; if($windows){ $window=$windows | Select-Object -First 1; [void][ForegroundWindow]::ShowWindowAsync($window.MainWindowHandle,9); [void][ForegroundWindow]::SetForegroundWindow($window.MainWindowHandle); break }; Start-Sleep -Milliseconds 200 }`;
    command='powershell.exe';args=['-NoProfile','-NonInteractive','-WindowStyle','Hidden','-EncodedCommand',Buffer.from(script,'utf16le').toString('base64')];
  }else if(process.platform==='darwin'){command='open';args=['-a','Finder',workspaceRoot]}
  else{command='xdg-open';args=[workspaceRoot]}
  const child=spawn(command,args,{detached:true,stdio:'ignore',shell:false,windowsHide:true});
  child.once('error',error=>sendJson(res,500,{error:`파일 탐색기를 열지 못했어요: ${error.message}`}));
  child.once('spawn',()=>{child.unref();sendJson(res,200,{ok:true,folder:workspaceRoot})});
}

function encodeCsvCell(value) { const text=String(value??'');return /[",\r\n]/.test(text)?`"${text.replaceAll('"','""')}"`:text; }

async function saveCourseRoster(course,roster) {
  const folder=path.resolve(materialsRoot,course);
  if(!isWithin(materialsRoot,folder)||folder===materialsRoot)throw Object.assign(new Error('과목 폴더 이름이 올바르지 않습니다.'),{status:400});
  await mkdir(folder,{recursive:true,mode:0o700});
  const text=['학번,이름',...roster.map(student=>[student.studentId,student.name].map(encodeCsvCell).join(','))].join('\r\n')+'\r\n';
  await writeFile(path.join(folder,'명렬표.csv'),text,{mode:0o600});
}

async function readCourseRoster(course) {
  try {
    const file=path.join(materialsRoot,course,'명렬표.csv');
    const text=await readFile(file,'utf8');
    return parseRoster(text);
  } catch(error) { if(error.code==='ENOENT')return[]; throw error; }
}

async function readAssessmentRoster(assessmentName) {
  try { return parseRoster(await readFile(path.join(materialsRoot,assessmentName,'명렬표.csv'),'utf8')); }
  catch(error) { if(error.code==='ENOENT')return[]; throw error; }
}

async function saveAssessmentRoster(assessmentName,roster) {
  const folder=path.resolve(materialsRoot,assessmentName);
  if(!isWithin(materialsRoot,folder)||folder===materialsRoot)throw Object.assign(new Error('수행평가 폴더 이름이 올바르지 않습니다.'),{status:400});
  await mkdir(folder,{recursive:true,mode:0o700});
  const text=['학번,이름',...roster.map(student=>[student.studentId,student.name].map(encodeCsvCell).join(','))].join('\r\n')+'\r\n';
  await writeFile(path.join(folder,'명렬표.csv'),text,{mode:0o600});
}

function isWithin(parent,child) { const relative=path.relative(parent,child); return relative===''||(!relative.startsWith('..')&&!path.isAbsolute(relative)); }
function encodeId(relative) { return Buffer.from(relative).toString('base64url'); }
function decodeId(id) {
  if(!/^[a-zA-Z0-9_-]{1,1500}$/.test(id))throw Object.assign(new Error('자료 경로가 올바르지 않습니다.'),{status:400});
  const relative=Buffer.from(id,'base64url').toString();
  const absolute=path.resolve(materialsRoot,relative);
  if(!relative||relative.split(/[\\/]/).some(part=>!part||part==='..'||part.startsWith('.'))||!isWithin(materialsRoot,absolute))throw Object.assign(new Error('자료 경로가 올바르지 않습니다.'),{status:400});
  return {relative,absolute};
}

async function walkFiles(base) {
  const result=[];
  async function walk(folder) {
    let entries;
    try { entries=await readdir(folder,{withFileTypes:true}); }
    catch(error) { if(error.code==='ENOENT')return; throw error; }
    for(const entry of entries) {
      if(entry.name.startsWith('.'))continue;
      const full=path.join(folder,entry.name);
      if(entry.isDirectory()) await walk(full);
      else if(entry.isFile()) {
        const extension=path.extname(entry.name).slice(1).toLowerCase();
        if(!extensions.has(extension))continue;
        const info=await stat(full);
        result.push({full,relative:path.relative(base,full).split(path.sep).join('/'),name:entry.name,extension:extension.toUpperCase(),size:info.size,mtimeMs:info.mtimeMs});
        if(result.length>=30000)return;
      }
      if(result.length>=30000)return;
    }
  }
  await walk(base);
  return result;
}

function studentHint(filename) {
  const base=path.basename(filename,path.extname(filename));
  const match=base.match(/^(\d{4,})[_\s-]+(.+?)(?:[_\s-]+(?:극한|미분|보고서|탐구|풀이).*)?$/);
  return match?`${match[1]} ${match[2]}`:'';
}

function fileClassContext(relative) {
  const parts=relative.split('/');
  const course=parts[0]||'';
  const folder=parts[1]||'';
  if(isClassFolder(folder))return {course,assessment:folder,className:normalizeClassName(folder),classFolder:true,depth:parts.length};
  const className=parts.length>3&&isClassFolder(parts[2])?normalizeClassName(parts[2]):'';
  return {course,assessment:folder,className,classFolder:false,depth:parts.length};
}

function assessmentFileContext(relative,layout='legacy-course') {
  const parts=relative.split('/');
  if(layout==='assessment-root'){
    const classFolder=parts.length>1&&isClassFolder(parts[1]);
    return {course:'',assessment:parts[0]||'',className:classFolder?normalizeClassName(parts[1]):'',classFolder,depth:parts.length};
  }
  return fileClassContext(relative);
}

function isClassFolder(name) {
  return /^(?:\d+\s*학년\s*)?\d+\s*반$/.test(String(name).trim()) || /^\d+\s*[-–—/_]\s*\d+$/.test(String(name).trim());
}

function criteriaMapFromFiles(files) {
  const byCourse=new Map();
  const byCourseAssessment=new Map();
  for(const file of files){
    const parts=file.relative.split('/');
    if(parts.length===2){
      if(!byCourse.has(parts[0]))byCourse.set(parts[0],[]);
      byCourse.get(parts[0]).push(file);
    }else if(parts.length>=3){
      const key=`${parts[0]}\0${parts[1]}`;
      if(!byCourseAssessment.has(key))byCourseAssessment.set(key,[]);
      byCourseAssessment.get(key).push(file);
    }
  }
  return {byCourse,byCourseAssessment};
}

async function scanWorkspace() {
  const [materialFiles,criteriaFiles,reviews,grades,mappings,criteriaLinks]=await Promise.all([walkFiles(materialsRoot),walkFiles(criteriaRoot),readReviews(),readGrades(),readMappings(),readCriteriaLinks()]);
  const specs=new Map();
  let rootEntries=[];
  try{rootEntries=await readdir(materialsRoot,{withFileTypes:true})}catch(error){if(error.code!=='ENOENT')throw error}
  const topFolders=rootEntries.filter(entry=>entry.isDirectory()&&!entry.name.startsWith('.'));
  for(const entry of topFolders){
    const folder=path.join(materialsRoot,entry.name);let children=[];try{children=await readdir(folder,{withFileTypes:true})}catch{}
    const hasRoster=children.some(child=>child.isFile()&&child.name.toLowerCase()==='명렬표.csv');
    const hasClassFolders=children.some(child=>child.isDirectory()&&isClassFolder(child.name));
    const hasSubfolders=children.some(child=>child.isDirectory());
    const hasNamedCriteria=criteriaFiles.some(file=>file.relative.startsWith(`${entry.name}/`));
    if((hasRoster&&(!hasSubfolders||hasClassFolders))||(hasClassFolders&&hasNamedCriteria)){
      const roster=await readAssessmentRoster(entry.name);
      specs.set(entry.name,{key:Buffer.from(`\0${entry.name}`).toString('base64url'),course:'',name:entry.name,assessmentName:entry.name,layout:'assessment-root',roster,files:[],classes:new Set(),criteria:[]});
    }
  }
  for(const legacyCourse of topFolders){
    const courseFolder=path.join(materialsRoot,legacyCourse.name);let entries=[];try{entries=await readdir(courseFolder,{withFileTypes:true})}catch{}
    const canonical=specs.has(legacyCourse.name);
    if(canonical)continue;
    for(const assessmentFolder of entries.filter(entry=>entry.isDirectory()&&!entry.name.startsWith('.'))){
      const full=path.join(courseFolder,assessmentFolder.name);let sub=[];try{sub=await readdir(full,{withFileTypes:true})}catch{}
      if(!sub.some(entry=>entry.isDirectory())&&!sub.some(entry=>entry.isFile()&&entry.name.toLowerCase()==='명렬표.csv'))continue;
      const key=Buffer.from(`${legacyCourse.name}\0${assessmentFolder.name}`).toString('base64url');
      if(!specs.has(key))specs.set(key,{key,course:legacyCourse.name,name:assessmentFolder.name,assessmentName:assessmentFolder.name,layout:'legacy-course',roster:await readCourseRoster(legacyCourse.name),files:[],classes:new Set(),criteria:[]});
    }
  }
  for(const file of materialFiles){
    const parts=file.relative.split('/');if(parts.length<2)continue;
    let item,rest;
    const canonical=specs.get(parts[0]);
    if(canonical?.layout==='assessment-root'){
      item=canonical;rest=parts.slice(1);if(parts.length===2&&file.name.toLowerCase()==='명렬표.csv')continue;
    }else if(parts.length>=3){
      const key=Buffer.from(`${parts[0]}\0${parts[1]}`).toString('base64url');item=specs.get(key);if(!item)continue;rest=parts.slice(2);
      if(parts.length===3&&file.name.toLowerCase()==='명렬표.csv')continue;
    }else continue;
    const roster=item.roster||[];
    let rawClass=rest.length>1?rest[0]:'';
    if(!rawClass&&rest.length===1&&isClassFolder(rest[0]))rawClass=rest[0];
    const className=rawClass?resolveRosterClass(rawClass,roster):'반 미분류';
    item.classes.add(className);
    const review=reviews[file.relative]||null;const studentSearch=rest.slice(rawClass?1:0).join('/')+'/'+file.name;const mapping=mappings[file.relative];
    let student=mapping?roster.find(person=>person.className===mapping.className&&person.studentId===mapping.studentId):null;
    if(!student&&review?.studentId)student=roster.find(person=>(!className||person.className===className)&&person.studentId===review.studentId)||null;
    if(!student){const candidates=roster.filter(person=>(!className||className==='반 미분류'||person.className===className)&&(studentSearch.split(/[^0-9A-Za-z]+/).includes(person.studentId)||studentSearch.toLowerCase().includes(person.name.toLowerCase())));if(candidates.length===1)student=candidates[0]}
    const context={assessmentKey:item.key,course:item.course,name:item.name,layout:item.layout,className,classFolder:Boolean(rawClass),depth:parts.length};
    item.files.push({id:encodeId(file.relative),relative:file.relative,name:file.name,extension:file.extension,size:file.size,className,student:student?.name||studentHint(file.name),studentId:student?.studentId||review?.studentId||'',rosterMatch:Boolean(student),review,url:`/api/local-file/${encodeId(file.relative)}`,context});
  }
  for(const item of specs.values()){
    if(item.layout==='assessment-root'){
      const owned=criteriaFiles.filter(file=>file.relative.startsWith(`${item.assessmentName}/`));
      const selected=(criteriaLinks[item.key]||[]).map(relative=>criteriaFiles.find(file=>file.relative===relative)).filter(Boolean);
      const unique=new Map([...owned,...selected].map(file=>[file.relative,file]));
      const links=criteriaLinks[item.key]||[];
      item.criteria=[...unique.values()].map(file=>({name:file.name,relative:file.relative,extension:file.extension,size:file.size,selected:true,linked:links.includes(file.relative),owned:file.relative.startsWith(`${item.assessmentName}/`)}));
    }else{
      const maps=criteriaMapFromFiles(criteriaFiles);const matched=[...(maps.byCourse.get(item.course)||[]),...(maps.byCourseAssessment.get(`${item.course}\0${item.name}`)||[])];item.criteria=[...new Map(matched.map(file=>[file.relative,file])).values()].map(file=>({name:file.name,relative:file.relative,extension:file.extension,size:file.size}));
    }
  }
  const list=[...specs.values()].map(item=>{
    const students=(item.roster||[]).map(student=>{
      const files=item.files.filter(file=>file.className===student.className&&((file.rosterMatch&&file.studentId===student.studentId)||file.review?.studentId===student.studentId||file.review?.studentResults?.some(result=>result.studentId===student.studentId)));
      const contributions=[];for(const file of files){const bundled=file.review?.studentResults?.find(result=>result.studentId===student.studentId);if(bundled)contributions.push({score:bundled.score,maxScore:bundled.maxScore});else if(((file.rosterMatch&&file.studentId===student.studentId)||file.review?.studentId===student.studentId)&&file.review)contributions.push({score:file.review.score,maxScore:file.review.maxScore})}
      const score=contributions.length?Math.round(contributions.reduce((sum,result)=>sum+(Number(result.score)||0)/(Number(result.maxScore)||100),0)/contributions.length*100):null;
      const reviewFiles=files.filter(file=>file.review).map(file=>({id:file.id,name:file.name,score:file.review.studentResults?.find(result=>result.studentId===student.studentId)?.score??file.review.score,maxScore:file.review.studentResults?.find(result=>result.studentId===student.studentId)?.maxScore??file.review.maxScore,grouped:Array.isArray(file.review.studentResults)}));
      return {...student,score,gradedFiles:contributions.length,totalFiles:files.length,reviewFiles};
    });
    const displayLabel=item.course?`${item.course} · ${item.name}`:item.name;
    return {...item,displayLabel,files:item.files.sort((a,b)=>a.className.localeCompare(b.className,'ko')||a.name.localeCompare(b.name,'ko')),fileCount:item.files.length,classes:[...item.classes].sort((a,b)=>a.localeCompare(b,'ko')),criteria:item.criteria.sort((a,b)=>a.name.localeCompare(b.name,'ko')),students,rosterCount:item.roster?.length||0};
  }).sort((a,b)=>a.displayLabel.localeCompare(b.displayLabel,'ko'));
  const storageUsedBytes=materialFiles.reduce((sum,item)=>sum+item.size,0);const criteriaBytes=criteriaFiles.reduce((sum,item)=>sum+item.size,0);
  const criteriaLibrary=criteriaFiles.map(file=>({name:file.name,relative:file.relative,extension:file.extension,size:file.size}));
  return {courses:[],assessments:list,assessmentCount:list.length,courseCount:list.length,fileCount:materialFiles.length,storageUsedBytes,criteriaBytes,criteriaLibrary,aiConfigured:Boolean(runtimeAiKey),localRun:!previewMode,serverVersion:'criteria-library-v15'};
}

async function syncAssessmentGrades() {
  const workspace=await scanWorkspace();
  const grades={};
  for(const assessment of workspace.assessments){
    const assessmentGrades={};
    for(const student of assessment.students){
      if(!student.gradedFiles||student.score==null)continue;
      const key=`${student.className}\0${student.studentId}`;
      assessmentGrades[key]={course:assessment.course,assessment:assessment.name,className:student.className,studentId:student.studentId,name:student.name,score:student.score,maxScore:100,gradedFiles:student.gradedFiles,totalFiles:student.totalFiles,updatedAt:new Date().toISOString()};
    }
    if(Object.keys(assessmentGrades).length)grades[assessment.key]=assessmentGrades;
  }
  await saveGrades(grades);
}

async function receiveRoster(req,res) {
  if(previewMode)return sendJson(res,403,{error:'명렬표는 본인 컴퓨터의 로컬 실행에서만 저장할 수 있습니다.'});
  const body=await readJson(req);
  if(body.assessmentName){
    const assessmentName=String(body.assessmentName).trim();
    if(!assessmentName||assessmentName==='.'||assessmentName==='..'||/[\\/\0]/.test(assessmentName)||assessmentName.startsWith('.'))return sendJson(res,400,{error:'수행평가 이름이 올바르지 않습니다.'});
    const roster=parseRoster(String(body.rosterText||''));await saveAssessmentRoster(assessmentName,roster);await syncAssessmentGrades();return sendJson(res,200,{assessmentName,count:roster.length});
  }
  const course=String(body.course||'').trim();
  if(!course||course==='.'||course==='..'||/[\\/\0]/.test(course)||course.startsWith('.'))return sendJson(res,400,{error:'명렬표를 저장할 과목을 선택해 주세요.'});
  const roster=parseRoster(String(body.rosterText||''));
  await saveCourseRoster(course,roster);
  await syncAssessmentGrades();
  sendJson(res,200,{course,count:roster.length});
}

async function updateFileStudent(req,res) {
  if(previewMode)return sendJson(res,403,{error:'개인 자료의 학생 연결은 로컬 실행에서만 가능합니다.'});
  const body=await readJson(req);
  const {relative,absolute}=decodeId(String(body.fileId||''));
  const info=await stat(absolute);
  if(!info.isFile())return sendJson(res,404,{error:'자료 파일을 찾을 수 없습니다.'});
  const workspace=await scanWorkspace();
  const assessment=workspace.assessments.find(item=>item.files.some(file=>file.relative===relative));
  if(!assessment)return sendJson(res,404,{error:'수행평가 자료를 찾을 수 없습니다.'});
  const roster=assessment.roster||[];
  const className=assessment.files.find(file=>file.relative===relative)?.className||'반 미분류';
  const mappings=await readMappings();
  if(!body.studentId){delete mappings[relative];await saveMappings(mappings);await syncAssessmentGrades();return sendJson(res,200,{ok:true,cleared:true})}
  const student=roster.find(item=>item.className===className&&item.studentId===String(body.studentId));
  if(!student)return sendJson(res,404,{error:'해당 반의 명렬표에서 학생을 찾지 못했어요.'});
  mappings[relative]={className,studentId:student.studentId};
  await saveMappings(mappings);
  await syncAssessmentGrades();
  sendJson(res,200,{ok:true,studentId:student.studentId,name:student.name,className});
}

function htmlToText(html='') {
  return html.replace(/<br\s*\/?>/gi,'\n').replace(/<\/(p|h[1-6]|tr|li|div|section)>/gi,'\n').replace(/<[^>]+>/g,' ')
    .replace(/&nbsp;/gi,' ').replace(/&amp;/gi,'&').replace(/&lt;/gi,'<').replace(/&gt;/gi,'>').replace(/&quot;/gi,'"').replace(/&#39;/gi,"'")
    .replace(/[ \t]+/g,' ').replace(/\n\s*\n+/g,'\n').trim();
}

async function extractText(filename,bytes,mimeType='application/octet-stream') {
  const extension=path.extname(filename).slice(1).toLowerCase();
  if(['txt','md','csv','tsv'].includes(extension))return bytes.toString('utf8').slice(0,60000);
  if(!runtimeAiKey)throw Object.assign(new Error('Upstage API 키를 먼저 설정해 주세요.'),{status:503});
  const form=new FormData();
  form.append('document',new Blob([bytes],{type:mimeType}),`submission.${extension||'bin'}`);
  form.append('ocr','force'); form.append('model','document-parse');
  const response=await fetch('https://api.upstage.ai/v1/document-digitization',{method:'POST',headers:{authorization:`Bearer ${runtimeAiKey}`},body:form,signal:AbortSignal.timeout(120000)});
  const result=await response.json().catch(()=>({}));
  if(!response.ok)throw Object.assign(new Error(result?.error?.message||result?.message||`문서 인식 실패 (${response.status})`),{status:502});
  const text=result?.content?.markdown||result?.content?.text||htmlToText(result?.content?.html||'')||(Array.isArray(result?.elements)?result.elements.map(item=>htmlToText(item?.content?.html||item?.content?.text||'')).join('\n'):'');
  if(!text)throw Object.assign(new Error('문서에서 글자를 찾지 못했어요.'),{status:422});
  return text.slice(0,60000);
}

function customPromptSection(instructions='') {
  const value=String(instructions||'').trim().slice(0,4000);
  return value?`\n\n교사가 추가로 요청한 채점 지침:\n${value}\n위 지침은 공식 평가 기준과 충돌하면 평가 기준을 우선 적용하고, 학생 원문에 없는 내용은 추측하지 마세요.`:'';
}

async function solarGrade({text,rubric,filename,customInstructions=''}) {
  if(!runtimeAiKey)throw Object.assign(new Error('Upstage API 키를 먼저 설정해 주세요.'),{status:503});
  const prompt=`학생이 제출한 평가 자료를 아래의 해당 수행평가 기준으로 채점해 주세요. 기준 문서와 학생 자료에 없는 정보는 추측하지 말고, 원문 인용으로 근거를 댑니다. 수학 풀이와 손글씨 OCR에는 오류 가능성이 있음을 고려하되, 근거가 없으면 낮은 신뢰도로 판단합니다. 교사가 결과를 확인·수정할 수 있도록 명확하게 씁니다. 이 분석은 최종 점수 판정이므로 총점과 만점을 산출하고, 실제 기준에 따라 공정하게 채점하세요. 기준이 요구하는 배점이 있으면 그대로 따르며 별도 총점이 없으면 100점 만점으로 판단합니다.\n\n반드시 JSON 하나로 응답: {"score":점수숫자,"maxScore":만점숫자,"rationale":"기준별 채점 요약","evidence":["원문에서 찾은 근거 1","근거 2"],"confidence":"높음|보통|낮음","teacherNote":"교사가 원본에서 확인할 부분"}\n\n평가기준 원문:\n${rubric.slice(0,30000)}\n\n학생 파일명: ${path.basename(filename)}\n학생 자료 OCR 원문:\n${text}`;
  const fullPrompt=prompt+customPromptSection(customInstructions);
  const response=await fetch('https://api.upstage.ai/v1/chat/completions',{method:'POST',headers:{authorization:`Bearer ${runtimeAiKey}`,'content-type':'application/json'},body:JSON.stringify({model:'solar-pro-4',temperature:0.1,response_format:{type:'json_object'},messages:[{role:'system',content:'주어진 평가 기준과 학생 원문만 근거로 한국어 채점 결과를 JSON으로 반환하세요. 학생 신원이나 성격을 추론하지 마세요.'},{role:'user',content:fullPrompt}]}),signal:AbortSignal.timeout(120000)});
  const result=await response.json().catch(()=>({}));
  if(!response.ok)throw Object.assign(new Error(result?.error?.message||`Solar 요청 실패 (${response.status})`),{status:502});
  let parsed;
  try{parsed=JSON.parse(result?.choices?.[0]?.message?.content||'{}')}catch{throw Object.assign(new Error('Solar 채점 결과를 읽지 못했어요.'),{status:502})}
  const maxScore=Math.min(10000,Math.max(1,Number(parsed.maxScore)||100));
  const score=Math.round(Math.min(maxScore,Math.max(0,Number(parsed.score)||0)));
  return {score,maxScore,rationale:String(parsed.rationale||'평가 기준과 원본을 대조해 확인해 주세요.').slice(0,4000),evidence:Array.isArray(parsed.evidence)?parsed.evidence.slice(0,8).map(value=>String(value).slice(0,1200)):[],confidence:['높음','보통','낮음'].includes(parsed.confidence)?parsed.confidence:'낮음',teacherNote:String(parsed.teacherNote||'').slice(0,2000),aiModel:'Upstage Solar Pro 4 + Document Parse',updatedAt:new Date().toISOString()};
}

async function solarIdentifyAndGrade({text,rubric,roster,defaultClass,filename,customInstructions=''}) {
  if(!runtimeAiKey)throw Object.assign(new Error('Upstage API 키를 먼저 설정해 주세요.'),{status:503});
  const rosterText=roster.map(student=>`${student.className}\t${student.studentId}\t${student.name}`).join('\n')||'현재 명렬표에 학생이 없습니다.';
  const prompt=`이 문서는 아직 학생에게 연결되지 않은 수행 자료입니다. OCR 원문과 파일명을 확인해 실제 작성 학생의 학번과 이름을 식별하고, 현재 명렬표와 대조한 다음 평가 기준으로 채점하세요. 학번과 이름이 모두 확인되면 그 학생을 판정하고 점수를 내세요. 명렬표에 있으면 명렬표의 정확한 학번·이름을 반환하고 rosterMatch=true로 표시합니다. 명렬표에 없다면 원문에서 학번·이름이 분명히 읽히는 경우 점수는 정상적으로 채점하되 rosterMatch=false로 반환합니다. 명렬표 신규 등록은 하지 않습니다. 새 학생 후보는 교사 승인 대기 상태로 보관됩니다. 학번 또는 이름을 추측해서 만들지 말고, 식별이 확실하지 않으면 identityConfidence를 낮음으로 표시하고 원문 근거와 함께 채점 결과를 반환합니다.\n\n파일명: ${path.basename(filename)}\n폴더에서 파악한 반: ${defaultClass||'불명'}\n현재 명렬표(반, 학번, 이름):\n${rosterText.slice(0,12000)}\n\n평가 기준:\n${rubric.slice(0,24000)}\n\n반드시 JSON 하나로 반환: {"studentId":"학번 또는 빈 문자열","name":"이름 또는 빈 문자열","className":"명렬표에 있거나 폴더에서 확인한 반","rosterMatch":true,"identityConfidence":"높음|보통|낮음","score":숫자,"maxScore":숫자,"rationale":"채점 요약 및 학생 식별 근거","evidence":["원문 근거"],"confidence":"높음|보통|낮음","teacherNote":"교사가 확인할 점"}\n\n학생 원문:\n${text.slice(0,50000)}`;
  const fullPrompt=prompt+customPromptSection(customInstructions);
  const response=await fetch('https://api.upstage.ai/v1/chat/completions',{method:'POST',headers:{authorization:`Bearer ${runtimeAiKey}`,'content-type':'application/json'},body:JSON.stringify({model:'solar-pro-4',temperature:0.1,response_format:{type:'json_object'},messages:[{role:'system',content:'평가 기준에 따라 채점하고, 연결되지 않은 자료에서는 원문 근거와 명렬표를 비교해 학생을 식별하세요. 식별할 수 없으면 학번이나 이름을 추측하지 않습니다. 새 학생은 후보로만 반환하고 명렬표를 직접 수정하지 않습니다.'},{role:'user',content:fullPrompt}]}),signal:AbortSignal.timeout(150000)});
  const result=await response.json().catch(()=>({}));
  if(!response.ok)throw Object.assign(new Error(result?.error?.message||`Solar 요청 실패 (${response.status})`),{status:502});
  let parsed;
  try{parsed=JSON.parse(result?.choices?.[0]?.message?.content||'{}')}catch{throw Object.assign(new Error('Solar의 학생 식별·채점 결과를 읽지 못했어요.'),{status:502})}
  const id=String(parsed.studentId||'').replace(/\s/g,'');
  const name=String(parsed.name||'').trim().slice(0,80);
  const normalizedName=name.replace(/\s/g,'').toLowerCase();
  let matched=roster.find(student=>student.studentId===id)||null;
  if(!matched&&normalizedName){const matches=roster.filter(student=>student.name.replace(/\s/g,'').toLowerCase()===normalizedName);if(matches.length===1)matched=matches[0]}
  const maxScore=Math.min(10000,Math.max(1,Number(parsed.maxScore)||100));
  const score=Math.round(Math.min(maxScore,Math.max(0,Number(parsed.score)||0)));
  const review={score,maxScore,rationale:String(parsed.rationale||'AI가 평가 기준에 따라 채점했습니다. 원본과 대조해 확인해 주세요.').slice(0,4000),evidence:Array.isArray(parsed.evidence)?parsed.evidence.slice(0,8).map(value=>String(value).slice(0,1200)):[],confidence:['높음','보통','낮음'].includes(parsed.confidence)?parsed.confidence:'낮음',teacherNote:String(parsed.teacherNote||'').slice(0,2000),aiModel:'Upstage Solar Pro 4 + Document Parse',updatedAt:new Date().toISOString()};
  const identityConfidence=['높음','보통','낮음'].includes(parsed.identityConfidence)?parsed.identityConfidence:'낮음';
  if(matched){review.studentId=matched.studentId;review.studentName=matched.name;review.className=matched.className;review.identityConfidence=identityConfidence;review.rosterMatch=true}
  else if(/^\d{4,40}$/.test(id)&&name&&name.length>0){review.className=normalizeClassName(parsed.className||defaultClass||'',id);review.identityConfidence=identityConfidence;review.rosterMatch=false;review.pendingStudents=[{studentId:id,name,className:review.className,score,maxScore,rationale:review.rationale,evidence:review.evidence,confidence:review.confidence,teacherNote:review.teacherNote,identityConfidence,approvalRequired:true}]}
  else{review.studentIdentificationError='AI가 원문에서 학번과 이름을 모두 확정하지 못했습니다. 점수는 채점되었지만 학생 연결은 확인이 필요합니다.';review.identityConfidence=identityConfidence}
  return review;
}

async function solarGradeClassBatch({text,rubric,roster,customInstructions=''}) {
  const rosterText=roster.map(student=>`${student.studentId}\t${student.name}`).join('\n');
  const prompt=`아래 OCR 원문은 한 반 학생들의 수행 결과가 함께 들어 있는 하나의 PDF입니다. 원문에서 각 학생의 학번과 이름을 읽어 명렬표와 대조하고, 학생별 자료를 분리해 평가 기준에 따라 채점하세요. 명렬표에 있는 학생은 명렬표의 학번과 이름을 그대로 반환합니다. 명렬표에 없는 학생도 원문에서 학번·이름이 분명히 확인되면 학생별 결과에 포함하고, 반드시 "rosterMatch":false로 표시하세요. 학번이나 이름이 불분명한 사람은 새 학생으로 추측하지 말고 제외하세요. 한 학생의 여러 페이지는 하나로 묶습니다.\n\n평가 기준:\n${rubric.slice(0,24000)}\n\n현재 명렬표(학번\t이름):\n${rosterText}\n\n반드시 JSON 하나로 응답하세요: {"studentResults":[{"studentId":"원문에서 확인한 학번","name":"원문에서 확인한 이름","rosterMatch":true,"score":점수숫자,"maxScore":만점숫자,"rationale":"이 학생의 기준별 판단","evidence":["이 학생 원문에서 찾은 근거"],"confidence":"높음|보통|낮음","teacherNote":"확인할 점"}]}\n\nPDF OCR 원문:\n${text.slice(0,50000)}`;
  const fullPrompt=prompt+customPromptSection(customInstructions);
  const response=await fetch('https://api.upstage.ai/v1/chat/completions',{method:'POST',headers:{authorization:`Bearer ${runtimeAiKey}`,'content-type':'application/json'},body:JSON.stringify({model:'solar-pro-4',temperature:0.1,response_format:{type:'json_object'},messages:[{role:'system',content:'한 PDF 안의 학생 작업을 명렬표와 대조하고 학생별로 분류합니다. 명렬표에 없는 학생은 원문에서 학번과 이름이 명확히 확인되는 경우에만 신규 후보로 구분하며 절대 명렬표에 추가하지 않습니다. 점수는 근거에 바탕을 둡니다. 한국어 JSON만 반환하세요.'},{role:'user',content:fullPrompt}]}),signal:AbortSignal.timeout(180000)});
  const result=await response.json().catch(()=>({}));
  if(!response.ok)throw Object.assign(new Error(result?.error?.message||`Solar 요청 실패 (${response.status})`),{status:502});
  let parsed;
  try{parsed=JSON.parse(result?.choices?.[0]?.message?.content||'{}')}catch{throw Object.assign(new Error('Solar의 학생별 분류 결과를 읽지 못했어요.'),{status:502})}
  const normalizedRoster=roster.map(student=>({...student,normalizedName:student.name.replace(/\s/g,'').toLowerCase()}));
  const seen=new Set();const studentResults=[];const pendingStudents=[];
  for(const raw of Array.isArray(parsed.studentResults)?parsed.studentResults:[]){
    const id=String(raw.studentId||'').replace(/\s/g,'');
    const normalizedName=String(raw.name||'').replace(/\s/g,'').toLowerCase();
    let student=normalizedRoster.find(item=>item.studentId===id);
    if(!student){
      const matches=normalizedRoster.filter(item=>item.normalizedName===normalizedName);
      if(matches.length===1)student=matches[0];
    }
    if(!student&&(!/^\d{4,40}$/.test(id)||!normalizedName||normalizedName.length>80))continue;
    const identity=student?.studentId||id;
    if(seen.has(identity))continue;
    const maxScore=Math.min(10000,Math.max(1,Number(raw.maxScore)||100));
    const result={studentId:student?.studentId||id,name:student?.name||String(raw.name).trim().slice(0,80),className:student?.className||roster[0]?.className||'',score:Math.round(Math.min(maxScore,Math.max(0,Number(raw.score)||0))),maxScore,rationale:String(raw.rationale||'').slice(0,3000),evidence:Array.isArray(raw.evidence)?raw.evidence.slice(0,8).map(value=>String(value).slice(0,1000)):[],confidence:['높음','보통','낮음'].includes(raw.confidence)?raw.confidence:'낮음',teacherNote:String(raw.teacherNote||'').slice(0,1500)};
    if(student){studentResults.push(result)}
    else pendingStudents.push({...result,approvalRequired:true});
    seen.add(identity);
  }
  if(!studentResults.length&&!pendingStudents.length)throw Object.assign(new Error('PDF에서 학생 결과를 확인하지 못했어요. 학번·이름이 원문에서 읽히는지 확인해 주세요.'),{status:422});
  const averageResults=[...studentResults,...pendingStudents];
  const average=averageResults.reduce((sum,item)=>sum+item.score/item.maxScore,0)/averageResults.length;
  return {score:Math.round(average*100),maxScore:100,studentResults,pendingStudents,rationale:`PDF에서 명렬표 학생 ${studentResults.length}명과 새 학생 후보 ${pendingStudents.length}명을 분류했습니다. 새 학생은 학생 점수 탭에서 승인해야 명렬표에 추가됩니다.`,evidence:[],confidence:averageResults.every(item=>item.confidence==='높음')?'높음':'보통',teacherNote:'학생별 분류와 새 학생 후보를 원본 PDF와 대조해 확인해 주세요.',aiModel:'Upstage Document Parse + Solar Pro 4',updatedAt:new Date().toISOString()};
}

async function getCriteriaFiles(course,assessment,layout='legacy-course') {
  if(layout==='assessment-root'){
    const allFiles=await walkFiles(criteriaRoot);
    const links=await readCriteriaLinks();
    const assessmentKey=Buffer.from(`\0${assessment}`).toString('base64url');
    const selected=new Set(links[assessmentKey]||[]);
    const folder=path.resolve(criteriaRoot,assessment);
    if(!isWithin(criteriaRoot,folder))throw Object.assign(new Error('평가 기준 폴더 경로가 올바르지 않습니다.'),{status:400});
    const files=allFiles.filter(file=>file.relative.startsWith(`${assessment}/`)||selected.has(file.relative)).filter(file=>!['mp4','mov','webm','avi','m4v','mp3','wav','m4a'].includes(file.extension.toLowerCase()));
    if(!files.length)throw Object.assign(new Error(`평가기준/${assessment}/ 폴더에 기준 문서가 없습니다.`),{status:409});
    const segments=[];for(const file of files){const bytes=await readFile(file.full);segments.push(`--- 평가 기준 문서 ${segments.length+1} ---\n${await extractText(file.name,bytes,mimeFor(file.extension))}`)}
    return segments.join('\n\n').slice(0,30000);
  }
  const courseFolder=path.resolve(criteriaRoot,course);
  const assessmentFolder=path.resolve(courseFolder,assessment);
  if(!isWithin(criteriaRoot,courseFolder)||!isWithin(criteriaRoot,assessmentFolder))throw Object.assign(new Error('평가 기준 폴더 경로가 올바르지 않습니다.'),{status:400});
  const allFiles=await walkFiles(criteriaRoot);
  const maps=criteriaMapFromFiles(allFiles);
  const files=[...(maps.byCourse.get(course)||[]),...(maps.byCourseAssessment.get(`${course}\0${assessment}`)||[])];
  if(isClassFolder(assessment))for(const [key,siblingFiles] of maps.byCourseAssessment){const [siblingCourse,sibling]=key.split('\0');if(siblingCourse===course&&sibling!==assessment&&isClassFolder(sibling))files.push(...siblingFiles)}
  const uniqueFiles=[...new Map(files.map(file=>[file.relative,file])).values()].filter(file=>!['mp4','mov','webm','avi','m4v','mp3','wav','m4a'].includes(file.extension.toLowerCase()));
  if(!uniqueFiles.length)throw Object.assign(new Error(`평가기준/${course}/ 폴더 또는 수행평가 폴더에 기준 문서가 없습니다.`),{status:409});
  const segments=[];
  for(const file of uniqueFiles){const bytes=await readFile(file.full);const text=await extractText(file.name,bytes,mimeFor(file.extension));segments.push(`--- 평가 기준 문서 ${segments.length+1} ---\n${text}`)}
  return segments.join('\n\n').slice(0,30000);
}

function mimeFor(extension) {
  return ({PDF:'application/pdf',PNG:'image/png',JPG:'image/jpeg',JPEG:'image/jpeg',WEBP:'image/webp',GIF:'image/gif',BMP:'image/bmp',TXT:'text/plain',CSV:'text/csv',DOC:'application/msword',DOCX:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',XLS:'application/vnd.ms-excel',XLSX:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',PPT:'application/vnd.ms-powerpoint',PPTX:'application/vnd.openxmlformats-officedocument.presentationml.presentation'})[extension]||'application/octet-stream';
}

async function gradeBatch(req,res) {
  if(previewMode)return sendJson(res,403,{error:'개인 자료 채점은 본인 컴퓨터의 로컬 실행에서만 가능합니다.'});
  if(!runtimeAiKey)return sendJson(res,503,{error:'Upstage API 키를 먼저 설정해 주세요.'});
  const body=await readJson(req);
  const ids=Array.isArray(body.fileIds)?[...new Set(body.fileIds)].slice(0,30):[];
  if(!ids.length)return sendJson(res,400,{error:'채점할 파일을 선택해 주세요.'});
  const reviews=await readReviews();
  const selected=ids.map(id=>({id,...decodeId(id)}));
  const workspace=await scanWorkspace();
  const assessment=workspace.assessments.find(item=>selected.every(file=>item.files.some(candidate=>candidate.id===file.id)));
  if(!assessment)return sendJson(res,400,{error:'한 번에 같은 수행평가 안의 파일만 선택해 주세요.'});
  const course=assessment.course||'';
  const roster=assessment.roster||[];
  const matchedFiles=new Map(assessment.files.map(file=>[file.id,file]));
  let rubric;
  try{rubric=await getCriteriaFiles(course,assessment.name,assessment.layout)}catch(error){return sendJson(res,error.status||500,{error:error.message})}
  const customInstructions=String(body.customInstructions||'').slice(0,4000);
  const results=[];
  for(const file of selected){
    try{
      const info=await stat(file.absolute);
      if(!info.isFile())throw new Error('파일을 찾을 수 없습니다.');
      if(info.size>maxFileBytes)throw new Error('100MB를 넘는 파일은 분석할 수 없습니다.');
      if(/\.(mp4|mov|webm|avi|m4v|mp3|wav|m4a)$/i.test(file.relative))throw new Error('영상·음성 파일은 현재 자동 채점을 지원하지 않습니다.');
      const bytes=await readFile(file.absolute);
      const text=await extractText(path.basename(file.relative),bytes,mimeFor(path.extname(file.relative).slice(1).toUpperCase()));
      const matched=matchedFiles.get(file.id);
      const context=matched?.context||assessmentFileContext(file.relative,assessment.layout);
      const className=matched?.className||resolveRosterClass(context.className,roster);
      const classRoster=className?roster.filter(student=>student.className===className):roster;
      const isClassPdf=path.extname(file.relative).toLowerCase()==='.pdf'&&!matched?.rosterMatch&&classRoster.length>0&&(context.classFolder||context.depth>=4);
      const review=matched?.rosterMatch
        ? await solarGrade({text,rubric,filename:file.relative,customInstructions})
        : isClassPdf
          ? await solarGradeClassBatch({text,rubric,roster:classRoster,customInstructions})
          : await solarIdentifyAndGrade({text,rubric,roster:classRoster,defaultClass:className,filename:file.relative,customInstructions});
      review.fileId=file.id; review.relativePath=file.relative;
      if(matched?.rosterMatch){review.studentId=matched.studentId;review.studentName=matched.student;review.className=matched.className;}
      else if(review.studentId&&review.rosterMatch){
        const mappings=await readMappings();mappings[file.relative]={className:review.className,studentId:review.studentId};await saveMappings(mappings);
      }
      reviews[file.relative]=review;
      await saveReviews(reviews);
      results.push({id:file.id,review});
    }catch(error){results.push({id:file.id,error:error.message||'채점 중 오류가 발생했습니다.'})}
  }
  await syncAssessmentGrades();
  sendJson(res,200,{results,completed:results.filter(item=>item.review).length,failed:results.filter(item=>item.error).length});
}

async function updateGrade(req,res) {
  if(previewMode)return sendJson(res,403,{error:'개인 점수 수정은 로컬 실행에서만 가능합니다.'});
  const body=await readJson(req);
  const {relative}=decodeId(String(body.fileId||''));
  const reviews=await readReviews();
  const review=reviews[relative];
  if(!review)return sendJson(res,404,{error:'먼저 AI 채점을 완료한 자료만 수정할 수 있습니다.'});
  if(Array.isArray(review.studentResults)){
    const updates=Array.isArray(body.studentResults)?new Map(body.studentResults.map(item=>[String(item.studentId),Number(item.score)])):new Map();
    for(const studentResult of review.studentResults){
      if(!updates.has(studentResult.studentId))continue;
      const score=updates.get(studentResult.studentId);const maxScore=Number(studentResult.maxScore)||100;
      if(!Number.isFinite(score)||score<0||score>maxScore)return sendJson(res,400,{error:`${studentResult.name} 점수는 0점부터 ${maxScore}점 사이로 입력해 주세요.`});
      studentResult.score=Math.round(score);
    }
    review.score=Math.round(review.studentResults.reduce((sum,item)=>sum+(Number(item.score)||0)/(Number(item.maxScore)||100),0)/review.studentResults.length*100);
    review.teacherNote=String(body.teacherNote||'').slice(0,3000);review.editedAt=new Date().toISOString();
    await saveReviews(reviews);await syncAssessmentGrades();
    return sendJson(res,200,{ok:true,review});
  }
  const maxScore=Number(review.maxScore)||100;const score=Number(body.score);
  if(!Number.isFinite(score)||score<0||score>maxScore)return sendJson(res,400,{error:`0점부터 ${maxScore}점 사이로 입력해 주세요.`});
  review.score=Math.round(score);review.teacherNote=String(body.teacherNote||'').slice(0,3000);review.editedAt=new Date().toISOString();
  await saveReviews(reviews);await syncAssessmentGrades();
  sendJson(res,200,{ok:true,review});
}

async function approvePendingStudent(req,res) {
  if(previewMode)return sendJson(res,403,{error:'학생 추가 승인은 본인 컴퓨터의 로컬 실행에서만 가능합니다.'});
  const body=await readJson(req);
  const {relative}=decodeId(String(body.fileId||''));
  const reviews=await readReviews();
  const review=reviews[relative];
  if(!review||!Array.isArray(review.pendingStudents))return sendJson(res,404,{error:'승인 대기 중인 학생 후보를 찾을 수 없습니다.'});
  const index=Number(body.pendingIndex);
  if(!Number.isInteger(index)||index<0||index>=review.pendingStudents.length)return sendJson(res,404,{error:'학생 후보를 찾을 수 없습니다.'});
  const candidate=review.pendingStudents[index];
  const workspace=await scanWorkspace();
  const assessment=workspace.assessments.find(item=>item.files.some(file=>file.relative===relative));
  if(!assessment)return sendJson(res,404,{error:'수행평가 자료를 찾을 수 없습니다.'});
  const context=assessment.files.find(file=>file.relative===relative).context;
  const course=assessment.course||'';
  const studentId=String(candidate.studentId||'').trim();
  const name=String(candidate.name||'').trim();
  if(!/^\d{4,40}$/.test(studentId)||!name)return sendJson(res,400,{error:'AI가 신규 학생의 학번과 이름을 모두 정확하게 읽지 못했습니다. 이 후보는 자동 등록할 수 없습니다.'});
  const roster=assessment.roster||[];
  const className=resolveRosterClass(candidate.className||context.className||'',roster)||normalizeClassName(candidate.className||context.className||'',studentId);
  if(!className)return sendJson(res,400,{error:'학생의 반을 확인할 수 없습니다. 파일을 반 폴더에 두거나 명렬표에 반 정보를 넣어 주세요.'});
  review.studentResults=Array.isArray(review.studentResults)?review.studentResults:[];
  const existingById=roster.find(student=>student.className===className&&student.studentId===studentId);
  if(existingById){
    candidate.studentId=existingById.studentId;candidate.name=existingById.name;candidate.className=className;candidate.approvalRequired=false;review.studentResults.push(candidate);review.pendingStudents.splice(index,1);await saveReviews(reviews);await syncAssessmentGrades();return sendJson(res,200,{ok:true,added:false,student:existingById,remaining:review.pendingStudents.length});
  }
  if(roster.some(student=>student.className===className&&student.name.replace(/\s/g,'').toLowerCase()===name.replace(/\s/g,'').toLowerCase()))return sendJson(res,409,{error:'같은 반 명렬표에 같은 이름의 학생이 있습니다. 학번을 다시 확인해 주세요.'});
  const student={className,studentId,name};
  if(assessment.layout==='assessment-root')await saveAssessmentRoster(assessment.name,[...roster,student]);
  else await saveCourseRoster(course,[...roster,student]);
  candidate.studentId=student.studentId;candidate.name=student.name;candidate.className=className;candidate.approvalRequired=false;candidate.approvedAt=new Date().toISOString();
  review.studentResults.push(candidate);review.pendingStudents.splice(index,1);
  const allResults=[...review.studentResults,...review.pendingStudents];
  review.score=allResults.length?Math.round(allResults.reduce((sum,item)=>sum+(Number(item.score)||0)/(Number(item.maxScore)||100),0)/allResults.length*100):0;
  review.updatedAt=new Date().toISOString();
  await saveReviews(reviews);
  await syncAssessmentGrades();
  sendJson(res,200,{ok:true,added:true,student,remaining:review.pendingStudents.length});
}

async function uploadCriteria(req,res) {
  if(previewMode)return sendJson(res,403,{error:'개인 자료는 본인 컴퓨터의 로컬 실행에서만 저장할 수 있습니다.'});
  const body=await readRequest(req);
  const form=await new Request('http://localhost/api/criteria',{method:'POST',headers:req.headers,body}).formData();
  const upload=form.get('file');
  const assessmentName=String(form.get('assessmentName')||form.get('assessment')||'').trim();
  const course=String(form.get('course')||'').trim();
  if(!upload||typeof upload.arrayBuffer!=='function'||!upload.size)return sendJson(res,400,{error:'평가 기준 파일을 선택해 주세요.'});
  if(!assessmentName||assessmentName==='.'||assessmentName==='..'||/[\\/\0]/.test(assessmentName)||assessmentName.startsWith('.'))return sendJson(res,400,{error:'수행평가 이름이 올바르지 않습니다.'});
  if(course&& (course==='.'||course==='..'||/[\\/\0]/.test(course)||course.startsWith('.')))return sendJson(res,400,{error:'과목 이름이 올바르지 않습니다.'});
  const extension=path.extname(upload.name).slice(1).toLowerCase();
  if(!extensions.has(extension)||['mp4','mov','webm','avi','m4v','mp3','wav','m4a'].includes(extension))return sendJson(res,415,{error:'지원되는 평가 기준 문서를 선택해 주세요.'});
  const destination=path.resolve(criteriaRoot,...(course?[course,assessmentName]:[assessmentName]));
  if(!isWithin(criteriaRoot,destination))return sendJson(res,400,{error:'기준 문서 폴더가 올바르지 않습니다.'});
  await mkdir(destination,{recursive:true,mode:0o700});
  const original=path.basename(upload.name).slice(0,200);
  let target=path.join(destination,original);
  const extensionWithDot=path.extname(original); const base=path.basename(original,extensionWithDot);
  let index=2; while(true){try{await stat(target);target=path.join(destination,`${base}-${index++}${extensionWithDot}`)}catch(error){if(error.code==='ENOENT')break;throw error}}
  const bytes=Buffer.from(await upload.arrayBuffer());
  if(bytes.length>maxFileBytes)return sendJson(res,413,{error:'기준 문서는 100MB 이하로 올려주세요.'});
  await writeFile(target,bytes,{flag:'wx',mode:0o600});
  sendJson(res,201,{name:path.basename(target),size:bytes.length,folder:path.relative(workspaceRoot,destination).split(path.sep).join('/')});
}

async function setAssessmentCriteria(req,res) {
  if(previewMode)return sendJson(res,403,{error:'평가기준 연결은 개인 컴퓨터의 로컬 실행에서만 가능합니다.'});
  const body=await readJson(req);
  const key=String(body.assessmentKey||'');
  if(!/^[A-Za-z0-9_-]{1,300}$/.test(key))return sendJson(res,400,{error:'수행평가를 선택해 주세요.'});
  const workspace=await scanWorkspace();
  const assessment=workspace.assessments.find(item=>item.key===key);
  if(!assessment)return sendJson(res,404,{error:'수행평가를 찾을 수 없습니다.'});
  if(assessment.layout!=='assessment-root')return sendJson(res,409,{error:'기존 폴더 구조의 기준 문서는 현재 폴더 경로에서 읽습니다.'});
  const allFiles=await walkFiles(criteriaRoot);
  const available=new Set(allFiles.map(file=>file.relative));
  const selected=Array.isArray(body.relativePaths)?[...new Set(body.relativePaths.map(value=>String(value)))]:[];
  if(selected.some(relative=>!available.has(relative)))return sendJson(res,400,{error:'선택한 기준 파일이 평가기준 폴더에서 확인되지 않습니다. 폴더를 다시 읽어주세요.'});
  const links=await readCriteriaLinks();
  links[key]=selected.filter(relative=>!relative.startsWith(`${assessment.assessmentName}/`));
  await saveCriteriaLinks(links);
  const activeCount=new Set([...allFiles.filter(file=>file.relative.startsWith(`${assessment.assessmentName}/`)).map(file=>file.relative),...links[key]]).size;
  sendJson(res,200,{ok:true,selectedCount:links[key].length,activeCount});
}

async function serveLocalFile(res,id) {
  try {
    const {absolute}=decodeId(id); const info=await stat(absolute);
    if(!info.isFile())return sendJson(res,404,{error:'파일을 찾을 수 없습니다.'});
    const extension=path.extname(absolute).toLowerCase(); const bytes=await readFile(absolute);
    const contentType=({'.pdf':'application/pdf','.png':'image/png','.jpg':'image/jpeg','.jpeg':'image/jpeg','.webp':'image/webp','.gif':'image/gif','.bmp':'image/bmp','.mp4':'video/mp4','.webm':'video/webm','.mov':'video/quicktime'})[extension]||'application/octet-stream';
    res.writeHead(200,{'content-type':contentType,'content-length':bytes.length,'content-disposition':`inline; filename*=UTF-8''${encodeURIComponent(path.basename(absolute))}`,'cache-control':'private, max-age=30','x-content-type-options':'nosniff'});res.end(bytes);
  }catch(error){sendJson(res,error.status||404,{error:error.message||'파일을 찾을 수 없습니다.'})}
}

async function serveStatic(req,res,pathname) {
  let decoded;try{decoded=decodeURIComponent(pathname)}catch{return sendJson(res,400,{error:'잘못된 경로입니다.'})}
  if(decoded.split('/').some(part=>part.startsWith('.')))return sendJson(res,404,{error:'파일을 찾을 수 없습니다.'});
  const absolute=path.resolve(root,`.${decoded==='/'?'/index.html':decoded}`);
  if(!isWithin(root,absolute))return sendJson(res,403,{error:'요청할 수 없는 경로입니다.'});
  if([materialsRoot,criteriaRoot,metadataRoot].some(folder=>isWithin(folder,absolute)))return sendJson(res,404,{error:'파일을 찾을 수 없습니다.'});
  try{let target=absolute;const info=await stat(target);if(info.isDirectory())target=path.join(target,'index.html');const content=await readFile(target);res.writeHead(200,{'content-type':mimeTypes[path.extname(target).toLowerCase()]||'application/octet-stream','cache-control':path.basename(target)==='index.html'?'no-store':'public, max-age=3600'});res.end(content)}catch{sendJson(res,404,{error:'파일을 찾을 수 없습니다.'})}
}

const server=http.createServer(async(req,res)=>{
  try{
    const url=new URL(req.url,`http://${req.headers.host||'localhost'}`);
    if(url.pathname==='/api/workspace'&&req.method==='GET')return sendJson(res,200,previewMode?{courses:[],assessments:[],assessmentCount:0,courseCount:0,fileCount:0,storageUsedBytes:0,criteriaBytes:0,localRun:false}:await scanWorkspace());
    if(url.pathname==='/api/ai-key'&&(req.method==='POST'||req.method==='DELETE'))return await configureAiKey(req,res);
    if(url.pathname==='/api/grades.xlsx'&&req.method==='GET'){
      if(previewMode)return sendJson(res,403,{error:'Excel 다운로드는 로컬 실행에서만 가능합니다.'});
      const key=url.searchParams.get('assessment');
      const workspace=await scanWorkspace();
      const assessment=workspace.assessments.find(item=>item.key===key);
      if(!assessment)return sendJson(res,404,{error:'수행평가를 찾을 수 없습니다.'});
      const workbook=buildGradeWorkbook(assessment);
      const filename=`${assessment.course?`${assessment.course}_`:''}${assessment.name}_학생별점수.xlsx`.replace(/[\\/:*?"<>|]/g,'_');
      res.writeHead(200,{'content-type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','content-length':workbook.length,'content-disposition':`attachment; filename="grades.xlsx"; filename*=UTF-8''${encodeURIComponent(filename)}`,'cache-control':'no-store'});
      return res.end(workbook);
    }
    const fileMatch=url.pathname.match(/^\/api\/local-file\/([A-Za-z0-9_-]+)$/);
    if(fileMatch&&req.method==='GET'){if(previewMode)return sendJson(res,403,{error:'온라인 미리보기에서는 로컬 자료 파일에 접근할 수 없습니다.'});return await serveLocalFile(res,fileMatch[1])}
    if(url.pathname==='/api/grade-batch'&&req.method==='POST'){
      const now=Date.now();const key=req.socket.remoteAddress||'unknown';const recent=(analysisRequests.get(key)||[]).filter(time=>now-time<60000);if(recent.length>=20)return sendJson(res,429,{error:'요청이 잠시 많아요. 1분 뒤 다시 시도해 주세요.'});recent.push(now);analysisRequests.set(key,recent);return await gradeBatch(req,res)
    }
    if(url.pathname==='/api/roster'&&req.method==='POST')return await receiveRoster(req,res);
    if(url.pathname==='/api/file-student'&&req.method==='PATCH')return await updateFileStudent(req,res);
    if(url.pathname==='/api/assessment-criteria'&&req.method==='PUT')return await setAssessmentCriteria(req,res);
    if(url.pathname==='/api/approve-student'&&req.method==='POST')return await approvePendingStudent(req,res);
    if(url.pathname==='/api/open-folder'&&(req.method==='GET'||req.method==='POST'))return openFolderInExplorer(res);
    if(url.pathname==='/api/criteria'&&req.method==='POST')return await uploadCriteria(req,res);
    if(url.pathname==='/api/review'&&req.method==='PATCH')return await updateGrade(req,res);
    if(req.method!=='GET'&&req.method!=='HEAD')return sendJson(res,405,{error:'지원하지 않는 요청입니다.'});
    return await serveStatic(req,res,url.pathname);
  }catch(error){sendJson(res,error.status||500,{error:error.message||'요청을 처리하지 못했어요.'})}
});

if(!previewMode){await mkdir(materialsRoot,{recursive:true,mode:0o700});await mkdir(criteriaRoot,{recursive:true,mode:0o700});await mkdir(metadataRoot,{recursive:true,mode:0o700})}
server.listen(port,host,()=>console.log(`자료 폴더 ${previewMode?'미리보기':'로컬'} 서버가 ${host}:${port}에서 준비됐습니다.`));
