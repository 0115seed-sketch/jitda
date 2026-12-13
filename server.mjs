import http from 'node:http';
import { mkdir, readFile, stat, statfs, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { randomUUID } from 'node:crypto';

const root = path.dirname(fileURLToPath(import.meta.url));
const port = Number(process.env.PORT || 3000);
const previewMode = process.argv.includes('--preview');
const host = previewMode ? '0.0.0.0' : '127.0.0.1';
const maxBytes = 100 * 1024 * 1024;
const dataRoot = path.resolve(process.env.DATA_DIR || path.join(root, 'data'));
const uploadsRoot = path.join(dataRoot, 'uploads');
const recordsPath = path.join(dataRoot, 'records.json');
const analysisRequests = new Map();
const mimeTypes = {
  '.html': 'text/html; charset=utf-8', '.css': 'text/css; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8', '.mjs': 'text/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8', '.pdf': 'application/pdf',
};

function sendJson(res, status, data) {
  res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' });
  res.end(JSON.stringify(data));
}

async function readRequest(req) {
  const parts = [];
  let size = 0;
  for await (const part of req) {
    size += part.length;
    if (size > maxBytes) throw Object.assign(new Error('파일이 100MB를 넘습니다.'), { status: 413 });
    parts.push(part);
  }
  return Buffer.concat(parts);
}

async function getRecords() {
  try {
    const records = JSON.parse(await readFile(recordsPath, 'utf8'));
    return Array.isArray(records) ? records : [];
  } catch (error) {
    if (error.code === 'ENOENT') return [];
    throw error;
  }
}

async function saveRecords(records) {
  await writeFile(recordsPath, JSON.stringify(records, null, 2), { mode: 0o600 });
}

function publicRecord(record) {
  const { storageName, ...safe } = record;
  return { ...safe, fileUrl: `/api/files/${record.id}/content` };
}

function safeExtension(filename) {
  const ext = path.extname(filename).toLowerCase();
  return /^\.[a-z0-9]{1,10}$/.test(ext) ? ext : '.bin';
}

async function storageInfo(records) {
  const usage = records.reduce((sum, record) => sum + (Number(record.fileSize) || 0), 0);
  try {
    const disk = await statfs(dataRoot);
    const diskTotalBytes = Number(disk.blocks) * Number(disk.bsize);
    const diskAvailableBytes = Number(disk.bavail) * Number(disk.bsize);
    return { storageMode: 'local', storageUsedBytes: usage, diskTotalBytes, diskAvailableBytes };
  } catch {
    return { storageMode: 'local', storageUsedBytes: usage, diskTotalBytes: null, diskAvailableBytes: null };
  }
}

function htmlToText(html = '') {
  return html
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|h[1-6]|tr|li|div|section)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ').replace(/&amp;/gi, '&').replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>').replace(/&quot;/gi, '"').replace(/&#39;/gi, "'")
    .replace(/[ \t]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim();
}

async function parseDocument(file) {
  const form = new FormData();
  form.append('document', new Blob([file.bytes], { type: file.type || 'application/octet-stream' }), file.name);
  form.append('ocr', 'force');
  form.append('model', 'document-parse');
  const response = await fetch('https://api.upstage.ai/v1/document-digitization', {
    method: 'POST', headers: { authorization: `Bearer ${process.env.UPSTAGE_API_KEY}` },
    body: form, signal: AbortSignal.timeout(120_000),
  });
  const result = await response.json().catch(() => ({}));
  if (!response.ok) {
    const message = result?.error?.message || result?.message || `문서 인식 요청이 실패했어요 (${response.status}).`;
    throw Object.assign(new Error(message), { status: 502 });
  }
  const text = result?.content?.markdown || result?.content?.text || htmlToText(result?.content?.html || '') ||
    (Array.isArray(result?.elements) ? result.elements.map(item => htmlToText(item?.content?.html || item?.content?.text || '')).join('\n') : '');
  if (!text) throw Object.assign(new Error('문서에서 읽을 수 있는 글자를 찾지 못했어요. 선명한 이미지나 PDF인지 확인해 주세요.'), { status: 422 });
  return text.slice(0, 60_000);
}

async function gradeWithSolar({ text, studentName, topic }) {
  const instructions = `당신은 미적분Ⅰ 수행평가에서 교사의 검토를 돕는 보조자입니다. 아래는 OCR로 읽은 학생의 원본 자료입니다. OCR 오류가 있을 수 있으므로 확인할 수 없는 계산이나 내용을 추측하지 마세요. 학생 이름은 출력하지 말고, 학생을 낙인찍거나 단정하지 마세요. 결과는 반드시 JSON 객체 하나로 반환하세요.\n\n평가 기준(100점):\n1) 함수의 극한 문제 해결 30점: 올바르게 해결 30, 과정에 수학적 오류 20, 해결하지 못함 10.\n2) 미분 문제 해결 30점: 올바르게 해결 30, 과정에 수학적 오류 20, 해결하지 못함 10.\n3) 탐구 보고서 40점: 주제 및 선정 이유, 수학 탐구 과정, 결론 및 느낀점의 3개 항목 작성 40, 2개 작성 30, 1개 이하 작성 20.\n항목별 점수는 각각 [30,20,10], [30,20,10], [40,30,20] 중 하나만 제시하세요. 보고서에서 문제 풀이 부분을 찾을 수 없는 경우 해결하지 못함으로 자동 단정하지 말고 해당 부분을 확인하도록 낮은 신뢰도로 표시하세요. 원문 근거가 없으면 '자료에서 확인 어려움'이라고 쓰세요.\n\nJSON 형식: {"summary":"자료 내용 요약 2~3문장","topic":"보고서에서 확인한 탐구 주제 또는 입력된 주제","scores":[30,30,40],"evidence":["극한 풀이에 대한 구체적인 원문 근거와 확인 의견","미분 풀이에 대한 구체적인 원문 근거와 확인 의견","보고서 세 항목의 작성 여부와 원문 근거"],"confidence":"높음|보통|낮음","teacherNote":"교사가 원본에서 추가로 확인할 점"}\n\n학생이 입력한 탐구 주제: ${topic || '입력되지 않음'}\nOCR 원문:\n${text}`;
  const response = await fetch('https://api.upstage.ai/v1/chat/completions', {
    method: 'POST',
    headers: { authorization: `Bearer ${process.env.UPSTAGE_API_KEY}`, 'content-type': 'application/json' },
    body: JSON.stringify({
      model: 'solar-pro-4', temperature: 0.1, response_format: { type: 'json_object' },
      messages: [
        { role: 'system', content: '주어진 근거만 사용해 한국어로 응답하세요. 교사를 위한 참고용이며 최종 판정은 하지 않습니다.' },
        { role: 'user', content: instructions },
      ],
    }),
    signal: AbortSignal.timeout(120_000),
  });
  const result = await response.json().catch(() => ({}));
  if (!response.ok) {
    const message = result?.error?.message || `Solar 요청이 실패했어요 (${response.status}).`;
    throw Object.assign(new Error(message), { status: 502 });
  }
  const content = result?.choices?.[0]?.message?.content;
  if (!content) throw Object.assign(new Error('Solar가 채점 의견을 반환하지 않았어요.'), { status: 502 });
  let parsed;
  try { parsed = JSON.parse(content); }
  catch { throw Object.assign(new Error('Solar 응답을 읽지 못했어요. 다시 시도해 주세요.'), { status: 502 }); }
  const allowed = [[30, 20, 10], [30, 20, 10], [40, 30, 20]];
  parsed.scores = allowed.map((options, index) => options.includes(Number(parsed.scores?.[index])) ? Number(parsed.scores[index]) : options.at(-1));
  parsed.evidence = [0, 1, 2].map(index => String(parsed.evidence?.[index] || '원본 자료에서 확인이 필요합니다.').slice(0, 1200));
  return {
    summary: String(parsed.summary || '원본 자료를 확인해 주세요.').slice(0, 1800),
    topic: String(parsed.topic || topic || '탐구 주제 확인 필요').slice(0, 180),
    scores: parsed.scores, evidence: parsed.evidence,
    confidence: ['높음', '보통', '낮음'].includes(parsed.confidence) ? parsed.confidence : '낮음',
    teacherNote: String(parsed.teacherNote || '원본과 대조해 최종 확인해 주세요.').slice(0, 1000),
  };
}

async function receiveUpload(req, res) {
  const body = await readRequest(req);
  const request = new Request('http://localhost/api/upload', { method: 'POST', headers: req.headers, body });
  const form = await request.formData();
  const upload = form.get('file');
  if (!upload || typeof upload.arrayBuffer !== 'function' || !upload.size) return sendJson(res, 400, { error: '분석할 파일을 선택해 주세요.' });
  if (upload.size > maxBytes) return sendJson(res, 413, { error: '파일은 100MB 이하로 올려주세요.' });
  const originalName = path.basename(String(upload.name || '제출자료')).slice(0, 240);
  const id = randomUUID();
  const storageName = `${id}${safeExtension(originalName)}`;
  const bytes = Buffer.from(await upload.arrayBuffer());
  await mkdir(uploadsRoot, { recursive: true, mode: 0o700 });
  await writeFile(path.join(uploadsRoot, storageName), bytes, { flag: 'wx', mode: 0o600 });
  const record = {
    id,
    name: String(form.get('studentName') || '이름 미입력').slice(0, 80),
    className: String(form.get('className') || '2학년 2반').slice(0, 40),
    topic: String(form.get('topic') || '탐구 주제 미입력').slice(0, 180),
    file: originalName,
    type: String(form.get('fileType') || safeExtension(originalName).slice(1).toUpperCase()).slice(0, 10),
    fileSize: bytes.length,
    createdAt: new Date().toISOString(),
    status: '검토 필요',
    score: 0,
    scores: [0, 0, 0],
    evidence: ['교사가 원본과 대조해 확인해 주세요.', '교사가 원본과 대조해 확인해 주세요.', '보고서 항목을 직접 확인해 주세요.'],
    report: '원본 자료가 로컬 폴더에 저장되었습니다. AI 분석을 하지 않았습니다.',
    aiGenerated: false,
    note: '',
    storageName,
  };
  const records = await getRecords();
  records.unshift(record);
  await saveRecords(records);

  const wantsAnalysis = form.get('analyze') === 'true';
  if (wantsAnalysis) {
    if (!process.env.UPSTAGE_API_KEY) {
      record.analysisError = '서버에 Upstage API 키가 설정되지 않아 원본만 저장했습니다.';
    } else if (/\.(mp4|mov|webm|avi|m4v|mp3|wav|m4a)$/i.test(originalName)) {
      record.analysisError = '영상·음성 자료는 자동 글자 인식 대상이 아니어서 원본만 저장했습니다.';
    } else {
      try {
        const text = await parseDocument({ name: originalName, type: upload.type, bytes });
        record.extractedText = text;
        const result = await gradeWithSolar({ text, studentName: record.name, topic: record.topic });
        Object.assign(record, result, {
          score: result.scores.reduce((sum, value) => sum + value, 0),
          report: result.summary,
          aiGenerated: true,
          aiModel: 'Upstage Solar Pro 4 + Document Parse',
        });
      } catch (error) {
        record.analysisError = error.message || 'AI 분석에 실패했습니다. 원본은 로컬에 저장했습니다.';
      }
    }
    if (record.analysisError) record.report = `AI 검토 초안을 만들지 못했습니다. 원본은 이 컴퓨터에 저장했습니다. ${record.analysisError}`;
  }
  await saveRecords(records);
  sendJson(res, 201, { record: publicRecord(record), saved: true, analysisRequested: wantsAnalysis });
}

async function updateRecord(req, res, id) {
  const bytes = await readRequest(req);
  let changes;
  try { changes = JSON.parse(bytes.toString('utf8')); }
  catch { return sendJson(res, 400, { error: '수정 내용을 읽지 못했어요.' }); }
  const records = await getRecords();
  const record = records.find(item => item.id === id);
  if (!record) return sendJson(res, 404, { error: '자료를 찾을 수 없습니다.' });
  if (Array.isArray(changes.scores) && changes.scores.length === 3) {
    const limits = [30, 30, 40];
    record.scores = changes.scores.map((score, index) => Math.max(0, Math.min(limits[index], Number(score) || 0)));
    record.score = record.scores.reduce((sum, score) => sum + score, 0);
  }
  if (typeof changes.note === 'string') record.note = changes.note.slice(0, 3000);
  if (changes.status === '검토 완료' || changes.status === '검토 필요') record.status = changes.status;
  await saveRecords(records);
  sendJson(res, 200, { record: publicRecord(record) });
}

async function listFiles(res) {
  const records = await getRecords();
  sendJson(res, 200, { records: records.map(publicRecord), ...(await storageInfo(records)) });
}

async function serveStoredFile(res, id) {
  const records = await getRecords();
  const record = records.find(item => item.id === id);
  if (!record || !record.storageName || !/^[\da-f-]{36}$/i.test(id)) return sendJson(res, 404, { error: '파일을 찾을 수 없습니다.' });
  try {
    const bytes = await readFile(path.join(uploadsRoot, record.storageName));
    const ext = safeExtension(record.file).toLowerCase();
    const contentType = ({ '.pdf': 'application/pdf', '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.webp': 'image/webp', '.gif': 'image/gif', '.mp4': 'video/mp4', '.webm': 'video/webm', '.mov': 'video/quicktime' })[ext] || 'application/octet-stream';
    res.writeHead(200, { 'content-type': contentType, 'content-length': bytes.length, 'content-disposition': `inline; filename*=UTF-8''${encodeURIComponent(record.file)}`, 'cache-control': 'private, max-age=60', 'x-content-type-options': 'nosniff' });
    res.end(bytes);
  } catch {
    sendJson(res, 404, { error: '저장된 원본 파일을 찾을 수 없습니다.' });
  }
}

async function serveStatic(req, res, pathname) {
  let decodedPath;
  try { decodedPath = decodeURIComponent(pathname); }
  catch { return sendJson(res, 400, { error: '잘못된 경로입니다.' }); }
  if (decodedPath.split('/').some(part => part.startsWith('.')) || decodedPath.split('/').includes('data')) return sendJson(res, 404, { error: '파일을 찾을 수 없습니다.' });
  let filePath = path.resolve(root, `.${decodedPath === '/' ? '/index.html' : decodedPath}`);
  const relativePath = path.relative(root, filePath);
  if (relativePath.startsWith('..') || path.isAbsolute(relativePath)) return sendJson(res, 403, { error: '요청할 수 없는 경로입니다.' });
  try {
    const info = await stat(filePath);
    if (info.isDirectory()) filePath = path.join(filePath, 'index.html');
    const content = await readFile(filePath);
    res.writeHead(200, { 'content-type': mimeTypes[path.extname(filePath).toLowerCase()] || 'application/octet-stream', 'cache-control': path.basename(filePath) === 'index.html' ? 'no-store' : 'public, max-age=3600' });
    res.end(content);
  } catch {
    sendJson(res, 404, { error: '파일을 찾을 수 없습니다.' });
  }
}

const server = http.createServer(async (req, res) => {
  try {
    const url = new URL(req.url, `http://${req.headers.host || 'localhost'}`);
    if (url.pathname === '/api/status' && req.method === 'GET') {
      const records = await getRecords();
      return sendJson(res, 200, { aiConnected: Boolean(process.env.UPSTAGE_API_KEY), localRun: !previewMode, ...(await storageInfo(records)) });
    }
    if (url.pathname === '/api/files' && req.method === 'GET') return await listFiles(res);
    const contentMatch = url.pathname.match(/^\/api\/files\/([\da-f-]{36})\/content$/i);
    if (contentMatch && req.method === 'GET') return await serveStoredFile(res, contentMatch[1]);
    const updateMatch = url.pathname.match(/^\/api\/files\/([\da-f-]{36})$/i);
    if (updateMatch && req.method === 'PATCH') {
      if (previewMode) return sendJson(res, 403, { error: '개인 자료는 사이트 미리보기가 아니라 본인 컴퓨터의 로컬 실행에서만 수정할 수 있어요.' });
      return await updateRecord(req, res, updateMatch[1]);
    }
    if (url.pathname === '/api/upload' && req.method === 'POST') {
      if (previewMode) return sendJson(res, 403, { error: '현재 사이트 미리보기는 온라인 작업 공간에서 실행 중이에요. 학생 자료 보호를 위해 이 화면에서는 업로드를 막았습니다. 파일을 본인 컴퓨터에 저장하려면 README의 로컬 실행 안내를 따라 실행해 주세요.' });
      const now = Date.now();
      const key = req.socket.remoteAddress || 'unknown';
      const recent = (analysisRequests.get(key) || []).filter(time => now - time < 60_000);
      if (recent.length >= 20) return sendJson(res, 429, { error: '요청이 잠시 많아요. 1분 뒤 다시 시도해 주세요.' });
      recent.push(now);
      analysisRequests.set(key, recent);
      return await receiveUpload(req, res);
    }
    if (req.method !== 'GET' && req.method !== 'HEAD') return sendJson(res, 405, { error: '지원하지 않는 요청입니다.' });
    return await serveStatic(req, res, url.pathname);
  } catch (error) {
    sendJson(res, error.status || 500, { error: error.message || '요청을 처리하지 못했어요.' });
  }
});

await mkdir(uploadsRoot, { recursive: true, mode: 0o700 });
server.listen(port, host, () => console.log(`수행온 ${previewMode ? '미리보기' : '로컬'} 서버가 ${host}:${port}에서 준비됐습니다.`));
