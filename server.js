import express from 'express';
import { readFileSync, writeFileSync, existsSync, mkdirSync, unlinkSync } from 'fs';
import { join, dirname } from 'path';
import { fileURLToPath } from 'url';
import { execSync } from 'child_process';
import multer from 'multer';

const __dirname = dirname(fileURLToPath(import.meta.url));
const CONFIG = JSON.parse(readFileSync(join(__dirname, 'demo', 'config.json'), 'utf-8'));
const GEN_PROMPT = readFileSync(join(__dirname, 'demo', 'generate_prompt.txt'), 'utf-8');
const OUTLINE_PROMPT = readFileSync(join(__dirname, 'demo', 'outline_prompt.txt'), 'utf-8');
const PROSE_PROMPT = readFileSync(join(__dirname, 'demo', 'chapter_prose_prompt.txt'), 'utf-8');
const FIGURE_PROMPT = readFileSync(join(__dirname, 'demo', 'figure_extract_prompt.txt'), 'utf-8');

const app = express();
const AI_KEY = process.env.AI_KEY;
if (!AI_KEY) { console.error('AI_KEY env var required'); process.exit(1); }
const AI_BASE = 'https://api.deepseek.com/v1';
const AI_MODEL = 'deepseek-v4-flash';
const OUTPUT_DIR = join(__dirname, 'output');
const PUBLIC_DIR = join(__dirname, 'demo');

[OUTPUT_DIR, join(PUBLIC_DIR, 'uploads')].forEach(d => {
  if (!existsSync(d)) mkdirSync(d, { recursive: true });
});

app.use(express.json({ limit: '5mb' }));
app.use(express.static(PUBLIC_DIR, {
  setHeaders: (res, path) => {
    if (path.endsWith('.html')) {
      res.set('Cache-Control', 'no-cache, no-store, must-revalidate');
    }
  }
}));
app.use('/output', express.static(OUTPUT_DIR));

const upload = multer({ dest: join(PUBLIC_DIR, 'uploads') });

// ===== HELPERS =====
const ipCounts = new Map();
setInterval(() => ipCounts.clear(), 60000);
function rateLimit(req, res, next) {
  const ip = req.ip || req.connection.remoteAddress;
  const count = (ipCounts.get(ip) || 0) + 1;
  ipCounts.set(ip, count);
  if (count > 30) return res.status(429).json({ error: 'Too fast' });
  next();
}
function sanitize(msg) { return String(msg).slice(0, 10000).replace(/[<>]/g, ''); }
function safeFilename(title) { return String(title || '论文').replace(/[\\/:*?"<>|]/g, '').slice(0, 40).trim() || '论文'; }

async function callAI(messages, maxTokens = 8000, temp = 0.7) {
  const body = JSON.stringify({ model: AI_MODEL, messages, temperature: temp, max_tokens: maxTokens, thinking: { type: "disabled" } });
  let lastError = null;

  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), 120000);
      const res = await fetch(AI_BASE + '/chat/completions', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + AI_KEY },
        body,
        signal: controller.signal,
      });
      clearTimeout(timer);
      const d = await res.json();
      const text = d.choices?.[0]?.message?.content || '';
      if (text) return text;
      lastError = new Error('Empty response');
      console.log('callAI attempt ' + (attempt+1) + ' empty, retrying...');
    } catch (e) {
      lastError = e;
      if (e.name === 'AbortError') {
        console.log('callAI attempt ' + (attempt+1) + ' timeout, retrying...');
      } else {
        console.log('callAI attempt ' + (attempt+1) + ' failed: ' + e.message);
      }
    }
    if (attempt < 2) await new Promise(r => setTimeout(r, (attempt + 1) * 2000));
  }
  throw lastError || new Error('callAI all attempts failed');
}

// Parse AI-generated markdown paper into structured config
function parseMarkdownPaper(text) {
  const lines = text.split('\n');
  const result = {
    title: '',
    abstract: '',
    keywords: '',
    sections: [],
    references: [],
    acknowledgments: ''
  };

  let currentSection = null;  // { heading, level, body }
  let state = 'preamble';     // preamble | abstract | keywords | body | references | acknowledgments
  let abstractLines = [];
  let refLines = [];
  let ackLines = [];

  // Regex patterns
  const H1_PATTERN = /^#{1,3}\s*(第.{1,25}章|第[一二三四五六七八九十]章|第[0-9]+章|[一二三四五六七八九十]、)/;
  const H2_PATTERN = /^###\s*\d+\.\d+/;
  const H3_PATTERN = /^####\s*\d+\.\d+\.\d+/;

  for (let i = 0; i < lines.length; i++) {
    let line = lines[i];

    // Title: first # heading
    if (/^# [^#]/.test(line) && !result.title) {
      result.title = line.replace(/^# /, '').trim();
      continue;
    }

    // Abstract section
    if (line.includes('摘要') && line.startsWith('##')) {
      state = 'abstract';
      continue;
    }

    // Keywords
    if (line.includes('关键词') && line.startsWith('##')) {
      if (state === 'abstract') result.abstract = abstractLines.join('\n').trim();
      state = 'keywords';
      continue;
    }
    if (state === 'keywords') {
      const kw = line.replace(/^[#\s]*关键词[：:]\s*/, '').trim();
      if (kw) result.keywords = kw;
      state = 'body';
      continue;
    }

    // References section
    if ((line.includes('参考文献') || line.includes('参考资料')) && line.startsWith('##')) {
      if (currentSection) { result.sections.push(currentSection); currentSection = null; }
      state = 'references';
      continue;
    }

    // Acknowledgments
    if ((line.includes('致谢') || line.includes('致  谢')) && line.startsWith('##')) {
      if (currentSection) { result.sections.push(currentSection); currentSection = null; }
      state = 'acknowledgments';
      continue;
    }

    // Collect content based on state
    if (state === 'abstract') {
      if (line.trim()) abstractLines.push(line.trim());
      continue;
    }
    if (state === 'references') {
      if (line.trim()) refLines.push(line.trim());
      continue;
    }
    if (state === 'acknowledgments') {
      if (line.trim()) ackLines.push(line.trim());
      continue;
    }

    // Body: chapter/section detection
    if (H1_PATTERN.test(line)) {
      if (currentSection) result.sections.push(currentSection);
      const rawLabel = line.replace(/^##\s*/, '').trim();
      let realHeading = rawLabel;
      let overflow = '';
      const commaIdx = rawLabel.search(/[，。；：]/);
      if (commaIdx > 10) {
        realHeading = rawLabel.slice(0, commaIdx).trim();
        overflow = rawLabel.slice(commaIdx + 1).trim();
      }
      currentSection = { heading: realHeading, level: 1, content: [] };
      if (overflow && overflow.length > 5) {
        currentSection.content.push({ type: 'para', text: overflow });
      }
      continue;
    }

    if (H2_PATTERN.test(line)) {
      if (currentSection) {
        const label = line.replace(/^###\s*/, '').trim();
        currentSection.content.push({ type: 'heading', text: label, level: 2 });
      }
      continue;
    }

    if (H3_PATTERN.test(line)) {
      if (currentSection) {
        const label = line.replace(/^####\s*/, '').trim();
        currentSection.content.push({ type: 'heading', text: label, level: 3 });
      }
      continue;
    }

    // Strip stray #### markers and **bold** markdown
    line = line.replace(/^####\s*/g, '').replace(/\*\*(.+?)\*\*/g, '$1');

    // Filter meta-commentary (AI sometimes outputs template instructions)
    if (/[（(].*?(?:示例|如下|数据|具体).*?[）)]/.test(line.trim())) continue;

    // Regular paragraph
    if (line.trim() && currentSection) {
      currentSection.content.push({ type: 'para', text: line.trim() });
    }
  }

  // Save last section
  if (currentSection) result.sections.push(currentSection);

  result.abstract = result.abstract || abstractLines.join('\n').trim();
  result.references = refLines.length ? refLines : ['[1] '];
  result.acknowledgments = ackLines.join('\n').trim() || '感谢指导老师及学院培养。';
  result.keywords = result.keywords || '';

  // Fallback: if no sections found, put entire text as one section
  if (!result.sections.length && text.length > 100) {
    result.sections = [{
      heading: '正文',
      level: 1,
      content: [{ type: 'para', text: text.slice(0, 8000) }]
    }];
  }

  return result;
}

// Parse Phase 3 figure extraction output into a map: key "图4-1" or "表4-3" -> data block text
function parseFigureOutput(text) {
  const map = {};
  const lines = text.split('\n');
  let currentKey = null;
  let currentLines = [];

  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed) {
      // Skip empty lines (AI often inserts blank lines between title and data)
      continue;
    }
    const headerMatch = trimmed.match(/^([图表])(\d+[-–—]\d+)\s+(.+)/);
    if (headerMatch) {
      // Save previous block (accept even single-line entries as fallback)
      if (currentKey && currentLines.length > 1) {
        map[currentKey] = currentLines.join('\n');
      }
      currentKey = headerMatch[1] + headerMatch[2];
      currentLines = [trimmed];
    } else if (currentKey) {
      currentLines.push(trimmed);
    }
  }
  // Save last block (accept even single-line entries)
  if (currentKey && currentLines.length > 1) {
    map[currentKey] = currentLines.join('\n');
  }
  return map;
}

// Reconcile Phase 3 output keys with expected marker numbers.
// Phase 3 AI sometimes renumbers figures — match by title similarity instead.
function alignFigureMap(rawMap, markers) {
  if (!markers || markers.length === 0) return rawMap;

  const aligned = {};
  const rawEntries = Object.entries(rawMap); // [key, blockText]
  const used = new Set();

  for (const marker of markers) {
    // marker[0] = full match, marker[1] = number, marker[2] = title
    const mType = marker[0].startsWith('[表格') ? '表' : '图';
    const mNum = marker[1];  // e.g., "2-1"
    const mTitle = (marker[2] || '').trim();
    const expectedKey = mType + mNum;

    // If Phase 3 already used the correct key, use it
    if (rawMap[expectedKey] && !used.has(expectedKey)) {
      aligned[expectedKey] = rawMap[expectedKey];
      used.add(expectedKey);
      continue;
    }

    // Find best title match among unused entries
    let bestKey = null, bestScore = 0;
    for (const [rawKey, blockText] of rawEntries) {
      if (used.has(rawKey)) continue;
      const firstLine = blockText.split('\n')[0] || '';
      // Score: number of common characters / length of shorter title
      const shorter = mTitle.length < firstLine.length ? mTitle : firstLine;
      const longer = mTitle.length < firstLine.length ? firstLine : mTitle;
      if (shorter.length === 0) continue;
      let common = 0;
      for (const c of shorter) { if (longer.includes(c)) common++; }
      const score = common / shorter.length;
      if (score > bestScore) { bestScore = score; bestKey = rawKey; }
    }

    if (bestKey && bestScore > 0.5) {
      // Rename block to use correct number
      const block = rawMap[bestKey];
      const lines = block.split('\n');
      lines[0] = mType + mNum + ' ' + mTitle; // Fix the first line with correct number+title
      aligned[expectedKey] = lines.join('\n');
      used.add(bestKey);
      if (bestKey !== expectedKey) {
        console.log('  Aligned: ' + bestKey + ' -> ' + expectedKey + ' (score=' + (bestScore*100|0) + '%)');
      }
    } else {
      // No match — use raw data if available, otherwise leave missing
      if (rawMap[expectedKey]) {
        aligned[expectedKey] = rawMap[expectedKey];
        used.add(expectedKey);
      }
    }
  }

  // Keep any unmatched entries that have numbers matching expected pattern
  for (const [rawKey, blockText] of rawEntries) {
    if (!used.has(rawKey)) {
      aligned[rawKey] = blockText;
    }
  }

  return aligned;
}

// Deduplicate [图表:X-X ...] and [表格:X-X ...] markers within the prose
// AI sometimes outputs the same marker twice in one chapter; keep only first occurrence
// Also detects same-number 图表+表格 cross-type duplicates (same data, two formats)
function dedupMarkers(proseText) {
  const seen = new Set();
  const seenCross = new Map(); // num -> {type, title, match}
  let dupesRemoved = 0;
  let crossRemoved = 0;

  // Pass 1: remove exact duplicates
  let result = proseText.replace(/\[(图表|表格):(\d+[-–—]\d+)\s+([^\]]+)\]/g, (match, type, num, title) => {
    const key = type + ':' + num + ':' + title.trim();
    if (seen.has(key)) {
      dupesRemoved++;
      return '';
    }
    seen.add(key);

    // Track cross-type usage of same number
    const crossKey = num;  // just the number part
    if (seenCross.has(crossKey)) {
      const prev = seenCross.get(crossKey);
      if (prev.type !== type) {
        // Same number used for both 图表 and 表格 — check title similarity
        const t1 = prev.title.replace(/\s+/g, '');
        const t2 = title.replace(/\s+/g, '');
        const shorter = t1.length < t2.length ? t1 : t2;
        const longer = t1.length < t2.length ? t2 : t1;
        // Simple overlap: if one title contains the other or shares >60% chars
        let overlap = 0;
        for (const c of shorter) { if (longer.includes(c)) overlap++; }
        const sim = shorter.length > 0 ? overlap / shorter.length : 0;
        if (sim > 0.5) {
          // Same data, two formats — keep table (表格), remove chart (图表)
          crossRemoved++;
          console.log('Cross-dedup: removing [' + type + ':' + num + ' ' + title.trim().slice(0,20) + '] (sim=' + (sim*100|0) + '%), keeping [' + prev.type + ':' + num + ']');
          return type === '图表' ? '' : match;  // remove chart, keep table
        }
      }
    }
    seenCross.set(crossKey, { type, title: title.trim(), match });
    return match;
  });

  if (dupesRemoved > 0) console.log('Deduped ' + dupesRemoved + ' exact duplicate markers');
  if (crossRemoved > 0) console.log('Cross-deduped ' + crossRemoved + ' chart+table duplicates');

  // Pass 2: Renumber duplicate numbers within same type+chapter
  // If AI used 表2-1 for three different tables, renumber to 表2-1, 表2-2, 表2-3
  const renumberMap = new Map(); // old marker text -> new marker text
  const typeChCounters = {}; // "表格:2" -> next available number

  // Find all markers in order
  const allMarkers = [...result.matchAll(/\[(图表|表格):(\d+)[-–—](\d+)\s+([^\]]+)\]/g)];
  for (const m of allMarkers) {
    const type = m[1], chNum = m[2], figNum = m[3], title = m[4];
    const tKey = type + ':' + chNum;
    if (!typeChCounters[tKey]) typeChCounters[tKey] = new Set();

    if (typeChCounters[tKey].has(parseInt(figNum))) {
      // Duplicate number — assign next available
      let next = 1;
      while (typeChCounters[tKey].has(next)) next++;
      const newMarker = '[' + type + ':' + chNum + '-' + next + ' ' + title + ']';
      renumberMap.set(m[0], newMarker);
      typeChCounters[tKey].add(next);
    } else {
      typeChCounters[tKey].add(parseInt(figNum));
    }
  }

  if (renumberMap.size > 0) {
    console.log('Renumbered ' + renumberMap.size + ' duplicate-number markers:');
    for (const [old, new_] of renumberMap) {
      console.log('  ' + old.slice(0, 40) + ' -> ' + new_.slice(0, 40));
      result = result.replace(old, new_);
    }
  }

  return result;
}

// Merge figure data blocks into prose text, replacing [图表:...] and [表格:...] markers
function mergeFigures(proseText, figureMap) {
  if (!figureMap || Object.keys(figureMap).length === 0) {
    // No figures to merge, strip markers but keep as comments
    return proseText.replace(/\[(?:图表|表格):\d+[-–—]\d+\s+[^\]]+\]/g, '');
  }

  return proseText.replace(/\[(图表|表格):(\d+[-–—]\d+)\s+([^\]]+)\]/g, (match, type, num, title) => {
    // type is "图表" or "表格"
    // Map to Phase 3 output key: "图表:4-1" -> "图4-1", "表格:4-3" -> "表4-3"
    const prefix = type === '表格' ? '表' : '图';
    const key = prefix + num;
    const block = figureMap[key];
    if (block) {
      return '\n' + block + '\n';
    }
    // No matching data: remove marker, leave a note
    return '\n' + prefix + num + ' ' + title + '\n(图表数据暂缺)\n';
  });
}


// ===== CrossRef API: search real academic references =====
async function searchReferences(title) {
  try {
    const CN_SURNAMES = '王李张刘陈杨黄赵周吴徐孙马胡朱郭何罗高林郑梁谢宋唐许韩冯邓曹彭曾萧田董潘袁于蒋蔡余杜叶程苏魏吕丁任卢姚钟姜崔谭陆范汪廖石金贾韦夏付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤温芦施欧阳司马上官诸葛宇文鲜于';
    const cleanTitle = title.replace(/[（(].+?[）)]/g, '').replace(/[《》""""''""""""]/g, '');

    // Helper to format a single ref item
    function formatRef(item, n) {
      const t = (item.title && item.title[0]) || '';
      if (!t || t.length < 5) return null;
      const authors = (item.author || []).map(function(a) {
        var fam = (a.family || '').trim();
        var giv = (a.given || '').trim();
        if (!fam && !giv) return '';
        if (giv.length <= 2 && CN_SURNAMES.indexOf(giv) >= 0 && !(CN_SURNAMES.indexOf(fam) >= 0)) {
          var tmp = fam; fam = giv; giv = tmp;
        }
        if (fam.length <= 2 && /^[一-鿿]+$/.test(fam)) return fam + giv;
        return fam ? (fam + (giv ? ', ' + giv : '')) : (giv || '');
      }).filter(function(s) { return s.length >= 2; }).slice(0, 3);
      var authorSeen = {}, deduped = [];
      for (var j = 0; j < authors.length; j++) {
        if (!authorSeen[authors[j]]) { authorSeen[authors[j]] = true; deduped.push(authors[j]); }
      }
      const ac = (item.author || []).length;
      const authorStr = deduped.length ? deduped.join('，') + (deduped.length < ac ? '，等' : '') : '';
      var finalAuthor = authorStr || '佚名';
      const dp = ((item['published-print'] || item['created'] || {})['date-parts']);
      const year = (dp && dp[0] && dp[0][0]) || '';
      const journal = (item['container-title'] && item['container-title'][0]) || '';
      const volume = item.volume || '';
      const issue = item.issue || '';
      const page = item.page || '';
      let ref = '[' + n + '] ' + finalAuthor + '. ' + t;
      if (journal) ref += '[J]. ' + journal;
      if (year) ref += ', ' + year;
      if (volume) ref += ', ' + volume + (issue ? '(' + issue + ')' : '');
      if (page) ref += ': ' + page + '.';
      if (!page) ref += '.';
      return ref;
    }

    // Search with keywords extracted from title
    async function searchCrossRef(queryStr) {
      const q = encodeURIComponent(queryStr.slice(0, 80));
      const u = 'https://api.crossref.org/works?query=' + q + '&rows=25&filter=from-pub-date:2024-01-01';
      const ctrl = new AbortController();
      const tmr = setTimeout(function() { ctrl.abort(); }, 15000);
      const res = await fetch(u, {
        headers: { 'User-Agent': 'ThesisAgent/1.0 (mailto:student@example.com)' },
        signal: ctrl.signal,
      });
      clearTimeout(tmr);
      if (!res.ok) return [];
      const data = await res.json();
      return (data.message && data.message.items) || [];
    }

    // Search with main title
    var items = await searchCrossRef(cleanTitle);
    var cnOut = [], enOut = [], seen = new Set();

    function collect(items, maxCN, maxEN) {
      for (var i = 0; i < items.length; i++) {
        if (cnOut.length >= maxCN && enOut.length >= maxEN) break;
        var item = items[i];
        var t = (item.title && item.title[0]) || '';
        if (!t || t.length < 5) continue;
        var prefix = t.slice(0, 30);
        if (seen.has(prefix)) continue;
        seen.add(prefix);
        if (/[一-鿿]/.test(t) && cnOut.length < maxCN) {
          cnOut.push(item);
        } else if (!/[一-鿿]/.test(t) && enOut.length < maxEN) {
          enOut.push(item);
        }
      }
    }

    collect(items, 10, 1);

    // If not enough Chinese refs, search with broader keywords
    if (cnOut.length < 8) {
      var keywords = cleanTitle.replace(/[的地得了吗呢啊是的不和与或]/g, ' ').split(/\s+/).filter(function(w) { return w.length >= 2; }).slice(0, 3);
      if (keywords.length > 0) {
        var moreItems = await searchCrossRef(keywords.join(' '));
        collect(moreItems, 10, 1);
      }
    }

    // Still not enough? Try without year filter (older papers)
    if (cnOut.length < 5) {
      try {
        var oldUrl = 'https://api.crossref.org/works?query=' + encodeURIComponent(cleanTitle.slice(0, 80)) + '&rows=25';
        var oldRes = await fetch(oldUrl, { headers: { 'User-Agent': 'ThesisAgent/1.0 (mailto:student@example.com)' } });
        var oldData = await oldRes.json();
        var oldItems = (oldData.message && oldData.message.items) || [];
        collect(oldItems, 10, 1);
      } catch(e) {}
    }

    // Format: Chinese first, then English
    var refs = [];
    for (var k = 0; k < cnOut.length; k++) {
      var r = formatRef(cnOut[k], refs.length + 1);
      if (r) refs.push(r);
      if (refs.length >= 10) break;
    }
    for (var k2 = 0; k2 < enOut.length; k2++) {
      if (refs.length >= 11) break;
      var r2 = formatRef(enOut[k2], refs.length + 1);
      if (r2) refs.push(r2);
    }

    console.log('CrossRef found ' + refs.length + ' refs (CN=' + cnOut.length + ' EN=' + enOut.length + ')');
    return refs.length >= 3 ? refs.join('\n') : null;
  } catch (e) {
    console.error('CrossRef failed: ' + e.message);
    return null;
  }
}

// ===== UPLOAD + GENERATE =====
app.post('/generate-paper', upload.single('file'), async (req, res) => {
  try {
    let requirements = '';

    if (req.file) {
      const ext = req.file.originalname.split('.').pop().toLowerCase();
      if (ext === 'txt') {
        requirements = readFileSync(req.file.path, 'utf-8').slice(0, 8000);
      } else if (ext === 'docx') {
      try {
        requirements = execSync(
          'python3 ' + join(__dirname, 'report', 'extract_text.py') + ' ' +
          JSON.stringify(req.file.path),
          { timeout: 10000, encoding: 'utf-8' }
        ).slice(0, 8000);
      } catch (e) {
        console.error('Docx extract:', e.message);
        requirements = '';
      }
      if (!requirements.trim()) requirements = '[文件已上传: ' + req.file.originalname + ']';
      } else {
        requirements = '[文件: ' + req.file.originalname + ']';
      }
      // Clean up upload
      try { unlinkSync(req.file.path); } catch {}
    } else if (req.body.text) {
      requirements = String(req.body.text).slice(0, 8000);
    }

    if (!requirements.trim()) {
      return res.status(400).json({ error: 'Cannot extract text from file' });
    }

    // ===== PHASE 1: Generate outline =====
    console.log('Phase 1: Generating outline...');
    const outlineText = await callAI([
      { role: 'system', content: OUTLINE_PROMPT },
      { role: 'user', content: '根据以下材料生成论文提纲：\n\n' + requirements.slice(0, 3000) }
    ], 3000, 0.7);

    // Parse outline
    const titleMatch = outlineText.match(/##\s*论文题目\s*\n(.+)/);
    const absMatch = outlineText.match(/##\s*摘要\s*\n([\s\S]+?)(?=##\s*关键词)/);
    const kwMatch = outlineText.match(/##\s*关键词\s*\n(.+)/);
    let chapters = [...outlineText.matchAll(/###\s*(第.{1,25}章\s*.+)/g)].map(m => m[1].trim());
    if (chapters.length === 0) chapters = [...outlineText.matchAll(/##\s*(第.{1,25}章\s*.+)/g)].map(m => m[1].trim());
    console.log('Chapters found:', chapters.length, chapters.map(c => c.slice(0,20)));
    const title = titleMatch?.[1]?.trim() || '毕业论文';
    const abstract = absMatch?.[1]?.trim() || '';
    const keywords = kwMatch?.[1]?.trim() || '';

    // Phase 1.5: Search real references via CrossRef
    console.log('Phase 1.5: Searching references via CrossRef...');
    let refs = '';
    try {
      refs = await searchReferences(title) || '';
    } catch(e) { console.error('Ref search error:', e.message); }
    if (!refs || refs.length < 30) {
      refs = '[No refs found, please add manually]';
    }

    if (chapters.length === 0) {
      // Fallback: generate in one shot
      console.log('No chapters found, falling back to one-shot');
      const paperContent = await callAI([
        { role: 'system', content: GEN_PROMPT },
        { role: 'user', content: '请根据以下要求，撰写一篇完整的毕业设计论文：\n\n' + requirements }
      ], 8000, 0.7);
      return res.json({ success: true, reply: paperContent, requirements });
    }

     // ===== PHASE 2: Generate chapter prose with word count distribution =====
    console.log('Phase 2: Generating chapter prose...');

    // Extract target word count from requirements (e.g. "8000字", "1万字")
    const wordMatch = requirements.match(/(\d+)\s*[字万]/);
    let totalWords = 8000;
    if (wordMatch) {
      totalWords = parseInt(wordMatch[1]);
      if (requirements.includes('万')) totalWords *= 10000;
    }
    console.log('Target total words: ' + totalWords);

    // Distribute words across chapters (绪论: 15%, middle: ~25% each, 总结: 15%)
    const totalChs = chapters.length;
    const weights = chapters.map((ch, i) => {
      if (ch.includes('绪论') || ch.includes('引言')) return 0.15;
      if (ch.includes('总结') || ch.includes('展望') || ch.includes('结论')) return 0.15;
      return 0.70 / Math.max(totalChs - 2, 1);
    });
    const weightSum = weights.reduce((a, b) => a + b, 0);
    const chWords = weights.map(w => Math.round(totalWords * w / weightSum));

    const outlineCtx = outlineText.slice(0, 2000);
    const chapterJobs = chapters.map((ch, idx) => {
      const chNum = idx + 1;
      const refContext = refs ? '\n\n参考文献列表：\n' + refs : '';
      const chPrompt = '论文题目：' + title + '\n\n请撰写以下章节（第' + chNum + '章，目标' + chWords[idx] + '字）：\n' + ch + refContext;
      return callAI([
        { role: 'system', content: PROSE_PROMPT },
        { role: 'user', content: chPrompt }
      ], 6000, 0.7).then(content => ({ heading: ch, content }));
    });

    const chapterResults = (await Promise.allSettled(chapterJobs))
      .map((r, idx) => {
        if (r.status === 'rejected' || !r.value?.content || r.value.content.length <= 100) {
          console.log('Chapter ' + (idx+1) + ' MISSING: ' + chapters[idx]?.slice(0, 30));
          return null;
        }
        return r.value;
      })
      .filter(Boolean);

    if (chapterResults.length === 0) {
      console.log('All chapters failed, falling back to one-shot');
      const paperContent = await callAI([
        { role: 'system', content: GEN_PROMPT },
        { role: 'user', content: '请根据以下要求，撰写一篇完整的毕业设计论文：\n\n' + requirements }
      ], 8000, 0.7);
      return res.json({ success: true, reply: paperContent, requirements });
    }

    console.log('Phase 2 done: ' + chapterResults.length + '/' + chapters.length + ' chapters');

    // Assemble prose paper
    let prosePaper = '# ' + title + '\n\n## 摘要\n' + abstract + '\n\n## 关键词\n' + keywords + '\n\n';
    for (const ch of chapterResults) {
      prosePaper += ch.content + '\n\n';
    }

    // Strip inline markdown tables (AI sometimes outputs them instead of [表格:X-X] markers)
    prosePaper = prosePaper.replace(/^\|[-|\s]+\|$/gm, '').replace(/^\|.*\|$/gm, '');
    // Deduplicate markers BEFORE Phase 3 (AI sometimes outputs same marker twice)
    prosePaper = dedupMarkers(prosePaper);

    // ===== PHASE 3: Figure extraction (1 call, scans all markers) =====
    console.log('Phase 3: Extracting figure data...');
    let figureMap = {};
    try {
      // Collect all markers from the prose
      const markers = [...prosePaper.matchAll(/\[(?:图表|表格):(\d+[-–—]\d+)\s+([^\]]+)\]/g)];
      console.log('Figure markers found:', markers.length, markers.map(m => m[0].slice(0, 30)));

      if (markers.length > 0) {
        // Phase 3 may need multiple calls if many markers (avoid output truncation)
        const BATCH_SIZE = 10;
        figureMap = {};

        if (markers.length <= BATCH_SIZE) {
          const figureText = await callAI([
            { role: 'system', content: FIGURE_PROMPT },
            { role: 'user', content: '以下是论文全文，文中用 [图表:编号 标题] 或 [表格:编号 标题] 标记了需要插图/表格的位置。请为每个标记生成数据表格。\n\n=== 正文 ===\n' + prosePaper.slice(0, 16000) }
          ], 10000, 0.7);
          Object.assign(figureMap, parseFigureOutput(figureText));
        } else {
          // Batch mode: split markers into groups to avoid AI output truncation
          console.log('Phase 3 batching: ' + markers.length + ' markers in groups of ' + BATCH_SIZE);
          for (let b = 0; b < markers.length; b += BATCH_SIZE) {
            const batch = markers.slice(b, b + BATCH_SIZE);
            const batchList = batch.map(m => m[0]).join('\n');
            const figureText = await callAI([
              { role: 'system', content: FIGURE_PROMPT },
              { role: 'user', content: '请为以下标记生成数据表格（共' + batch.length + '个）：\n\n' + batchList }
            ], 8000, 0.7);
            const batchMap = parseFigureOutput(figureText);
            console.log('  Batch ' + (b/BATCH_SIZE + 1) + ': ' + Object.keys(batchMap).length + '/' + batch.length + ' generated');
            Object.assign(figureMap, batchMap);
          }
        }

        // Reconcile AI numbering with marker numbering
        figureMap = alignFigureMap(figureMap, markers);

        console.log('Phase 3 done:', Object.keys(figureMap).length, '/' + markers.length + ' figures/tables generated');
        console.log('Figure keys:', Object.keys(figureMap));
      } else {
        console.log('Phase 3 skipped: no markers in prose');
      }
    } catch (e) {
      console.error('Phase 3 failed:', e.message);
      // Continue without figures
    }

    // ===== PHASE 3.5: Generate acknowledgments =====
    console.log('Phase 3.5: Generating acknowledgments...');
    let ackText = '感谢指导教师的悉心指导和学院的大力培养。';
    try {
      const ackPrompt = '请为这篇毕业论文写一段致谢（200-400字）。要真诚、具体，包括：感谢指导教师的具体指导、感谢学院培养、感谢同学朋友帮助、感谢家人支持。用"时光荏苒"或"光阴似箭"开头。只输出致谢内容，不要加标题。';
      ackText = await callAI([
        { role: 'system', content: '你是毕业论文写作助手，专门撰写致谢部分。' },
        { role: 'user', content: ackPrompt + '\n\n论文题目：' + title + '\n摘要：' + abstract.slice(0, 300) }
      ], 1500, 0.8);
      if (!ackText || ackText.length < 20) ackText = '感谢指导教师的悉心指导和学院的大力培养。';
      console.log('Acknowledgments: ' + ackText.length + ' chars');
    } catch(e) {
      console.log('Acknowledgments generation failed, using default');
    }
    // ===== PHASE 3.6: Generate review form content =====
    console.log('Phase 3.6: Generating review form content...');
    let reviewContent = { purpose: '', outline: '', methods: '', lunzheng: '', fangan: '' };
    try {
      const reviewPrompt = [
        '根据以下论文信息，生成毕业设计评审表和开题报告书所需的内容。',
        '',
        '论文题目：' + title,
        '摘要：' + abstract.slice(0, 400),
        '章节结构：' + chapters.map(c => c.replace(/^第.+章\s*/, '')).join('、'),
        '',
        '请严格按以下格式输出（每个【标记】独占一行开头，标记后换行写内容）：',
        '',
        '【研究目的】',
        '（150-200字，说明为什么选这个题目，研究的意义和价值，要解决什么问题）',
        '',
        '【主要内容】',
        '1. （30-50字，第一个核心内容要点）',
        '2. （30-50字，第二个核心内容要点）',
        '3. （30-50字，第三个核心内容要点）',
        '4. （30-50字，第四个核心内容要点）',
        '',
        '【基本观点和研究方法】',
        '（200-300字，阐述论文的核心观点和采用的研究方法/技术路线/实验方案）',
        '',
        '【论证】',
        '（300-400字，从研究目的与意义、研究基本内容、重点难点、研究方法四个方面进行综合论证，用于开题报告书的论证栏）',
        '',
        '【方案设计】',
        '（200-300字，概述论文的技术方案、系统设计或研究框架，说明整体思路和实现路径）',
        '',
        '要求：学术化表达，内容不重复，直接输出不要额外解释，每个【标记】必须独占一行。'
      ].join('\n');
      const reviewText = await callAI([
        { role: 'system', content: '你是毕业论文评审专家，擅长撰写评审意见和开题报告。严格按格式要求输出，每个【标记】独占一行。' },
        { role: 'user', content: reviewPrompt }
      ], 3000, 0.7);

      const STOP = '(?=\n【研究目的】|\n【主要内容】|\n【基本观点|\n【论证】|\n【方案设计】|$)';
      const pMatch = reviewText.match(new RegExp('【研究目的】\\s*\\n?([\\s\\S]+?)' + STOP));
      const oMatch = reviewText.match(new RegExp('【主要内容】\\s*\\n?([\\s\\S]+?)' + STOP));
      const mMatch = reviewText.match(new RegExp('【基本观点和研究方法】\\s*\\n?([\\s\\S]+?)' + STOP));
      const lMatch = reviewText.match(new RegExp('【论证】\\s*\\n?([\\s\\S]+?)' + STOP));
      const fMatch = reviewText.match(new RegExp('【方案设计】\\s*\\n?([\\s\\S]+?)' + STOP));

      if (pMatch) reviewContent.purpose = pMatch[1].trim();
      if (oMatch) reviewContent.outline = oMatch[1].trim();
      if (mMatch) reviewContent.methods = mMatch[1].trim();
      if (lMatch) reviewContent.lunzheng = lMatch[1].trim();
      if (fMatch) reviewContent.fangan = fMatch[1].trim();

      console.log('Review content: purpose=' + reviewContent.purpose.length + 'c outline=' + reviewContent.outline.length + 'c methods=' + reviewContent.methods.length + 'c lz=' + (reviewContent.lunzheng||'').length + 'c fangan=' + (reviewContent.fangan||'').length + 'c');
    } catch(e) {
      console.log('Review content generation failed, using defaults');
    }
    console.log('Phase 4: Merging...');
    let finalPaper = mergeFigures(prosePaper, figureMap);
    finalPaper += '## 参考文献\n' + refs + '\n\n## 致谢\n' + ackText;

    console.log('Final paper:', finalPaper.length, 'chars');
    console.log('Phase 4 done');

    // Strip HTML tags that AI sometimes outputs
    finalPaper = finalPaper.replace(/<\/?[^>]+(>|$)/g, '');

    // Store paper for later chat sessions
    const sessionId = 'sess_' + Date.now();
    paperStore.set(sessionId, { paper: finalPaper, title, time: Date.now(), chatHistory: [], reviewContent });
    // Clean old sessions (>2 hours)
    for (const [sid, s] of paperStore) {
      if (Date.now() - s.time > 7200000) paperStore.delete(sid);
    }

    res.json({ success: true, reply: finalPaper, sessionId, requirements });
  } catch (e) {
    console.error('Generate:', e.message);
    res.status(500).json({ error: 'Generation failed: ' + e.message });
  }
});

// ===== PAPER STORE (server-side, avoids sending full paper in chat) =====
const paperStore = new Map();

// Convert Arabic chapter numbers to Chinese (e.g. "第5章" → "第五章")
function toChineseChapter(text) {
  const map = { '0': '零', '1': '一', '2': '二', '3': '三', '4': '四',
                '5': '五', '6': '六', '7': '七', '8': '八', '9': '九', '10': '十' };
  return text.replace(/第(\d+)章/g, (_, n) => '第' + ((map[n] || n) + '章'));
}

// Extract relevant content from stored paper based on user's request
function getPaperContext(paper, userMsg) {
  // Build table of contents (chapter headings only)
  const toc = [...paper.matchAll(/^##\s*(第.+章\s*.+)/gm)].map(m => m[1].trim());
  const tocStr = toc.length > 0 ? toc.join('\n') : '(无章节)';

  // Normalize Arabic chapter numbers to Chinese for matching
  const normalizedMsg = toChineseChapter(userMsg);

  // Section keywords → heading patterns to look for
  const sectionMap = [
    { keys: ['摘要'], pattern: '## 摘要' },
    { keys: ['绪论', '引言', '前言'], pattern: null },
    { keys: ['致谢', '致  谢'], pattern: '## 致谢' },
    { keys: ['参考文献', '参考资料'], pattern: '## 参考文献' },
    { keys: ['关键词'], pattern: '## 关键词' },
  ];

  let relevantContent = '';

  // 0. Check for subsection reference (e.g. "2.2.1") — only send that subsection
  const subRef = userMsg.match(/(\d+\.\d+\.\d+|\d+\.\d+)/);
  if (subRef) {
    // Find the subsection heading in the paper
    const subPattern = new RegExp('(?:^|\n)(#{2,4}\\s*' + subRef[0].replace(/\./g, '\\.') + '\\s+.+)', 'm');
    const subMatch = paper.match(subPattern);
    if (subMatch) {
      const subStart = subMatch.index + (subMatch[0].startsWith('\n') ? 1 : 0);
      // Find next heading of same or higher level
      const afterSub = paper.slice(subStart + subMatch[0].length);
      const nextHdr = afterSub.match(/(?:^|\n)#{2,4}\s+\d+\./);
      const subEnd = nextHdr ? subStart + subMatch[0].length + nextHdr.index : Math.min(subStart + 3000, paper.length);
      relevantContent = paper.slice(subStart, subEnd);
    }
  }

  // 1. Check for chapter reference (第X章) - try both original and normalized
  if (!relevantContent) {
  const chMatch = userMsg.match(/第[一二三四五六七八九十\d]+章/);
  if (chMatch) {
    const chName = chMatch[0];
    let chStart = paper.indexOf('## ' + chName);
    // Try normalized version
    if (chStart < 0) {
      chStart = paper.indexOf('## ' + toChineseChapter(chName));
    }
    // Fuzzy: try to find by chapter number
    if (chStart < 0) {
      const n = parseInt(chMatch[0].match(/\d+/)?.[0] || '0');
      const cnNums = ['', '一', '二', '三', '四', '五', '六', '七', '八', '九', '十'];
      const allChapters = [...paper.matchAll(/^## (第.+?章\s*.+)/gm)];
      for (const ch of allChapters) {
        if (ch[1].includes('第' + n + '章') || ch[1].includes('第' + (cnNums[n] || '') + '章')) {
          chStart = ch.index;
          break;
        }
      }
    }
    if (chStart >= 0) {
      const nextChMatch = paper.slice(chStart + 10).match(/\n##\s+(?:第[一二三四五六七八九十\d]+章|摘要|致谢|参考文献)/);
      const chEnd = nextChMatch ? chStart + 10 + nextChMatch.index : paper.length;
      relevantContent = paper.slice(chStart, chEnd).slice(0, 5000);
    }
  }
  } // end if (!relevantContent)

  // 2. Check for special section keywords (摘要, 致谢, 参考文献, 关键词)
  if (!relevantContent) {
    for (const sec of sectionMap) {
      for (const kw of sec.keys) {
        if (userMsg.includes(kw) && sec.pattern) {
          const secStart = paper.indexOf(sec.pattern);
          if (secStart >= 0) {
            const nextMatch = paper.slice(secStart + 10).match(/\n##\s+(?:第[一二三四五六七八九十\d]+章|摘要|致谢|参考文献)/);
            const secEnd = nextMatch ? secStart + 10 + nextMatch.index : paper.length;
            relevantContent = paper.slice(secStart, secEnd).slice(0, 2000);
          }
          break;
        }
      }
      if (relevantContent) break;
    }
  }

  // 3. Fallback: send TOC + first and last sections (cover intro + conclusion)
  if (!relevantContent) {
    const intro = paper.slice(0, 3000);
    // Also include last 2000 chars (usually 总结/展望 + 致谢)
    const tail = paper.length > 25000 ? paper.slice(-2000) : '';
    relevantContent = '## 论文目录\n' + tocStr + '\n\n' + intro;
    if (tail) relevantContent += '\n\n...(中间省略)...\n\n' + tail;
    relevantContent = relevantContent.slice(0, 5000);
  }

  return { tocStr, relevantContent };
}

// ===== CHAT =====
app.post('/chat', rateLimit, async (req, res) => {
  try {
    const msg = sanitize(req.body.message || '');
    let sessionId = req.body.sessionId || '';
    const clientPaper = String(req.body.paperText || '').slice(0, 50000).replace(/<[^>]*>/g, '');
    if (!msg) return res.status(400).json({ error: 'empty' });

    // Try session store first, fall back to client-provided paper
    let stored = sessionId ? paperStore.get(sessionId) : null;
    if (!stored && clientPaper && clientPaper.length > 500) {
      // Rebuild session from client paper (survives server restart)
      // Also restore chat history from client
      let restoredHistory = [];
      try {
        restoredHistory = JSON.parse(req.body.chatHistory || '[]');
      } catch(e) {}
      sessionId = 'sess_' + Date.now();
      paperStore.set(sessionId, { paper: clientPaper, title: '', time: Date.now(), chatHistory: restoredHistory, reviewContent: {} });
      stored = paperStore.get(sessionId);
      console.log('Rebuilt session from client paper: ' + sessionId + ' (history: ' + restoredHistory.length + ' msgs)');
    }

    let paperCtx = '';
    if (stored) {
      const { tocStr, relevantContent } = getPaperContext(stored.paper, msg);
      paperCtx = tocStr + '\n\n---\n\n' + relevantContent;
      const ctxHasH3 = /###\s/.test(paperCtx);
      const ctxHasMarkers = /\[(?:图表|表格):/.test(paperCtx);
      console.log('Chat context: ' + paperCtx.length + ' chars, H3=' + ctxHasH3 + ' markers=' + ctxHasMarkers + ' (session ' + sessionId + ')');
    }

    const isThesisSession = stored || clientPaper || sessionId;
    const systemPrompt = isThesisSession
      ? '你是论文修改助手。只输出被修改的文本，不要输出目录和上下文。如果用户指定了具体小节（如2.2.1），只输出那一小节的内容和标题。如果用户说整章（如"修改第二章"），输出完整章节。无论哪种情况，保留原文中的###标题和[图表:X-X]等格式标记。'
      : '你是一个友好的AI助手，简洁回答用户问题。';

    const messages = [
      { role: 'system', content: systemPrompt },
    ];
    // Include recent chat history for conversation memory
    if (stored && stored.chatHistory) {
      for (const h of stored.chatHistory.slice(-6)) {
        messages.push(h);
      }
    }
    if (paperCtx) {
      messages.push({ role: 'user', content: '论文结构和内容：\n\n' + paperCtx });
    }
    messages.push({ role: 'user', content: msg });

    let reply = await callAI(messages, 4000, 0.7);
    // Strip any HTML tags AI might have output
    reply = reply.replace(/<\/?[^>]+(>|$)/g, '');

    // DEBUG: check if AI preserved formatting
    const hasH3 = /###\s/.test(reply);
    const hasMarkers = /\[(?:图表|表格):/.test(reply);
    const hasBold = /\*\*/.test(reply);
    console.log('AI reply format: H3=' + hasH3 + ' markers=' + hasMarkers + ' bold=' + hasBold + ' len=' + reply.length);

    // Patch stored paper with AI reply
    if (stored && reply && reply.length > 10) {
      // Detect which section the user asked about
      const sectionTargets = [
        { keys: ['致谢'], heading: '## 致谢' },
        { keys: ['摘要'], heading: '## 摘要' },
        { keys: ['关键词'], heading: '## 关键词' },
        { keys: ['参考文献', '参考资料'], heading: '## 参考文献' },
      ];

      // Robust section matching: try exact, then fuzzy, then AI heading
      let targetHeading = null;

      // 1. Chapter reference: normalize Arabic→Chinese, try multiple variants
      const chRef = msg.match(/第[一二三四五六七八九十\d]+章/);
      if (chRef) {
        const variants = [...new Set([chRef[0], toChineseChapter(chRef[0])])];
        for (const v of variants) {
          if (stored.paper.includes('## ' + v)) { targetHeading = '## ' + v; break; }
        }
        // Fuzzy: try each chapter heading in paper for number match
        const numMatch = chRef[0].match(/\d+/);
        if (!targetHeading && numMatch) {
          const n = parseInt(numMatch[0]);
          const allChapters = [...stored.paper.matchAll(/^## (第.+?章\s*.+)/gm)];
          const cnNums = ['', '一', '二', '三', '四', '五', '六', '七', '八', '九', '十'];
          for (const ch of allChapters) {
            const title = ch[1];
            if (title.includes('第' + n + '章') || title.includes('第' + (cnNums[n] || '') + '章')) {
              targetHeading = '## ' + title;
              break;
            }
          }
        }
      }

      // 2. Special sections (摘要/致谢/参考文献/关键词)
      if (!targetHeading) {
        const sectionTargets = [
          { keys: ['致谢'], heading: '## 致谢' },
          { keys: ['摘要'], heading: '## 摘要' },
          { keys: ['关键词'], heading: '## 关键词' },
          { keys: ['参考文献', '参考资料'], heading: '## 参考文献' },
        ];
        for (const t of sectionTargets) {
          if (t.keys.some(k => msg.includes(k)) && stored.paper.includes(t.heading)) {
            targetHeading = t.heading;
            break;
          }
        }
      }

      // 3. Fallback: use AI reply's own heading (## or ### or ####)
      const aiHeading = reply.match(/^#{2,4}\s*(.+)/m);
      if (!targetHeading && aiHeading) {
        const level = reply.match(/^(#{2,4})/m);
        targetHeading = (level ? level[1] : '##') + ' ' + aiHeading[1].trim();
      }

      if (targetHeading) {
        const secStart = stored.paper.indexOf(targetHeading);
        if (secStart >= 0) {
          // Extract the FULL heading line from paper (e.g. "## 第一章 绪论")
          const headingEnd = stored.paper.indexOf('\n', secStart);
          const fullHeading = stored.paper.slice(secStart, headingEnd > 0 ? headingEnd : secStart + 80).trim();

          // Find next section boundary, skipping any duplicate of current heading
          const searchStart = headingEnd > 0 ? headingEnd : secStart + fullHeading.length;
          let nextMatch = null;
          let searchOffset = 0;
          const searchText = stored.paper.slice(searchStart);
          // For subsections, match any heading level; for chapters, only chapter-level
          const isSub = fullHeading.startsWith('###') || fullHeading.startsWith('####');
          const boundaryRx = isSub
            ? /(?:^|\n)#{2,4}\s+\d+\.\d+/
            : /(?:^|\n)##\s+(?:第[一二三四五六七八九十\d]+章|摘要|致谢|参考文献|关键词)/;
          // Keep searching until we find a DIFFERENT heading (skip duplicates)
          while (true) {
            const m = searchText.slice(searchOffset).match(boundaryRx);
            if (!m) break;
            const foundHeading = m[0].replace(/^\n/, '').trim();
            if (foundHeading !== fullHeading) {
              nextMatch = m;
              nextMatch.index += searchOffset; // adjust index
              break;
            }
            searchOffset += m.index + m[0].length;
          }
          const secEnd = nextMatch
            ? searchStart + nextMatch.index
            : stored.paper.length;

          // For short sections (致谢/摘要/关键词), replace entire section with AI reply
          // For chapters, insert AI reply after the heading
          const secLen = secEnd - secStart;
          // Strip heading from reply if AI included it (avoid double heading)
          let cleanReply = reply.trim();
          if (cleanReply.startsWith(fullHeading)) {
            cleanReply = cleanReply.slice(fullHeading.length).replace(/^\n+/, '');
          } else if (cleanReply.startsWith(targetHeading)) {
            cleanReply = cleanReply.slice(targetHeading.length).replace(/^\n+/, '');
          } else {
            // Also strip bare heading text (e.g. "致谢" without "## " prefix)
            const bareHeading = targetHeading.replace(/^## /, '');
            if (cleanReply.startsWith(bareHeading + '\n') || cleanReply === bareHeading) {
              cleanReply = cleanReply.slice(bareHeading.length).replace(/^\n+/, '');
            }
          }

          
          // Truncate at next section heading (AI sometimes outputs extra sections)
          const nextHdrMatch = cleanReply.match(/(?:^|\n)##\s+(?:第[一二三四五六七八九十\d]+章|摘要|致谢|参考文献|关键词)/);
          if (nextHdrMatch) {
            cleanReply = cleanReply.slice(0, nextHdrMatch.index).trim();
            console.log('Truncated AI reply at next heading: ' + nextHdrMatch[0].trim().slice(0, 30));
          }

          if (secLen < 3000 && cleanReply.length > 20) {
            // Short section (致谢/摘要/关键词): replace content after heading
            stored.paper = stored.paper.slice(0, secStart) + fullHeading + '\n' + cleanReply + '\n\n' + stored.paper.slice(secEnd).replace(/^\n+/, '');
          } else if (aiHeading) {
            // Chapter: AI reply includes heading, replace entire chapter
            stored.paper = stored.paper.slice(0, secStart) + reply.trim() + '\n\n' + stored.paper.slice(secEnd).replace(/^\n+/, '');
          }
          console.log('Patched: ' + targetHeading);
        }
      }
    }

    // Cleanup: remove duplicate headings (safety net for bad patches)
    if (stored) {
      // Find all headings in the paper and check for duplicates
      const allHeadings = [...new Set(
        [...stored.paper.matchAll(/^##\s+.+/gm)].map(m => m[0].split('\n')[0].trim())
      )];
      for (const h of allHeadings) {
        const first = stored.paper.indexOf(h);
        const second = stored.paper.indexOf(h, first + h.length);
        if (second > 0) {
          // Find the real next section after the first heading
          const afterFirst = stored.paper.slice(first + h.length);
          const nextSec = afterFirst.match(/(?:^|\n)##\s+(?:第[一二三四五六七八九十\d]+章|摘要|致谢|参考文献|关键词)/);
          const realEnd = nextSec ? first + h.length + nextSec.index : stored.paper.length;
          // If second heading is BEFORE the real next section, it's a duplicate — remove it
          if (second < realEnd) {
            stored.paper = stored.paper.slice(0, second) + stored.paper.slice(second).replace(h + '\n', '').replace(h + ' ', '');
            console.log('Cleaned duplicate heading: ' + h);
          }
        }
      }
    }

    // Save chat history
    if (stored && reply) {
      if (!stored.chatHistory) stored.chatHistory = [];
      stored.chatHistory.push({ role: 'user', content: msg });
      stored.chatHistory.push({ role: 'assistant', content: reply.slice(0, 500) }); // cap reply in history
      if (stored.chatHistory.length > 20) stored.chatHistory = stored.chatHistory.slice(-20);
    }

    const result = {
      reply,
      sessionId: sessionId || null,
      updatedPaper: stored ? stored.paper : null,
    };
    console.log('Chat response: reply=' + (result.reply ? result.reply.length : 0) + 'c, updatedPaper=' + (result.updatedPaper ? result.updatedPaper.length : 0) + 'c, sid=' + (result.sessionId || 'none'));
    res.json(result);
  } catch (e) {
    console.error('Chat:', e.message);
    res.status(500).json({ error: 'AI error' });
  }
});

// ===== EXPORT DOCX =====
app.post('/export-docx', rateLimit, async (req, res) => {
  try {
    const { messages, schoolInfo, paperText: directPaper } = req.body;

    // Accept paper text directly (from chat updatedPaper) or extract from messages
    let paperText = directPaper || '';
    if (!paperText && messages && messages.length) {
      paperText = messages.filter(m => m.role === 'ai' || m.role === 'assistant')
        .map(m => m.content).filter(Boolean).reverse()
        .find(c => c.includes('# ')) || '';
    }
    if (!paperText) return res.status(400).json({ error: 'No content' });

    const timestamp = new Date().toLocaleDateString('zh-CN', { year: 'numeric', month: 'long', day: 'numeric' });

    // Parse markdown paper into structured config
    const paper = parseMarkdownPaper(paperText);

    const stamp = Date.now();
    const config = {
      meta: { output_filename: join(OUTPUT_DIR, 'paper_' + stamp + '.docx') },
      cover_info: {
        project_topic: paper.title || '',
        student_name: schoolInfo?.name || '',
        advisor: schoolInfo?.advisor || '',
        department: schoolInfo?.dept || '',
        major: schoolInfo?.major || '',
        class_name: schoolInfo?.className || '',
        completion_date: timestamp
      },
      abstract: { body: paper.abstract || '', keywords: paper.keywords || '' },
      sections: paper.sections || [],
      references: { entries: paper.references || ['[1] '] },
      acknowledgments: { body: paper.acknowledgments || '感谢指导老师及学院培养。' }
    };

    const configPath = join(OUTPUT_DIR, 'cfg_' + stamp + '.json');
    writeFileSync(configPath, JSON.stringify(config, null, 2), 'utf-8');
    execSync('python3 ' + join(__dirname, 'report', 'thesis_gen.py') + ' ' + configPath, { timeout: 60000 });

    res.json({ success: true, download_url: '/output/paper_' + stamp + '.docx' });
  } catch (e) {
    console.error('Export:', e.message);
    res.status(500).json({ error: 'Export failed: ' + e.message });
  }
});

// ===== EXPORT BOOKLET =====
app.post('/export-booklet', rateLimit, async (req, res) => {
  try {
    var paperText = String(req.body.paperText || '').slice(0, 50000);
    if (!paperText) return res.status(400).json({ error: 'No content' });
    var paper = parseMarkdownPaper(paperText);
    var title = paper.title || '';
    var chapters = (paper.sections || []).map(function(s) { return s.heading || ''; }).filter(Boolean);
    var stamp = Date.now();

    // Generate booklet AI content
    console.log('Booklet: generating AI content...');
    var jsonTemplate = '{"research_goal":"","research_method":"","main_content":["","","",""],"argument":{"goal":"","significance":"","content":"","focus":"","difficulty":"","method":""},"design_plan":""}';
    var bookletText = await callAI([
      { role: 'system', content: 'You are a thesis writing assistant. Output ONLY valid JSON, no markdown, no explanation.' },
      { role: 'user', content: 'Generate content for a graduation thesis task book and opening report. Output this exact JSON structure:\n' + jsonTemplate + '\n\nPaper title: ' + title + '\nAbstract: ' + (paper.abstract || '').slice(0, 300) + '\nChapters: ' + chapters.join('; ') }
    ], 4000, 0.7);

    // Parse JSON from AI response
    var bc = { research_goal: '', research_method: '', main_content: chapters.slice(0, 4), argument: {}, design_plan: '' };
    var jsonMatch = bookletText.match(/\{[\s\S]*\}/);
    if (jsonMatch) {
      try { var parsed = JSON.parse(jsonMatch[0]); bc = { ...bc, ...parsed }; } catch(e) {}
    }
    console.log('Booklet: AI content generated, goal=' + (bc.research_goal || '').length + 'c');

    // Build config
    var bCfg = {
      title: title,
      research_goal: bc.research_goal || '',
      research_method: bc.research_method || '',
      main_content: bc.main_content || chapters.slice(0, 4),
      references: paper.references || [],
      argument: bc.argument || {},
      design_plan: bc.design_plan || '',
      abstract_text: paper.abstract || ''
    };
    var bCfgPath = join(OUTPUT_DIR, 'booklet_cfg_' + stamp + '.json');
    writeFileSync(bCfgPath, JSON.stringify(bCfg, null, 2), 'utf-8');

    // Call fill_booklet.py
    var bookletPath = execSync('python3 ' + join(__dirname, 'report', 'fill_booklet.py') + ' ' + bCfgPath, { timeout: 30000, encoding: 'utf-8' }).trim();
    if (!bookletPath || !existsSync(bookletPath)) {
      return res.status(500).json({ error: 'Booklet generation failed' });
    }
    var bookletUrl = '/output/' + bookletPath.split('/').pop();
    console.log('Booklet generated: ' + bookletUrl);
    res.json({ success: true, download_url: bookletUrl });
  } catch (e) {
    console.error('Booklet export:', e.message);
    res.status(500).json({ error: 'Booklet failed: ' + e.message });
  }
});

// ===== EXPORT REVIEW FORM (评阅书) =====
app.post('/export-review-form', rateLimit, async (req, res) => {
  try {
    const { paperText, sessionId: sid } = req.body;
    if (!paperText || typeof paperText !== 'string') return res.status(400).json({ error: 'No content' });

    // Get AI-generated review content from paperStore if available
    const stored = sid ? paperStore.get(sid) : null;
    let reviewContent = stored?.reviewContent || {};

    // --- Parse paper text to extract title, abstract, chapters, refs ---
    const lines = paperText.split('\n');
    let title = '', abstract = '', refs = [];
    const chapters = [];
    let inRefs = false;

    for (let i = 0; i < lines.length; i++) {
      const s = lines[i].trim();
      if (s.startsWith('# ') && !title) { title = s.replace('# ', '').trim(); }
      else if (s.startsWith('## ') && s.includes('摘要')) {
        const absLines = [];
        let j = i + 1;
        while (j < lines.length) { const ns = lines[j].trim(); if (ns.startsWith('## ')) break; if (ns) absLines.push(ns); j++; }
        abstract = absLines.join(' ');
      }
      else if (s.startsWith('## ') && s.includes('第') && s.includes('章')) { chapters.push(s.replace('## ', '').trim()); }
      else if (s.startsWith('## ') && s.includes('参考')) { inRefs = true; }
      else if (s.startsWith('## ') && s.includes('致谢')) { inRefs = false; }
      else if (inRefs && s) { refs.push(s); }
    }

    // --- If reviewContent is empty, regenerate on the fly ---
    const hasReviewContent = reviewContent.purpose || reviewContent.outline || reviewContent.methods || reviewContent.lunzheng || reviewContent.fangan;
    // TODO: re-enable after format verification
    if (false && !hasReviewContent && title) {
      console.log('Review content missing, regenerating...');
      try {
        const regenPrompt = [
          '根据以下论文信息，生成毕业设计评审表和开题报告书所需的内容。',
          '', '论文题目：' + title, '摘要：' + (abstract || '').slice(0, 400),
          '章节结构：' + chapters.join('、'),
          '', '请严格按以下格式输出（每个【标记】独占一行）：',
          '', '【研究目的】', '（150-200字）',
          '', '【主要内容】', '1. （30-50字）', '2. （30-50字）', '3. （30-50字）', '4. （30-50字）',
          '', '【基本观点和研究方法】', '（200-300字）',
          '', '【论证】', '（300-400字，用于开题报告书论证栏）',
          '', '【方案设计】', '（200-300字，概述技术方案或研究框架）',
          '', '要求：学术化表达，直接输出。'
        ].join('\n');
        const regenText = await callAI([
          { role: 'system', content: '你是毕业论文评审专家。严格按格式要求输出。' },
          { role: 'user', content: regenPrompt }
        ], 3000, 0.7);
        const STOP = '(?=\\n【研究目的】|\\n【主要内容】|\\n【基本观点|\\n【论证】|\\n【方案设计】|$)';
        const rp = regenText.match(new RegExp('【研究目的】\\s*\\n?([\\s\\S]+?)' + STOP));
        const ro = regenText.match(new RegExp('【主要内容】\\s*\\n?([\\s\\S]+?)' + STOP));
        const rm = regenText.match(new RegExp('【基本观点和研究方法】\\s*\\n?([\\s\\S]+?)' + STOP));
        const rl = regenText.match(new RegExp('【论证】\\s*\\n?([\\s\\S]+?)' + STOP));
        const rf = regenText.match(new RegExp('【方案设计】\\s*\\n?([\\s\\S]+?)' + STOP));
        reviewContent = {
          purpose: rp ? rp[1].trim() : '',
          outline: ro ? ro[1].trim() : '',
          methods: rm ? rm[1].trim() : '',
          lunzheng: rl ? rl[1].trim() : '',
          fangan: rf ? rf[1].trim() : ''
        };
        console.log('Regenerated review content: purpose=' + reviewContent.purpose.length + 'c');
        // Cache back: update stored session or create one
        if (stored) {
          stored.reviewContent = reviewContent;
        } else if (sid) {
          paperStore.set(sid, { paper: paperText, title, time: Date.now(), chatHistory: [], reviewContent });
        }
      } catch(e) {
        console.log('Review content regeneration failed:', e.message);
      }
    }

    // --- Extract main content bullets from reviewContent ---
    let bullets = [];
    if (reviewContent.outline) {
      bullets = reviewContent.outline
        .replace(/^(\d+)[.、\s]+/gm, '')
        .split(/\n+/)
        .map(b => b.trim())
        .filter(b => b.length > 5);
    }
    if (bullets.length === 0) {
      bullets = chapters.map(c => c.replace(/^第.+章\s*/, '')).filter(b => b);
    }
    while (bullets.length < 4) bullets.push('');

    // --- Build fills config for cleaned template ---
    const fills = {};

    // 评审表: p21=replace title, ap24-27=append after labels
    if (title) fills.p21 = title;
    if (reviewContent.purpose) fills.ap24 = reviewContent.purpose;
    // 4 content bullets all in one paragraph
    const bulletsText = bullets.filter(b => b).join('\n');
    if (bulletsText) fills.ap25 = bulletsText;
    if (reviewContent.methods) fills.ap26 = reviewContent.methods;
    const refsText = refs.slice(0, 7).join('\n');
    if (refsText) fills.ap27 = refsText;

    // 开题报告书 Table 1
    if (title) fills.t1_0_3 = title;
    if (reviewContent.lunzheng) fills.t1_2_0 = reviewContent.lunzheng;
    if (reviewContent.fangan) fills.t1_3_0 = reviewContent.fangan;

    // 答辩书 Table 2
    if (title) fills.t2_1_1 = title;
    if (abstract) fills.t2_2_1 = abstract;

    const stamp = Date.now();
    const configPath = join(OUTPUT_DIR, 'review_cfg_' + stamp + '.json');
    const outputPath = join(OUTPUT_DIR, 'review_' + stamp + '.docx');
    const templatePath = join(__dirname, 'report', '格式要求.docx');

    writeFileSync(configPath, JSON.stringify({ output: outputPath, fills }), 'utf-8');

    execSync('python3 ' + join(__dirname, 'report', 'fill_booklet.py') + ' ' + templatePath + ' ' + configPath, { timeout: 30000 });

    const fillCount = Object.values(fills).filter(v => v && v.length > 0).length;
    const expectedMin = 8;
    const warning = fillCount < expectedMin
      ? 'Only ' + fillCount + ' of ' + Object.keys(fills).length + ' fields have content. Some sections may be empty because AI generation was incomplete. Try regenerating the paper first.'
      : null;

    res.json({ success: true, download_url: '/output/review_' + stamp + '.docx', fillCount, totalFields: Object.keys(fills).length, warning });
  } catch (e) {
    console.error('Review form:', e.message);
    res.status(500).json({ error: 'Review form failed: ' + e.message });
  }
});


// ===== BATCH GENERATE =====
app.post('/batch-generate', rateLimit, async (req, res) => {
  const topics = (req.body.topics || []).map(t => typeof t === 'string' ? t.trim() : String(t.text || '').trim()).filter(Boolean);
  if (!topics.length) return res.status(400).json({ error: 'No topics provided' });

  res.writeHead(200, {
    'Content-Type': 'text/event-stream',
    'Cache-Control': 'no-cache',
    'Connection': 'keep-alive',
    'X-Accel-Buffering': 'no'
  });

  const send = (data) => { res.write('data: ' + JSON.stringify(data) + '\n\n'); };
  const results = [];
  const generatedFiles = [];

  send({ type: 'start', total: topics.length, topics });

  for (let i = 0; i < topics.length; i++) {
    const topic = topics[i];
    const num = i + 1;
    send({ type: 'progress', current: num, total: topics.length, topic, phase: 'outline' });
    console.log('Batch [' + num + '/' + topics.length + ']: ' + topic.slice(0, 40));

    let batchRetries = 0;
    const MIN_PAPER_CHARS = 10000;
    while (batchRetries < 3) {
    try {
      // Phase 1: Outline
      const outlineText = await callAI([
        { role: 'system', content: OUTLINE_PROMPT },
        { role: 'user', content: '根据以下材料生成论文提纲：\n\n' + topic.slice(0, 3000) }
      ], 3000, 0.7);

      const titleMatch = outlineText.match(/##\s*论文题目\s*\n(.+)/);
      const absMatch = outlineText.match(/##\s*摘要\s*\n([\s\S]+?)(?=##\s*关键词)/);
      const kwMatch = outlineText.match(/##\s*关键词\s*\n(.+)/);
      let chapters = [...outlineText.matchAll(/###\s*(第.+章\s*.+)/g)].map(m => m[1].trim());
      if (chapters.length === 0) chapters = [...outlineText.matchAll(/##\s*(第.+章\s*.+)/g)].map(m => m[1].trim());
      const title = titleMatch?.[1]?.trim() || topic.slice(0, 40);
      const abstract = absMatch?.[1]?.trim() || '';
      const keywords = kwMatch?.[1]?.trim() || '';

      // Phase 1.5: Search real references via CrossRef
      console.log('Batch Phase 1.5: Searching references...');
      let refs = '';
      try {
        refs = await searchReferences(title) || '';
      } catch(e) { console.error('Ref search error:', e.message); }
      if (!refs || refs.length < 30) {
        refs = '[No refs found, please add manually]';
      }

      if (chapters.length === 0) chapters = ['第一章 绪论', '第二章 相关技术', '第三章 系统设计', '第四章 总结'];

      // Phase 2: Chapters
      send({ type: 'progress', current: num, total: topics.length, topic, phase: 'chapters', chapterCount: chapters.length });
      const totalChs = chapters.length;
      const weights = chapters.map((ch, i) => {
        if (ch.includes('绪论') || ch.includes('引言')) return 0.15;
        if (ch.includes('总结') || ch.includes('展望') || ch.includes('结论')) return 0.15;
        return 0.70 / Math.max(totalChs - 2, 1);
      });
      const weightSum = weights.reduce((a, b) => a + b, 0);
      const chWords = weights.map(w => Math.round(8000 * w / weightSum));
      const outlineCtx = outlineText.slice(0, 2000);

      const chapterJobs = chapters.map((ch, idx) => {
        const refContext = refs ? '\n\n参考文献列表：\n' + refs : '';
        const chPrompt = '论文题目：' + title + '\n\n请撰写以下章节（第' + (idx+1) + '章，目标' + chWords[idx] + '字）：\n' + ch + refContext;
        return callAI([{ role: 'system', content: PROSE_PROMPT }, { role: 'user', content: chPrompt }], 8000, 0.7).then(content => ({ heading: ch, content }));
      });

      const chapterResults = (await Promise.allSettled(chapterJobs)).map((r, idx) => {
        if (r.status === 'rejected' || !r.value?.content || r.value.content.length <= 100) return null;
        return r.value;
      }).filter(Boolean);

      let prosePaper = '# ' + title + '\n\n## 摘要\n' + abstract + '\n\n## 关键词\n' + keywords + '\n\n';
      for (const ch of chapterResults) prosePaper += ch.content + '\n\n';
      prosePaper = prosePaper.replace(/^\|[-|\s]+\|$/gm, '').replace(/^\|.*\|$/gm, '');
      prosePaper = dedupMarkers(prosePaper);

      // Phase 3: Figures
      send({ type: 'progress', current: num, total: topics.length, topic, phase: 'figures' });
      let figureMap = {};
      try {
        const markers = [...prosePaper.matchAll(/\[(?:图表|表格):(\d+[-–—]\d+)\s+([^\]]+)\]/g)];
        if (markers.length > 0) {
          const figureText = await callAI([
            { role: 'system', content: FIGURE_PROMPT },
            { role: 'user', content: '以下是论文全文，文中用 [图表:编号 标题] 或 [表格:编号 标题] 标记了需要插图/表格的位置。请为每个标记生成数据表格。\n\n=== 正文 ===\n' + markers.map(m => m[0]).join('\n') }
          ], 8000, 0.7);
          figureMap = parseFigureOutput(figureText);
          figureMap = alignFigureMap(figureMap, markers);
        }
      } catch(e) { console.log('Batch figures failed: ' + e.message); }

      // Phase 3.5: Acknowledgments
      let ackText = '感谢指导教师的悉心指导和学院的大力培养。';
      try {
        ackText = await callAI([
          { role: 'system', content: '你是毕业论文写作助手，专门撰写致谢部分。' },
          { role: 'user', content: '请为这篇毕业论文写一段致谢（200-400字）。用"时光荏苒"或"光阴似箭"开头。只输出致谢内容，不要加标题。\n\n论文题目：' + title + '\n摘要：' + abstract.slice(0, 300) }
        ], 1500, 0.8);
        if (!ackText || ackText.length < 20) ackText = '感谢指导教师的悉心指导和学院的大力培养。';
      } catch(e) {}

      // Phase 3.6: Review content
      send({ type: 'progress', current: num, total: topics.length, topic, phase: 'review' });
      let reviewContent = { purpose: '', outline: '', methods: '', lunzheng: '', fangan: '' };
      try {
        const reviewPrompt = [
          '根据以下论文信息，生成毕业设计评审表和开题报告书所需的内容。',
          '论文题目：' + title,
          '摘要：' + abstract.slice(0, 400),
          '章节结构：' + chapters.map(c => c.replace(/^第.+章\s*/, '')).join('、'),
          '请严格按以下格式输出（每个【标记】独占一行）：',
          '【研究目的】', '（150-200字）',
          '【主要内容】', '1. （30-50字）', '2. （30-50字）', '3. （30-50字）', '4. （30-50字）',
          '【基本观点和研究方法】', '（200-300字）',
          '【论证】', '（300-400字，用于开题报告书论证栏）',
          '【方案设计】', '（200-300字，概述技术方案或研究框架）'
        ].join('\n');
        const reviewText = await callAI([
          { role: 'system', content: '你是毕业论文评审专家。严格按格式要求输出。' },
          { role: 'user', content: reviewPrompt }
        ], 3000, 0.7);
        const STOP = '(?=\n【研究目的】|\n【主要内容】|\n【基本观点|\n【论证】|\n【方案设计】|$)';
        const rp = reviewText.match(new RegExp('【研究目的】\\s*\\n?([\\s\\S]+?)' + STOP));
        const ro = reviewText.match(new RegExp('【主要内容】\\s*\\n?([\\s\\S]+?)' + STOP));
        const rm = reviewText.match(new RegExp('【基本观点和研究方法】\\s*\\n?([\\s\\S]+?)' + STOP));
        const rl = reviewText.match(new RegExp('【论证】\\s*\\n?([\\s\\S]+?)' + STOP));
        const rf = reviewText.match(new RegExp('【方案设计】\\s*\\n?([\\s\\S]+?)' + STOP));
        if (rp) reviewContent.purpose = rp[1].trim();
        if (ro) reviewContent.outline = ro[1].trim();
        if (rm) reviewContent.methods = rm[1].trim();
        if (rl) reviewContent.lunzheng = rl[1].trim();
        if (rf) reviewContent.fangan = rf[1].trim();
      } catch(e) { console.log('Batch review failed: ' + e.message); }

      // Phase 4: Merge
      let finalPaper = mergeFigures(prosePaper, figureMap);
      finalPaper += '## 参考文献\n' + refs + '\n\n## 致谢\n' + ackText;
      finalPaper = finalPaper.replace(/<\/?[^>]+(>|$)/g, '');

      if (finalPaper.length < MIN_PAPER_CHARS && batchRetries < 2) {
        batchRetries++;
        console.log('Batch [' + num + '/' + topics.length + '] too short (' + finalPaper.length + ' chars), retry ' + batchRetries + '/2');
        send({ type: 'progress', current: num, total: topics.length, topic, phase: 'retry', retry: batchRetries });
        continue;
      }

      // Export DOCX
      send({ type: 'progress', current: num, total: topics.length, topic, phase: 'export' });
      const paper = parseMarkdownPaper(finalPaper);
      const ts = Date.now();
      const config = {
        meta: { output_filename: join(OUTPUT_DIR, 'paper_' + ts + '.docx') },
        cover_info: { project_topic: paper.title || title, student_name: '', advisor: '', department: '', major: '', class_name: '', completion_date: new Date().toLocaleDateString('zh-CN') },
        abstract: { body: paper.abstract || abstract, keywords: paper.keywords || keywords },
        sections: paper.sections,
        references: { entries: paper.references },
        acknowledgments: { body: paper.acknowledgments || ackText },
        appendix: []
      };
      const cfgPath = join(OUTPUT_DIR, 'cfg_' + ts + '.json');
      writeFileSync(cfgPath, JSON.stringify(config, null, 2), 'utf-8');
      execSync('python3 ' + join(__dirname, 'report', 'thesis_gen.py') + ' ' + JSON.stringify(cfgPath), { timeout: 30000 });

      // Export booklet (FILL_BOOKLET_PLACEHOLDER + new template)
      let bookletUrl = '';
      try {
        const chapters = (paper.sections || []).map(function(s) { return s.heading || ''; }).filter(Boolean);
        const bc = {
          title: paper.title || title,
          research_goal: reviewContent.purpose || '',
          research_method: reviewContent.methods || '',
          main_content: chapters.slice(0, 4),
          references: paper.references || [],
          argument: { goal: reviewContent.purpose || '', significance: '', content: chapters.slice(0,3).join('; '), focus: '', difficulty: '', method: reviewContent.methods || '' },
          design_plan: reviewContent.fangan || '',
          abstract_text: paper.abstract || abstract
        };
        const bCfgPath = join(OUTPUT_DIR, 'booklet_cfg_' + ts + '.json');
        writeFileSync(bCfgPath, JSON.stringify(bc, null, 2), 'utf-8');
        const bookletPath = execSync('python3 ' + join(__dirname, 'report', 'FILL_BOOKLET_PLACEHOLDER') + ' ' + bCfgPath, { timeout: 30000, encoding: 'utf-8' }).trim();
        if (bookletPath && existsSync(bookletPath)) {
          bookletUrl = '/output/' + bookletPath.split('/').pop();
        }
      } catch(e) { console.log('Batch booklet failed: ' + e.message); }

      // Save to paperStore
      const sessionId = 'batch_' + ts;
      paperStore.set(sessionId, { paper: finalPaper, title: paper.title || title, time: Date.now(), chatHistory: [], reviewContent });

      const downloadUrl = '/output/paper_' + ts + '.docx';
      results.push({ topic, title: paper.title || title, download_url: downloadUrl, booklet_url: bookletUrl, success: true, chars: finalPaper.length });
      send({ type: 'paper_done', current: num, total: topics.length, topic, title: paper.title || title, download_url: downloadUrl, booklet_url: bookletUrl, chars: finalPaper.length });
      console.log('Batch [' + num + '/' + topics.length + '] done: ' + finalPaper.length + ' chars');
      generatedFiles.push(downloadUrl);
      if (bookletUrl) generatedFiles.push(bookletUrl);
      break;

    } catch(e) {
      console.error('Batch [' + num + '/' + topics.length + '] failed: ' + e.message);
      results.push({ topic, success: false, error: e.message });
      send({ type: 'paper_error', current: num, total: topics.length, topic, error: e.message });
      break;
    }
    batchRetries++;
    }

    // Small delay between papers to avoid API rate limits
    if (i < topics.length - 1) await new Promise(r => setTimeout(r, 2000));
  }

  // Create ZIP archive
  let zipUrl = '';
  if (generatedFiles.length > 0) {
    try {
      const zipName = 'papers_' + Date.now() + '.zip';
      const zipPath = join(OUTPUT_DIR, zipName);
      const fileList = generatedFiles.map(f => join(OUTPUT_DIR, f.split('/').pop())).filter(f => existsSync(f));
      if (fileList.length > 0) {
        execSync('python3 -c "import zipfile,os,sys; z=zipfile.ZipFile(sys.argv[1],chr(119)); [z.write(f,os.path.basename(f)) for f in sys.argv[2:]]; z.close()" ' + JSON.stringify(zipPath) + ' ' + fileList.map(f => JSON.stringify(f)).join(' '), { timeout: 30000 });
        zipUrl = '/output/' + zipName;
      }
    } catch(e) { console.log('ZIP failed: ' + e.message); }
  }

  send({ type: 'done', results, zip_url: zipUrl });
  res.end();
  console.log('Batch done: ' + results.filter(r => r.success).length + '/' + topics.length + ' papers');
});


app.listen(3100, '0.0.0.0', () => console.log('Server on :3100'));
