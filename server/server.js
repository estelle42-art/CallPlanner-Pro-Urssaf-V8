
/* CallPlanner PRO — URSSAF Final (Local + Mode Propriétaire) */
const express = require('express');
const cors = require('cors');
const helmet = require('helmet');
const rateLimit = require('express-rate-limit');
const cookieParser = require('cookie-parser');
const multer = require('multer');
const XLSX = require('xlsx');
const dayjs = require('dayjs');
const path = require('path');
const fs = require('fs');
const sqlite3 = require('sqlite3').verbose();

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

app.use(cors());
app.use(helmet());
app.use(express.json({limit:"5mb"}));
app.use(cookieParser());
app.use(express.static(path.join(__dirname, "..", "public")));
const limiter = rateLimit({ windowMs: 60*1000, max: 300 });
app.use(limiter);

// ---------- Keys (Access + Owner) ----------
const ACCESS_KEY_FILE = path.join(__dirname, "..", "access.key");
const OWNER_KEY_FILE  = path.join(__dirname, "..", "owner.key");
function readKey(file){ try { return fs.readFileSync(file, "utf8").trim(); } catch(e) { return null; } }
let ACCESS_KEY = readKey(ACCESS_KEY_FILE);
let OWNER_KEY  = readKey(OWNER_KEY_FILE);
function randomKey(){ return 'key_' + Math.random().toString(36).slice(2, 12); }

if(!ACCESS_KEY){
  ACCESS_KEY = randomKey();
  try { fs.writeFileSync(ACCESS_KEY_FILE, ACCESS_KEY, { encoding:'utf8' }); } catch(e){ console.error("Write access.key failed:", e); }
  console.log("Access key created:", ACCESS_KEY);
}
if(!OWNER_KEY){
  OWNER_KEY = 'owner_' + Math.random().toString(36).slice(2, 12);
  try { fs.writeFileSync(OWNER_KEY_FILE, OWNER_KEY, { encoding:'utf8' }); } catch(e){ console.error("Write owner.key failed:", e); }
  console.log("Owner key created (keep it secret):", OWNER_KEY);
}
function validAccess(k){ return !!k && k === ACCESS_KEY; }
function validOwner(k){ return !!k && k === OWNER_KEY; }

// Allow page loads without key; protect API except validation and key change
app.use((req, res, next) => {
  const open = [
    '/', '/index.html', '/styles.css', '/templates/planning_template.csv',
    '/api/validate_key', '/api/owner/ping'
  ];
  if (req.method === 'GET' && open.includes(req.path)) return next();
  if (req.path === '/api/key/change' || req.path === '/api/validate_key' || req.path === '/api/owner/ping') return next();
  const key = req.headers['x-access-key'] || req.query.access_key || '';
  if(!validAccess(key)) return res.status(401).json({ error: "Access denied. Invalid access key." });
  next();
});

// Validate access key
app.post('/api/validate_key', express.json(), (req, res) => {
  const { key } = req.body || {};
  if(validAccess(key)) return res.json({ ok:true });
  return res.status(401).json({ error: "Invalid key" });
});

// Owner ping (to check owner key quickly)
app.post('/api/owner/ping', express.json(), (req, res) => {
  const { ownerKey } = req.body || {};
  if(validOwner(ownerKey)) return res.json({ ok:true });
  return res.status(401).json({ error: "Owner key invalid" });
});

// Change access key (needs both: current access key + owner key)
app.post('/api/key/change', express.json(), (req, res) => {
  const currentAccess = req.headers['x-access-key'] || '';
  const ownerKey = req.headers['x-owner-key'] || (req.body ? req.body.ownerKey : '');
  const { newKey } = req.body || {};
  if(!validAccess(currentAccess)) return res.status(401).json({ error: "Current access key invalid" });
  if(!validOwner(ownerKey)) return res.status(401).json({ error: "Owner key invalid" });
  if(!newKey || typeof newKey !== 'string' || newKey.length < 6) return res.status(400).json({ error: "Provide newKey (min 6 chars)" });
  try {
    fs.writeFileSync(ACCESS_KEY_FILE, newKey, { encoding:'utf8' });
    ACCESS_KEY = newKey;
    return res.json({ ok:true });
  } catch(e) {
    return res.status(500).json({ error: "Failed to write access key" });
  }
});

// ---------- DB ----------
const dbFile = path.join(__dirname, "..", "database.sqlite");
const db = new sqlite3.Database(dbFile);
function run(sql, params=[]) { return new Promise((resolve, reject) => db.run(sql, params, function(err){ if(err) reject(err); else resolve(this); })); }
function all(sql, params=[]) { return new Promise((resolve, reject) => db.all(sql, params, (err, rows)=>{ if(err) reject(err); else resolve(rows); })); }
function get(sql, params=[]) { return new Promise((resolve, reject) => db.get(sql, params, (err, row)=>{ if(err) reject(err); else resolve(row); })); }
function uid(prefix="id"){ return prefix+"_"+Math.random().toString(36).slice(2,10); }

async function init(){
  await run(`CREATE TABLE IF NOT EXISTS units(id TEXT PRIMARY KEY, name TEXT, created_at TEXT DEFAULT CURRENT_TIMESTAMP)`);
  await run(`CREATE TABLE IF NOT EXISTS collaborators(id TEXT PRIMARY KEY, unit_id TEXT, name TEXT)`);
  await run(`CREATE TABLE IF NOT EXISTS needs(id TEXT PRIMARY KEY, unit_id TEXT, date TEXT, slot TEXT, tel INTEGER DEFAULT 0, UNIQUE(unit_id,date,slot))`);
  await run(`CREATE TABLE IF NOT EXISTS wishes(id TEXT PRIMARY KEY, unit_id TEXT, agent TEXT, day_of_week INTEGER, slot TEXT, prefer INTEGER DEFAULT 1)`);
  await run(`CREATE TABLE IF NOT EXISTS planning_rows(id INTEGER PRIMARY KEY AUTOINCREMENT, unit_id TEXT, date TEXT, jour TEXT, collaborator TEXT, slot TEXT, canal TEXT, statut TEXT, comment TEXT)`);
}
init().catch(console.error);

// ---------- Excel helpers ----------
function parseWorkbook(buffer){
  const wb = XLSX.read(buffer, {type:'buffer'});
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const json = XLSX.utils.sheet_to_json(ws, {header:1, defval:""});
  return json;
}
function normalizeRows(rows){
  const header = ["Date","Jour","Collaborateur","Slot","Canal","Statut","Commentaire"];
  const hasHeader = Array.isArray(rows[0]) && (rows[0][0]||"").toString().toLowerCase().includes("date");
  if(!hasHeader) rows = [header, ...rows];
  rows = rows.map(r => {
    const a = new Array(7).fill("");
    for(let i=0;i<Math.min(r.length,7);i++){ a[i]=r[i]; }
    return a;
  });
  return rows;
}
function rowsToWorkbook(rows){
  const ws = XLSX.utils.aoa_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Planning");
  return XLSX.write(wb, {type:'buffer', bookType:'xlsx'});
}

// ---------- APIs (manager-only) ----------
app.post('/api/unit', async (req,res)=>{
  try{
    const { name, collaborators=[] } = req.body;
    const unitId = uid("unit");
    await run(`INSERT INTO units(id,name) VALUES(?,?)`, [unitId, name]);
    for(const c of collaborators){ await run(`INSERT INTO collaborators(id,unit_id,name) VALUES(?,?,?)`, [uid("agent"), unitId, c]); }
    const list = await all(`SELECT id,name FROM collaborators WHERE unit_id=? ORDER BY name`, [unitId]);
    res.json({ unitId, name, collaborators: list });
  }catch(e){ res.status(400).json({error:e.message}); }
});
app.get('/api/units', async (req,res)=>{
  const list = await all(`SELECT id,name FROM units ORDER BY created_at DESC`);
  res.json({ list });
});
app.get('/api/unit/:unitId', async (req,res)=>{
  const unit = await get(`SELECT id,name FROM units WHERE id=?`, [req.params.unitId]);
  if(!unit) return res.status(404).json({error:"unit not found"});
  const collabs = await all(`SELECT id,name FROM collaborators WHERE unit_id=? ORDER BY name`, [unit.id]);
  res.json({ name: unit.name, collaborators: collabs });
});
app.post('/api/unit/:unitId/collaborators', async (req,res)=>{
  const { collaborators=[] } = req.body;
  for(const c of collaborators){ await run(`INSERT INTO collaborators(id,unit_id,name) VALUES(?,?,?)`, [uid("agent"), req.params.unitId, c]); }
  const list = await all(`SELECT id,name FROM collaborators WHERE unit_id=? ORDER BY name`, [req.params.unitId]);
  res.json({ ok:true, collaborators: list });
});
app.post('/api/unit/:unitId/import', upload.single('file'), async (req,res)=>{
  try{
    if(!req.file) return res.status(400).json({error:"file missing"});
    const rows = normalizeRows(parseWorkbook(req.file.buffer));
    await run(`DELETE FROM planning_rows WHERE unit_id=?`, [req.params.unitId]);
    for(let i=1;i<rows.length;i++){
      const [date, jour, collab, slot, canal, statut, comment] = rows[i];
      await run(`INSERT INTO planning_rows(unit_id,date,jour,collaborator,slot,canal,statut,comment) VALUES(?,?,?,?,?,?,?,?)`,
        [req.params.unitId, date, jour, collab, slot, (canal||"").toUpperCase(), statut, comment]);
    }
    res.json({ ok:true, rows: rows.length-1 });
  }catch(e){ res.status(400).json({error:e.message}); }
});
app.post('/api/unit/:unitId/needs', async (req,res)=>{
  const { items=[] } = req.body;
  for(const it of items){
    await run(`INSERT INTO needs(id,unit_id,date,slot,tel) VALUES(?,?,?,?,?)
               ON CONFLICT(unit_id,date,slot) DO UPDATE SET tel=excluded.tel`,
      [uid("need"), req.params.unitId, it.date, it.slot, Number(it.tel||0)]);
  }
  const list = await all(`SELECT date,slot,tel FROM needs WHERE unit_id=? ORDER BY date,slot`, [req.params.unitId]);
  res.json({ ok:true, list });
});
app.post('/api/unit/:unitId/wishes', async (req,res)=>{
  const { items=[] } = req.body;
  for(const it of items){
    await run(`INSERT INTO wishes(id,unit_id,agent,day_of_week,slot,prefer) VALUES(?,?,?,?,?,?)`,
      [uid("wish"), req.params.unitId, it.agentName, Number(it.dayOfWeek), it.slot, it.prefer?1:0]);
  }
  const list = await all(`SELECT agent,day_of_week as dayOfWeek,slot,prefer FROM wishes WHERE unit_id=?`, [req.params.unitId]);
  res.json({ ok:true, list });
});
app.post('/api/unit/:unitId/auto_schedule', async (req,res)=>{
  const unitId = req.params.unitId;
  const collabs = (await all(`SELECT name FROM collaborators WHERE unit_id=?`, [unitId])).map(r=>r.name);
  const needs = await all(`SELECT date,slot,tel FROM needs WHERE unit_id=?`, [unitId]);
  const wishes = await all(`SELECT agent,day_of_week as dow, slot, prefer FROM wishes WHERE unit_id=?`, [unitId]);

  function wishScore(agent, dateStr, slot){
    const dow = dayjs(dateStr).day() || 7;
    let s = 0;
    for(const w of wishes){ if(w.agent===agent && w.dow===dow && w.slot===slot){ s += (w.prefer?2:-3); } }
    return s;
  }

  const alerts = [];
  for(const n of needs){
    const {date, slot, tel} = n;
    if((tel||0) <= 0) continue;
    const blocked = new Set((await all(`SELECT collaborator FROM planning_rows WHERE unit_id=? AND date=? AND slot=? AND canal!='TEL' AND canal!=''`,
      [unitId, date, slot])).map(r=>r.collaborator).filter(Boolean));
    const already = new Set((await all(`SELECT collaborator FROM planning_rows WHERE unit_id=? AND date=? AND slot=? AND canal='TEL'`,
      [unitId, date, slot])).map(r=>r.collaborator).filter(Boolean));
    const candidates = collabs.filter(c=>!blocked.has(c)&&!already.has(c)).map(name=>({name,s:wishScore(name,date,slot)})).sort((a,b)=>b.s-a.s);
    let count = already.size, i=0;
    while(count < tel && i < candidates.length){
      const pick = candidates[i].name;
      await run(`INSERT INTO planning_rows(unit_id,date,jour,collaborator,slot,canal,statut,comment) VALUES(?,?,?,?,?,'TEL','auto','')`, [unitId,date,"",pick,slot]);
      count++; i++;
    }
    if(count < tel){ alerts.push({kind:"missing_tel", date, slot, missing: tel-count}); }
    const conflicts = await all(`SELECT collaborator, canal FROM planning_rows WHERE unit_id=? AND date=? AND slot=? GROUP BY collaborator, canal`, [unitId,date,slot]);
    const byAgent = {}; for(const r of conflicts){ if(!r.collaborator) continue; byAgent[r.collaborator]=byAgent[r.collaborator]||new Set(); byAgent[r.collaborator].add(r.canal); }
    for(const agent of Object.keys(byAgent)){
      const s = byAgent[agent]; if(s.has('TEL') && (s.has('CHAT')||s.has('ABSENCE')||s.has('FORMATION')||s.has('REUNION'))){ alerts.push({kind:"conflict", date, slot, agent}); }
    }
  }
  res.json({ ok:true, alerts });
});
app.get('/api/unit/:unitId/export', async (req,res)=>{
  const rows = await all(`SELECT date,jour,collaborator,slot,canal,statut,comment FROM planning_rows WHERE unit_id=? ORDER BY date, slot, collaborator`, [req.params.unitId]);
  const aoa = [["Date","Jour","Collaborateur","Slot","Canal","Statut","Commentaire"]];
  for(const r of rows){ aoa.push([r.date||"", r.jour||"", r.collaborator||"", r.slot||"", r.canal||"", r.statut||"", r.comment||""]); }
  const buf = rowsToWorkbook(aoa);
  res.setHeader("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  res.setHeader("Content-Disposition","attachment; filename=planning.xlsx");
  res.send(buf);
});

// pages
app.get('/', (req,res)=> res.sendFile(path.join(__dirname,"..","public","index.html")));

const PORT = process.env.PORT || 3000;
app.listen(PORT, ()=> console.log("CallPlanner PRO — URSSAF Final → http://localhost:"+PORT));
