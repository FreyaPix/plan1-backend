/**
 * PLAN1 Backend - Express + MongoDB (Mongoose) + ExcelJS + Multer
 * Features:
 * - Login (Token), Rollen: admin | planer | mitarbeiter
 * - Mitarbeiter (CRUD) mit Lohn + Zuschlägen
 * - Schichten (Arbeit/Urlaub/Krank/Mutterschutz/Beschäftigungsverbot/Frei/Feiertag)
 * - Monatsauswertung + Excel-Export
 * - Urlaube (beantragen + genehmigen/ablehnen)
 * - Dateien Upload/Download je Mitarbeiter
 * - Demo-Seed (3 User + 3 Mitarbeiter)
 */
const express = require('express');
const mongoose = require('mongoose');
const cors = require('cors');
const dotenv = require('dotenv');
const bcrypt = require('bcryptjs');
const { v4: uuidv4 } = require('uuid');
const ExcelJS = require('exceljs');
const multer = require('multer');
const path = require('path');
const fs = require('fs');

dotenv.config();

const app = express();
app.use(express.json());
app.use(cors({ origin: true })); // für Tests lokal + GH Pages

// --------- MongoDB verbinden ----------
const MONGO_URI = process.env.MONGO_URI;
const PORT = process.env.PORT || 5050;

mongoose.connect(MONGO_URI, { dbName: 'plan1' })
  .then(() => console.log('✅ MongoDB verbunden'))
  .catch(err => {
    console.error('❌ MongoDB Fehler:', err);
    process.exit(1);
  });

// --------- Schemas/Modelle ----------
const UserSchema = new mongoose.Schema({
  username: { type: String, unique: true },
  passwordHash: String,
  role: { type: String, enum: ['admin','planer','mitarbeiter'], default: 'mitarbeiter' },
  name: String
});

const EmployeeSchema = new mongoose.Schema({
  name: String,
  abteilung: String,
  rolle: { type: String, enum: ['admin','planer','mitarbeiter'], default: 'mitarbeiter' },
  stundenlohn: { type: Number, default: 20 },
  zuschlag_nacht: { type: Number, default: 25 },
  zuschlag_wochenende: { type: Number, default: 20 },
  zuschlag_feiertag: { type: Number, default: 35 },
  userId: { type: mongoose.Schema.Types.ObjectId, ref: 'User' },
  active: { type: Boolean, default: true }
});

const ShiftSchema = new mongoose.Schema({
  employeeId: { type: mongoose.Schema.Types.ObjectId, ref: 'Employee' },
  date: String,               // YYYY-MM-DD
  typ: { type: String, enum: ['Arbeit','Urlaub','Krank','Mutterschutz','Beschäftigungsverbot','Frei','Feiertag'], default: 'Arbeit' },
  start: String,              // HH:MM
  end: String,                // HH:MM
  kommentar: String,
  createdAt: { type: Date, default: Date.now }
});

const VacationSchema = new mongoose.Schema({
  employeeId: { type: mongoose.Schema.Types.ObjectId, ref: 'Employee' },
  startDate: String,  // YYYY-MM-DD
  endDate: String,    // YYYY-MM-DD
  status: { type: String, enum: ['beantragt','genehmigt','abgelehnt'], default: 'beantragt' },
  createdAt: { type: Date, default: Date.now }
});

const FileSchema = new mongoose.Schema({
  employeeId: { type: mongoose.Schema.Types.ObjectId, ref: 'Employee' },
  filename: String,
  originalname: String,
  mimetype: String,
  size: Number,
  uploadedAt: { type: Date, default: Date.now }
});

const User = mongoose.model('User', UserSchema);
const Employee = mongoose.model('Employee', EmployeeSchema);
const Shift = mongoose.model('Shift', ShiftSchema);
const Vacation = mongoose.model('Vacation', VacationSchema);
const FileRec = mongoose.model('File', FileSchema);

// --------- In-Memory Token Store (für Demo) ----------
const sessions = new Map(); // token -> { _id, name, role, username }

// --------- Helpers ----------
function parseHM(hm){ // "HH:MM" -> minutes
  if(!hm || !/^\d{2}:\d{2}$/.test(hm)) return 0;
  const [h,m] = hm.split(':').map(Number);
  return h*60 + m;
}
function minutesToHours(min){ return +(min/60).toFixed(2); }

function isWeekend(iso){ const d = new Date(iso); const k = d.getDay(); return (k===0||k===6); }
// Sehr einfache Feiertagsliste (Beispiele für DE, kannst du erweitern)
const FEIERTAGE_2025 = new Set([
  '2025-01-01','2025-04-18','2025-04-21','2025-05-01','2025-05-29','2025-06-09','2025-10-03','2025-12-25','2025-12-26'
]);
function isHoliday(iso){ return FEIERTAGE_2025.has(iso); }

function calcNightMinutes(startMin, endMin){
  // Nacht 22:00-06:00 -> 1320..1440 und 0..360
  // Wir rechnen innerhalb eines Tages; wenn Schicht über Mitternacht geht, splitten
  let mins = 0;
  function overlap(a1,a2,b1,b2){ // [a1,a2) ∩ [b1,b2)
    const x = Math.max(a1,b1), y = Math.min(a2,b2);
    return Math.max(0, y-x);
  }
  if (endMin >= startMin){
    mins += overlap(startMin,endMin,1320,1440); // 22-24
    mins += overlap(startMin,endMin,0,360);     // 00-06
  } else {
    // über Mitternacht, splitten in [start,1440) und [0,end)
    mins += calcNightMinutes(startMin,1440);
    mins += calcNightMinutes(0,endMin);
  }
  return mins;
}

// --------- Auth Middleware ----------
function authRequired(req,res,next){
  const h = req.headers.authorization||'';
  const token = h.startsWith('Bearer ') ? h.slice(7) : null;
  if(!token || !sessions.has(token)) return res.status(401).json({error:'unauthorized'});
  req.user = sessions.get(token);
  next();
}
function roleRequired(...roles){
  return (req,res,next)=>{
    if(!req.user) return res.status(401).json({error:'unauthorized'});
    if(!roles.includes(req.user.role)) return res.status(403).json({error:'forbidden'});
    next();
  }
}

// --------- Seed Demo-Daten ----------
async function seed(){
  const count = await User.countDocuments();
  if (count>0) return;
  const users = [
    { username:'admin',  name:'Admin',   role:'admin',        pass:'test123' },
    { username:'planer', name:'Planerin',role:'planer',       pass:'test123' },
    { username:'lisa',   name:'Lisa M.', role:'mitarbeiter',  pass:'test123' }
  ];
  const savedUsers = [];
  for (const u of users){
    const passwordHash = await bcrypt.hash(u.pass, 10);
    savedUsers.push(await User.create({ username:u.username, name:u.name, role:u.role, passwordHash }));
  }
  const emps = [
    { name:'Lisa Müller', abteilung:'Pflege', rolle:'mitarbeiter', stundenlohn:21, zuschlag_nacht:25, zuschlag_wochenende:20, zuschlag_feiertag:35, userId: savedUsers[2]._id },
    { name:'Tom Becker',  abteilung:'Pflege', rolle:'planer',      stundenlohn:24, zuschlag_nacht:30, zuschlag_wochenende:25, zuschlag_feiertag:50, userId: savedUsers[1]._id },
    { name:'Anna Roth',   abteilung:'Pflege', rolle:'mitarbeiter', stundenlohn:22, zuschlag_nacht:25, zuschlag_wochenende:20, zuschlag_feiertag:35 }
  ];
  const savedEmps = await Employee.insertMany(emps);

  // Beispiel-Schichten (aktueller Monat)
  const today = new Date();
  const y = today.getFullYear();
  const m = String(today.getMonth()+1).padStart(2,'0');
  await Shift.insertMany([
    { employeeId: savedEmps[0]._id, date: `${y}-${m}-05`, typ:'Arbeit', start:'08:00', end:'16:00', kommentar:'Früh' },
    { employeeId: savedEmps[0]._id, date: `${y}-${m}-06`, typ:'Urlaub' },
    { employeeId: savedEmps[1]._id, date: `${y}-${m}-07`, typ:'Arbeit', start:'22:00', end:'06:00', kommentar:'Nacht' }
  ]);
  console.log('🌱 Demo-Daten erzeugt.');
}
seed();

// --------- Routes ----------

// Health
app.get('/', (req,res)=> res.send('✅ PLAN1 API läuft'));

// Login
app.post('/api/login', async (req,res)=>{
  const { username, password } = req.body||{};
  const u = await User.findOne({ username });
  if (!u) return res.status(400).json({error:'Login fehlgeschlagen'});
  const ok = await bcrypt.compare(password||'', u.passwordHash||'');
  if(!ok) return res.status(400).json({error:'Login fehlgeschlagen'});
  const token = uuidv4();
  const userObj = { _id: u._id.toString(), name:u.name, role:u.role, username:u.username };
  sessions.set(token, userObj);
  res.json({ token, user: userObj });
});

app.get('/api/me', authRequired, (req,res)=> res.json({ user: req.user }));

// Mitarbeiter
app.get('/api/employees', authRequired, async (req,res)=>{
  const list = await Employee.find({ active:true }).sort({ name:1 });
  res.json(list);
});
app.post('/api/employees', authRequired, roleRequired('admin','planer'), async (req,res)=>{
  const m = await Employee.create(req.body);
  res.json(m);
});
app.put('/api/employees/:id', authRequired, roleRequired('admin','planer'), async (req,res)=>{
  const m = await Employee.findByIdAndUpdate(req.params.id, req.body, { new:true });
  res.json(m);
});
app.delete('/api/employees/:id', authRequired, roleRequired('admin'), async (req,res)=>{
  await Employee.findByIdAndUpdate(req.params.id, { active:false });
  res.json({ ok:true });
});

// Schichten
app.get('/api/shifts', authRequired, async (req,res)=>{
  const { month, employeeId } = req.query; // month: YYYY-MM
  const filter = {};
  if (month) filter.date = new RegExp('^'+month);
  if (employeeId) filter.employeeId = employeeId;

  // Rechte: Mitarbeiter sieht nur eigene
  if (req.user.role==='mitarbeiter'){
    const me = await Employee.findOne({ userId: req.user._id });
    if (me) filter.employeeId = me._id;
  }
  const list = await Shift.find(filter).sort({ date:1 });
  res.json(list);
});

app.post('/api/shifts', authRequired, async (req,res)=>{
  // Mitarbeiter darf nur eigene Schichten anlegen
  if (req.user.role==='mitarbeiter'){
    const me = await Employee.findOne({ userId: req.user._id });
    if (!me || (req.body.employeeId && req.body.employeeId !== me._id.toString()))
      return res.status(403).json({error:'nur eigene Schichten'});
    req.body.employeeId = me._id;
  }
  const s = await Shift.create(req.body);
  res.json(s);
});

app.delete('/api/shifts/:id', authRequired, async (req,res)=>{
  // Mitarbeiter darf nur eigene löschen
  if (req.user.role==='mitarbeiter'){
    const me = await Employee.findOne({ userId: req.user._id });
    const s = await Shift.findById(req.params.id);
    if (!s || s.employeeId.toString() !== me._id.toString())
      return res.status(403).json({error:'forbidden'});
  }
  await Shift.findByIdAndDelete(req.params.id);
  res.json({ok:true});
});

// Urlaube
app.get('/api/vacations', authRequired, async (req,res)=>{
  const filter = {};
  if (req.user.role==='mitarbeiter'){
    const me = await Employee.findOne({ userId: req.user._id });
    if (me) filter.employeeId = me._id;
  }
  const list = await Vacation.find(filter).sort({ createdAt:-1 });
  res.json(list);
});
app.post('/api/vacations', authRequired, async (req,res)=>{
  if (req.user.role==='mitarbeiter'){
    const me = await Employee.findOne({ userId: req.user._id });
    if (!me) return res.status(400).json({error:'kein Mitarbeiter verknüpft'});
    req.body.employeeId = me._id;
  }
  const v = await Vacation.create(req.body);
  res.json(v);
});
app.patch('/api/vacations/:id/status', authRequired, roleRequired('admin','planer'), async (req,res)=>{
  const v = await Vacation.findByIdAndUpdate(req.params.id, { status: req.body.status }, { new:true });
  res.json(v);
});

// Dateien (Multer)
const upload = multer({ dest: path.join(__dirname,'uploads') });
app.post('/api/files/upload/:employeeId', authRequired, upload.single('file'), async (req,res)=>{
  const rec = await FileRec.create({
    employeeId: req.params.employeeId,
    filename: req.file.filename,
    originalname: req.file.originalname,
    mimetype: req.file.mimetype,
    size: req.file.size
  });
  res.json(rec);
});
app.get('/api/files/:employeeId', authRequired, async (req,res)=>{
  const list = await FileRec.find({ employeeId: req.params.employeeId }).sort({ uploadedAt:-1 });
  res.json(list);
});
app.get('/api/files/download/:id', authRequired, async (req,res)=>{
  const f = await FileRec.findById(req.params.id);
  if(!f) return res.status(404).end();
  const p = path.join(__dirname,'uploads', f.filename);
  res.download(p, f.originalname);
});

// Auswertung + Excel
app.get('/api/employees/:id/report', authRequired, async (req,res)=>{
  const empId = req.params.id;
  const { year, month } = req.query; // YYYY, MM
  const ym = `${year}-${String(month).padStart(2,'0')}`;
  const m = await Employee.findById(empId);
  if (!m) return res.status(404).json({error:'not found'});

  // Rechte: Mitarbeiter darf nur eigene
  if (req.user.role==='mitarbeiter'){
    const me = await Employee.findOne({ userId: req.user._id });
    if (!me || me._id.toString() !== empId) return res.status(403).json({error:'forbidden'});
  }

  const shifts = await Shift.find({ employeeId: empId, date: new RegExp('^'+ym) });

  let baseMin=0, nightMin=0, weMin=0, ftMin=0;
  const absences = { Urlaub:0, Krank:0, Mutterschutz:0, Beschäftigungsverbot:0, Frei:0, Feiertag:0 };

  for (const s of shifts){
    if (['Urlaub','Krank','Mutterschutz','Beschäftigungsverbot','Frei'].includes(s.typ)){
      absences[s.typ] = (absences[s.typ]||0)+1;
      continue;
    }
    const start = parseHM(s.start);
    const end = parseHM(s.end);
    const dur = (end>=start) ? (end-start) : ((24*60-start)+end);
    if (s.typ==='Arbeit' || s.typ==='Feiertag'){
      baseMin += dur;
      nightMin += calcNightMinutes(start,end);
      if (isWeekend(s.date)) weMin += dur;
      if (s.typ==='Feiertag' || isHoliday(s.date)) ftMin += dur;
    }
  }

  const baseH = minutesToHours(baseMin);
  const nightH = minutesToHours(nightMin);
  const weH = minutesToHours(weMin);
  const ftH = minutesToHours(ftMin);

  const lohn_basis = +(baseH * m.stundenlohn).toFixed(2);
  const z_nacht = +(nightH * m.stundenlohn * (m.zuschlag_nacht/100)).toFixed(2);
  const z_we = +(weH * m.stundenlohn * (m.zuschlag_wochenende/100)).toFixed(2);
  const z_ft = +(ftH * m.stundenlohn * (m.zuschlag_feiertag/100)).toFixed(2);
  const brutto = +(lohn_basis + z_nacht + z_we + z_ft).toFixed(2);

  res.json({
    employee: { id:m._id, name:m.name },
    period: ym,
    basisStunden: baseH,
    nachtStunden: nightH,
    wochenendStunden: weH,
    feiertagStunden: ftH,
    lohn_basis,
    zuschlag_nacht: z_nacht,
    zuschlag_wochenende: z_we,
    zuschlag_feiertag: z_ft,
    brutto,
    abwesenheiten: {
      urlaub: absences.Urlaub||0,
      krank: absences.Krank||0,
      mutterschutz: absences.Mutterschaft||absences.Mutterschutz||0,
      beschaeftigungsverbot: absences['Beschäftigungsverbot']||0,
      frei: absences.Frei||0
    }
  });
});

app.get('/api/employees/:id/export', authRequired, async (req,res)=>{
  const empId = req.params.id;
  const { year, month } = req.query;
  const ym = `${year}-${String(month).padStart(2,'0')}`;
  const m = await Employee.findById(empId);
  const shifts = await Shift.find({ employeeId: empId, date: new RegExp('^'+ym) }).sort({ date:1 });

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Monat');

  ws.addRow(['Mitarbeiter', m.name]);
  ws.addRow(['Zeitraum', ym]);
  ws.addRow([]);
  ws.addRow(['Datum','Typ','Start','Ende','Dauer (h)','Kommentar']);

  let totalMin = 0;
  for (const s of shifts){
    const start = parseHM(s.start);
    const end = parseHM(s.end);
    const dur = (s.typ==='Arbeit'||s.typ==='Feiertag') ? ((end>=start)?(end-start):((24*60-start)+end)) : 0;
    totalMin += dur;
    ws.addRow([s.date, s.typ, s.start||'', s.end||'', (dur/60).toFixed(2), s.kommentar||'']);
  }
  ws.addRow([]);
  ws.addRow(['Summe Stunden', (totalMin/60).toFixed(2)]);

  res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${m.name}-${ym}.xlsx"`);
  await wb.xlsx.write(res);
  res.end();
});

// Dateien statisch ausliefern (optional)
app.use('/uploads', express.static(path.join(__dirname,'uploads')));

app.listen(PORT, ()=> console.log(`🚀 PLAN1 Backend läuft auf Port ${PORT}`));
