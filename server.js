require('dotenv').config();
const express = require('express');
const fetch = require('node-fetch');
const PptxGenJS = require('pptxgenjs');
const bcrypt = require('bcryptjs');
const session = require('express-session');
const { rateLimit, ipKeyGenerator } = require('express-rate-limit');
const mongoose = require('mongoose');
const { Document, Packer, Paragraph, HeadingLevel, TextRun } = require('docx');
const fs = require('fs');
const app = express();
const PORT = 3000;

if (!fs.existsSync('downloads')) fs.mkdirSync('downloads');

mongoose.connect(process.env.MONGODB_URI)
  .then(() => console.log('✅ MongoDB ga ulandi'))
  .catch(err => console.error('❌ MongoDB ulanish xatosi:', err.message));

const userSchema = new mongoose.Schema({
  username: { type: String, unique: true, required: true },
  passwordHash: String,
  balance: { type: Number, default: 0 },
  history: { type: Array, default: [] },
  transactions: { type: Array, default: [] },
  settings: { type: Object, default: { til: 'uz', dizayn: 'biznes' } },
  referralKod: String,
  referredBy: { type: String, default: null }
});
const User = mongoose.model('User', userSchema);

app.use(express.static('public'));
app.use('/downloads', express.static('downloads'));
app.use(express.json());
app.use(session({
  secret: process.env.SESSION_SECRET,
  resave: false,
  saveUninitialized: false,
  cookie: { maxAge: 30 * 24 * 60 * 60 * 1000 }
}));

function requireAuth(req, res, next) {
  if (!req.session.username) return res.status(401).json({ xato: 'Avval tizimga kiring' });
  next();
}

function requireAdmin(req, res, next) {
  if (!req.session.username) return res.status(401).json({ xato: 'Avval tizimga kiring' });
  if (req.session.username !== process.env.ADMIN_USERNAME) return res.status(403).json({ xato: 'Sizda ruxsat yo\'q' });
  next();
}

const loginLimiter = rateLimit({
  windowMs: 10 * 60 * 1000,
  max: 10,
  keyGenerator: (req) => req.body.username || ipKeyGenerator(req.ip),
  message: { xato: "Juda ko'p urinish qildingiz. 10 daqiqadan so'ng qaytadan urinib ko'ring." }
});

const generateLimiter = rateLimit({
  windowMs: 30 * 1000,
  max: 1,
  keyGenerator: (req) => req.session.username || ipKeyGenerator(req.ip),
  message: { xato: "Juda tez-tez so'rov yuboryapsiz. 30 soniya kutib, qaytadan urinib ko'ring." }
});

const NARX = 1000;
const SIGNUP_BONUS = 1000;
const REFERRAL_BONUS = 1000;
const TIL_NOMLARI = { uz: "o'zbek", ru: 'rus', en: 'ingliz' };

const DIZAYNLAR = {
  biznes: { fon: '1E293B', sarlavhaRang: 'FFFFFF', slaydFon: 'FFFFFF', slaydSarlavha: '1E293B', matnRang: '334155', urgu: '6366F1' },
  minimal: { fon: 'FFFFFF', sarlavhaRang: '1E293B', slaydFon: 'FFFFFF', slaydSarlavha: '1E293B', matnRang: '475569', urgu: '0F172A' },
  ilmiy: { fon: '0C4A6E', sarlavhaRang: 'FFFFFF', slaydFon: 'F0F9FF', slaydSarlavha: '0C4A6E', matnRang: '075985', urgu: '0EA5E9' },
  kreativ: { fon: '581C87', sarlavhaRang: 'FFFFFF', slaydFon: 'FAF5FF', slaydSarlavha: '581C87', matnRang: '7E22CE', urgu: 'D946EF' },
  tabiiy: { fon: '14532D', sarlavhaRang: 'FFFFFF', slaydFon: 'F0FDF4', slaydSarlavha: '14532D', matnRang: '166534', urgu: '22C55E' }
};

app.post('/api/register', loginLimiter, async (req, res) => {
  try {
    const { username, password, referralKod } = req.body;
    if (!username || !password || password.length < 4) {
      return res.status(400).json({ xato: 'Login va parol kiriting (parol kamida 4 belgi)' });
    }
    if (!/^[a-zA-Z0-9_]{3,20}$/.test(username)) {
      return res.status(400).json({ xato: "Login faqat lotin harflari, raqam va pastki chiziqdan iborat bo'lsin (3-20 belgi)" });
    }
    const mavjud = await User.findOne({ username });
    if (mavjud) return res.status(400).json({ xato: 'Bu login band, boshqasini tanlang' });

    const hash = await bcrypt.hash(password, 10);
    let balance = SIGNUP_BONUS;
    const transactions = [{ sana: new Date().toISOString(), tur: 'bonus', summa: SIGNUP_BONUS, izoh: "Ro'yxatdan o'tish bonusi" }];
    let referredBy = null;

    const tozaRefKod = (referralKod || '').trim();
    if (tozaRefKod && tozaRefKod !== username) {
      const referrer = await User.findOne({ username: tozaRefKod });
      if (referrer) {
        referrer.balance += REFERRAL_BONUS;
        referrer.transactions.push({ sana: new Date().toISOString(), tur: 'bonus', summa: REFERRAL_BONUS, izoh: `Do'stingiz "${username}" ro'yxatdan o'tdi` });
        await referrer.save();
        balance += REFERRAL_BONUS;
        transactions.push({ sana: new Date().toISOString(), tur: 'bonus', summa: REFERRAL_BONUS, izoh: 'Taklif kodi bonusi' });
        referredBy = tozaRefKod;
      }
    }

    const yangiUser = new User({
      username, passwordHash: hash, balance, transactions,
      history: [], settings: { til: 'uz', dizayn: 'biznes' },
      referralKod: username, referredBy
    });
    await yangiUser.save();

    req.session.username = username;
    res.json({ ok: true });
  } catch (err) {
    console.error('Register xatosi:', err.message);
    res.status(500).json({ xato: "Ro'yxatdan o'tishda xatolik yuz berdi" });
  }
});

app.post('/api/login', loginLimiter, async (req, res) => {
  try {
    const { username, password } = req.body;
    const user = await User.findOne({ username });
    if (!user) return res.status(400).json({ xato: 'Login yoki parol xato' });
    const match = await bcrypt.compare(password, user.passwordHash);
    if (!match) return res.status(400).json({ xato: 'Login yoki parol xato' });
    req.session.username = username;
    res.json({ ok: true });
  } catch (err) {
    res.status(500).json({ xato: 'Xatolik yuz berdi' });
  }
});

app.post('/api/logout', (req, res) => { req.session.destroy(() => res.json({ ok: true })); });

app.get('/api/profile', requireAuth, async (req, res) => {
  const user = await User.findOne({ username: req.session.username });
  if (!user) return res.status(404).json({ xato: 'Foydalanuvchi topilmadi' });
  const jamiIshlar = user.history.length;
  const jamiSarflandi = jamiIshlar * NARX;
  res.json({
    username: req.session.username,
    balance: user.balance,
    settings: user.settings,
    referralKod: user.referralKod,
    isAdmin: req.session.username === process.env.ADMIN_USERNAME,
    statistika: { jamiIshlar, jamiSarflandi }
  });
});

app.get('/api/history', requireAuth, async (req, res) => {
  const user = await User.findOne({ username: req.session.username });
  res.json({ history: user.history.slice().reverse() });
});

app.get('/api/transactions', requireAuth, async (req, res) => {
  const user = await User.findOne({ username: req.session.username });
  res.json({ transactions: user.transactions.slice().reverse() });
});

app.post('/api/settings', requireAuth, async (req, res) => {
  const { til, dizayn } = req.body;
  const user = await User.findOne({ username: req.session.username });
  if (til) user.settings.til = til;
  if (dizayn) user.settings.dizayn = dizayn;
  user.markModified('settings');
  await user.save();
  res.json({ ok: true, settings: user.settings });
});

app.post('/api/change-password', requireAuth, async (req, res) => {
  const { eskiParol, yangiParol } = req.body;
  if (!yangiParol || yangiParol.length < 4) return res.status(400).json({ xato: "Yangi parol kamida 4 belgi bo'lsin" });
  const user = await User.findOne({ username: req.session.username });
  const match = await bcrypt.compare(eskiParol, user.passwordHash);
  if (!match) return res.status(400).json({ xato: 'Eski parol xato' });
  user.passwordHash = await bcrypt.hash(yangiParol, 10);
  await user.save();
  res.json({ ok: true });
});

app.post('/api/toggle-favorite', requireAuth, async (req, res) => {
  const { id } = req.body;
  const user = await User.findOne({ username: req.session.username });
  const item = user.history.find(h => h.id === id);
  if (!item) return res.status(404).json({ xato: 'Topilmadi' });
  item.sevimli = !item.sevimli;
  user.markModified('history');
  await user.save();
  res.json({ ok: true, sevimli: item.sevimli });
});

app.post('/api/admin/add-balance', requireAdmin, async (req, res) => {
  const { username, amount } = req.body;
  const user = await User.findOne({ username });
  if (!user) return res.status(400).json({ xato: 'Bunday foydalanuvchi topilmadi' });
  user.balance += Number(amount);
  user.transactions.push({ sana: new Date().toISOString(), tur: 'toldirish', summa: Number(amount), izoh: "Admin orqali balans to'ldirildi" });
  await user.save();
  res.json({ ok: true, yangiBalans: user.balance });
});

app.post('/api/admin/reset-password', requireAdmin, async (req, res) => {
  const { username, yangiParol } = req.body;
  if (!yangiParol || yangiParol.length < 4) return res.status(400).json({ xato: "Yangi parol kamida 4 belgi bo'lsin" });
  const user = await User.findOne({ username });
  if (!user) return res.status(400).json({ xato: 'Bunday foydalanuvchi topilmadi' });
  user.passwordHash = await bcrypt.hash(yangiParol, 10);
  await user.save();
  res.json({ ok: true });
});

app.get('/api/admin/users', requireAdmin, async (req, res) => {
  const allUsers = await User.find({});
  const list = allUsers.map(u => ({
    username: u.username, balance: u.balance,
    jamiIshlar: u.history.length, jamiSarflandi: u.history.length * NARX
  }));
  const umumiyFoydalanuvchilar = list.length;
  const umumiySorovlar = list.reduce((s, u) => s + u.jamiIshlar, 0);
  const umumiyDaromad = list.reduce((s, u) => s + u.jamiSarflandi, 0);
  res.json({ users: list.sort((a, b) => b.jamiSarflandi - a.jamiSarflandi), statistika: { umumiyFoydalanuvchilar, umumiySorovlar, umumiyDaromad } });
});

async function askAI(prompt, maxUrinish = 3) {
  let oxirgiXato;
  for (let i = 0; i < maxUrinish; i++) {
    try {
      const response = await fetch(
        `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${process.env.GEMINI_API_KEY}`,
        { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] }) }
      );
      const data = await response.json();
      if (data.error) { oxirgiXato = new Error(data.error.message || 'AI xatosi'); await new Promise(r => setTimeout(r, 1000)); continue; }
      const matn = data.candidates?.[0]?.content?.parts?.[0]?.text;
      if (!matn || matn.trim().length === 0) { oxirgiXato = new Error("AI bo'sh javob qaytardi"); await new Promise(r => setTimeout(r, 1000)); continue; }
      return matn;
    } catch (err) { oxirgiXato = err; await new Promise(r => setTimeout(r, 1000)); }
  }
  throw oxirgiXato || new Error("AI'dan javob olinmadi");
}

async function askAIJson(prompt, maxUrinish = 3) {
  let oxirgiXato;
  for (let i = 0; i < maxUrinish; i++) {
    try {
      let raw = await askAI(prompt, 1);
      raw = raw.replace(/```json|```/g, '').trim();
      const startIdx = raw.indexOf('{');
      const endIdx = raw.lastIndexOf('}');
      if (startIdx === -1 || endIdx === -1) throw new Error('JSON topilmadi');
      raw = raw.slice(startIdx, endIdx + 1);
      return JSON.parse(raw);
    } catch (err) { oxirgiXato = err; await new Promise(r => setTimeout(r, 800)); }
  }
  throw oxirgiXato || new Error("To'g'ri formatdagi javob olinmadi");
}

async function getSlideImage(query) {
  if (!process.env.PEXELS_API_KEY) return null;
  try {
    const res = await fetch(`https://api.pexels.com/v1/search?query=${encodeURIComponent(query)}&per_page=1`, { headers: { Authorization: process.env.PEXELS_API_KEY } });
    const data = await res.json();
    if (data.photos && data.photos.length > 0) {
      const imgRes = await fetch(data.photos[0].src.medium);
      const buffer = await imgRes.buffer();
      return `data:image/jpeg;base64,${buffer.toString('base64')}`;
    }
  } catch (e) { console.error('Rasm topilmadi:', e.message); }
  return null;
}

async function matnniDocxQil(mavzu, matn) {
  const qatorlar = matn.split('\n').filter(q => q.trim().length > 0);
  const paragraflar = [new Paragraph({ text: mavzu, heading: HeadingLevel.TITLE }), new Paragraph({ text: '' })];
  for (const qator of qatorlar) {
    const tozaQator = qator.replace(/^#+\s*/, '').trim();
    const sarlavhaMi = /^#+\s/.test(qator) || /^(KIRISH|ASOSIY QISM|XULOSA|FOYDALANILGAN ADABIYOTLAR|[A-ZА-Я\s]{5,40})$/.test(tozaQator);
    if (sarlavhaMi && tozaQator.length < 60) paragraflar.push(new Paragraph({ text: tozaQator, heading: HeadingLevel.HEADING_1, spacing: { before: 200, after: 100 } }));
    else paragraflar.push(new Paragraph({ children: [new TextRun(tozaQator)], spacing: { after: 150 } }));
  }
  const doc = new Document({ sections: [{ children: paragraflar }] });
  const buffer = await Packer.toBuffer(doc);
  const fileName = `hujjat-${Date.now()}.docx`;
  fs.writeFileSync(`downloads/${fileName}`, buffer);
  return `/downloads/${fileName}`;
}

function yangiId() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }

app.post('/api/generate', requireAuth, generateLimiter, async (req, res) => {
  const user = await User.findOne({ username: req.session.username });
  if (!user) return res.status(404).json({ xato: 'Foydalanuvchi topilmadi' });

  if (user.balance < NARX) return res.status(402).json({ xato: `Balansingiz yetarli emas. Kerak: ${NARX} so'm, mavjud: ${user.balance} so'm` });

  const { mavzu, turi, slaydSoni, til, dizayn } = req.body;
  if (!mavzu || mavzu.trim().length < 2) return res.status(400).json({ xato: "Mavzuni to'liqroq kiriting" });
  const tilNomi = TIL_NOMLARI[til] || "o'zbek";

  try {
    let javob;
    if (turi === 'slayd matni') {
      const soni = Math.min(Math.max(parseInt(slaydSoni) || 6, 3), 15);
      const prompt = `"${mavzu}" mavzusida taqdimot uchun ${soni} ta slayd tayyorla.
Faqat JSON formatda javob ber, boshqa hech narsa (izoh, tushuntirish, markdown belgilar) yozma. Aynan shu strukturada:
{"sarlavha": "Taqdimot nomi", "slaydlar": [{"sarlavha": "Slayd sarlavhasi", "matn": ["to'liq gap 1", "to'liq gap 2", "to'liq gap 3"], "rasm_kalit_soz": "1-2 ta inglizcha kalit so'z rasm qidirish uchun"}]}

QAT'IY TALABLAR:
1. Har bir band ("matn" massividagi har bir element) — kamida 10-15 so'zdan iborat TO'LIQ, mazmunli gap bo'lishi kerak. HECH QACHON 1-3 so'zli qisqa iboralar yozma
2. Har bir slaydda 3-4 ta shunday to'liq gap-band bo'lsin
3. Har bir slaydda kamida 1 ta aniq raqam, statistika yoki foiz keltirilgan bo'lsin, gap ichida tabiiy tarzda
4. Gaplar bir-birini takrorlamasin, har biri yangi fakt yoki fikr bersin
5. Oxirgi slayd — "Xulosa" nomli, asosiy natijalarni to'liq gaplar bilan umumlashtiruvchi
6. Til: ${tilNomi}`;

      const dataJson = await askAIJson(prompt);
      if (!dataJson.slaydlar || !Array.isArray(dataJson.slaydlar) || dataJson.slaydlar.length === 0) throw new Error("AI slaydlar tuzilmasini noto'g'ri qaytardi");

      const tanlanganDizayn = DIZAYNLAR[dizayn] || DIZAYNLAR.biznes;
      const pptx = new PptxGenJS();
      const titleSlide = pptx.addSlide();
      titleSlide.background = { color: tanlanganDizayn.fon };
      titleSlide.addText(dataJson.sarlavha || mavzu, { x: 0.5, y: 2, w: 9, h: 1.5, fontSize: 36, bold: true, color: tanlanganDizayn.sarlavhaRang, align: 'center' });
      titleSlide.addShape('rect', { x: 3.5, y: 3.6, w: 3, h: 0.05, fill: { color: tanlanganDizayn.urgu } });

      for (const slide of dataJson.slaydlar) {
        const s = pptx.addSlide();
        s.background = { color: tanlanganDizayn.slaydFon };
        s.addShape('rect', { x: 0, y: 0, w: 0.15, h: 5.63, fill: { color: tanlanganDizayn.urgu } });
        s.addText(slide.sarlavha || '', { x: 0.5, y: 0.3, w: 5.4, h: 0.8, fontSize: 24, bold: true, color: tanlanganDizayn.slaydSarlavha });
        const bullets = (slide.matn || []).map(t => ({ text: t, options: { bullet: { code: '25CF', color: tanlanganDizayn.urgu }, breakLine: true, paraSpaceAfter: 10 } }));
        s.addText(bullets, { x: 0.5, y: 1.3, w: 5.4, h: 4.2, fontSize: 13, color: tanlanganDizayn.matnRang, valign: 'top', autoFit: true });
        const img = await getSlideImage(slide.rasm_kalit_soz || slide.sarlavha || mavzu);
        if (img) s.addImage({ data: img, x: 6.2, y: 1.0, w: 3.2, h: 3.2 });
      }

      const fileName = `slayd-${Date.now()}.pptx`;
      await pptx.writeFile({ fileName: `downloads/${fileName}` });
      javob = { turi: 'pptx', fayl: `/downloads/${fileName}`, natija: `${dataJson.slaydlar.length} ta slayd tayyor bo'ldi` };
    } else {
      const prompt = `Sen tajribali o'qituvchi va ilmiy muharrirsan. "${mavzu}" mavzusida to'liq ${turi} yoz.

QAT'IY TALABLAR:
1. Til: ${tilNomi}
2. Tuzilma quyidagicha bo'lsin:
   - KIRISH (mavzuning dolzarbligi, maqsad va vazifalar, 1-2 paragraf)
   - ASOSIY QISM — kamida 3 ta mavzuga oid bo'limga bo'lingan, har bir bo'lim sarlavhali va batafsil yoritilgan (har biri 2-4 paragraf)
   - XULOSA (asosiy fikrlarni umumlashtirish, 1 paragraf)
   - FOYDALANILGAN ADABIYOTLAR (3-5 ta umumiy, mavzuga oid manba nomini keltir)
3. Umumiy hajm kamida 600-900 so'z bo'lsin
4. Sarlavhalarni katta harflar yoki "##" belgisi bilan aniq ajrat
5. Aniq faktlar, tushunarli tilda, takrorlarsiz yoz

Faqat tayyor matnni yoz, "Mana sizning referatingiz" kabi kirish so'zlarsiz boshla.`;

      const natija = await askAI(prompt);
      if (natija.trim().length < 200) throw new Error("AI juda qisqa javob qaytardi, qaytadan urinib ko'ring");
      const docxFayl = await matnniDocxQil(mavzu, natija);
      javob = { turi: 'matn', natija, fayl: docxFayl };
    }

    user.balance -= NARX;
    user.history.push({ id: yangiId(), sana: new Date().toISOString(), turi, mavzu, fayl: javob.fayl || null, sevimli: false });
    user.transactions.push({ sana: new Date().toISOString(), tur: 'sarf', summa: -NARX, izoh: `${turi}: ${mavzu}` });
    await user.save();
    javob.qolganBalans = user.balance;
    res.json(javob);
  } catch (err) {
    console.error('Generatsiya xatosi:', err.message);
    res.status(500).json({ xato: "AI hozircha javob bera olmadi. Iltimos, qaytadan urinib ko'ring. Balansingizdan pul yechilmadi." });
  }
});

app.listen(PORT, () => { console.log(`Server ${PORT}-portda ishga tushdi`); });
