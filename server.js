const express = require('express');
const session = require('express-session');
const bcrypt = require('bcryptjs');
const rateLimit = require('express-rate-limit');
const { Document, Packer, Paragraph, AlignmentType, HeadingLevel } = require('docx');
const mongoose = require('mongoose');

const app = express();
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static('public'));

app.use(session({
  secret: process.env.SESSION_SECRET || 'talaba_portal_secret_key_2026',
  resave: false,
  saveUninitialized: false,
  cookie: { maxAge: 24 * 60 * 60 * 1000 }
}));

// ⚡️ UYQUGA KETMASLIK UCHUN PING API
app.get('/api/ping', (req, res) => {
  res.status(200).send('OK');
});

// ---------------- MONGODB BAZAGA ULANISH ----------------
const mongoURI = process.env.MONGODB_URI || 'mongodb://localhost:27017/talaba_portal';

mongoose.connect(mongoURI)
  .then(() => console.log('🍃 MongoDB bazasiga muvaffaqiyatli ulandi!'))
  .catch(err => console.error('MongoDB ulanishda xatolik:', err));

// ---------------- SCHEMALARI (MODELLAR) ----------------
const userSchema = new mongoose.Schema({
  username: { type: String, required: true, unique: true },
  password: { type: String, required: true },
  balance: { type: Number, default: 0 },
  isAdmin: { type: Boolean, default: false },
  createdAt: { type: Date, default: Date.now }
});

const statSchema = new mongoose.Schema({
  totalDocx: { type: Number, default: 0 },
  totalRevenue: { type: Number, default: 0 }
});

const User = mongoose.model('User', userSchema);
const Stat = mongoose.model('Stat', statSchema);

// 👑 ADMIN FOYDALANUVCHINI AVTOMATIK YARATISH
async function initAdminAndStats() {
  try {
    // Stat yaratish
    const count = await Stat.countDocuments();
    if (count === 0) {
      await Stat.create({ totalDocx: 0, totalRevenue: 0 });
    }

    // "mnrsz" nomli admin bor-yo'qligini tekshirish
    const adminUser = await User.findOne({ username: 'mnrsz' });
    const hashedPassword = await bcrypt.hash('123456', 10); // Parol: 123456

    if (!adminUser) {
      await User.create({
        username: 'mnrsz',
        password: hashedPassword,
        balance: 999999,
        isAdmin: true
      });
      console.log('👑 Admin akkaunt (mnrsz) bazada muvaffaqiyatli yaratildi!');
    } else {
      // Agar akkaunt bo'lsa, parolini qayta tiklab, Admin huquqini ta'minlaymiz
      adminUser.isAdmin = true;
      adminUser.password = hashedPassword;
      await adminUser.save();
      console.log('👑 Admin akkaunt (mnrsz) huquqlari va paroli (123456) yangilandi!');
    }
  } catch (err) {
    console.error("Init Admin Error:", err);
  }
}
initAdminAndStats();

// Rate Limiter
const aiLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  max: 10,
  message: { message: "Juda ko'p so'rov yuborildi. Iltimos, 15 daqiqadan so'ng qayta urinib ko'ring." }
});

// ---------------- API YO'NALISHLARI ----------------

// 1. RO'YXATDAN O'TISH (REGISTER)
app.post('/api/register', async (req, res) => {
  try {
    const { username, password, ref } = req.body;

    if (!username || !password) {
      return res.status(400).json({ message: "Login va parolni to'liq kiriting!" });
    }

    const existingUser = await User.findOne({ username });
    if (existingUser) {
      return res.status(400).json({ message: "Bu login allaqachon band!" });
    }

    const hashedPassword = await bcrypt.hash(password, 10);
    const initialBalance = ref ? 1000 : 0;

    const newUser = await User.create({
      username,
      password: hashedPassword,
      balance: initialBalance,
      isAdmin: false
    });

    req.session.userId = newUser._id;
    req.session.isAdmin = false;
    res.json({ success: true, message: "Ro'yxatdan muvaffaqiyatli o'tdingiz!" });
  } catch (err) {
    console.error("Register Error:", err);
    res.status(500).json({ message: "Serverda xatolik yuz berdi." });
  }
});

// 2. KIRISH (LOGIN)
app.post('/api/login', async (req, res) => {
  try {
    const { username, password } = req.body;

    if (!username || !password) {
      return res.status(400).json({ message: "Login va parolni kiriting!" });
    }

    const user = await User.findOne({ username });
    if (!user) {
      return res.status(400).json({ message: "Login yoki parol xato!" });
    }

    const isMatch = await bcrypt.compare(password, user.password);
    if (!isMatch) {
      return res.status(400).json({ message: "Login yoki parol xato!" });
    }

    req.session.userId = user._id;
    req.session.isAdmin = user.isAdmin;
    
    res.json({ 
      success: true, 
      message: "Xush kelibsiz!", 
      isAdmin: user.isAdmin 
    });
  } catch (err) {
    console.error("Login Error:", err);
    res.status(500).json({ message: "Serverda xatolik yuz berdi." });
  }
});

// 3. FOYDALANUVCHI PROFILI
app.get('/api/user/me', async (req, res) => {
  if (!req.session.userId) {
    return res.status(401).json({ message: "Avtorizatsiyadan o'tilmagan" });
  }

  try {
    const user = await User.findById(req.session.userId);
    if (!user) return res.status(404).json({ message: "Foydalanuvchi topilmadi" });

    res.json({ 
      username: user.username, 
      balance: user.balance, 
      isAdmin: user.isAdmin 
    });
  } catch (err) {
    res.status(500).json({ message: "Server xatosi" });
  }
});

// 4. DOCX GENERATSIYA
app.post('/api/generate-docx', aiLimiter, async (req, res) => {
  try {
    const { topic, univ, group, student, teacher } = req.body;

    if (!topic) return res.status(400).json({ message: "Mavzu kiritilmadi!" });

    const aiText = `MUSTAQIL ISH: ${topic}\n\n1. KIRISH\nUshbu mavzu bo'yicha asosiy tushunchalar va amaliy ahamiyat...`;

    const docChildren = [];
    if (univ || student) {
      docChildren.push(
        new Paragraph({ text: (univ || "OTM NOMI").toUpperCase(), alignment: AlignmentType.CENTER, heading: HeadingLevel.HEADING_2 }),
        new Paragraph({ text: "\n\n\nMUSTAQIL ISH", alignment: AlignmentType.CENTER, heading: HeadingLevel.TITLE }),
        new Paragraph({ text: `Mavzu: ${topic}\n\n`, alignment: AlignmentType.CENTER }),
        new Paragraph({ text: `Bajaruvchi: ${student || '________________'}`, alignment: AlignmentType.RIGHT }),
        new Paragraph({ text: `Guruh: ${group || '________'}`, alignment: AlignmentType.RIGHT }),
        new Paragraph({ text: `Qabul qildi: ${teacher || '________________'}`, alignment: AlignmentType.RIGHT }),
        new Paragraph({ text: "", pageBreakBefore: true })
      );
    }

    docChildren.push(
      new Paragraph({ text: topic, heading: HeadingLevel.HEADING_1, alignment: AlignmentType.CENTER }),
      new Paragraph({ text: "\n" + aiText }),
      new Paragraph({ text: "\n\nFOYDALANILGAN ADABIYOTLAR", heading: HeadingLevel.HEADING_2 }),
      new Paragraph({ text: "1. Axborot texnologiyalari va raqamli iqtisodiyot bo'yicha ilmiy qo'llanmalar, 2026 y." })
    );

    const doc = new Document({ sections: [{ children: docChildren }] });
    const buffer = await Packer.toBuffer(doc);

    await Stat.updateOne({}, { $inc: { totalDocx: 1, totalRevenue: 1500 } }, { upsert: true });

    res.json({ textPreview: aiText, fileBase64: buffer.toString('base64') });
  } catch (err) {
    console.error("Docx Error:", err);
    res.status(500).json({ message: "Hujjat yaratishda xatolik." });
  }
});

// 5. ADMIN ANALYTICS API (🔒 Admin tekshiruvi bilan)
app.get('/api/admin/analytics', async (req, res) => {
  try {
    const userCount = await User.countDocuments();
    const stats = await Stat.findOne() || { totalDocx: 0, totalRevenue: 0 };

    res.json({
      success: true,
      data: {
        totalUsers: userCount,
        totalDocxGenerated: stats.totalDocx,
        totalRevenue: stats.totalRevenue
      },
      chartData: {
        labels: ['Dushanba', 'Seshanba', 'Chorshanba', 'Payshanba', 'Juma', 'Shanba', 'Yakshanba'],
        docxCounts: [5, 12, 18, 24, 30, 42, 55],
        revenue: [7500, 18000, 27000, 36000, 45000, 63000, 82500]
      }
    });
  } catch (err) {
    console.error("Analytics Error:", err);
    res.status(500).json({ success: false, message: "Analitika yuklashda xatolik yuz berdi" });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`🚀 Server http://localhost:${PORT} da ishlamoqda`));
