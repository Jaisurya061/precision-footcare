require('dotenv').config();
const express = require('express');
const mongoose = require('mongoose');
const cors = require('cors');
const bodyParser = require('body-parser');
let ExcelJS = null;
let excelAvailable = false;
try { ExcelJS = require('exceljs'); excelAvailable = true; } catch (e) {}
const bcrypt = require('bcryptjs');

const app = express();
app.use(cors());
app.use(bodyParser.json());

/* =========================
   ✅ ENV VALIDATION (IMPORTANT)
========================= */
const MONGO_URI = process.env.MONGO_URI;

if (!MONGO_URI) {
  console.error("❌ MONGO_URI is missing in environment variables");
  throw new Error("MONGO_URI is not defined");
}

/* =========================
   ✅ SERVERLESS SAFE DB CONNECTION
========================= */
let cached = global.mongoose;

if (!cached) {
  cached = global.mongoose = { conn: null, promise: null };
}

async function connectDB() {
  if (cached.conn) return cached.conn;

  if (!cached.promise) {
    console.log("⏳ Connecting to MongoDB...");

    cached.promise = mongoose.connect(MONGO_URI, {
      useNewUrlParser: true,
      useUnifiedTopology: true,
    }).then((mongoose) => {
      console.log("✅ MongoDB connected");
      return mongoose;
    }).catch(err => {
      console.error("❌ MongoDB connection error:", err);
      throw err;
    });
  }

  cached.conn = await cached.promise;
  return cached.conn;
}

/* =========================
   ✅ DB MIDDLEWARE
========================= */
app.use(async (req, res, next) => {
  try {
    await connectDB();
    next();
  } catch (err) {
    console.error("❌ DB connection failed:", err);
    res.status(500).json({
      error: "Database connection failed",
      details: err.message
    });
  }
});

const stockSchema = new mongoose.Schema({ model: { type: String, required: true }, colour: { type: String, required: true }, size: { type: String, required: true }, spec: String, quantity: { type: Number, required: true }, createdAt: { type: Date, default: Date.now } });
const Stock = mongoose.models.Stock || mongoose.model('Stock', stockSchema);

const salesSchema = new mongoose.Schema({ model: { type: String, required: true }, colour: { type: String, required: true }, size: { type: String, required: true }, spec: String, quantitySold: { type: Number, required: true }, createdAt: { type: Date, default: Date.now } });
const Sale = mongoose.models.Sale || mongoose.model('Sale', salesSchema);

const rawMaterialSchema = new mongoose.Schema({ materialType: { type: String, required: true }, spec: String, colour: String, sizeOrCount: String, quantity: { type: Number, required: true }, createdAt: { type: Date, default: Date.now } });
const RawMaterial = mongoose.models.RawMaterial || mongoose.model('RawMaterial', rawMaterialSchema);

const rawMaterialUsageSchema = new mongoose.Schema({ materialType: { type: String, required: true }, spec: String, colour: String, sizeOrCount: String, quantity: { type: Number, required: true }, createdAt: { type: Date, default: Date.now } });
const RawMaterialUsage = mongoose.models.RawMaterialUsage || mongoose.model('RawMaterialUsage', rawMaterialUsageSchema);

const userSchema = new mongoose.Schema({ username: { type: String, required: true, unique: true }, password: { type: String, required: true }, role: { type: String, enum: ['admin', 'user', 'branch'], default: 'user' }, rawMaterialAccess: { type: Boolean, default: false }, createdAt: { type: Date, default: Date.now } });
const User = mongoose.models.User || mongoose.model('User', userSchema);

// Middleware to ensure DB connection on every request
app.use(async (req, res, next) => { try { await connectDB(); next(); } catch (err) { res.status(500).json({ error: 'DB connection failed' }); } });

app.get('/api/stock', async (req, res) => { try { res.json(await Stock.find().sort({ createdAt: -1 })); } catch { res.status(500).json({ error: 'Failed to fetch stock' }); } });
app.get('/api/stock/report', async (req, res) => {
  try {
    const now = new Date(); let start = null, end = null;
    const range = (req.query.range || '').toLowerCase();
    if (req.query.start && req.query.end) { const s = new Date(req.query.start), e = new Date(req.query.end); if (!isNaN(s) && !isNaN(e)) { start = s; end = new Date(e.getFullYear(), e.getMonth(), e.getDate(), 23,59,59,999); } }
    else if (range === 'day' || range === 'today') { start = new Date(now.getFullYear(), now.getMonth(), now.getDate()); end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23,59,59,999); }
    else if (range === 'week') start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 7);
    else if (range === 'month') start = new Date(now.getFullYear(), now.getMonth() - 1, now.getDate());
    else if (range === 'year') start = new Date(now.getFullYear() - 1, now.getMonth(), now.getDate());
    const pipeline = [];
    if (start && end) pipeline.push({ $match: { createdAt: { $gte: start, $lte: end } } });
    else if (start) pipeline.push({ $match: { createdAt: { $gte: start } } });
    pipeline.push({ $group: { _id: { model: '$model', colour: '$colour', size: '$size' }, totalQty: { $sum: '$quantity' } } });
    pipeline.push({ $project: { model: '$_id.model', colour: '$_id.colour', size: '$_id.size', totalQty: 1, _id: 0 } });
    pipeline.push({ $sort: { model: 1, totalQty: -1 } });
    res.json(await Stock.aggregate(pipeline));
  } catch { res.status(500).json({ error: 'Failed to generate stock report' }); }
});
app.get('/api/stock/original', async (req, res) => { try { res.json(await Stock.find({ quantity: { $gt: 0 } }).sort({ createdAt: -1 })); } catch { res.status(500).json({ error: 'Failed to fetch original stock' }); } });
app.get('/api/stock/export', async (req, res) => {
  try {
    if (!excelAvailable) return res.status(500).json({ error: 'Excel export not available' });
    const items = await Stock.find().sort({ createdAt: -1 });
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Stock');
    sheet.columns = [{ header: 'Model', key: 'model', width: 30 }, { header: 'Colour', key: 'colour', width: 20 }, { header: 'Size', key: 'size', width: 15 }, { header: 'Quantity', key: 'quantity', width: 10 }, { header: 'Created At', key: 'createdAt', width: 20 }];
    items.forEach(item => sheet.addRow({ model: item.model, colour: item.colour, size: item.size, quantity: item.quantity, createdAt: item.createdAt }));
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=stock-report.xlsx');
    await workbook.xlsx.write(res); res.end();
  } catch { res.status(500).json({ error: 'Failed to generate Excel' }); }
});
app.get('/api/stock/additions-report', async (req, res) => {
  try {
    const now = new Date(); let start = null, end = null;
    const range = (req.query.range || '').toLowerCase();
    if (req.query.start && req.query.end) { const s = new Date(req.query.start), e = new Date(req.query.end); if (!isNaN(s) && !isNaN(e)) { start = s; end = new Date(e.getFullYear(), e.getMonth(), e.getDate(), 23,59,59,999); } }
    else if (range === 'week') start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 7);
    else if (range === 'month') start = new Date(now.getFullYear(), now.getMonth() - 1, now.getDate());
    else if (range === 'year') start = new Date(now.getFullYear() - 1, now.getMonth(), now.getDate());
    const pipeline = [];
    if (start && end) pipeline.push({ $match: { createdAt: { $gte: start, $lte: end } } });
    pipeline.push({ $group: { _id: { model: '$model', colour: '$colour', size: '$size' }, totalAdded: { $sum: '$quantity' } } });
    pipeline.push({ $project: { model: '$_id.model', colour: '$_id.colour', size: '$_id.size', totalAdded: 1, _id: 0 } });
    pipeline.push({ $sort: { model: 1, totalAdded: -1 } });
    res.json(await Stock.aggregate(pipeline));
  } catch { res.status(500).json({ error: 'Failed to generate stock additions report' }); }
});
app.get('/api/stock/:id', async (req, res) => { try { const item = await Stock.findById(req.params.id); if (!item) return res.status(404).json({ error: 'Stock not found' }); res.json(item); } catch { res.status(500).json({ error: 'Failed to fetch stock' }); } });
app.post('/api/stock', async (req, res) => { try { const { model, colour, size, quantity, spec } = req.body; if (!model || !colour || !size || !quantity) return res.status(400).json({ error: 'Missing fields' }); const item = new Stock({ model: model.trim(), colour: colour.trim(), size: size.trim(), spec: (spec || '').trim(), quantity: Number(quantity) }); await item.save(); res.status(201).json(item); } catch { res.status(500).json({ error: 'Failed to add stock' }); } });
app.put('/api/stock/:id', async (req, res) => { try { const { quantity, spec } = req.body || {}; const update = {}; if (typeof quantity !== 'undefined') update.quantity = Number(quantity) || 0; if (typeof spec !== 'undefined') update.spec = spec; const updated = await Stock.findByIdAndUpdate(req.params.id, update, { new: true }); if (!updated) return res.status(404).json({ error: 'Stock not found' }); res.json(updated); } catch { res.status(500).json({ error: 'Failed to update stock' }); } });
app.delete('/api/stock/:id', async (req, res) => { try { const deleted = await Stock.findByIdAndDelete(req.params.id); if (!deleted) return res.status(404).json({ error: 'Not found' }); res.json({ success: true }); } catch { res.status(500).json({ error: 'Failed to delete stock' }); } });

app.get('/api/sales', async (req, res) => { try { res.json(await Sale.find().sort({ createdAt: -1 })); } catch { res.status(500).json({ error: 'Failed to fetch sales' }); } });
app.get('/api/sales/report', async (req, res) => {
  try {
    const now = new Date(); let start = new Date(0), end = now;
    const range = (req.query.range || '').toLowerCase();
    if (req.query.start && req.query.end) { const s = new Date(req.query.start), e = new Date(req.query.end); if (!isNaN(s) && !isNaN(e)) { start = s; end = new Date(e.getFullYear(), e.getMonth(), e.getDate(), 23,59,59,999); } }
    else if (range === 'day' || range === 'today') { start = new Date(now.getFullYear(), now.getMonth(), now.getDate()); end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23,59,59,999); }
    else if (range === 'week') start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 7);
    else if (range === 'month') start = new Date(now.getFullYear(), now.getMonth() - 1, now.getDate());
    else if (range === 'year') start = new Date(now.getFullYear() - 1, now.getMonth(), now.getDate());
    const agg = await Sale.aggregate([{ $match: { createdAt: { $gte: start, $lte: end } } }, { $group: { _id: { model: '$model', colour: '$colour', size: '$size' }, totalSold: { $sum: '$quantitySold' } } }, { $project: { model: '$_id.model', colour: '$_id.colour', size: '$_id.size', totalSold: 1, _id: 0 } }, { $sort: { totalSold: -1 } }]);
    res.json(agg);
  } catch { res.status(500).json({ error: 'Failed to generate report' }); }
});
app.get('/api/sales/export', async (req, res) => {
  try {
    if (!excelAvailable) return res.status(500).json({ error: 'Excel export not available' });
    const items = await Sale.find().sort({ createdAt: -1 });
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sales');
    sheet.columns = [{ header: 'Date', key: 'createdAt', width: 20 }, { header: 'Model', key: 'model', width: 30 }, { header: 'Colour', key: 'colour', width: 20 }, { header: 'Size', key: 'size', width: 15 }, { header: 'Quantity Sold', key: 'quantitySold', width: 15 }];
    items.forEach(item => sheet.addRow({ createdAt: item.createdAt, model: item.model, colour: item.colour, size: item.size, quantitySold: item.quantitySold }));
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=sales-report.xlsx');
    await workbook.xlsx.write(res); res.end();
  } catch { res.status(500).json({ error: 'Failed to generate Excel' }); }
});
app.post('/api/sales', async (req, res) => {
  try {
    const { model, colour, size, spec, quantitySold } = req.body;
    if (!model || !colour || !size || !quantitySold) return res.status(400).json({ error: 'Missing fields' });
    const item = new Sale({ model, colour, size, spec, quantitySold }); await item.save();
    try {
      const qtyToDec = Math.abs(Number(quantitySold) || 0);
      const modelNorm = (model || '').trim().toUpperCase();
      const colourNorm = (colour || '').trim().toLowerCase();
      const specNorm = (spec || '').trim().toLowerCase();
      const existing = await Stock.findOne({ model: { $regex: new RegExp(`^${(model||'').trim()}$`, 'i') }, colour: { $regex: new RegExp(`^${(colour||'').trim()}$`, 'i') }, size: size.trim(), quantity: { $gt: 0 } });
      if (existing) { existing.quantity = Math.max(0, (Number(existing.quantity) || 0) - qtyToDec); await existing.save(); }
    } catch (e) { console.error('Failed to update stock after sale:', e); }
    res.status(201).json(item);
  } catch { res.status(500).json({ error: 'Failed to add sale' }); }
});
app.delete('/api/sales/:id', async (req, res) => { try { const deleted = await Sale.findByIdAndDelete(req.params.id); if (!deleted) return res.status(404).json({ error: 'Sale not found' }); res.json({ success: true }); } catch { res.status(500).json({ error: 'Failed to delete sale' }); } });

app.get('/api/raw-material/summary', async (req, res) => {
  try {
    const agg = await RawMaterial.aggregate([{ $project: { materialType: 1, colour: 1, sizeOrCount: 1, qty: '$quantity' } }, { $unionWith: { coll: 'rawmaterialusages', pipeline: [{ $project: { materialType: 1, colour: 1, sizeOrCount: 1, qty: { $multiply: ['$quantity', -1] } } }] } }, { $group: { _id: { materialType: '$materialType', colour: '$colour', sizeOrCount: '$sizeOrCount' }, totalQty: { $sum: '$qty' } } }, { $project: { materialType: '$_id.materialType', colour: '$_id.colour', sizeOrCount: '$_id.sizeOrCount', totalQty: 1, _id: 0 } }, { $sort: { materialType: 1, totalQty: -1 } }]);
    res.json(agg);
  } catch { res.status(500).json({ error: 'Failed to fetch raw material summary' }); }
});
app.get('/api/raw-material/available', async (req, res) => {
  try {
    const agg = await RawMaterial.aggregate([{ $project: { materialType: 1, colour: 1, sizeOrCount: 1, qty: '$quantity' } }, { $unionWith: { coll: 'rawmaterialusages', pipeline: [{ $project: { materialType: 1, colour: 1, sizeOrCount: 1, qty: { $multiply: ['$quantity', -1] } } }] } }, { $group: { _id: { materialType: '$materialType', colour: '$colour', sizeOrCount: '$sizeOrCount' }, totalQty: { $sum: '$qty' } } }, { $project: { materialType: '$_id.materialType', colour: '$_id.colour', sizeOrCount: '$_id.sizeOrCount', totalQty: 1, _id: 0 } }, { $sort: { materialType: 1, totalQty: -1 } }]);
    res.json(agg);
  } catch { res.status(500).json({ error: 'Failed to fetch raw material available' }); }
});
app.get('/api/raw-material/report', async (req, res) => {
  try {
    const now = new Date(); let start = new Date(0), end = now;
    const range = (req.query.range || '').toLowerCase();
    if (req.query.start && req.query.end) { const s = new Date(req.query.start), e = new Date(req.query.end); if (!isNaN(s) && !isNaN(e)) { start = s; end = new Date(e.getFullYear(), e.getMonth(), e.getDate(), 23,59,59,999); } }
    else if (range === 'day' || range === 'today') { start = new Date(now.getFullYear(), now.getMonth(), now.getDate()); end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23,59,59,999); }
    else if (range === 'week') start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 7);
    else if (range === 'month') start = new Date(now.getFullYear(), now.getMonth() - 1, now.getDate());
    else if (range === 'year') start = new Date(now.getFullYear() - 1, now.getMonth(), now.getDate());
    const agg = await RawMaterial.aggregate([{ $match: { createdAt: { $gte: start, $lte: end } } }, { $group: { _id: '$materialType', totalQty: { $sum: '$quantity' } } }, { $project: { materialType: '$_id', totalQty: 1, _id: 0 } }, { $sort: { totalQty: -1 } }]);
    res.json(agg);
  } catch { res.status(500).json({ error: 'Failed to generate raw material report' }); }
});
app.get('/api/raw-material/usage/export', async (req, res) => {
  try {
    if (!excelAvailable) return res.status(500).json({ error: 'Excel export not available' });
    const items = await RawMaterialUsage.find().sort({ createdAt: -1 });
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('RawMaterialUsage');
    sheet.columns = [{ header: 'Date', key: 'createdAt', width: 20 }, { header: 'Material Type', key: 'materialType', width: 30 }, { header: 'Specification', key: 'spec', width: 30 }, { header: 'Colour', key: 'colour', width: 20 }, { header: 'Size/Count', key: 'sizeOrCount', width: 15 }, { header: 'Quantity Used', key: 'quantity', width: 10 }];
    items.forEach(item => sheet.addRow({ createdAt: item.createdAt, materialType: item.materialType, spec: item.spec, colour: item.colour, sizeOrCount: item.sizeOrCount, quantity: item.quantity }));
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=raw-material-usage.xlsx');
    await workbook.xlsx.write(res); res.end();
  } catch { res.status(500).json({ error: 'Failed to export usages' }); }
});
app.get('/api/raw-material/usage', async (req, res) => { try { res.json(await RawMaterialUsage.find().sort({ createdAt: -1 })); } catch { res.status(500).json({ error: 'Failed to fetch raw material usages' }); } });
app.get('/api/raw-material/export', async (req, res) => {
  try {
    if (!excelAvailable) return res.status(500).json({ error: 'Excel export not available' });
    const items = await RawMaterial.find().sort({ createdAt: -1 });
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('RawMaterials');
    sheet.columns = [{ header: 'Date', key: 'createdAt', width: 20 }, { header: 'Material Type', key: 'materialType', width: 30 }, { header: 'Specification', key: 'spec', width: 30 }, { header: 'Colour', key: 'colour', width: 20 }, { header: 'Size/Count', key: 'sizeOrCount', width: 15 }, { header: 'Quantity', key: 'quantity', width: 10 }];
    items.forEach(item => sheet.addRow({ createdAt: item.createdAt, materialType: item.materialType, spec: item.spec, colour: item.colour, sizeOrCount: item.sizeOrCount, quantity: item.quantity }));
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=raw-materials-report.xlsx');
    await workbook.xlsx.write(res); res.end();
  } catch { res.status(500).json({ error: 'Failed to generate Excel' }); }
});
app.get('/api/raw-material', async (req, res) => { try { res.json(await RawMaterial.find().sort({ createdAt: -1 })); } catch { res.status(500).json({ error: 'Failed to fetch raw materials' }); } });
app.post('/api/raw-material/use', async (req, res) => {
  try {
    const { materialType, sizeOrCount } = req.body || {};
    const colour = ((req.body || {}).colour || '').trim().toLowerCase();
    const spec = ((req.body || {}).spec || '').trim().toLowerCase();
    const quantity = req.body && (req.body.quantity || req.body.quantityUsed || req.body.qty || 0);
    if (!materialType || !quantity) return res.status(400).json({ error: 'Missing fields' });
    const qNum = Number(quantity);
    if (isNaN(qNum) || qNum <= 0) return res.status(400).json({ error: 'Quantity must be positive' });
    const item = new RawMaterialUsage({ materialType, spec, colour, sizeOrCount, quantity: qNum });
    await item.save(); res.status(201).json(item);
  } catch { res.status(500).json({ error: 'Failed to record usage' }); }
});
app.post('/api/raw-material', async (req, res) => { try { const { materialType, sizeOrCount, quantity } = req.body; const colour = (req.body.colour || '').trim().toLowerCase(); const spec = (req.body.spec || '').trim().toLowerCase(); if (!materialType || !quantity) return res.status(400).json({ error: 'Missing fields' }); const item = new RawMaterial({ materialType, spec, colour, sizeOrCount, quantity }); await item.save(); res.status(201).json(item); } catch { res.status(500).json({ error: 'Failed to add raw material' }); } });
app.delete('/api/raw-material/usage/:id', async (req, res) => { try { const deleted = await RawMaterialUsage.findByIdAndDelete(req.params.id); if (!deleted) return res.status(404).json({ error: 'Usage record not found' }); res.json({ success: true }); } catch { res.status(500).json({ error: 'Failed to delete usage record' }); } });
app.delete('/api/raw-material/:id', async (req, res) => { try { const deleted = await RawMaterial.findByIdAndDelete(req.params.id); if (!deleted) return res.status(404).json({ error: 'Raw material record not found' }); res.json({ success: true }); } catch { res.status(500).json({ error: 'Failed to delete raw material record' }); } });

const workerSchema = new mongoose.Schema({ name: { type: String, required: true }, role: { type: String }, createdAt: { type: Date, default: Date.now } });
const Worker = mongoose.models.Worker || mongoose.model('Worker', workerSchema);

const productionSchema = new mongoose.Schema({ workerId: { type: mongoose.Schema.Types.ObjectId, ref: 'Worker', required: true }, workerName: { type: String }, model: { type: String, required: true }, colour: { type: String, required: true }, size: { type: String, required: true }, quantity: { type: Number, required: true }, date: { type: Date, required: true }, createdAt: { type: Date, default: Date.now } });
const Production = mongoose.models.Production || mongoose.model('Production', productionSchema);

// Worker routes
app.get('/api/workers', async (req, res) => { try { res.json(await Worker.find().sort({ createdAt: -1 })); } catch { res.status(500).json({ error: 'Failed to fetch workers' }); } });
app.post('/api/workers', async (req, res) => { try { const { name, role } = req.body; if (!name) return res.status(400).json({ error: 'Name required' }); const w = new Worker({ name: name.trim(), role: (role||'').trim() }); await w.save(); res.status(201).json(w); } catch { res.status(500).json({ error: 'Failed to add worker' }); } });
app.delete('/api/workers/:id', async (req, res) => { try { const deleted = await Worker.findByIdAndDelete(req.params.id); if (!deleted) return res.status(404).json({ error: 'Worker not found' }); res.json({ success: true }); } catch { res.status(500).json({ error: 'Failed to delete worker' }); } });

// Production routes
app.get('/api/production', async (req, res) => { try { const filter = {}; if (req.query.workerId) filter.workerId = req.query.workerId; if (req.query.date) { const d = new Date(req.query.date); filter.date = { $gte: new Date(d.getFullYear(), d.getMonth(), d.getDate()), $lte: new Date(d.getFullYear(), d.getMonth(), d.getDate(), 23,59,59,999) }; } res.json(await Production.find(filter).sort({ date: -1, createdAt: -1 })); } catch { res.status(500).json({ error: 'Failed to fetch production' }); } });
app.post('/api/production', async (req, res) => { try { const { workerId, model, colour, size, quantity, date } = req.body; if (!workerId || !model || !colour || !size || !quantity || !date) return res.status(400).json({ error: 'Missing fields' }); const worker = await Worker.findById(workerId); if (!worker) return res.status(404).json({ error: 'Worker not found' }); const p = new Production({ workerId, workerName: worker.name, model: model.trim(), colour: colour.trim(), size: size.trim(), quantity: Number(quantity), date: new Date(date) }); await p.save(); res.status(201).json(p); } catch { res.status(500).json({ error: 'Failed to log production' }); } });
app.delete('/api/production/:id', async (req, res) => { try { const deleted = await Production.findByIdAndDelete(req.params.id); if (!deleted) return res.status(404).json({ error: 'Record not found' }); res.json({ success: true }); } catch { res.status(500).json({ error: 'Failed to delete production record' }); } });

app.get('/api/users', async (req, res) => { try { const users = await User.find().sort({ createdAt: -1 }); res.json(users.map(u => ({ _id: u._id, username: u.username, role: u.role, rawMaterialAccess: u.rawMaterialAccess, createdAt: u.createdAt }))); } catch { res.status(500).json({ error: 'Failed to fetch users' }); } });
app.put('/api/users/:id', async (req, res) => { try { const { role, rawMaterialAccess } = req.body || {}; const update = {}; if (role && ['admin','user','branch'].includes(role)) update.role = role; if (typeof rawMaterialAccess === 'boolean') update.rawMaterialAccess = rawMaterialAccess; const updated = await User.findByIdAndUpdate(req.params.id, update, { new: true }); if (!updated) return res.status(404).json({ error: 'User not found' }); res.json({ _id: updated._id, username: updated.username, role: updated.role, rawMaterialAccess: updated.rawMaterialAccess, createdAt: updated.createdAt }); } catch { res.status(500).json({ error: 'Failed to update user' }); } });
app.post('/api/users', async (req, res) => {
  try {
    const { username, password, role, creatorUsername, creatorPassword } = req.body || {};
    if (!username || !password) return res.status(400).json({ error: 'Missing username or password' });
    if (await User.findOne({ username })) return res.status(409).json({ error: 'Username already exists' });
    const totalUsers = await User.countDocuments();
    if (totalUsers === 0) {
      const hash = await bcrypt.hash(password, 10);
      const user = new User({ username, password: hash, role: ['admin', 'user', 'branch'].includes(role) ? role : 'admin' });
      await user.save(); return res.status(201).json({ _id: user._id, username: user.username, role: user.role, createdAt: user.createdAt });
    }
    if (!creatorUsername || !creatorPassword) return res.status(403).json({ error: 'Creator credentials required' });
    const creator = await User.findOne({ username: creatorUsername });
    if (!creator || !(await bcrypt.compare(creatorPassword, creator.password)) || creator.role !== 'admin') return res.status(403).json({ error: 'Creator not authorized' });
    const hash = await bcrypt.hash(password, 10);
    const user = new User({ username, password: hash, role: (role === 'admin' || role === 'branch') ? role : 'user' });
    await user.save(); res.status(201).json({ _id: user._id, username: user.username, role: user.role, createdAt: user.createdAt });
  } catch { res.status(500).json({ error: 'Failed to create user' }); }
});
app.delete('/api/users/:id', async (req, res) => { try { const deleted = await User.findByIdAndDelete(req.params.id); if (!deleted) return res.status(404).json({ error: 'User not found' }); res.json({ success: true }); } catch { res.status(500).json({ error: 'Failed to delete user' }); } });

app.post('/api/auth/login', async (req, res) => {
  try {
    const { username, password } = req.body || {};
    if (!username || !password) return res.status(400).json({ error: 'Missing username or password' });
    const user = await User.findOne({ username });
    if (!user || !(await bcrypt.compare(password, user.password))) return res.status(401).json({ error: 'Invalid credentials' });
    res.json({ username: user.username, role: user.role, rawMaterialAccess: user.rawMaterialAccess });
  } catch { res.status(500).json({ error: 'Login failed' }); }
});

app.post('/api/clear-all', async (req, res) => {
  try {
    const stockDel = await Stock.deleteMany({});
    const salesDel = await Sale.deleteMany({});
    const rawDel = await RawMaterial.deleteMany({});
    const usageDel = await RawMaterialUsage.deleteMany({});
    res.json({ success: true, deleted: { stock: stockDel.deletedCount, sales: salesDel.deletedCount, rawMaterials: rawDel.deletedCount, usages: usageDel.deletedCount } });
  } catch { res.status(500).json({ error: 'Failed to clear records' }); }
});
app.get('/api/clear-all', (req, res) => res.json({ ok: true, message: 'Use POST /api/clear-all to delete records.' }));
app.get('/api/debug/counts', async (req, res) => {
  try { res.json({ stock: await Stock.countDocuments(), sales: await Sale.countDocuments(), rawMaterials: await RawMaterial.countDocuments(), usages: await RawMaterialUsage.countDocuments() }); }
  catch { res.status(500).json({ error: 'Failed to get counts' }); }
});

module.exports = app;
