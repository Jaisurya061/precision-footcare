require('dotenv').config();
const express = require('express');
const mongoose = require('mongoose');
const cors = require('cors');
const bodyParser = require('body-parser');
const path = require('path');
let ExcelJS = null;
let excelAvailable = false;
try {
  ExcelJS = require('exceljs');
  excelAvailable = true;
} catch (e) {
  console.warn('ExcelJS not available; export endpoints will return errors.');
}
const bcrypt = require('bcryptjs');

const app = express();
app.use(cors());
app.use(bodyParser.json());

// Simple request logger to help debug API calls
app.use((req, res, next) => {
  if (req.path && req.path.startsWith('/api/clear-all')) {
    console.log('Incoming request:', req.method, req.originalUrl, 'from', req.ip);
  }
  next();
});

const MONGO_URI = process.env.MONGO_URI || 'mongodb://127.0.0.1:27017/precision';
const PORT = process.env.PORT || 3000;

mongoose.connect(MONGO_URI, { useNewUrlParser: true, useUnifiedTopology: true })
  .then(() => console.log('Connected to MongoDB'))
  .catch(err => console.error('MongoDB connection error:', err));

const stockSchema = new mongoose.Schema({
  model: { type: String, required: true },
  colour: { type: String, required: true },
  size: { type: String, required: true },
  spec: { type: String },
  quantity: { type: Number, required: true },
  createdAt: { type: Date, default: Date.now }
});

const Stock = mongoose.model('Stock', stockSchema);

// Sales schema
const salesSchema = new mongoose.Schema({
  model: { type: String, required: true },
  colour: { type: String, required: true },
  size: { type: String, required: true },
  spec: { type: String },
  quantitySold: { type: Number, required: true },
  createdAt: { type: Date, default: Date.now }
});

const Sale = mongoose.model('Sale', salesSchema);

// Raw Material schema
const rawMaterialSchema = new mongoose.Schema({
  materialType: { type: String, required: true },
  spec: { type: String },
  colour: { type: String },
  sizeOrCount: { type: String },
  quantity: { type: Number, required: true },
  createdAt: { type: Date, default: Date.now }
});

const RawMaterial = mongoose.model('RawMaterial', rawMaterialSchema);

// Raw material usage (consumption)
const rawMaterialUsageSchema = new mongoose.Schema({
  materialType: { type: String, required: true },
  spec: { type: String },
  colour: { type: String },
  sizeOrCount: { type: String },
  quantity: { type: Number, required: true },
  createdAt: { type: Date, default: Date.now }
});

const RawMaterialUsage = mongoose.model('RawMaterialUsage', rawMaterialUsageSchema);

// User schema (simple, no auth middleware for now)
const userSchema = new mongoose.Schema({
  username: { type: String, required: true, unique: true },
  password: { type: String, required: true },
  role: { type: String, enum: ['admin', 'user', 'branch'], default: 'user' },
  rawMaterialAccess: { type: Boolean, default: false },
  createdAt: { type: Date, default: Date.now }
});

const User = mongoose.model('User', userSchema);

// GET all stock
app.get('/api/stock', async (req, res) => {
  try {
    const items = await Stock.find().sort({ createdAt: -1 });
    res.json(items);
  } catch (err) {
    res.status(500).json({ error: 'Failed to fetch stock' });
  }
});

// GET single stock by id
app.get('/api/stock/:id', async (req, res) => {
  try {
    const id = req.params.id;
    const item = await Stock.findById(id);
    if (!item) return res.status(404).json({ error: 'Stock not found' });
    res.json(item);
  } catch (err) {
    console.error('Failed to fetch stock by id', err);
    res.status(500).json({ error: 'Failed to fetch stock' });
  }
});

// POST new stock
app.post('/api/stock', async (req, res) => {
  try {
    const { model, colour, size, quantity, spec } = req.body;
    if (!model || !colour || !size || !quantity) {
      return res.status(400).json({ error: 'Missing fields' });
    }
    const modelNorm = model.trim().toUpperCase();
    const colourNorm = colour.trim().toLowerCase();
    const specNorm = (spec || '').trim().toLowerCase();
    const item = await Stock.findOneAndUpdate(
      { model: modelNorm, colour: { $regex: new RegExp(`^${colourNorm}$`, 'i') }, size, spec: specNorm },
      { $inc: { quantity: Number(quantity) }, $setOnInsert: { colour: colourNorm, createdAt: new Date() } },
      { new: true, upsert: true }
    );
    res.status(201).json(item);
  } catch (err) {
    res.status(500).json({ error: 'Failed to add stock' });
  }
});

// SALES endpoints
// GET sales
app.get('/api/sales', async (req, res) => {
  try {
    const items = await Sale.find().sort({ createdAt: -1 });
    res.json(items);
  } catch (err) {
    res.status(500).json({ error: 'Failed to fetch sales' });
  }
});

// RAW MATERIAL endpoints
// GET raw materials
app.get('/api/raw-material', async (req, res) => {
  try {
    const items = await RawMaterial.find().sort({ createdAt: -1 });
    res.json(items);
  } catch (err) {
    res.status(500).json({ error: 'Failed to fetch raw materials' });
  }
});

// Aggregated summary of raw materials by materialType, colour, sizeOrCount
app.get('/api/raw-material/summary', async (req, res) => {
  try {
    // aggregate procured quantities and subtract usages using $unionWith
    const agg = await RawMaterial.aggregate([
      { $project: { materialType: 1, colour: 1, sizeOrCount: 1, qty: '$quantity' } },
      { $unionWith: { coll: 'rawmaterialusages', pipeline: [ { $project: { materialType: 1, colour: 1, sizeOrCount: 1, qty: { $multiply: [ '$quantity', -1 ] } } } ] } },
      { $group: { _id: { materialType: '$materialType', colour: '$colour', sizeOrCount: '$sizeOrCount' }, totalQty: { $sum: '$qty' } } },
      { $project: { materialType: '$_id.materialType', colour: '$_id.colour', sizeOrCount: '$_id.sizeOrCount', totalQty: 1, _id: 0 } },
      { $sort: { materialType: 1, totalQty: -1 } }
    ]);
    res.json(agg);
  } catch (err) {
    res.status(500).json({ error: 'Failed to fetch raw material summary' });
  }
});

// record raw material usage
app.post('/api/raw-material/use', async (req, res) => {
  try {
    // normalize incoming payload (accept quantity, quantityUsed, qty)
    const { materialType, spec, colour, sizeOrCount } = req.body || {};
    const quantity = req.body && (req.body.quantity || req.body.quantityUsed || req.body.qty || 0);
    console.log('POST /api/raw-material/use payload:', { materialType, spec, colour, sizeOrCount, quantity });
    if (!materialType || !quantity) return res.status(400).json({ error: 'Missing fields: materialType and quantity are required' });
    const qNum = Number(quantity);
    if (Number.isNaN(qNum) || qNum <= 0) return res.status(400).json({ error: 'Quantity must be a positive number' });
    const colourNorm = (colour || '').trim().toLowerCase();
    const specNorm = (spec || '').trim().toLowerCase();
    const item = new RawMaterialUsage({ materialType, spec: specNorm, colour: colourNorm, sizeOrCount, quantity: qNum });
    await item.save();
    res.status(201).json(item);
  } catch (err) {
    res.status(500).json({ error: 'Failed to record usage' });
  }
});

// list usages
app.get('/api/raw-material/usage', async (req, res) => {
  try {
    const items = await RawMaterialUsage.find().sort({ createdAt: -1 });
    res.json(items);
  } catch (err) {
    res.status(500).json({ error: 'Failed to fetch raw material usages' });
  }
});

// export usages to excel
app.get('/api/raw-material/usage/export', async (req, res) => {
  try {
    if (!excelAvailable) return res.status(500).json({ error: 'Excel export not available (exceljs not installed)' });
    const items = await RawMaterialUsage.find().sort({ createdAt: -1 });
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('RawMaterialUsage');
    sheet.columns = [
      { header: 'Date', key: 'createdAt', width: 20 },
      { header: 'Material Type', key: 'materialType', width: 30 },
      { header: 'Specification', key: 'spec', width: 30 },
      { header: 'Colour', key: 'colour', width: 20 },
      { header: 'Size/Count', key: 'sizeOrCount', width: 15 },
      { header: 'Quantity Used', key: 'quantity', width: 10 }
    ];
    items.forEach(item => {
      sheet.addRow({ createdAt: item.createdAt, materialType: item.materialType, spec: item.spec, colour: item.colour, sizeOrCount: item.sizeOrCount, quantity: item.quantity });
    });
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=raw-material-usage.xlsx');
    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).json({ error: 'Failed to export usages' });
  }
});

// POST raw material (add new procurement)
app.post('/api/raw-material', async (req, res) => {
  try {
    const { materialType, sizeOrCount, quantity } = req.body;
    const colour = (req.body.colour || '').trim().toLowerCase();
    const spec = (req.body.spec || '').trim().toLowerCase();
    if (!materialType || !quantity) return res.status(400).json({ error: 'Missing fields' });
    const item = new RawMaterial({ materialType, spec, colour, sizeOrCount, quantity });
    await item.save();
    res.status(201).json(item);
  } catch (err) {
    res.status(500).json({ error: 'Failed to add raw material' });
  }
});

// Export raw materials to Excel
app.get('/api/raw-material/export', async (req, res) => {
  try {
    if (!excelAvailable) return res.status(500).json({ error: 'Excel export not available (exceljs not installed)' });
    const items = await RawMaterial.find().sort({ createdAt: -1 });
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('RawMaterials');
    sheet.columns = [
      { header: 'Date', key: 'createdAt', width: 20 },
      { header: 'Material Type', key: 'materialType', width: 30 },
      { header: 'Specification', key: 'spec', width: 30 },
      { header: 'Colour', key: 'colour', width: 20 },
      { header: 'Size/Count', key: 'sizeOrCount', width: 15 },
      { header: 'Quantity', key: 'quantity', width: 10 }
    ];
    items.forEach(item => {
      sheet.addRow({ createdAt: item.createdAt, materialType: item.materialType, spec: item.spec, colour: item.colour, sizeOrCount: item.sizeOrCount, quantity: item.quantity });
    });
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=raw-materials-report.xlsx');
    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).json({ error: 'Failed to generate Excel' });
  }
});

// Raw material aggregated report (group by materialType)
app.get('/api/raw-material/report', async (req, res) => {
  try {
    // Accept range=week|month|year|day or custom start/end (ISO date strings)
    const now = new Date();
    let start = new Date(0);
    let end = now;
    const range = (req.query.range || '').toLowerCase();
    if (req.query.start && req.query.end) {
      const s = new Date(req.query.start);
      const e = new Date(req.query.end);
      if (!isNaN(s.getTime()) && !isNaN(e.getTime())) {
        start = s;
        // include end of day for end
        end = new Date(e.getFullYear(), e.getMonth(), e.getDate(), 23,59,59,999);
      }
    } else if (range === 'day' || range === 'today') {
      start = new Date(now.getFullYear(), now.getMonth(), now.getDate());
      end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23,59,59,999);
    } else if (range === 'week') start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 7);
    else if (range === 'month') start = new Date(now.getFullYear(), now.getMonth() - 1, now.getDate());
    else if (range === 'year') start = new Date(now.getFullYear() - 1, now.getMonth(), now.getDate());

    const agg = await RawMaterial.aggregate([
      { $match: { createdAt: { $gte: start, $lte: end } } },
      { $group: { _id: '$materialType', totalQty: { $sum: '$quantity' } } },
      { $project: { materialType: '$_id', totalQty: 1, _id: 0 } },
      { $sort: { totalQty: -1 } }
    ]);
    res.json(agg);
  } catch (err) {
    res.status(500).json({ error: 'Failed to generate raw material report' });
  }
});

// POST sale
app.post('/api/sales', async (req, res) => {
  try {
    const { model, colour, size, spec, quantitySold } = req.body;
    if (!model || !colour || !size || !quantitySold) return res.status(400).json({ error: 'Missing fields' });
    const item = new Sale({ model, colour, size, spec, quantitySold });
    await item.save();

    // decrement stock for the sold item safely: update if exists, otherwise create a record with negative quantity
    try {
      const qtyToDec = Math.abs(Number(quantitySold) || 0);
      const modelNorm = (model || '').trim().toUpperCase();
      const colourNorm = (colour || '').trim().toLowerCase();
      const specNorm = (spec || '').trim().toLowerCase();
      const existing = await Stock.findOne({ model: modelNorm, colour: { $regex: new RegExp(`^${colourNorm}$`, 'i') }, size, spec: specNorm });
      if (existing) {
        existing.quantity = (Number(existing.quantity) || 0) - qtyToDec;
        await existing.save();
      } else {
        const newStock = new Stock({ model: modelNorm, colour: colourNorm, size, spec: specNorm, quantity: -qtyToDec });
        await newStock.save();
      }
    } catch (err) {
      console.error('Failed to update stock after sale:', err);
    }

    res.status(201).json(item);
  } catch (err) {
    res.status(500).json({ error: 'Failed to add sale' });
  }
});

// Sales report aggregated by model (range: Week|Month|Year)
app.get('/api/sales/report', async (req, res) => {
  try {
    // Support range=week|month|year|day or custom start/end
    const now = new Date();
    let start = new Date(0);
    let end = now;
    const range = (req.query.range || '').toLowerCase();
    if (req.query.start && req.query.end) {
      const s = new Date(req.query.start);
      const e = new Date(req.query.end);
      if (!isNaN(s.getTime()) && !isNaN(e.getTime())) {
        start = s;
        end = new Date(e.getFullYear(), e.getMonth(), e.getDate(), 23,59,59,999);
      }
    } else if (range === 'day' || range === 'today') {
      start = new Date(now.getFullYear(), now.getMonth(), now.getDate());
      end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23,59,59,999);
    } else if (range === 'week') start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 7);
    else if (range === 'month') start = new Date(now.getFullYear(), now.getMonth() - 1, now.getDate());
    else if (range === 'year') start = new Date(now.getFullYear() - 1, now.getMonth(), now.getDate());

    const agg = await Sale.aggregate([
      { $match: { createdAt: { $gte: start, $lte: end } } },
      { $group: { _id: { model: '$model', colour: '$colour', size: '$size' }, totalSold: { $sum: '$quantitySold' } } },
      { $project: { model: '$_id.model', colour: '$_id.colour', size: '$_id.size', totalSold: 1, _id: 0 } },
      { $sort: { totalSold: -1 } }
    ]);

    res.json(agg);
  } catch (err) {
    res.status(500).json({ error: 'Failed to generate report' });
  }
});

// Export sales to Excel
app.get('/api/sales/export', async (req, res) => {
  try {
    if (!excelAvailable) return res.status(500).json({ error: 'Excel export not available (exceljs not installed)' });
    const items = await Sale.find().sort({ createdAt: -1 });
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sales');
    sheet.columns = [
      { header: 'Date', key: 'createdAt', width: 20 },
      { header: 'Model', key: 'model', width: 30 },
      { header: 'Colour', key: 'colour', width: 20 },
      { header: 'Size', key: 'size', width: 15 },
      { header: 'Quantity Sold', key: 'quantitySold', width: 15 }
    ];
    items.forEach(item => {
      sheet.addRow({ createdAt: item.createdAt, model: item.model, colour: item.colour, size: item.size, quantitySold: item.quantitySold });
    });
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=sales-report.xlsx');
    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).json({ error: 'Failed to generate Excel' });
  }
});

// DELETE stock
app.delete('/api/stock/:id', async (req, res) => {
  try {
    const id = req.params.id;
    const deleted = await Stock.findByIdAndDelete(id);
    if (!deleted) return res.status(404).json({ error: 'Not found' });
    res.json({ success: true });
  } catch (err) {
    res.status(500).json({ error: 'Failed to delete stock' });
  }
});

// DELETE sale
app.delete('/api/sales/:id', async (req, res) => {
  try {
    const id = req.params.id;
    const deleted = await Sale.findByIdAndDelete(id);
    if (!deleted) return res.status(404).json({ error: 'Sale not found' });
    res.json({ success: true });
  } catch (err) {
    console.error('Failed to delete sale', err);
    res.status(500).json({ error: 'Failed to delete sale' });
  }
});

// DELETE raw material procurement record
app.delete('/api/raw-material/:id', async (req, res) => {
  try {
    const id = req.params.id;
    const deleted = await RawMaterial.findByIdAndDelete(id);
    if (!deleted) return res.status(404).json({ error: 'Raw material record not found' });
    res.json({ success: true });
  } catch (err) {
    console.error('Failed to delete raw material record', err);
    res.status(500).json({ error: 'Failed to delete raw material record' });
  }
});

// DELETE raw material usage record
app.delete('/api/raw-material/usage/:id', async (req, res) => {
  try {
    const id = req.params.id;
    const deleted = await RawMaterialUsage.findByIdAndDelete(id);
    if (!deleted) return res.status(404).json({ error: 'Usage record not found' });
    res.json({ success: true });
  } catch (err) {
    console.error('Failed to delete usage record', err);
    res.status(500).json({ error: 'Failed to delete usage record' });
  }
});

// Update stock item (modify quantity/spec)
app.put('/api/stock/:id', async (req, res) => {
  try {
    const id = req.params.id;
    const { quantity, spec } = req.body || {};
    const update = {};
    if (typeof quantity !== 'undefined') update.quantity = Number(quantity) || 0;
    if (typeof spec !== 'undefined') update.spec = spec;
    const updated = await Stock.findByIdAndUpdate(id, update, { new: true });
    if (!updated) return res.status(404).json({ error: 'Stock not found' });
    res.json(updated);
  } catch (err) {
    console.error('Failed to update stock', err);
    res.status(500).json({ error: 'Failed to update stock' });
  }
});

// Clear all records (dangerous - clears all collections)
app.post('/api/clear-all', async (req, res) => {
  try {
    const stockDel = await Stock.deleteMany({});
    const salesDel = await Sale.deleteMany({});
    const rawDel = await RawMaterial.deleteMany({});
    const usageDel = await RawMaterialUsage.deleteMany({});
    console.log('Cleared all collections:', { stockDel: stockDel.deletedCount, salesDel: salesDel.deletedCount, rawDel: rawDel.deletedCount, usageDel: usageDel.deletedCount });
    res.json({ success: true, deleted: { stock: stockDel.deletedCount, sales: salesDel.deletedCount, rawMaterials: rawDel.deletedCount, usages: usageDel.deletedCount } });
  } catch (err) {
    console.error('Failed to clear all records', err);
    res.status(500).json({ error: 'Failed to clear records' });
  }
});

// Convenience GET for debugging (does not delete) - returns server reachable
app.get('/api/clear-all', (req, res) => {
  res.json({ ok: true, message: 'Use POST /api/clear-all to delete records. Server reachable.' });
});

// Debug: return counts for each collection
app.get('/api/debug/counts', async (req, res) => {
  try {
    const stockCount = await Stock.countDocuments();
    const salesCount = await Sale.countDocuments();
    const rawCount = await RawMaterial.countDocuments();
    const usageCount = await RawMaterialUsage.countDocuments();
    res.json({ stock: stockCount, sales: salesCount, rawMaterials: rawCount, usages: usageCount });
  } catch (err) {
    console.error('Failed to get debug counts', err);
    res.status(500).json({ error: 'Failed to get counts' });
  }
});

// Stock report: aggregated current stock summary by model/colour/size
app.get('/api/stock/report', async (req, res) => {
  try {
    // Support optional date filtering via start/end or range (today/week/month/year)
    const now = new Date();
    let start = null;
    let end = null;
    const range = (req.query.range || '').toLowerCase();
    if (req.query.start && req.query.end) {
      const s = new Date(req.query.start);
      const e = new Date(req.query.end);
      if (!isNaN(s.getTime()) && !isNaN(e.getTime())) {
        start = s;
        end = new Date(e.getFullYear(), e.getMonth(), e.getDate(), 23,59,59,999);
      }
    } else if (range === 'day' || range === 'today') {
      start = new Date(now.getFullYear(), now.getMonth(), now.getDate());
      end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23,59,59,999);
    } else if (range === 'week') start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 7);
    else if (range === 'month') start = new Date(now.getFullYear(), now.getMonth() - 1, now.getDate());
    else if (range === 'year') start = new Date(now.getFullYear() - 1, now.getMonth(), now.getDate());

    // If no date filter, aggregate whole collection
    const pipeline = [];
    if (start && end) pipeline.push({ $match: { createdAt: { $gte: start, $lte: end } } });
    else if (start) pipeline.push({ $match: { createdAt: { $gte: start } } });
    pipeline.push({ $group: { _id: { model: '$model', colour: '$colour', size: '$size' }, totalQty: { $sum: '$quantity' } } });
    pipeline.push({ $project: { model: '$_id.model', colour: '$_id.colour', size: '$_id.size', totalQty: 1, _id: 0 } });
    pipeline.push({ $sort: { model: 1, totalQty: -1 } });

    const agg = await Stock.aggregate(pipeline);
    res.json(agg);
  } catch (err) {
    console.error('Failed to generate stock report', err);
    res.status(500).json({ error: 'Failed to generate stock report' });
  }
});

// Stock additions report: shows original stock entries (what was added, not current quantities)
app.get('/api/stock/original', async (req, res) => {
  try {
    // Get all positive stock entries (original additions)
    const items = await Stock.find({ quantity: { $gt: 0 } }).sort({ createdAt: -1 });
    res.json(items);
  } catch (err) {
    res.status(500).json({ error: 'Failed to fetch original stock' });
  }
});

// Stock additions report: total quantity added (by stock POST) over a date range
app.get('/api/stock/additions-report', async (req, res) => {
  try {
    const now = new Date();
    let start = null;
    let end = null;
    const range = (req.query.range || '').toLowerCase();
    if (req.query.start && req.query.end) {
      const s = new Date(req.query.start);
      const e = new Date(req.query.end);
      if (!isNaN(s.getTime()) && !isNaN(e.getTime())) {
        start = s;
        end = new Date(e.getFullYear(), e.getMonth(), e.getDate(), 23,59,59,999);
      }
    } else if (range === 'day' || range === 'today') {
      start = new Date(now.getFullYear(), now.getMonth(), now.getDate());
      end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23,59,59,999);
    } else if (range === 'week') start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 7);
    else if (range === 'month') start = new Date(now.getFullYear(), now.getMonth() - 1, now.getDate());
    else if (range === 'year') start = new Date(now.getFullYear() - 1, now.getMonth(), now.getDate());

    const pipeline = [];
    if (start && end) pipeline.push({ $match: { createdAt: { $gte: start, $lte: end } } });
    else if (start) pipeline.push({ $match: { createdAt: { $gte: start } } });
    pipeline.push({ $group: { _id: { model: '$model', colour: '$colour', size: '$size' }, totalAdded: { $sum: '$quantity' } } });
    pipeline.push({ $project: { model: '$_id.model', colour: '$_id.colour', size: '$_id.size', totalAdded: 1, _id: 0 } });
    pipeline.push({ $sort: { model: 1, totalAdded: -1 } });

    const agg = await Stock.aggregate(pipeline);
    res.json(agg);
  } catch (err) {
    console.error('Failed to generate stock additions report', err);
    res.status(500).json({ error: 'Failed to generate stock additions report' });
  }
});

// Raw material available (current) - uses existing summary logic
app.get('/api/raw-material/available', async (req, res) => {
  try {
    const agg = await RawMaterial.aggregate([
      { $project: { materialType: 1, colour: 1, sizeOrCount: 1, qty: '$quantity' } },
      { $unionWith: { coll: 'rawmaterialusages', pipeline: [ { $project: { materialType: 1, colour: 1, sizeOrCount: 1, qty: { $multiply: [ '$quantity', -1 ] } } } ] } },
      { $group: { _id: { materialType: '$materialType', colour: '$colour', sizeOrCount: '$sizeOrCount' }, totalQty: { $sum: '$qty' } } },
      { $project: { materialType: '$_id.materialType', colour: '$_id.colour', sizeOrCount: '$_id.sizeOrCount', totalQty: 1, _id: 0 } },
      { $sort: { materialType: 1, totalQty: -1 } }
    ]);
    res.json(agg);
  } catch (err) {
    console.error('Failed to fetch raw material available', err);
    res.status(500).json({ error: 'Failed to fetch raw material available' });
  }
});

// User management endpoints
app.get('/api/users', async (req, res) => {
  try {
    const users = await User.find().sort({ createdAt: -1 });
    // do not send passwords
    const safe = users.map(u => ({ _id: u._id, username: u.username, role: u.role, rawMaterialAccess: u.rawMaterialAccess, createdAt: u.createdAt }));
    res.json(safe);
  } catch (err) {
    console.error('Failed to fetch users', err);
    res.status(500).json({ error: 'Failed to fetch users' });
  }
});

app.post('/api/users', async (req, res) => {
  try {
    const { username, password, role, creatorUsername, creatorPassword } = req.body || {};
    if (!username || !password) return res.status(400).json({ error: 'Missing username or password' });
    const exists = await User.findOne({ username });
    if (exists) return res.status(409).json({ error: 'Username already exists' });
    const totalUsers = await User.countDocuments();
    if (totalUsers === 0) {
      const hash = await bcrypt.hash(password, 10);
      const user = new User({ username, password: hash, role: ['admin', 'user', 'branch'].includes(role) ? role : 'admin' });
      await user.save();
      return res.status(201).json({ _id: user._id, username: user.username, role: user.role, createdAt: user.createdAt });
    }
    if (!creatorUsername || !creatorPassword) return res.status(403).json({ error: 'Creator credentials required' });
    const creator = await User.findOne({ username: creatorUsername });
    if (!creator) return res.status(403).json({ error: 'Creator not found or not authorized' });
    const ok = await bcrypt.compare(creatorPassword, creator.password);
    if (!ok || creator.role !== 'admin') return res.status(403).json({ error: 'Creator not authorized' });
    const hash = await bcrypt.hash(password, 10);
    const user = new User({ username, password: hash, role: ['admin', 'user', 'branch'].includes(role) ? role : 'user' });
    await user.save();
    res.status(201).json({ _id: user._id, username: user.username, role: user.role, createdAt: user.createdAt });
  } catch (err) {
    console.error('Failed to create user', err);
    res.status(500).json({ error: 'Failed to create user' });
  }
});

app.put('/api/users/:id', async (req, res) => {
  try {
    const { role, rawMaterialAccess } = req.body || {};
    const update = {};
    if (role && ['admin', 'user', 'branch'].includes(role)) update.role = role;
    if (typeof rawMaterialAccess === 'boolean') update.rawMaterialAccess = rawMaterialAccess;
    const updated = await User.findByIdAndUpdate(req.params.id, update, { new: true });
    if (!updated) return res.status(404).json({ error: 'User not found' });
    res.json({ _id: updated._id, username: updated.username, role: updated.role, rawMaterialAccess: updated.rawMaterialAccess, createdAt: updated.createdAt });
  } catch (err) {
    console.error('Failed to update user', err);
    res.status(500).json({ error: 'Failed to update user' });
  }
});

app.delete('/api/users/:id', async (req, res) => {
  try {
    const id = req.params.id;
    const deleted = await User.findByIdAndDelete(id);
    if (!deleted) return res.status(404).json({ error: 'User not found' });
    res.json({ success: true });
  } catch (err) {
    console.error('Failed to delete user', err);
    res.status(500).json({ error: 'Failed to delete user' });
  }
});

// Authentication endpoint - login with username/password
app.post('/api/auth/login', async (req, res) => {
  try {
    const { username, password } = req.body || {};
    if (!username || !password) return res.status(400).json({ error: 'Missing username or password' });
    const user = await User.findOne({ username });
    if (!user) return res.status(401).json({ error: 'Invalid credentials' });
    const ok = await bcrypt.compare(password, user.password);
    if (!ok) return res.status(401).json({ error: 'Invalid credentials' });
    res.json({ username: user.username, role: user.role, rawMaterialAccess: user.rawMaterialAccess });
  } catch (err) {
    console.error('Login failed', err);
    res.status(500).json({ error: 'Login failed' });
  }
});

// Export stock to Excel
app.get('/api/stock/export', async (req, res) => {
  try {
    if (!excelAvailable) return res.status(500).json({ error: 'Excel export not available (exceljs not installed)' });
    const items = await Stock.find().sort({ createdAt: -1 });

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Stock');
    sheet.columns = [
      { header: 'Model', key: 'model', width: 30 },
      { header: 'Colour', key: 'colour', width: 20 },
      { header: 'Size', key: 'size', width: 15 },
      { header: 'Quantity', key: 'quantity', width: 10 },
      { header: 'Created At', key: 'createdAt', width: 20 }
    ];

    items.forEach(item => {
      sheet.addRow({ model: item.model, colour: item.colour, size: item.size, quantity: item.quantity, createdAt: item.createdAt });
    });

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=stock-report.xlsx');

    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    res.status(500).json({ error: 'Failed to generate Excel' });
  }
});

// Serve frontend (a.html and assets) from project root
app.use(express.static(path.join(__dirname)));
app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'a.html'));
});

app.listen(PORT, () => console.log(`Server running on http://localhost:${PORT}`));
