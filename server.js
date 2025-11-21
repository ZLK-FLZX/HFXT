const express = require('express');
const http = require('http');
const { Server } = require('socket.io');
const sqlite3 = require('sqlite3').verbose();
const XLSX = require('xlsx');

const app = express();
const server = http.createServer(app);
const io = new Server(server, {
  cors: { origin: "*" }
});

// 数据库初始化
const db = new sqlite3.Database('db.sqlite', (err) => {
  if (err) console.error(err.message);
  console.log('Connected to the SQLite database.');
  db.run(`CREATE TABLE IF NOT EXISTS patients (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT UNIQUE,
    deceased BOOLEAN DEFAULT 0
  )`);
  db.run(`CREATE TABLE IF NOT EXISTS followups (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    patient_name TEXT,
    user_name TEXT,
    follow_date TEXT,
    follow_method TEXT,
    follow_content TEXT
  )`);
});

app.use(express.json());

// 前端页面（单文件）
app.get('/', (req, res) => {
  res.send(`
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>肿瘤科实时回访系统</title>
<style>
  body { font-family: Arial, sans-serif; margin: 20px; }
  h1 { color: #333; border-bottom: 2px solid #4CAF50; padding-bottom: 10px; }
  table { width: 100%; border-collapse: collapse; margin-top: 20px; }
  th, td { border: 1px solid #ccc; padding: 8px; }
  th { background: #f2f2f2; }
  .form-group { margin-top: 10px; }
  button { margin-top: 10px; padding: 8px 16px; background: #4CAF50; color: #fff; border: none; cursor: pointer; }
  button:hover { background: #45a049; }
  .new-record { animation: highlight 2s; }
  @keyframes highlight { background: #d4edda; }
  .filter-bar, .search-bar { margin-top: 10px; }
  input, select, textarea { margin-right: 10px; padding: 8px; border-radius: 4px; border: 1px solid #ccc; }
  .deceased-form { margin-top: 15px; padding: 10px; background: #fff3cd; border-radius: 4px; }
</style>
</head>
<body>
<h1>肿瘤科实时回访系统</h1>

<div class="filter-bar">
  <select id="filter_user" onchange="loadFollowups()">
    <option value="">所有人员</option>
  </select>
  <button onclick="exportExcel()">导出 Excel</button>
</div>

<div class="search-bar">
  <input id="search_patient" placeholder="输入病人姓名模糊查询">
  <button onclick="searchByPatient()">查询</button>
  <button onclick="loadFollowups()">重置</button>
</div>

<div>
  <h3>新增回访记录</h3>
  <div class="form-group">
    <input id="patient_name" placeholder="病人姓名">
    <input id="user_name" placeholder="回访人（医生/护士）">
    <input id="follow_method" placeholder="回访方式（门诊/电话/线上）">
  </div>
  <div class="form-group">
    <textarea id="follow_content" placeholder="回访内容" style="width: 50%; height: 80px;"></textarea>
  </div>
  <button onclick="addFollowup()">提交</button>
</div>

<div class="deceased-form">
  <h4>标记病人去世</h4>
  <input id="deceased_name" placeholder="输入去世病人姓名">
  <button onclick="markDeceased()">标记去世</button>
</div>

<table id="followupsTable">
  <thead>
    <tr>
      <<th>回访时间</</th>
      <<th>回访人</</th>
      <<th>病人姓名</</th>
      <<th>回访方式</</th>
      <<th>内容</</th>
    </tr>
  </thead>
  <tbody id="followupsBody"></tbody>
</table>

<script src="/socket.io/socket.io.js"></script>
<script>
const socket = io();
const tableBody = document.getElementById('followupsBody');
const filterUser = document.getElementById('filter_user');

function loadFollowups() {
  const user = filterUser.value;
  fetch(\`/api/followups\${user ? '?user_name=' + encodeURIComponent(user) : ''}\`)
    .then(res => res.json())
    .then(records => {
      tableBody.innerHTML = '';
      records.forEach(addRow);
      const users = [...new Set(records.map(r => r.user_name))];
      filterUser.innerHTML = '<option value="">所有人员</option>';
      users.forEach(u => {
        const opt = document.createElement('option');
        opt.value = u;
        opt.textContent = u;
        filterUser.appendChild(opt);
      });
    });
}

function searchByPatient() {
  const name = document.getElementById('search_patient').value.trim();
  if (!name) { loadFollowups(); return; }
  fetch(\`/api/followups?patient_name_like=\${encodeURIComponent(name)}\`)
    .then(res => res.json())
    .then(records => {
      tableBody.innerHTML = '';
      records.forEach(addRow);
    });
}

function addRow(record) {
  const tr = document.createElement('tr');
  tr.className = 'new-record';
  tr.innerHTML = \`
    <td>\${record.follow_date}</td>
    <td>\${record.user_name}</td>
    <td>\${record.patient_name}</td>
    <td>\${record.follow_method}</td>
    <td>\${record.follow_content}</td>
  \`;
  tableBody.prepend(tr);
}

function addFollowup() {
  const patient_name = document.getElementById('patient_name').value;
  const user_name = document.getElementById('user_name').value;
  const follow_method = document.getElementById('follow_method').value;
  const follow_content = document.getElementById('follow_content').value;
  const follow_date = new Date().toISOString().slice(0, 16);
  fetch('/api/followups', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ patient_name, user_name, follow_date, follow_method, follow_content })
  }).catch(err => alert('添加失败：' + err));
  document.getElementById('patient_name').value = '';
  document.getElementById('user_name').value = '';
  document.getElementById('follow_method').value = '';
  document.getElementById('follow_content').value = '';
}

function markDeceased() {
  const name = document.getElementById('deceased_name').value;
  fetch('/api/deceased', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name })
  });
  document.getElementById('deceased_name').value = '';
}

function exportExcel() {
  const user = filterUser.value;
  const patient = document.getElementById('search_patient').value.trim();
  let url = '/api/export';
  const params = [];
  if (user) params.push('user_name=' + encodeURIComponent(user));
  if (patient) params.push('patient_name_like=' + encodeURIComponent(patient));
  if (params.length) url += '?' + params.join('&');
  window.location.href = url;
}

socket.on('new_followup', () => loadFollowups());
socket.on('patient_deceased', () => loadFollowups());
loadFollowups();
</script>
</body>
</html>
  `);
});

// API - 获取回访记录（支持人员筛选、病人模糊查询）
app.get('/api/followups', (req, res) => {
  const { user_name, patient_name_like } = req.query;
  let sql = `
    SELECT f.* FROM followups f
    LEFT JOIN patients p ON p.name = f.patient_name
    WHERE p.deceased IS NULL OR p.deceased = 0
  `;
  const params = [];
  if (user_name) { sql += ' AND f.user_name = ?'; params.push(user_name); }
  if (patient_name_like) { sql += ' AND f.patient_name LIKE ?'; params.push('%' + patient_name_like + '%'); }
  sql += ' ORDER BY f.follow_date DESC';
  db.all(sql, params, (err, rows) => res.json(rows));
});

// API - 添加回访记录
app.post('/api/followups', (req, res) => {
  const { patient_name, user_name, follow_date, follow_method, follow_content } = req.body;
  db.get('SELECT deceased FROM patients WHERE name = ?', [patient_name], (err, row) => {
    if (row && row.deceased) return res.status(403).json({ error: '该病人已去世，无法添加回访记录' });
    db.run(
      'INSERT INTO followups (patient_name, user_name, follow_date, follow_method, follow_content) VALUES (?, ?, ?, ?, ?)',
      [patient_name, user_name, follow_date, follow_method, follow_content],
      function (err) {
        if (err) return res.status(500).json({ error: err.message });
        io.emit('new_followup');
        res.json({ id: this.lastID });
      }
    );
  });
});

// API - 标记病人去世
app.post('/api/deceased', (req, res) => {
  const { name } = req.body;
  db.run('INSERT OR REPLACE INTO patients (name, deceased) VALUES (?, 1)', [name], (err) => {
    if (err) return res.status(500).json({ error: err.message });
    io.emit('patient_deceased');
    res.json({ message: '病人已标记为去世' });
  });
});

// API - 导出 Excel（支持当前筛选条件）
app.get('/api/export', (req, res) => {
  const { user_name, patient_name_like } = req.query;
  let sql = `
    SELECT f.* FROM followups f
    LEFT JOIN patients p ON p.name = f.patient_name
    WHERE p.deceased IS NULL OR p.deceased = 0
  `;
  const params = [];
  if (user_name) { sql += ' AND f.user_name = ?'; params.push(user_name); }
  if (patient_name_like) { sql += ' AND f.patient_name LIKE ?'; params.push('%' + patient_name_like + '%'); }
  sql += ' ORDER BY f.follow_date DESC';

  db.all(sql, params, (err, rows) => {
    if (err) return res.status(500).json({ error: err.message });
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, "回访记录");
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="followups_${new Date().toISOString().slice(0,10)}.xlsx"`);
    const excelBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'buffer' });
    res.send(excelBuffer);
  });
});

// WebSocket 实时同步
io.on('connection', (socket) => {
  console.log('A client connected');
  socket.on('disconnect', () => {
    console.log('Client disconnected');
  });
});

const PORT = process.env.PORT || 3000;
server.listen(PORT, () => {
  console.log(`Server running on http://localhost:${PORT}`);
});