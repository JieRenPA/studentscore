const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;

// 中间件
app.use(express.json());
app.use(express.static('public'));  // 静态文件目录

// 数据文件路径
const DATA_FILE = path.join(__dirname, 'data.json');

// 初始化数据文件
if (!fs.existsSync(DATA_FILE)) {
    fs.writeFileSync(DATA_FILE, JSON.stringify({ students: [], queriedIds: [] }, null, 2));
}

// 读取数据
function readData() {
    const raw = fs.readFileSync(DATA_FILE);
    return JSON.parse(raw);
}

// 写入数据
function writeData(data) {
    fs.writeFileSync(DATA_FILE, JSON.stringify(data, null, 2));
}

// ---------- API 路由 ----------

// 1. 上传 Excel（管理员）
const upload = multer({ dest: 'uploads/' });
app.post('/api/upload', upload.single('excel'), (req, res) => {
    if (!req.file) {
        return res.status(400).json({ success: false, message: '未上传文件' });
    }
    const workbook = XLSX.readFile(req.file.path);
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet);

    const students = [];
    for (const row of rows) {
        let studentId = row['学号'] || row['studentId'] || '';
        let name = row['姓名'] || row['name'] || '';
        let score = row['成绩'] || row['score'] || '';
        let rank = row['班级排名'] || row['rank'] || '';

        if (!studentId || !name || score === '' || rank === '') continue;
        const numScore = parseFloat(score);
        const numRank = parseInt(rank, 10);
        if (isNaN(numScore) || isNaN(numRank)) continue;

        students.push({
            studentId: String(studentId).trim(),
            name: String(name).trim(),
            score: numScore,
            rank: numRank
        });
    }

    if (students.length === 0) {
        return res.status(400).json({ success: false, message: 'Excel 无有效数据（需包含：学号,姓名,成绩,班级排名）' });
    }

    // 覆盖原有成绩 & 重置所有查询记录
    const newData = { students, queriedIds: [] };
    writeData(newData);

    // 删除临时文件
    fs.unlinkSync(req.file.path);
    res.json({ success: true, count: students.length });
});

// 2. 查询成绩（学生端）
app.post('/api/query', (req, res) => {
    const { studentId } = req.body;
    if (!studentId) {
        return res.status(400).json({ success: false, message: '学号不能为空' });
    }

    const data = readData();
    const student = data.students.find(s => s.studentId === studentId);
    if (!student) {
        return res.json({ success: false, message: '学号不存在，请核对后重试' });
    }

    if (data.queriedIds.includes(studentId)) {
        return res.json({ success: false, message: '您已查询成绩！' });
    }

    // 记录本次查询
    data.queriedIds.push(studentId);
    writeData(data);

    res.json({
        success: true,
        name: student.name,
        score: student.score,
        rank: student.rank
    });
});

// 3. 获取当前数据统计（管理员后台用）
app.get('/api/stats', (req, res) => {
    const data = readData();
    res.json({
        totalStudents: data.students.length,
        queriedCount: data.queriedIds.length,
        students: data.students.slice(0, 10)  // 只返回前10条用于展示
    });
});

// 4. 清空所有数据（管理员）
app.post('/api/clear', (req, res) => {
    writeData({ students: [], queriedIds: [] });
    res.json({ success: true });
});

// 启动服务器
app.listen(PORT, () => {
    console.log(`✅ 服务器运行在 http://localhost:${PORT}`);
});