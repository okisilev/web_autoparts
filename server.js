const express = require('express');
const sqlite3 = require('sqlite3').verbose();
const multer = require('multer');
const XLSX = require('xlsx');
const nodemailer = require('nodemailer');
const path = require('path');
const fs = require('fs');
const cors = require('cors');
require('dotenv').config();

const app = express();
const PORT = 3000;

// Middleware
app.use(cors());
app.use(express.json());
app.use(express.static('public'));
app.use('/uploads', express.static('uploads'));

// Создаём папки если не существуют
if (!fs.existsSync('./db')) fs.mkdirSync('./db');
if (!fs.existsSync('./uploads')) fs.mkdirSync('./uploads');

// Настройка хранилища для Excel файлов
const storage = multer.diskStorage({
    destination: (req, file, cb) => cb(null, 'uploads/'),
    filename: (req, file, cb) => cb(null, Date.now() + '-' + file.originalname)
});
const upload = multer({ storage });

// Инициализация БД
const db = new sqlite3.Database('./db/database.sqlite', (err) => {
    if (err) {
        console.error('Ошибка подключения к БД:', err.message);
    } else {
        console.log('✅ Подключено к базе данных SQLite.');
        initializeDatabase();
    }
});

// Создание таблиц
function initializeDatabase() {
    db.run(`CREATE TABLE IF NOT EXISTS categories (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT UNIQUE
    )`);

    db.run(`CREATE TABLE IF NOT EXISTS products (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT,
        sku TEXT,
        price REAL,
        stock INTEGER,
        description TEXT,
        category_id INTEGER,
        FOREIGN KEY (category_id) REFERENCES categories(id)
    )`);

    db.run(`CREATE TABLE IF NOT EXISTS orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        customer_name TEXT,
        phone TEXT,
        email TEXT,
        address TEXT,
        items TEXT,
        total REAL,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`, (err) => {
        if (err) console.error('Ошибка создания таблиц:', err.message);
        else console.log('✅ Таблицы базы данных готовы.');
    });
}

// ==================== API ДЛЯ ПОКУПАТЕЛЕЙ ====================

// Получить все категории
app.get('/api/categories', (req, res) => {
    db.all("SELECT * FROM categories ORDER BY name", (err, rows) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(rows);
    });
});

// Получить товары с фильтрацией и пагинацией
app.get('/api/products', (req, res) => {
    const { 
        q = '', 
        category = '', 
        minPrice = '', 
        maxPrice = '', 
        inStock = '', 
        page = 1, 
        limit = 12 
    } = req.query;
    
    const offset = (page - 1) * limit;
    
    let query = "SELECT * FROM products WHERE 1=1";
    let params = [];
    
    if (q) {
        query += " AND (name LIKE ? OR sku LIKE ?)";
        params.push(`%${q}%`, `%${q}%`);
    }
    
    if (category) {
        query += " AND category_id = ?";
        params.push(category);
    }
    
    if (minPrice) {
        query += " AND price >= ?";
        params.push(parseFloat(minPrice));
    }
    
    if (maxPrice) {
        query += " AND price <= ?";
        params.push(parseFloat(maxPrice));
    }
    
    if (inStock === 'true') {
        query += " AND stock > 0";
    }
    
    const countQuery = query.replace("SELECT *", "SELECT COUNT(*) as count");
    
    db.get(countQuery, params, (err, countResult) => {
        if (err) return res.status(500).json({ error: err.message });
        
        const total = countResult.count;
        const totalPages = Math.ceil(total / limit);
        
        query += " ORDER BY name LIMIT ? OFFSET ?";
        params.push(parseInt(limit), parseInt(offset));
        
        db.all(query, params, (err, rows) => {
            if (err) return res.status(500).json({ error: err.message });
            res.json({
                products: rows,
                pagination: {
                    page: parseInt(page),
                    limit: parseInt(limit),
                    total,
                    totalPages
                }
            });
        });
    });
});

// Создать заказ
app.post('/api/orders', async (req, res) => {
    const { name, phone, email, address, items, total } = req.body;
    
    if (!name || !phone) {
        return res.status(400).json({ error: 'Имя и телефон обязательны' });
    }
    
    const stmt = db.prepare(`INSERT INTO orders 
        (customer_name, phone, email, address, items, total) 
        VALUES (?, ?, ?, ?, ?, ?)`);
    
    stmt.run(name, phone, email, address, JSON.stringify(items), total, function(err) {
        if (err) {
            stmt.finalize();
            return res.status(500).json({ error: err.message });
        }
        stmt.finalize();
        
        const orderId = this.lastID;
        sendOrderEmail({ orderId, name, phone, email, address, items, total });
        
        res.json({ 
            success: true, 
            message: 'Заказ успешно оформлен!',
            orderId
        });
    });
});

// ==================== API ДЛЯ АДМИНА ====================

// Добавить категорию
app.post('/api/admin/category', (req, res) => {
    const { name } = req.body;
    if (!name) return res.status(400).json({ success: false, message: 'Название категории обязательно' });
    
    db.run("INSERT INTO categories (name) VALUES (?)", [name], function(err) {
        if (err) {
            return res.status(400).json({ 
                success: false, 
                message: 'Категория с таким названием уже существует' 
            });
        }
        res.json({ 
            success: true, 
            message: 'Категория добавлена', 
            id: this.lastID 
        });
    });
});

// Получить все заказы
app.get('/api/admin/orders', (req, res) => {
    db.all("SELECT * FROM orders ORDER BY created_at DESC", (err, rows) => {
        if (err) return res.status(500).json({ error: err.message });
        res.json(rows);
    });
});

// Импорт товаров из Excel
app.post('/api/admin/import', upload.single('file'), async (req, res) => {
    if (!req.file) return res.status(400).json({ success: false, message: 'Файл не загружен' });

    try {
        const workbook = XLSX.readFile(req.file.path);
        const sheetName = workbook.SheetNames[0];
        const data = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);

        if (data.length === 0) {
            fs.unlinkSync(req.file.path);
            return res.status(400).json({ success: false, message: 'Файл пуст' });
        }

        let imported = 0;
        let errors = 0;

        // Очищаем таблицу товаров (опционально)
        // db.run("DELETE FROM products");

        for (const row of data) {
            try {
                let categoryId = null;
                
                // Если есть категория, ищем или создаем её
                if (row.Category || row.category) {
                    const categoryName = row.Category || row.category;
                    
                    // Пробуем найти существующую категорию
                    const category = await new Promise((resolve, reject) => {
                        db.get("SELECT id FROM categories WHERE name = ?", [categoryName], (err, row) => {
                            if (err) reject(err);
                            else resolve(row);
                        });
                    });
                    
                    if (category) {
                        categoryId = category.id;
                    } else {
                        // Создаем новую категорию
                        const result = await new Promise((resolve, reject) => {
                            db.run("INSERT INTO categories (name) VALUES (?)", [categoryName], function(err) {
                                if (err) reject(err);
                                else resolve({ id: this.lastID });
                            });
                        });
                        categoryId = result.id;
                    }
                }
                
                // Вставляем товар с category_id
                await new Promise((resolve, reject) => {
                    db.run(
                        `INSERT INTO products (name, sku, price, stock, description, category_id) 
                         VALUES (?, ?, ?, ?, ?, ?)`,
                        [
                            row.Name || row.name || 'Без названия',
                            row.SKU || row.sku || 'N/A',
                            parseFloat(row.Price || row.price || 0),
                            parseInt(row.Stock || row.stock || 0),
                            row.Description || row.description || '',
                            categoryId
                        ],
                        function(err) {
                            if (err) reject(err);
                            else resolve();
                        }
                    );
                });
                
                imported++;
            } catch (e) {
                errors++;
                console.error('Ошибка импорта строки:', e.message);
            }
        }

        fs.unlinkSync(req.file.path);

        res.json({ 
            success: true, 
            message: `✅ Импортировано: ${imported}, Ошибок: ${errors}` 
        });
    } catch (error) {
        console.error('Ошибка импорта:', error);
        res.status(500).json({ success: false, message: error.message });
    }
});

// ==================== ОТПРАВКА EMAIL ====================

async function sendOrderEmail(order) {
    if (!process.env.EMAIL_USER || !process.env.EMAIL_PASS) {
        console.log('⚠️ Email не настроен. Заказ сохранён в БД.');
        console.log('📦 Заказ #' + order.orderId, order);
        return;
    }

    const transporter = nodemailer.createTransport({
        service: 'gmail',
        auth: {
            user: process.env.EMAIL_USER,
            pass: process.env.EMAIL_PASS
        }
    });

    const itemsHtml = order.items.map(i => 
        `<li>${i.name} (${i.sku}) — ${i.qty} шт. × ${i.price} ₽ = <b>${i.qty * i.price} ₽</b></li>`
    ).join('');

    const mailOptions = {
        from: process.env.EMAIL_USER,
        to: process.env.ADMIN_EMAIL || process.env.EMAIL_USER,
        subject: `🛒 Новый заказ #${order.orderId} от ${order.name}`,
        html: `
            <div style="font-family: Arial, sans-serif; max-width: 600px;">
                <h2 style="color: #2c3e50;">🛒 Новый заказ #${order.orderId}</h2>
                <hr>
                <p><strong>👤 Клиент:</strong> ${order.name}</p>
                <p><strong>📞 Телефон:</strong> ${order.phone}</p>
                <p><strong>📧 Email:</strong> ${order.email}</p>
                <p><strong>📍 Адрес:</strong> ${order.address}</p>
                <hr>
                <h3>📦 Товары:</h3>
                <ul>${itemsHtml}</ul>
                <hr>
                <h3 style="color: #27ae60;">💰 Итого: ${order.total} ₽</h3>
                <p style="color: #7f8c8d; font-size: 12px;">
                    Время заказа: ${new Date().toLocaleString('ru-RU')}
                </p>
            </div>
        `
    };

    try {
        await transporter.sendMail(mailOptions);
        console.log('✅ Письмо отправлено администратору');
    } catch (error) {
        console.error('❌ Ошибка отправки почты:', error.message);
    }
}

// ==================== ЗАПУСК СЕРВЕРА ====================

app.listen(PORT, () => {
    console.log('========================================');
    console.log(`✅ Сервер запущен: http://localhost:${PORT}`);
    console.log(`🛒 Магазин: http://localhost:${PORT}`);
    console.log(`🔧 Админка: http://localhost:${PORT}/admin.html`);
    console.log('========================================');
});

// Обработка закрытия процесса
process.on('SIGINT', () => {
    db.close();
    console.log('\n✅ База данных закрыта. Сервер остановлен.');
    process.exit(0);
});