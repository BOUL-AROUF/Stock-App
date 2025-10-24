// ==========================
// IMPORTS & INITIAL SETUP
// ==========================
const express = require('express');
const session = require('express-session');
const bcrypt = require('bcrypt');
const mysql = require('mysql2');
const cors = require('cors');
const path = require('path');
const multer = require('multer');
const excel = require('exceljs');
const moment = require('moment');

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

// ==========================
// DATABASE POOL
// ==========================
const pool = mysql.createPool({
    host: "localhost",
    user: "oth",
    password: "AbBa@2002####",
    database: "Biozagora_Stock",
    port: 3306,
    waitForConnections: true,
    connectionLimit: 10,
    queueLimit: 0,
    connectTimeout: 60000,
    acquireTimeout: 60000,
    timeout: 120000,
    enableKeepAlive: true,
    keepAliveInitialDelay: 30000,
    multipleStatements: false,
    maxPreparedStatements: 100,
    charset: 'utf8mb4',
    flags: ['-FOUND_ROWS', '+IGNORE_SPACE']
});

// Pool event handlers
pool.on('error', (err) => {
    console.error('Unexpected database error on idle client:', err);
    process.exit(-1);
});
pool.on('acquire', (connection) => {
    console.log('Connection %d acquired', connection.threadId);
});
pool.on('release', (connection) => {
    console.log('Connection %d released', connection.threadId);
});

// ==========================
// MIDDLEWARE
// ==========================
app.use(cors({
    origin: ('http://localhost:3000','http://192.168.0.244:3000'),
    methods: ['GET', 'POST', 'PUT', 'DELETE'],
}));
app.use(session({
    secret: 'your-secret-key',
    resave: false,
    saveUninitialized: true,
    cookie: { secure: false }
}));
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static(path.join(__dirname, 'src')));

// ==========================
// AUTHENTICATION ROUTES
// ==========================
app.post('/login', (req, res) => {
    const { username, password } = req.body;
    if (!username || !password) {
        return res.status(400).json({ error: 'Username and password are required' });
    }
    const query = 'SELECT username, role, store FROM stock_login WHERE username = ? AND password = ?';
    pool.query(query, [username, password], (err, results) => {
        if (err) {
            console.error('Database error:', err);
            return res.status(500).json({ error: 'Database error' });
        }
        if (results.length === 0) {
            return res.status(401).json({ error: 'Invalid username or password' });
        }
        const user = results[0];
        res.json({
            message: 'Login successful!',
            role: user.role,
            store: user.store
        });
    });
});
app.post('/logout', (req, res) => {
    req.session.destroy((err) => {
        if (err) return res.status(500).json({ error: 'Failed to logout' });
        res.json({ message: 'Logged out successfully!' });
    });
});

// ==========================
// PRODUCTS ROUTES
// ==========================
app.get('/api/products', async (req, res) => {
    try {
        const [rows] = await pool.promise().query(`
            SELECT 
                p.ID_ARTICLE, p.Code, p.Designation, 
                c.nom AS Famille, 
                f.supplier_name AS Fornisseur,
                p.Prix_Achat, p.Prix_Vente, p.Stock, 
                p.date_expiration AS Date_Expiration,
                p.categorie_id, p.fournisseur_id,
                p.created_at, p.updated_at
            FROM Products p
            LEFT JOIN categories c ON p.categorie_id = c.id
            LEFT JOIN fornisseurs f ON p.fournisseur_id = f.id
        `);
        res.json(rows);
    } catch (err) {
        console.error(err);
        res.status(500).json({ error: 'Erreur serveur' });
    }
});
app.get('/api/products/stats', async (req, res) => {
    try {
        const [categoryStats] = await pool.promise().query(
            'SELECT Famille as category, COUNT(*) as count FROM Products GROUP BY Famille'
        );
        const [stockStats] = await pool.promise().query(
            'SELECT CASE WHEN Stock > 0 THEN "En Stock" ELSE "Rupture" END as status, COUNT(*) as count FROM Products GROUP BY status'
        );
        const [priceStats] = await pool.promise().query(
            'SELECT CASE WHEN Prix_Vente < 20 THEN "0-20 MAD" WHEN Prix_Vente BETWEEN 20 AND 50 THEN "20-50 MAD" WHEN Prix_Vente BETWEEN 50 AND 100 THEN "50-100 MAD" ELSE "100+ MAD" END as `range`, COUNT(*) as count FROM Products GROUP BY `range`'
        );
        res.json({
            categories: categoryStats,
            stockStatus: stockStats,
            priceRanges: priceStats
        });
    } catch (err) {
        console.error(err);
        res.status(500).json({ error: 'Erreur lors de la récupération des statistiques' });
    }
});
app.get('/api/products/export', async (req, res) => {
    try {
        const [rows] = await pool.promise().query(`
            SELECT 
                p.Code, p.Designation AS Article, 
                c.nom AS Famille, 
                f.supplier_name AS Fornisseur,
                p.Prix_Vente AS PRIX_V, 
                p.Stock, 
                p.date_expiration AS Date_Expiration
            FROM Products p
            LEFT JOIN categories c ON p.categorie_id = c.id
            LEFT JOIN fornisseurs f ON p.fournisseur_id = f.id
        `);
        const workbook = new excel.Workbook();
        const worksheet = workbook.addWorksheet('Produits');
        worksheet.columns = [
            { header: 'Code', key: 'Code', width: 15 },
            { header: 'Article', key: 'Article', width: 30 },
            { header: 'Famille', key: 'Famille', width: 20 },
            { header: 'Fournisseur', key: 'Fournisseur', width: 20 },
            { header: 'Prix (MAD)', key: 'PRIX_V', width: 12 },
            { header: 'Stock', key: 'Stock', width: 10 },
            { header: 'Expiration', key: 'Date_Expiration', width: 15 },
            { header: 'Statut', key: 'Statut', width: 12 }
        ];
        rows.forEach(product => {
            const statut = product.Stock > 0 ? 'En stock' : 'Rupture';
            worksheet.addRow({
                ...product,
                Statut: statut
            });
        });
        res.setHeader(
            'Content-Type',
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        );
        res.setHeader(
            'Content-Disposition',
            'attachment; filename=produits.xlsx'
        );
        await workbook.xlsx.write(res);
        res.end();
    } catch (err) {
        console.error(err);
        res.status(500).json({ error: 'Erreur lors de l\'exportation' });
    }
});
app.post('/api/products', async (req, res) => {
    const { id_article, code, designation, categorie_id, fournisseur_id, prix_achat, prix_vente, stock, date_expiration } = req.body;
    try {
        const [result] = await pool.promise().query(
            `INSERT INTO Products 
            (ID_ARTICLE, Code, Designation, categorie_id, fournisseur_id, Prix_Achat, Prix_Vente, Stock, date_expiration) 
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
            [id_article, code, designation, categorie_id, fournisseur_id, prix_achat, prix_vente, stock, date_expiration || null]
        );
        res.status(201).json({ id: result.insertId });
    } catch (err) {
        console.error(err);
        res.status(500).json({ error: 'Erreur lors de l\'ajout du produit' });
    }
});
app.put('/api/products/:id', async (req, res) => {
    const { id } = req.params;
    const { code, designation, categorie_id, fournisseur_id, prix_achat, prix_vente, stock, date_expiration } = req.body;
    try {
        await pool.promise().query(
            `UPDATE Products 
            SET Code = ?, Designation = ?, categorie_id = ?, fournisseur_id = ?, Prix_Achat = ?, Prix_Vente = ?, Stock = ?, date_expiration = ?, updated_at = CURRENT_TIMESTAMP
            WHERE ID_ARTICLE = ?`,
            [code, designation, categorie_id, fournisseur_id, prix_achat, prix_vente, stock, date_expiration || null, id]
        );
        res.json({ success: true });
    } catch (err) {
        console.error(err);
        res.status(500).json({ error: 'Erreur lors de la mise à jour du produit' });
    }
});
app.delete('/api/products', async (req, res) => {
    const { ids } = req.body;
    if (!ids || !Array.isArray(ids) || ids.length === 0) {
        return res.status(400).json({ error: 'IDs invalides' });
    }
    try {
        await pool.promise().query('DELETE FROM Products WHERE ID_ARTICLE IN (?)', [ids]);
        res.json({ success: true });
    } catch (err) {
        console.error(err);
        res.status(500).json({ error: 'Erreur lors de la suppression des produits' });
    }
});
app.put('/api/products/:id/restock', async (req, res) => {
    const { id } = req.params;
    const { amount } = req.body;
    if (!amount || isNaN(amount) || amount <= 0) {
        return res.status(400).json({ error: 'Quantité de réapprovisionnement invalide' });
    }
    try {
        await pool.promise().query(
            'UPDATE Products SET Stock = Stock + ?, updated_at = CURRENT_TIMESTAMP WHERE ID_ARTICLE = ?',
            [parseInt(amount), id]
        );
        res.json({ success: true });
    } catch (err) {
        console.error(err);
        res.status(500).json({ error: 'Erreur lors du réapprovisionnement du produit' });
    }
});
app.get('/api/articles/last-id', async (req, res) => {
    try {
        const [rows] = await pool.promise().query('SELECT MAX(ID_ARTICLE) AS lastID FROM Products');
        const lastID = rows[0].lastID || 0;
        res.json({ lastID });
    } catch (err) {
        console.error('Error fetching last ID:', err);
        res.status(500).json({ error: 'Failed to fetch last ID' });
    }
});
app.post('/api/get-product-ids', async (req, res) => {
    const { products } = req.body;
    if (!products || !Array.isArray(products)) {
        return res.status(400).json({ success: false, message: 'Invalid products array' });
    }
    try {
        const query = 'SELECT ID_ARTICLE, Designation FROM Products WHERE Designation IN (?)';
        const [rows] = await pool.promise().query(query, [products]);
        res.json({ success: true, products: rows });
    } catch (err) {
        console.error('Error fetching product IDs:', err);
        res.status(500).json({ success: false, message: 'Database error', error: err.message });
    }
});
app.get('/get-products', async (req, res) => {
    try {
        const page = parseInt(req.query.page) || 1;
        const itemsPerPage = 10;
        const search = req.query.search ? req.query.search.trim() : '';
        const status = req.query.status || 'all';

        let whereClauses = [];
        let params = [];

        if (search) {
            whereClauses.push('Designation LIKE ?');
            params.push(`%${search}%`);
        }
        if (status === 'En stock') {
            whereClauses.push('Stock > 0');
        } else if (status === 'Rupture') {
            whereClauses.push('Stock <= 0');
        }

        const whereSQL = whereClauses.length ? 'WHERE ' + whereClauses.join(' AND ') : '';

        // Get total count
        const [countRows] = await pool.promise().query(
            `SELECT COUNT(*) as totalItems FROM Products ${whereSQL}`,
            params
        );
        const totalItems = countRows[0].totalItems;
        const totalPages = Math.ceil(totalItems / itemsPerPage);

        // Get paginated products
        const offset = (page - 1) * itemsPerPage;
        const [products] = await pool.promise().query(
            `SELECT Code, Designation AS Article, Stock FROM Products ${whereSQL} ORDER BY Designation ASC LIMIT ? OFFSET ?`,
            [...params, itemsPerPage, offset]
        );

        res.json({
            success: true,
            products,
            pagination: {
                totalItems,
                totalPages,
                currentPage: page
            }
        });
    } catch (err) {
        console.error('Error fetching products:', err);
        res.status(500).json({ success: false, message: 'Erreur serveur' });
    }
});
app.get('/get-product/:code', async (req, res) => {
    try {
        const code = req.params.code;
        const [rows] = await pool.promise().query(
            'SELECT Code, Designation AS Article, Stock FROM Products WHERE Code = ?',
            [code]
        );
        if (rows.length === 0) {
            return res.status(404).json({ success: false, message: 'Produit non trouvé' });
        }
        res.json({ success: true, product: rows[0] });
    } catch (err) {
        console.error('Error fetching product:', err);
        res.status(500).json({ success: false, message: 'Erreur serveur' });
    }
});

// ==========================
// CATEGORIES ROUTES
// ==========================
app.get('/api/categories', async (req, res) => {
    try {
        const [categories] = await pool.promise().query(
            'SELECT id, nom FROM categories ORDER BY nom ASC'
        );
        res.json(categories);
    } catch (err) {
        console.error('Error fetching categories:', err);
        res.status(500).json({ error: 'Failed to fetch categories' });
    }
});
app.post('/api/categories', async (req, res) => {
    const { nom } = req.body;
    if (!nom) {
        return res.status(400).json({ error: 'Category name is required' });
    }
    try {
        const [result] = await pool.promise().query(
            'INSERT INTO categories (nom) VALUES (?)',
            [nom]
        );
        res.status(201).json({ id: result.insertId, nom });
    } catch (err) {
        if (err.code === 'ER_DUP_ENTRY') {
            return res.status(400).json({ error: 'Category already exists' });
        }
        console.error('Error adding category:', err);
        res.status(500).json({ error: 'Failed to add category' });
    }
});
app.put('/api/categories/:id', async (req, res) => {
    const { id } = req.params;
    const { nom } = req.body;
    if (!nom) {
        return res.status(400).json({ error: 'Category name is required' });
    }
    try {
        const [result] = await pool.promise().query(
            'UPDATE categories SET nom = ? WHERE id = ?',
            [nom, id]
        );
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Category not found' });
        }
        res.json({ success: true });
    } catch (err) {
        if (err.code === 'ER_DUP_ENTRY') {
            return res.status(400).json({ error: 'Category already exists' });
        }
        console.error('Error updating category:', err);
        res.status(500).json({ error: 'Failed to update category' });
    }
});
app.delete('/api/categories/:id', async (req, res) => {
    const { id } = req.params;
    try {
        const [result] = await pool.promise().query(
            'DELETE FROM categories WHERE id = ?',
            [id]
        );
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Category not found' });
        }
        res.json({ success: true });
    } catch (err) {
        console.error('Error deleting category:', err);
        res.status(500).json({ error: 'Failed to delete category' });
    }
});

// ==========================
// SUPPLIERS (FORNISSEURS) ROUTES
// ==========================
app.get('/api/suppliers', async (req, res) => {
    try {
        const [suppliers] = await pool.promise().query(
            'SELECT id, supplier_name AS nom FROM fornisseurs ORDER BY supplier_name ASC'
        );
        res.json(suppliers);
    } catch (err) {
        console.error('Error fetching suppliers:', err);
        res.status(500).json({ error: 'Failed to fetch suppliers' });
    }
});
app.get('/api/fornisseurs', async (req, res) => {
    try {
        const [suppliers] = await pool.promise().query(
            'SELECT id, supplier_name AS supplier_name, ice_number, city FROM fornisseurs ORDER BY supplier_name ASC'
        );
        res.json({ success: true, suppliers });
    } catch (err) {
        console.error('Error fetching suppliers:', err);
        res.status(500).json({ success: false, message: 'Failed to fetch suppliers' });
    }
});
app.get('/api/fornisseurs/:id', async (req, res) => {
    const { id } = req.params;
    try {
        const [rows] = await pool.promise().query(
            'SELECT id, supplier_name, ice_number, city FROM fornisseurs WHERE id = ?',
            [id]
        );
        if (rows.length === 0) {
            return res.status(404).json({ success: false, message: 'Fournisseur non trouvé' });
        }
        res.json({ success: true, supplier: rows[0] });
    } catch (err) {
        console.error('Error fetching supplier:', err);
        res.status(500).json({ success: false, message: 'Erreur serveur' });
    }
});
app.post('/api/fornisseurs', async (req, res) => {
    const { supplier_name, ice_number, city } = req.body;
    if (!supplier_name) {
        return res.status(400).json({ success: false, message: 'Le nom du fournisseur est obligatoire' });
    }
    try {
        const [result] = await pool.promise().query(
            'INSERT INTO fornisseurs (supplier_name, ice_number, city) VALUES (?, ?, ?)',
            [supplier_name, ice_number || null, city || null]
        );
        res.json({ success: true, id: result.insertId });
    } catch (err) {
        console.error('Error adding supplier:', err);
        res.status(500).json({ success: false, message: 'Erreur lors de l\'ajout du fournisseur' });
    }
});
app.put('/api/fornisseurs/:id', async (req, res) => {
    const { id } = req.params;
    const { supplier_name, ice_number, city } = req.body;
    if (!supplier_name) {
        return res.status(400).json({ success: false, message: 'Le nom du fournisseur est obligatoire' });
    }
    try {
        const [result] = await pool.promise().query(
            'UPDATE fornisseurs SET supplier_name = ?, ice_number = ?, city = ? WHERE id = ?',
            [supplier_name, ice_number || null, city || null, id]
        );
        if (result.affectedRows === 0) {
            return res.status(404).json({ success: false, message: 'Fournisseur non trouvé' });
        }
        res.json({ success: true });
    } catch (err) {
        console.error('Error updating supplier:', err);
        res.status(500).json({ success: false, message: 'Erreur lors de la mise à jour du fournisseur' });
    }
});
app.delete('/api/fornisseurs/:id', async (req, res) => {
    const { id } = req.params;
    try {
        const [result] = await pool.promise().query(
            'DELETE FROM fornisseurs WHERE id = ?',
            [id]
        );
        if (result.affectedRows === 0) {
            return res.status(404).json({ success: false, message: 'Fournisseur non trouvé' });
        }
        res.json({ success: true });
    } catch (err) {
        console.error('Error deleting supplier:', err);
        res.status(500).json({ success: false, message: 'Erreur lors de la suppression du fournisseur' });
    }
});

// ==========================
// PRODUCT MOVEMENTS ROUTES
// ==========================

// --- Place summary and bestsellers BEFORE :id route ---
app.get('/api/movements/summary', async (req, res) => {
    try {
        const { start, end, search } = req.query;
        let query = `
            SELECT 
                m.id_article, 
                p.Designation AS product_name,
                SUM(CASE WHEN m.movement_type = 'CMD' THEN m.quantity ELSE 0 END) AS total_cmd,
                GROUP_CONCAT(DISTINCT CASE WHEN m.movement_type = 'CMD' THEN m.reason END SEPARATOR '; ') AS cmd_reasons,
                SUM(CASE WHEN m.movement_type = 'IN' THEN m.quantity ELSE 0 END) AS total_in,
                GROUP_CONCAT(DISTINCT CASE WHEN m.movement_type = 'IN' THEN m.reason END SEPARATOR '; ') AS in_reasons,
                SUM(CASE WHEN m.movement_type = 'OUT' THEN m.quantity ELSE 0 END) AS total_out,
                GROUP_CONCAT(DISTINCT CASE WHEN m.movement_type = 'OUT' THEN m.reason END SEPARATOR '; ') AS out_reasons
            FROM product_movements m
            LEFT JOIN Products p ON m.id_article = p.ID_ARTICLE
            WHERE 1=1
        `;
        const params = [];
        if (start && end) {
            query += ' AND m.Date BETWEEN ? AND ?';
            params.push(start, end);
        }
        if (search) {
            query += ' AND p.Designation LIKE ?';
            params.push(`%${search}%`);
        }
        query += `
            GROUP BY m.id_article, p.Designation
            ORDER BY p.Designation ASC
        `;
        const [rows] = await pool.promise().query(query, params);
        res.json(rows);
    } catch (err) {
        console.error('Error fetching movement summary:', err);
        res.status(500).json({ error: 'Erreur lors de la récupération du résumé des mouvements' });
    }
});
app.get('/api/movements/bestsellers', async (req, res) => {
    try {
        const { start, end, search } = req.query;
        let query = `
            SELECT 
                m.id_article, 
                p.Designation AS product_name,
                SUM(m.quantity) AS total_out
            FROM product_movements m
            LEFT JOIN Products p ON m.id_article = p.ID_ARTICLE
            WHERE m.movement_type = 'OUT'
        `;
        const params = [];
        if (start && end) {
            query += ' AND m.Date BETWEEN ? AND ?';
            params.push(start, end);
        }
        if (search) {
            query += ' AND p.Designation LIKE ?';
            params.push(`%${search}%`);
        }
        query += `
            GROUP BY m.id_article, p.Designation
            ORDER BY total_out DESC
        `;
        const [rows] = await pool.promise().query(query, params);
        res.json(rows);
    } catch (err) {
        console.error('Error fetching bestsellers:', err);
        res.status(500).json({ error: 'Erreur lors de la récupération des produits les plus vendus' });
    }
});
app.get('/api/movements', async (req, res) => {
    try {
        const { start, end, store } = req.query;
        let query = `
            SELECT 
                id, id_article, movement_type, quantity, store, destination, reason, Date, created_at
            FROM product_movements
            WHERE 1=1
        `;
        const params = [];
        if (start && end) {
            query += ' AND Date BETWEEN ? AND ?';
            params.push(start, end);
        }
        if (store && store !== 'all') {
            query += ' AND store = ?';
            params.push(store);
        }
        query += ' ORDER BY Date DESC, created_at DESC';
        const [rows] = await pool.promise().query(query, params);
        res.json(rows);
    } catch (err) {
        console.error('Error fetching movements:', err);
        res.status(500).json({ error: 'Erreur lors de la récupération des mouvements' });
    }
});
app.get('/api/movements/stats', async (req, res) => {
    try {
        const [counts] = await pool.promise().query(`
            SELECT 
                movement_type, 
                COUNT(*) as count, 
                SUM(quantity) as total_quantity
            FROM product_movements
            GROUP BY movement_type
        `);
        res.json({ success: true, stats: counts });
    } catch (err) {
        console.error('Error fetching movement stats:', err);
        res.status(500).json({ error: 'Erreur lors de la récupération des statistiques de mouvements' });
    }
});
app.post('/api/movements', async (req, res) => {
    const { id_article, movement_type, quantity, store, destination, reason, date } = req.body;
    if (!id_article || !movement_type || !quantity || !store) {
        return res.status(400).json({ error: 'Champs obligatoires manquants' });
    }
    try {
        const [result] = await pool.promise().query(
            `INSERT INTO product_movements 
            (id_article, movement_type, quantity, store, destination, reason, Date) 
            VALUES (?, ?, ?, ?, ?, ?, ?)`,
            [id_article, movement_type, quantity, store, destination || null, reason || null, date || null]
        );
        res.status(201).json({ success: true, id: result.insertId });
    } catch (err) {
        console.error('Error adding movement:', err);
        res.status(500).json({ error: 'Erreur lors de l\'ajout du mouvement' });
    }
});
app.post('/api/record-movements', async (req, res) => {
    const { movements } = req.body;
    if (!Array.isArray(movements) || movements.length === 0) {
        return res.status(400).json({ success: false, message: 'No movements provided' });
    }
    try {
        const values = movements.map(m => [
            m.ID_ARTICLE,
            m.mouvement_type || m.movement_type || 'OUT',
            m.quantity,
            m.store,
            m.destination || null,
            m.reason || null,
            m.date || new Date()
        ]);
        const sql = `
            INSERT INTO product_movements
            (id_article, movement_type, quantity, store, destination, reason, Date)
            VALUES ?
        `;
        await pool.promise().query(sql, [values]);
        res.json({ success: true, message: 'Movements recorded' });
    } catch (err) {
        console.error('Error recording movements:', err);
        res.status(500).json({ success: false, message: 'Failed to record movements' });
    }
});
app.get('/api/movements/:id', async (req, res) => {
    const { id } = req.params;
    try {
        const [rows] = await pool.promise().query(
            'SELECT * FROM product_movements WHERE id = ?', [id]
        );
        if (rows.length === 0) {
            return res.status(404).json({ error: 'Mouvement non trouvé' });
        }
        res.json(rows[0]);
    } catch (err) {
        console.error('Error fetching movement:', err);
        res.status(500).json({ error: 'Erreur serveur' });
    }
});
app.put('/api/movements/:id', async (req, res) => {
    const { id } = req.params;
    const { id_article, movement_type, quantity, store, destination, reason, date } = req.body;
    try {
        const [result] = await pool.promise().query(
            `UPDATE product_movements SET 
                id_article = ?, movement_type = ?, quantity = ?, store = ?, destination = ?, reason = ?, Date = ?
            WHERE id = ?`,
            [id_article, movement_type, quantity, store, destination || null, reason || null, date || null, id]
        );
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Mouvement non trouvé' });
        }
        res.json({ success: true });
    } catch (err) {
        console.error('Error updating movement:', err);
        res.status(500).json({ error: 'Erreur lors de la mise à jour du mouvement' });
    }
});
app.delete('/api/movements/:id', async (req, res) => {
    const { id } = req.params;
    try {
        const [result] = await pool.promise().query(
            'DELETE FROM product_movements WHERE id = ?', [id]
        );
        if (result.affectedRows === 0) {
            return res.status(404).json({ error: 'Mouvement non trouvé' });
        }
        res.json({ success: true });
    } catch (err) {
        console.error('Error deleting movement:', err);
        res.status(500).json({ error: 'Erreur lors de la suppression du mouvement' });
    }
});

// ==========================
// ORDERS ROUTES
// ==========================
app.get('/api/orders/recent', async (req, res) => {
    try {
        const [orders] = await pool.promise().query(`
            SELECT 
                date, store AS magasin, produit, quantite, serie
            FROM orders
            ORDER BY date DESC
            LIMIT 20
        `);
        res.json(orders);
    } catch (err) {
        console.error('Error fetching recent orders:', err);
        res.status(500).json({ error: 'Erreur lors de la récupération des commandes récentes' });
    }
});
app.post('/save-orders', (req, res) => {
    const orders = req.body.orders;
    orders.forEach(order => {
        const query = 'INSERT INTO orders (store, serie, produit, quantite, date) VALUES (?, ?, ?, ?, ?)';
        pool.query(query, [order.store, order.serie, order.produit, order.quantite, order.date], (err, result) => {
            if (err) {
                console.error('Error inserting order:', err);
                res.status(500).json({ success: false, message: 'Error inserting order' });
            }
        });
    });
    res.json({ success: true, message: 'Orders have been saved!' });
});
app.get('/get-orders', (req, res) => {
    const today = new Date().toISOString().split('T')[0];
    const query = `
        SELECT store, serie, produit, quantite, DATE_FORMAT(date, '%d.%m.%Y') AS date
        FROM orders 
        WHERE date = ?
        ORDER BY FIELD(store, 'Rabat', 'Tanger', 'Salé', 'Kénitra', 'Laayoune')`;
    pool.query(query, [today], (err, results) => {
        if (err) {
            return res.status(500).json({ success: false, message: "Database error", error: err });
        }
        results.forEach(order => {
            const localDate = new Date(order.date);
            order.formatted_date = `${localDate.getDate().toString().padStart(2, '0')}.${(localDate.getMonth() + 1).toString().padStart(2, '0')}.${localDate.getFullYear()}`;
        });
        const groupedOrders = results.reduce((acc, order) => {
            if (!acc[order.store]) acc[order.store] = [];
            acc[order.store].push(order);
            return acc;
        }, {});
        res.json({ success: true, orders: groupedOrders });
    });
});
// get-orders-2 route
app.get('/get-orders-2', (req, res) => {
    const filterDate = req.query.date;
    let query;
    if (filterDate) {
        query = `
            SELECT store, serie, produit, quantite, 
                   DATE_FORMAT(date, '%d.%m.%Y') AS date,
                   DATE_FORMAT(created_at, '%H:%i:%s') AS order_time,
                   created_at
            FROM orders 
            WHERE DATE_FORMAT(date, '%Y-%m-%d') = ? 
            ORDER BY FIELD(store, 'Rabat', 'Tanger', 'Salé', 'Kénitra', 'Laayoune'), 
                     created_at DESC`;
    } else {
        query = `
            SELECT store, serie, produit, quantite, 
                   DATE_FORMAT(date, '%d.%m.%Y') AS date,
                   DATE_FORMAT(created_at, '%H:%i:%s') AS order_time,
                   created_at
            FROM orders 
            ORDER BY FIELD(store, 'Rabat', 'Tanger', 'Salé', 'Kénitra', 'Laayoune'), 
                     created_at DESC`;
    }
    pool.query(query, filterDate ? [filterDate] : [], (err, results) => {
        if (err) {
            console.error('Database error:', err);
            return res.status(500).json({ success: false, message: "Database error", error: err });
        }
        const groupedOrders = results.reduce((acc, order) => {
            if (!acc[order.store]) acc[order.store] = [];
            acc[order.store].push(order);
            return acc;
        }, {});
        res.json({ success: true, orders: groupedOrders });
    });
});

app.get('/user-orders', (req, res) => {
    const { store, date } = req.query;
    if (!store || !date) {
        return res.status(400).json({ error: 'Missing store or date parameter' });
    }
    const query = `
        SELECT serie, produit, quantite, DATE_FORMAT(date, '%d.%m.%Y') AS date
        FROM orders
        WHERE store = ? AND DATE(date) = ?
    `;
    pool.query(query, [store, date], (err, results) => {
        if (err) {
            console.error('Database error:', err);
            return res.status(500).json({ error: 'Database query failed' });
        }
        res.json({ orders: results });
    });
});

// ==========================
// INVOICES ROUTES
// ==========================
app.post('/save-invoice', upload.single('file'), async (req, res) => {
    console.log('Request received at:', new Date().toISOString());
    console.log('Request body fields:', Object.keys(req.body));
    console.log('Request body values:', req.body); // Added for debugging
    
    let connection;
    try {
        // 1. Check if file is provided directly or needs to be generated
        let pdfBuffer;
        
        if (req.file && req.file.buffer) {
            // Use the uploaded file if available
            console.log('Using uploaded file:', req.file.size, 'bytes');
            pdfBuffer = req.file.buffer;
        } else {
            // If no file is uploaded, we'll need to generate it - but this is not implemented here
            // as it should be handled on the client side
            return res.status(400).json({ 
                success: false,
                message: 'No PDF file provided and server-side generation is not supported'
            });
        }
        
        // 2. Validate required fields
        const { store, date, type } = req.body;
        
        console.log('Extracted fields:', { store, date, type }); // Added for debugging
        
        if (!store) {
            return res.status(400).json({
                success: false,
                message: 'Store information is required'
            });
        }

        // Validate and set default type if missing
        const documentType = type && type.trim() !== '' ? type : 'Document';
        console.log('Document type set to:', documentType);

        // 3. Format the date properly
        const formattedDate = date 
            ? moment(date).format('YYYY-MM-DD HH:mm:ss')
            : moment().format('YYYY-MM-DD HH:mm:ss');

        // 4. Check file size before trying to save
        const maxFileSizeBytes = 10 * 1024 * 1024; // 10MB max size
        if (pdfBuffer.length > maxFileSizeBytes) {
            return res.status(400).json({
                success: false,
                message: `File too large (${Math.round(pdfBuffer.length/1024/1024)}MB). Maximum size is ${Math.round(maxFileSizeBytes/1024/1024)}MB.`
            });
        }
        
        console.log('PDF size:', Math.round(pdfBuffer.length/1024), 'KB');

        // 5. Get database connection with longer timeout for large files
        connection = await pool.promise().getConnection();
        console.log('Connected to database');
        
        // 6. Set longer query timeout for this specific query
        await connection.query('SET SESSION wait_timeout = 120'); // 2 minutes timeout

        // 7. Use prepared statement to save file
        const query = `INSERT INTO invoices (store, date, type, file) VALUES (?, ?, ?, ?)`;
        const [result] = await connection.query(query, [
            store,
            formattedDate,
            documentType, // Use the validated document type
            pdfBuffer
        ]);

        console.log('Database save successful, inserted ID:', result.insertId);
        
        // Fixed response to match what the client expects
        res.json({ 
            success: true,
            message: 'Invoice saved successfully',
            invoiceId: result.insertId,
            documentId: result.insertId, // Added this field that the client is looking for
            documentType: documentType // Include the type in response for confirmation
        });

    } catch (err) {
        console.error('Error saving invoice:', err);
        console.error('Error details:', {
            code: err.code,
            sqlState: err.sqlState,
            sqlMessage: err.sqlMessage
        });
        
        // Handle specific MySQL errors with user-friendly messages
        let errorMessage = 'Database error occurred';
        
        if (err.code === 'ER_PACKET_TOO_LARGE') {
            errorMessage = 'PDF file is too large to save to the database. Please reduce the file size.';
        } else if (err.code === 'PROTOCOL_SEQUENCE_TIMEOUT') {
            errorMessage = 'Database connection timed out while saving the file. Please try again.';
        } else if (err.code === 'ER_DATA_TOO_LONG') {
            errorMessage = 'File data is too long for the database field. Please reduce the file size.';
        }
        
        res.status(500).json({ 
            success: false,
            message: errorMessage,
            errorCode: err.code
        });
    } finally {
        if (connection) {
            try {
                connection.release();
                console.log('Database connection released');
            } catch (releaseErr) {
                console.error('Error releasing connection:', releaseErr);
            }
        }
    }
});

// Get all invoices with optional filtering
app.get('/api/invoices', async (req, res) => {
    try {
        const { date, type } = req.query;
        let query = 'SELECT id, store, type, date FROM invoices';
        const params = [];
        
        // Build WHERE clause based on query parameters
        const conditions = [];
        if (date) {
            conditions.push('DATE(date) = ?');
            params.push(date);
        }
        if (type) {
            conditions.push('type = ?');
            params.push(type);
        }
        
        if (conditions.length > 0) {
            query += ' WHERE ' + conditions.join(' AND ');
        }
        
        query += ' ORDER BY date DESC';
        
        const [invoices] = await pool.promise().query(query, params);
        res.json(invoices);
    } catch (err) {
        console.error('Error fetching invoices:', err);
        res.status(500).json({ error: 'Erreur lors de la récupération des factures' });
    }
});

// View invoice (opens in browser)
app.get('/api/invoices/:id/view', async (req, res) => {
    try {
        const { id } = req.params;
        const [rows] = await pool.promise().query(
            'SELECT file FROM invoices WHERE id = ?', [id]
        );
        
        if (rows.length === 0) {
            return res.status(404).send('Document non trouvé');
        }
        
        res.contentType('application/pdf');
        res.send(rows[0].file);
    } catch (err) {
        console.error('Error viewing invoice:', err);
        res.status(500).send('Erreur lors de l\'affichage du document');
    }
});

// Download invoice
app.get('/api/invoices/:id/download', async (req, res) => {
    try {
        const { id } = req.params;
        const [rows] = await pool.promise().query(
            'SELECT file, type, store, date FROM invoices WHERE id = ?', [id]
        );
        
        if (rows.length === 0) {
            return res.status(404).json({ error: 'Document non trouvé' });
        }
        
        const invoice = rows[0];
        const fileName = `${invoice.type}_${invoice.store}_${moment(invoice.date).format('YYYY-MM-DD')}.pdf`;
        
        res.setHeader('Content-Disposition', `attachment; filename="${fileName}"`);
        res.contentType('application/pdf');
        res.send(invoice.file);
    } catch (err) {
        console.error('Error downloading invoice:', err);
        res.status(500).json({ error: 'Erreur lors du téléchargement du document' });
    }
});

// Delete invoice
app.delete('/api/invoices/:id', async (req, res) => {
    try {
        const { id } = req.params;
        const [result] = await pool.promise().query(
            'DELETE FROM invoices WHERE id = ?', [id]
        );
        
        if (result.affectedRows === 0) {
            return res.status(404).json({ success: false, message: 'Document non trouvé' });
        }
        
        res.json({ success: true });
    } catch (err) {
        console.error('Error deleting invoice:', err);
        res.status(500).json({ success: false, message: 'Erreur lors de la suppression du document' });
    }
});

// ==========================
// DASHBOARD ROUTES
// ==========================
app.get('/api/dashboard/stats', async (req, res) => {
    try {
        const [stats] = await pool.promise().query(`
            SELECT 
                (SELECT COUNT(*) FROM Products) as totalProducts,
                (SELECT COUNT(*) FROM Products WHERE Stock <= 0) as outOfStock,
                (SELECT COUNT(*) FROM orders WHERE DATE(date) = CURDATE()) as todayOrders,
                (SELECT SUM(Stock) FROM Products) as totalInventory
        `);
        res.json(stats[0]);
    } catch (err) {
        console.error(err);
        res.status(500).json({ error: 'Erreur serveur' });
    }
});
app.get('/api/dashboard/sales-trend', async (req, res) => {
    try {
        const { store } = req.query;
        let query = `
            SELECT 
                DATE_FORMAT(date, '%Y-%m-%d') as day,
                COUNT(*) as count
            FROM orders
            WHERE date >= DATE_SUB(CURDATE(), INTERVAL 6 DAY)
        `;
        if (store && store !== 'all') {
            query += ` AND store = ? GROUP BY day ORDER BY day`;
            const [results] = await pool.promise().query(query, [store]);
            res.json(results);
        } else {
            query += ` GROUP BY day ORDER BY day`;
            const [results] = await pool.promise().query(query);
            res.json(results);
        }
    } catch (err) {
        console.error(err);
        res.status(500).json({ error: 'Erreur serveur' });
    }
});

// ==========================
// SERVER START
// ==========================
app.listen(3000, '0.0.0.0', () => {
    console.log('Server is running on port 3000');
});
