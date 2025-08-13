// services/db.js
const mysql = require('mysql2/promise');

const pool = mysql.createPool({
 
    host: '10.100.3.78',
    port: 3306,
    user: 'user-ro-admin',
    password: 'linkedme@RO1',
    database: 'linkedme',
    charset: 'utf8mb4'
 
});
async function runQuery2(query, params = []) {
    const [rows] = await pool.execute(query, params); // ✅ ต้องใช้ execute ไม่ใช่ query
    return rows;
}

module.exports = { runQuery2 };
