const express = require('express')
const app = express()
const port = 3000
const { runQuery } = require('./service/db');
const { runQuery2 } = require('./service/db2');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');


app.get('/', (req, res) => {
  res.send('Hello World!')
})

app.listen(port, () => {
  console.log(`Example app listening on port ${port}`)
}) 

app.get('/checkin-all', async (req, res) => {
    const { date } = req.query;
    if (!date) return res.status(400).send('Missing date');
  
    try {
      const result = await runQuery(
        `SELECT user_id, checkin_date, checkin_time, location_work_id, remark_user AS f, location_other
         FROM linkedme_ndcfl.checkin
         WHERE DATE(checkin_date) = ?
           AND active = 'Y'
         GROUP BY user_id
         ORDER BY user_id`,
        [date] // ✅ ส่งมาเป็น array
      );
  
    
    res.json(result); 
    } catch (err) {
      console.error(err);
      res.status(500).send('Error fetching data');
    }
  });


  app.get('/user', async (req, res) => {  
    try {
      const result = await runQuery2(
        `SELECT * FROM linkedme.users;`
      );
  
      res.json(result);
    } catch (err) {
      console.error(err);
      res.status(500).send('Error fetching data');
    }
  });
  


app.get('/users-by-checkin', async (req, res) => {
  const { date } = req.query;
  if (!date) return res.status(400).send('Missing date');

  try {
    // 1. ดึง user_id + checkin_date จาก checkin
    const checkinResult = await runQuery(
      `SELECT user_id, checkin_date,checkin_time,location_work_id
       FROM linkedme_ndcfl.checkin
       WHERE DATE(checkin_date) = ?
         AND active = 'Y'
       GROUP BY user_id
       ORDER BY user_id`,
      [date]
    );

    const userIds = checkinResult.map(r => r.user_id);
    if (userIds.length === 0) {
      return res.json([]); // ไม่มีคนเช็คอิน
    }

    // 2. ดึงข้อมูลจาก users
    const placeholder = userIds.map(() => '?').join(',');
    const userResult = await runQuery2(
      `
      SELECT
        a.user_id, 
        CONVERT(AES_DECRYPT(UNHEX(title_th), 'Qny6m3B5Raiv0pA0OdtzqeLevnAibBlO') USING utf8) AS title_th,
        CONVERT(AES_DECRYPT(UNHEX(firstname_th), 'Qny6m3B5Raiv0pA0OdtzqeLevnAibBlO') USING utf8) AS firstname_th,
        CONVERT(AES_DECRYPT(UNHEX(lastname_th), 'Qny6m3B5Raiv0pA0OdtzqeLevnAibBlO') USING utf8) AS lastname_th
      FROM linkedme.organize_user a 
      LEFT JOIN linkedme.users b ON a.user_id = b.user_id 
      WHERE organize_id = 19 
        AND a.user_id IN (${placeholder})
      ORDER BY FIELD(a.user_id, ${placeholder})
      `,
      [...userIds, ...userIds]
    );

    // 3️⃣ รวมข้อมูล พร้อมเพิ่มลำดับ และ checkin_date
    const userResultWithDate = userResult.map((user, index) => {
      const match = checkinResult.find(c => c.user_id === user.user_id);
    
      let formattedDate = '';
      if (match?.checkin_date) {
        const date = new Date(match.checkin_date);
        date.setHours(date.getHours() + 7); // ✅ ปรับเป็นเวลาไทย
        formattedDate = `${date.getDate()}/${date.getMonth() + 1}/${date.getFullYear()}`; // ✅ 6/8/2025
        location_work_id = match.location_work_id ?? -1;
      }

      let checkin_type = 'การลา';
      if (location_work_id === 2) checkin_type = 'เช็คอินในพื้นที่';
      else if (location_work_id === 0) checkin_type = 'เช็คอินนอกพื้นที่';
      else if (location_work_id === -1) checkin_type = 'ไม่มีการเช็คอิน';
    
      return {
        no: index + 1,
        ...user,
        checkin_date: formattedDate,
        checkin_time: match ? match.checkin_time : '',
        location_work_id: match ? match.location_work_id : '',
        checkin_type 
      };
    });
    

    // 4️⃣ สร้าง Excel
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Checkin Users');

    sheet.columns = [
      { header: 'ลำดับ', key: 'no', width: 10 },
      { header: 'รหัสพนักงาน', key: 'user_id', width: 15 },
      { header: 'คำนำหน้า', key: 'title_th', width: 10 },
      { header: 'ชื่อ', key: 'firstname_th', width: 20 },
      { header: 'นามสกุล', key: 'lastname_th', width: 20 },
      { header: 'วันที่เช็คอิน', key: 'checkin_date', width: 15, alignment: { horizontal: 'left' } }, 
      { header: 'เวลาที่เช็คอิน', key: 'checkin_time', width: 15, alignment: { horizontal: 'left' } }, 
      { header: '', key: 'location_work_id', width: 15, alignment: { horizontal: 'left' } }, 
      { header: 'ประเภทการเช็คอิน', key: 'checkin_type', width: 20, alignment: { horizontal: 'left' } },
    ];

    // ✅ ใส่สี header
    sheet.getRow(1).eachCell(cell => {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFCCE5FF' } // ฟ้าอ่อน
      };
      cell.font = { bold: true };
    });

    // เพิ่มข้อมูล
    sheet.addRows(userResultWithDate);

    // 5️⃣ บันทึกไฟล์
    const filename = `users_by_checkin_${date}.xlsx`;
    const filepath = path.join(__dirname, filename);
    await workbook.xlsx.writeFile(filepath);

    // ✅ ดาวน์โหลด
    // ทดสอบเพิ่ม
    res.download(filepath, filename, () => {
      fs.unlinkSync(filepath);
    });

  } catch (err) {
    console.error(err);
    return res.status(500).send('Error fetching data');
  }
});
