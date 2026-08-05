
const express = require("express");
const mysql = require("mysql2");
const bodyParser = require("body-parser");
const cors = require("cors");
const util = require("util");

// const util = require("util");
const ExcelJS = require("exceljs");
const PDFDocument = require("pdfkit");

const multer = require("multer");
const xlsx = require("xlsx");
const upload = multer({ dest: "uploads/" });



const app = express();

app.use(cors());
app.use(bodyParser.json());
 app.use(express.static("frontend"));




// MySQL Connection
const db = mysql.createConnection({
    host: "localhost",
    user: "root",
    password: "ravisaritha",       // change to your MySQL password
    database: "studentdb"
});
  // Connect to DB
db.connect(err => {
    if (err) {
        console.log("DB Connection Error:", err);
        return;
    }
    console.log("MySQL Connected ✔");
});
const dbQuery = util.promisify(db.query).bind(db);
// ======================
// REGISTER STUDENT
// ======================
app.post("/admin/upload-all-branches", upload.fields([
  { name: "cse" },
  { name: "ece" },
  { name: "eee" },
  { name: "civil" },
  { name: "mech" }
]), async (req, res) => {

  try {

    const branches = ["cse","ece","eee","civil","mech"];
    let totalInserted = 0;

    for (let b of branches) {

      if (!req.files[b]) continue;

      const filePath = req.files[b][0].path;

      // READ EXCEL
      const workbook = xlsx.readFile(filePath);
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const data = xlsx.utils.sheet_to_json(sheet);

      if (!data.length) continue;

      // FORMAT DATA
      const values = data.map(row => ([
        row.firstname || "",
        row.lastname || "",
        row.rollno || "",
        row.regno || "",
        row.year || "",
        b.toUpperCase(),   // CSE, ECE...
        row.email || "",
        row.mobile || ""
      ]));

      // INSERT (IGNORE DUPLICATES)
      const sql = `
        INSERT IGNORE INTO students
        (firstname, lastname, rollno, regno, year, branch, email, mobile)
        VALUES ?
      `;

      const [result] = await db.promise().query(sql, [values]);

      totalInserted += result.affectedRows;
    }

    res.json({
      success: true,
      message: "Upload completed",
      inserted: totalInserted
    });

  } catch (err) {

    console.log("UPLOAD ERROR:", err.sqlMessage || err);

    res.json({
      success: false,
      message: err.sqlMessage || "Upload failed"
    });

  }

});
app.post("/login", (req, res) => {
    const { rollno, year, branch } = req.body;

    // Basic validation
    if (!rollno || !year || !branch) {
        return res.json({
            success: false,
            message: "All fields are required"
        });
    }

    const query = `
        SELECT * FROM students 
        WHERE rollno = ? AND year = ? AND branch = ?
    `;

    db.query(query, [rollno, year, branch], (err, results) => {

        if (err) {
            console.log(err);
            return res.json({
                success: false,
                message: "Database error"
            });
        }

        if (results.length === 0) {
            return res.json({
                success: false,
                message: "Invalid Roll Number / Year / Branch"
            });
        }

        // ✅ Login success (from DB only)
        const student = results[0];

        res.json({
            success: true,
            message: "Login successful",
            data: {
                rollno: student.rollno,
                firstname: student.firstname,
                lastname: student.lastname,
                year: student.year,
                branch: student.branch
            }
        });
    });
});

app.post("/hall/add", (req, res) => {
    const { hall_name, rooms, nrows, ncols } = req.body;

    const sql = "INSERT INTO halls (hall_name, rooms, nrows, ncols) VALUES (?, ?, ?, ?)";

    db.query(sql, [hall_name, rooms, nrows, ncols], (err, result) => {
        if (err) {
            console.log("Error inserting hall:", err);
            return res.json({ success: false });
        }
        res.json({ success: true });
    });
});


app.post("/lab/add", (req, res) => {
    const { block, labs, systems } = req.body;

    const sql = "INSERT INTO labs (block, labs, systems) VALUES (?, ?, ?)";

    db.query(sql, [block, labs, systems], (err, result) => {
        if (err) {
            console.log("Error inserting lab:", err);
            return res.json({ success: false });
        }
        res.json({ success: true });
    });
});


app.post("/generate/staff", async (req, res) => {

  const { exam, exam_date, exam_start, exam_end } = req.body;

  if (!exam || !exam_date || !exam_start || !exam_end) {
    return res.json({
      success: false,
      message: "All fields are required"
    });
  }

  try {

    /* ================= GET ROOMS ================= */

    const rooms = await dbQuery(
      "SELECT DISTINCT hall_name, room_no FROM seating WHERE exam = ? ORDER BY hall_name, room_no",
      [exam]
    );

    if (!rooms.length) {
      return res.json({
        success: false,
        message: "Generate student seating first"
      });
    }

    /* ================= GET STAFF ================= */

    const staff = await dbQuery(
      "SELECT staff_name, staff_id FROM staff ORDER BY staff_id"
    );

    if (!staff.length) {
      return res.json({
        success: false,
        message: "No staff available"
      });
    }

    const totalRooms = rooms.length;

    /* ================= 🔥 REMOVE BUSY STAFF (TIME CONFLICT) ================= */

    const busyStaff = await dbQuery(
      `SELECT staff_id FROM staff_seating
       WHERE exam_date = ?
       AND TIME_FORMAT(exam_start,'%H:%i') = ?`,
      [exam_date, exam_start]
    );

    const busySet = new Set(busyStaff.map(s => s.staff_id));

    const availableStaff = staff.filter(s => !busySet.has(s.staff_id));

    if (availableStaff.length < totalRooms) {
      return res.json({
        success: false,
        message: "Not enough free staff for this time slot"
      });
    }

    /* ================= CLEAR OLD ================= */

    await dbQuery(
      "DELETE FROM staff_seating WHERE exam = ? AND exam_date = ?",
      [exam, exam_date]
    );

    /* ================= ASSIGN ================= */

    let staffRows = [];
    let usedStaff = new Set(); // 🔥 no duplicate staff
    let usedRoom = new Set();  // 🔥 no same room repeat

    let staffIndex = 0;

    for (let i = 0; i < rooms.length; i++) {

      const room = rooms[i];
      const roomKey = `${room.hall_name}_${room.room_no}`;

      if (usedRoom.has(roomKey)) continue;

      // find next unused staff
      while (staffIndex < availableStaff.length &&
             usedStaff.has(availableStaff[staffIndex].staff_id)) {
        staffIndex++;
      }

      if (staffIndex >= availableStaff.length) break;

      const inv = availableStaff[staffIndex];

      staffRows.push([
        inv.staff_id,
        inv.staff_name,
        room.hall_name,
        room.room_no,
        exam,
        exam_date,
        exam_start,
        exam_end
      ]);

      usedStaff.add(inv.staff_id);
      usedRoom.add(roomKey);
      staffIndex++;
    }

    /* ================= INSERT ================= */

    if (staffRows.length) {
      await dbQuery(
        `INSERT INTO staff_seating
        (staff_id, staff_name, hall_name, room_no, exam, exam_date, exam_start, exam_end)
        VALUES ?`,
        [staffRows]
      );
    }

    res.json({
      success: true,
      rooms: staffRows.length,
      staff_used: staffRows.length
    });

  } catch (err) {

    console.log(err);

    res.json({
      success: false,
      message: err.message
    });

  }

});






// Mark attendance
app.post("/staff/attendance", async (req, res) => {
  const { staff_id, student_id, exam, room_no, hall_name, status } = req.body;

  try {
    // Check if attendance already exists
    const existing = await dbQuery(
      "SELECT * FROM attendance WHERE staff_id = ? AND student_id = ? AND exam = ? AND room_no = ? AND hall_name = ?",
      [staff_id, student_id, exam, room_no, hall_name]
    );

    if (existing.length) {
      await dbQuery(
        "UPDATE attendance SET status = ? WHERE staff_id = ? AND student_id = ? AND exam = ? AND room_no = ? AND hall_name = ?",
        [status, staff_id, student_id, exam, room_no, hall_name]
      );
    } else {
      await dbQuery(
        "INSERT INTO attendance (staff_id, student_id, exam, room_no, hall_name, status) VALUES (?, ?, ?, ?, ?, ?)",
        [staff_id, student_id, exam, room_no, hall_name, status]
      );
    }

    res.json({ success: true });
  } catch (err) {
    console.log(err);
    res.json({ success: false, message: err.message });
  }
});


app.post("/generate/student", async (req, res) => {
  try {

    const { exam, year, branch, exam_date, exam_start, exam_end } = req.body;

    if (!exam || !year || !branch || !exam_date || !exam_start || !exam_end) {
      return res.json({
        success: false,
        message: "Exam, Year, Branch, Date and Time required"
      });
    }

    /* ===== EXAM DURATION BUFFER ===== */
    const getBufferMinutes = (examType) => {
      if (examType === "Assignment Exam") return 50;
      if (examType === "Mid Exam") return 110;
      return 180; // Sem or Lab
    };

    const newStart = new Date(`${exam_date} ${exam_start}`);
    const newEnd = new Date(`${exam_date} ${exam_end}`);

    /* ===== CHECK ROOM COLLISION ===== */
    const roomConflict = await dbQuery(
      `SELECT * FROM seating 
       WHERE exam_date = ?
       AND (
         (exam_start <= ? AND exam_end >= ?) OR
         (exam_start <= ? AND exam_end >= ?)
       )`,
      [exam_date, exam_start, exam_start, exam_end, exam_end]
    );

    if (roomConflict.length > 0) {
      return res.json({
        success: false,
        message: "Some rooms already have exam scheduled at this time"
      });
    }

    const YEAR_ORDER = ["1st Year", "2nd Year", "3rd Year", "4th Year"];
    const YEARS_TO_PROCESS = year === "All" ? YEAR_ORDER : [year];

    /* ===== GET HALLS ===== */
    const halls = await dbQuery("SELECT * FROM halls");

    if (!halls.length) {
      return res.json({ success: false, message: "No halls found" });
    }

    /* ===== GET STUDENTS ===== */
    let allStudents = [];

    for (const YR of YEARS_TO_PROCESS) {

      let sql = "SELECT * FROM students WHERE year = ?";
      let params = [YR];

      if (branch !== "All") {
        sql += " AND branch = ?";
        params.push(branch);
      }

      let students = await dbQuery(sql, params);

      students = students.map(s => ({
        ...s,
        branch: s.branch.toUpperCase().trim()
      }));

      allStudents.push(...students);
    }

    if (!allStudents.length) {
      return res.json({ success: false, message: "No students found" });
    }

    /* ===== STUDENT COLLISION FILTER ===== */
    const buffer = getBufferMinutes(exam);

    const existingExams = await dbQuery(
      `SELECT student_id, exam_date, exam_start, exam_end, exam FROM seating WHERE exam_date = ?`,
      [exam_date]
    );

    const validStudents = [];

    for (const stu of allStudents) {

      const stuExams = existingExams.filter(e => e.student_id === stu.id);

      let conflict = false;

      for (const ex of stuExams) {

        const oldStart = new Date(`${ex.exam_date} ${ex.exam_start}`);
        const oldEnd = new Date(`${ex.exam_date} ${ex.exam_end}`);

        const gapBefore = (newStart - oldEnd) / (1000 * 60);
        const gapAfter = (oldStart - newEnd) / (1000 * 60);

        if (
          (newStart < oldEnd && newEnd > oldStart) || // overlap
          gapBefore < buffer && gapBefore > 0 ||
          gapAfter < buffer && gapAfter > 0
        ) {
          conflict = true;
          break;
        }
      }

      if (!conflict) {
        validStudents.push(stu);
      }
    }

    allStudents = validStudents;

    if (!allStudents.length) {
      return res.json({
        success: false,
        message: "All students have exam conflicts in this time slot"
      });
    }

    /* ===== CAPACITY ===== */
    let totalCapacity = 0;

    halls.forEach(h => {
      const benches = h.nrows * h.ncols;
      const perBench = (exam === "Assignment Exam") ? 2 : 1;
      totalCapacity += h.rooms * benches * perBench;
    });

    if (allStudents.length > totalCapacity) {
      return res.json({
        success: false,
        message: "Not enough rooms"
      });
    }

    /* ===== CLEAR OLD ===== */
    await dbQuery("DELETE FROM seating WHERE exam = ?", [exam]);

    let seatingRows = [];
    let usedRooms = new Set();
    let index = 0;

    /* ===== SEATING (UNCHANGED) ===== */
    for (const hall of halls) {

      const block = hall.hall_name;
      const benchesPerRoom = hall.nrows * hall.ncols;

      for (let roomNo = 1; roomNo <= hall.rooms; roomNo++) {

        const roomKey = `${block}_${roomNo}`;
        if (usedRooms.has(roomKey)) continue;

        let bench = 1;

        while (bench <= benchesPerRoom && index < allStudents.length) {

          const row = ((bench - 1) % hall.nrows) + 1;
          const col = Math.ceil(bench / hall.nrows);
          const label = `Col ${col} - Bench ${row}`;

          if (exam === "Assignment Exam") {

            const first = allStudents[index++];
            let second = null;

            for (let i = index; i < allStudents.length; i++) {
              if (
                allStudents[i].branch !== first.branch &&
                allStudents[i].year === first.year
              ) {
                second = allStudents[i];
                allStudents.splice(i, 1);
                break;
              }
            }

            if (!second) {
              for (let i = index; i < allStudents.length; i++) {
                if (allStudents[i].branch !== first.branch) {
                  second = allStudents[i];
                  allStudents.splice(i, 1);
                  break;
                }
              }
            }

            const pair = second ? [first, second] : [first];

            pair.forEach(stu => {
              seatingRows.push([
                stu.id,
                block,
                roomNo,
                row,
                col,
                label,
                exam,
                exam_date,
                exam_start,
                exam_end,
                stu.year
              ]);
            });

          } else {

            const stu = allStudents[index++];

            seatingRows.push([
              stu.id,
              block,
              roomNo,
              row,
              col,
              exam === "Lab Exam"
                ? `Col ${col} - System ${row}`
                : label,
              exam,
              exam_date,
              exam_start,
              exam_end,
              stu.year
            ]);
          }

          bench++;
        }

        usedRooms.add(roomKey);

        if (index >= allStudents.length) break;
      }

      if (index >= allStudents.length) break;
    }

    /* ===== SAVE ===== */
    if (seatingRows.length) {
      await dbQuery(
        `INSERT INTO seating
        (student_id, hall_name, room_no, row_no, col_no, bench, exam, exam_date, exam_start, exam_end, year)
        VALUES ?`,
        [seatingRows]
      );
    }

    res.json({
      success: true,
      seats_assigned: seatingRows.length
    });

  } catch (err) {
    console.error(err);
    res.json({
      success: false,
      message: err.message
    });
  }
});





app.post("/view/seating", async (req, res) => {
  try {

    let {
      block, type, year, branch,
      exam, exam_date, exam_start,
      page = 1, limit = 10
    } = req.body;

    type = type?.toLowerCase().trim();
    const offset = (page - 1) * limit;

    /* ================= STUDENT ================= */

    if (type === "student") {

      let base = `
        FROM seating st
        JOIN students s ON s.id = st.student_id
        WHERE st.hall_name = ?
        AND st.exam = ?
        AND DATE(st.exam_date) = ?
        AND TIME_FORMAT(st.exam_start,'%H:%i') = ?
      `;

      let params = [block, exam, exam_date, exam_start];

      if (year !== "All") {
        base += " AND s.year = ?";
        params.push(year);
      }

      if (branch !== "All") {
        base += " AND s.branch = ?";
        params.push(branch);
      }

      const count = await dbQuery(`SELECT COUNT(*) AS total ${base}`, params);

      const rows = await dbQuery(
        `SELECT s.firstname,s.lastname,s.rollno,s.branch,
                st.room_no,st.bench,
                TIME_FORMAT(st.exam_start,'%H:%i') exam_start,
                TIME_FORMAT(st.exam_end,'%H:%i') exam_end
         ${base}
         ORDER BY st.room_no ASC
         LIMIT ? OFFSET ?`,
        [...params, Number(limit), Number(offset)]
      );

      return res.json({
        data: rows,
        total: count[0].total,
        page: Number(page),
        totalPages: Math.ceil(count[0].total / limit)
      });
    }

    /* ================= STAFF ================= */

    if (type === "staff") {

      let base = `
        FROM staff_seating
        WHERE hall_name = ?
        AND exam = ?
        AND DATE(exam_date) = ?
        AND TIME_FORMAT(exam_start,'%H:%i') = ?
      `;

      let params = [block, exam, exam_date, exam_start];

      const count = await dbQuery(`SELECT COUNT(*) AS total ${base}`, params);

      const rows = await dbQuery(
        `SELECT staff_id,staff_name,hall_name,room_no,exam,
                TIME_FORMAT(exam_start,'%H:%i') exam_start,
                TIME_FORMAT(exam_end,'%H:%i') exam_end
         ${base}
         ORDER BY room_no ASC
         LIMIT ? OFFSET ?`,
        [...params, Number(limit), Number(offset)]
      );

      return res.json({
        data: rows,
        total: count[0].total,
        page: Number(page),
        totalPages: Math.ceil(count[0].total / limit)
      });
    }

    res.json({ data: [] });

  } catch (err) {
    console.log(err);
    res.json({ data: [], error: err.message });
  }
});




app.get("/download/seating", async (req, res) => {
  try {
    const { exam, year, format } = req.query;
    if (!exam) return res.status(400).send("Exam required");

    let sql = `
      SELECT 
        s.rollno, s.firstname, s.lastname, s.branch, s.year,
        st.hall_name, st.room_no, st.bench
      FROM seating st
      JOIN students s ON s.id = st.student_id
      WHERE st.exam = ?
    `;
    const params = [exam];

    if (year && year !== "All") {
      sql += " AND s.year = ?";
      params.push(year);
    }

    const rows = await dbQuery(sql, params);
    if (!rows.length) return res.status(404).send("No data");

    /* ================= PDF ================= */
    if (format === "pdf") {
      const doc = new PDFDocument({ margin: 30 });
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader(
        "Content-Disposition",
        "attachment; filename=Seating_Plan.pdf"
      );

      doc.pipe(res);

      doc.fontSize(16).text("SEATING PLAN", { align: "center" });
      doc.moveDown();

      rows.forEach(r => {
        doc.fontSize(10).text(
          `${r.rollno} | ${r.firstname} ${r.lastname} | ${r.branch} | ${r.year} | ${r.hall_name} - Room ${r.room_no} | ${r.bench}`
        );
      });

      doc.end();
      return;
    }

    /* ================= EXCEL ================= */
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Seating Plan");

    sheet.columns = [
      { header: "Roll No", width: 15 },
      { header: "Name", width: 25 },
      { header: "Branch", width: 10 },
      { header: "Year", width: 12 },
      { header: "Hall", width: 15 },
      { header: "Room", width: 8 },
      { header: "Bench", width: 10 }
    ];

    rows.forEach(r => {
      sheet.addRow([
        r.rollno,
        `${r.firstname} ${r.lastname}`,
        r.branch,
        r.year,
        r.hall_name,
        r.room_no,
        r.bench
      ]);
    });

    res.setHeader(
      "Content-Disposition",
      "attachment; filename=Seating_Plan.xlsx"
    );
    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );

    await workbook.xlsx.write(res);
    res.end();

  } catch (err) {
    console.error(err);
    res.status(500).send("Server Error");
  }
});


app.get("/download/abstract", async (req, res) => {

try {

const { exam, year, branch, exam_date, exam_start, exam_end, format } = req.query;

if (!exam) {
return res.status(400).send("Exam required");
}

/* ================= DATE FORMAT ================= */

let formattedDate = "";

if (exam_date) {

const d = new Date(exam_date);

const day = String(d.getDate()).padStart(2,'0');
const month = String(d.getMonth()+1).padStart(2,'0');
const year2 = d.getFullYear();

formattedDate = `${day}-${month}-${year2}`;

}

const examTime = `${exam_start} - ${exam_end}`;


/* ================= GET ROOMS ================= */

const rooms = await dbQuery(

`
SELECT DISTINCT se.hall_name AS hall, s.year, s.branch
FROM seating se
JOIN students s ON s.id = se.student_id
WHERE se.exam = ?
AND (? = 'All' OR s.year = ?)
AND (? = 'All' OR s.branch = ?)
ORDER BY se.hall_name, s.branch, s.year
`,
[exam, year, year, branch, branch]

);

if (!rooms.length) {
return res.status(404).send("No data");
}

/* ================= PREPARE DATA ================= */

const dataRows = [];

for (const r of rooms) {

const students = await dbQuery(

`
SELECT s.rollno
FROM seating se
JOIN students s ON s.id = se.student_id
WHERE se.exam = ?
AND se.hall_name = ?
AND s.year = ?
AND s.branch = ?
ORDER BY s.rollno
`,
[exam, r.hall, r.year, r.branch]

);

if (students.length > 0) {

dataRows.push({
branch: r.branch,
year: r.year,
hall: r.hall,
room_no: 1,
rollFrom: students[0].rollno,
rollTo: students[students.length - 1].rollno,
count: students.length
});

}

}

/* =================================================
===================== EXCEL ======================
================================================= */

if (format === "excel") {

const wb = new ExcelJS.Workbook();
const ws = wb.addWorksheet("Abstract Seating");

ws.mergeCells("A1:G1");
ws.mergeCells("A2:G2");
ws.mergeCells("A3:G3");
ws.mergeCells("A4:G4");
ws.mergeCells("A5:G5");

ws.getCell("A1").value = "NARAYANA ENGINEERING COLLEGE :: NELLORE";
ws.getCell("A2").value = "AUTONOMOUS";
ws.getCell("A3").value = "ABSTRACT OF SEATING PLAN – BRANCHWISE";
ws.getCell("A4").value = `DATE : ${formattedDate}`;
ws.getCell("A5").value = `TIME : ${examTime}`;

["A1","A2","A3","A4","A5"].forEach(c => {
ws.getCell(c).font = { bold: true };
ws.getCell(c).alignment = { horizontal: "center" };
});

ws.addRow([]);

/* ===== HEADER ===== */

const header = ws.addRow([
"Branch",
"Year",
"Hall",
"Room No",
"Roll No From",
"Roll No To",
"No. of Students"
]);

header.eachCell(cell => {

cell.font = { bold: true };

cell.alignment = { horizontal: "center" };

cell.border = {
top: { style: "thin" },
left: { style: "thin" },
bottom: { style: "thin" },
right: { style: "thin" }
};

});

/* ===== DATA ===== */

dataRows.forEach(r => {

const row = ws.addRow([
r.branch,
r.year,
r.hall,
r.room_no,
r.rollFrom,
r.rollTo,
r.count
]);

row.eachCell(cell => {

cell.alignment = { horizontal: "center" };

cell.border = {
top: { style: "thin" },
left: { style: "thin" },
bottom: { style: "thin" },
right: { style: "thin" }
};

});

});

ws.columns.forEach(col => col.width = 18);

/* ===== DOWNLOAD ===== */

res.setHeader(
"Content-Type",
"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
);

res.setHeader(
"Content-Disposition",
"attachment; filename=Abstract_Seating.xlsx"
);

await wb.xlsx.write(res);

res.end();

return;

}

/* =================================================
====================== PDF ======================
================================================= */

if (format === "pdf") {

const doc = new PDFDocument({ size: "A4", margin: 30 });

res.setHeader("Content-Type","application/pdf");

res.setHeader(
"Content-Disposition",
"attachment; filename=Abstract_Seating.pdf"
);

doc.pipe(res);

/* ===== TITLE ===== */

doc.fontSize(14).text(
"NARAYANA ENGINEERING COLLEGE :: NELLORE",
{ align: "center" }
);

doc.fontSize(11).text("AUTONOMOUS",{ align: "center" });

doc.moveDown();

doc.fontSize(12).text(
"ABSTRACT OF SEATING PLAN – BRANCHWISE",
{ align: "center" }
);

doc.moveDown();

doc.fontSize(10).text(`DATE : ${formattedDate}`,{ align: "center" });

doc.fontSize(10).text(`TIME : ${examTime}`,{ align: "center" });

doc.moveDown(2);

/* ===== HEADER ===== */

doc.fontSize(10).font("Helvetica-Bold");

let y = doc.y;

doc.text("Branch",20,y);
doc.text("Year",80,y);
doc.text("Hall",135,y);
doc.text("Room",205,y);
doc.text("Roll No From",255,y);
doc.text("Roll No To",345,y);
doc.text("Students",435,y);

doc.moveDown();

doc.font("Helvetica");

/* ===== DATA ===== */

dataRows.forEach(r => {

let rowY = doc.y;

doc.text(r.branch,20,rowY);
doc.text(r.year,80,rowY);
doc.text(r.hall,135,rowY);
doc.text(String(r.room_no),205,rowY);
doc.text(r.rollFrom,255,rowY);
doc.text(r.rollTo,345,rowY);
doc.text(String(r.count),435,rowY);

doc.moveDown();

});

doc.end();

return;

}

res.status(400).send("Invalid format");

}

catch(err){

console.error(err);

res.status(500).send("Server Error");

}

});

// Dashboard statistics route
app.get("/admin/dashboard-stats", async (req, res) => {

try{

const halls = await dbQuery("SELECT COUNT(*) AS total FROM halls");
const labs = await dbQuery("SELECT COUNT(*) AS total FROM labs");
const students = await dbQuery("SELECT COUNT(*) AS total FROM students");
const staff = await dbQuery("SELECT COUNT(*) AS total FROM staff");

res.json({
totalHalls: halls[0].total,
totalLabs: labs[0].total,
totalStudents: students[0].total,
totalStaff: staff[0].total
});

}
catch(err){
console.log(err);
res.status(500).json({success:false,message:"Server error"});
}

});

app.post("/student/seat", async (req, res) => {

const { rollno, exam } = req.body;

try{

const rows = await dbQuery(`
SELECT 
    s.firstname,
    s.lastname,
    s.rollno,
    s.branch,
    s.year,
    st.exam,
    st.hall_name,
    st.room_no,
    st.bench
FROM seating st
JOIN students s ON s.id = st.student_id
WHERE s.rollno = ? AND st.exam = ?
`, [rollno, exam]);

if(rows.length === 0){
return res.json({
    success:false,
    message:"Seating not generated yet"
});
}

// get active exam
const activeExam = await dbQuery(
"SELECT exam FROM exam_status LIMIT 1"
);

res.json({
    success:true,
    data:rows[0],
    active_exam:activeExam[0].exam
});

}
catch(err){
console.log(err);
res.json({success:false});
}

});




app.get("/staff/invigilation", async (req, res) => {
    try {

        const staff_id = (req.query.staff_id || "").trim().toUpperCase();
        const exam_date = req.query.exam_date;

        const rows = await dbQuery(`
            SELECT
                ss.staff_id,
                ss.staff_name,
                ss.exam,
                ss.hall_name,
                ss.room_no,
                DATE_FORMAT(ss.exam_date,'%d-%m-%Y') AS exam_date,
                TIME_FORMAT(ss.exam_start,'%H:%i') AS exam_start,
                TIME_FORMAT(ss.exam_end,'%H:%i') AS exam_end,
                COUNT(st.student_id) AS total_students
            FROM staff_seating ss
            LEFT JOIN seating st
                ON ss.hall_name = st.hall_name
                AND ss.room_no = st.room_no
                AND ss.exam = st.exam
                AND ss.exam_date = st.exam_date
            WHERE ss.staff_id = ?
            AND ss.exam_date = ?
            GROUP BY
                ss.staff_id,
                ss.staff_name,
                ss.exam,
                ss.hall_name,
                ss.room_no,
                ss.exam_date,
                ss.exam_start,
                ss.exam_end
        `,[staff_id, exam_date]);

        if(rows.length === 0){
            return res.json({
                success:false,
                message:"No invigilation found"
            });
        }

        return res.json({
            success:true,
            staff_name:rows[0].staff_name,
            staff_id:rows[0].staff_id,
            exam:rows[0].exam,
            hall_name:rows[0].hall_name,
            room_no:rows[0].room_no,
            exam_date:rows[0].exam_date,
            exam_start:rows[0].exam_start,
            exam_end:rows[0].exam_end,
            total_students:rows[0].total_students
        });

    } catch(err) {

        console.log(err);

        return res.status(500).json({
            success:false,
            message:err.message
        });

    }
});



app.post("/staff/login", async (req, res) => {
    const { staff_id, staff_name, exam } = req.body;
    try {
        const staff = await dbQuery("SELECT * FROM staff WHERE staff_id = ? AND staff_name = ?", [staff_id, staff_name]);
        if (!staff.length) return res.json({ success: false, message: "Invalid Staff" });

        const seat = await dbQuery(`
            SELECT ss.hall_name, ss.room_no,
            COUNT(s.id) AS students
            FROM staff_seating ss
            LEFT JOIN seating st
            ON st.hall_name = ss.hall_name
            AND st.room_no = ss.room_no
            AND st.exam = ss.exam
            LEFT JOIN students s
            ON s.id = st.student_id
            WHERE ss.staff_id = ? AND ss.exam = ?
            GROUP BY ss.hall_name, ss.room_no
        `, [staff[0].staff_id, exam]);

        if (!seat.length) return res.json({ success: false, message: "No invigilation assigned" });

        res.json({
            success: true,
            data: {
                name: staff[0].staff_name,
                designation: staff[0].designation,
                exam: exam,
                hall: seat[0].hall_name,
                room: seat[0].room_no,
                students: seat[0].students
            }
        });
    } catch (err) {
        console.log(err);
        res.json({ success: false, message: "Server error" });
    }
});





app.post("/admin/upload-staff", upload.single("file"), async (req, res) => {
  try {

    if (!req.file) {
      return res.json({ success: false, message: "No file uploaded" });
    }

    const workbook = xlsx.readFile(req.file.path);
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const data = xlsx.utils.sheet_to_json(sheet);

    if (!data.length) {
      return res.json({ success: false, message: "Excel is empty" });
    }

    // 🔥 IMPORTANT: match Excel column names
    const values = data.map(row => ([
      row["staff_name"] || row["Staff Name"] || "",
      row["staff_id"] || row["Staff ID"] || "",
      row["department"] || row["Department"] || "",
      row["designation"] || row["Designation"] || "",
      row["email"] || row["Email"] || "",
      row["mobile"] || row["Mobile"] || ""
    ]));

    const sql = `
      INSERT INTO staff
      (staff_name, staff_id, department, designation, email, mobile)
      VALUES ?
    `;

    const [result] = await db.promise().query(sql, [values]);

    res.json({
      success: true,
      message: "Staff uploaded successfully",
      inserted: result.affectedRows
    });

  } catch (err) {
    console.log(err);
    res.json({ success: false, message: "Upload failed" });
  }
});
// Start Server
app.listen(3000, () => {
    console.log("Server running at http://localhost:3000");
});
