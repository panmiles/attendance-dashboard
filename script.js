(function () {
  "use strict";

  let allRecords = [];
  let filteredRecords = [];

  let excelReady = false;
  let currentPage = 1;
  let pageSize = 20;
  let absenceCurrentPage = 1;
  const absencePageSize = 20;
  let alertCurrentPage = 1;
  let alertPageSize = 20;
  let recordSort = "dateDesc";
  let alertSort = "dateDesc";

  const $ = (id) => document.getElementById(id);
console.log("เริ่มทำงาน JavaScript ชุด Attendance");
  

window.checkAttendanceData = function () {
  console.log("ข้อมูลทั้งหมด:", allRecords.length);
  console.log("ข้อมูลที่กรองแล้ว:", filteredRecords.length);
  console.log("ตัวอย่างข้อมูล:", allRecords.slice(0, 3));

  console.log(
    "รายการคำขอที่ต้องแจ้งเตือน:",
    allRecords.filter(r => r.requestAlert)
  );
};

window.checkRequestAlerts = function () {
  console.log("จำนวนข้อมูลทั้งหมด:", allRecords.length);

  console.log("หัวข้อข้อมูลที่ระบบอ่านได้:");
  console.log(Object.keys(allRecords[0] || {}));

  console.table(
    allRecords.slice(0, 30).map(r => ({
      code: r.code,
      name: r.name,
      date: r.date,
      status: r.status,
      requestAlert: r.requestAlert,
      editStatus: r.editStatus,
      leaveStatus: r.leaveStatus
    }))
  );
};
  


window.checkAllStatuses = function () {
  console.log("===== สถานะแก้ไขเวลา =====");
  console.log(
    [...new Set(allRecords.map(r => r.editStatus))]
      .map((v, i) => (i + 1) + ". " + String(v))
      .join("\n")
  );

  console.log("===== สถานะอนุมัติลา =====");
  console.log(
    [...new Set(allRecords.map(r => r.leaveStatus))]
      .map((v, i) => (i + 1) + ". " + String(v))
      .join("\n")
  );
};


  
function getTableBody(tableId) {
  const element = $(tableId);
  if (!element) return null;

  // ถ้า ID อยู่บน tbody อยู่แล้ว ให้ส่งกลับได้เลย
  if (element.tagName === "TBODY") {
    return element;
  }

  // กรณี ID อยู่บน table
  return element.querySelector("tbody");
}

function init() {
    setupExcelImport();
    setupFilters();
    setupExport();
    setupRecordsExport();
    setupAbsenceSummaryExport();
    renderDashboard();
    renderAbsenceSummary();
    renderTables();
    loadExcelLibrary();
  }

function setupRecordsExport() {
  const button = $("exportRecordsBtn");

  if (!button) return;

  button.addEventListener("click", async function () {
    try {
      await loadExcelLibrary();

      // ส่งออกข้อมูลตามตัวกรองที่เลือก
      const records = filteredRecords;

      if (records.length === 0) {
        showMessage("ไม่มีข้อมูลสำหรับส่งออก");
        return;
      }

      const data = [
        [
          "รหัสพนักงาน",
          "ชื่อ - นามสกุล",
          "วันที่ทำงาน",
          "เวลาเข้า",
          "เวลาออก",
          "สถานะ"
        ],
        ...records.map((record) => [
          record.code,
          record.name,
          record.date,
          record.scanIn || "-",
          record.scanOut || "-",
          statusInfo[record.status]?.label || record.status
        ])
      ];

      const worksheet = XLSX.utils.aoa_to_sheet(data);
      const workbook = XLSX.utils.book_new();

      XLSX.utils.book_append_sheet(
        workbook,
        worksheet,
        "ข้อมูลพนักงาน"
      );

      XLSX.writeFile(
        workbook,
        "Attendance_All_Records.xlsx"
      );

      showMessage("ส่งออกข้อมูลพนักงานสำเร็จ");

    } catch (error) {
      console.error(error);
      showMessage("ส่งออกไม่สำเร็จ: " + error.message);
    }
    
  });
}

function setupAbsenceSummaryExport() {
  const button = $("exportAbsenceSummaryBtn");

  if (!button) {
    console.error("ไม่พบปุ่ม exportAbsenceSummaryBtn");
    return;
  }

  button.addEventListener("click", async function () {
    try {
      if (!allRecords || allRecords.length === 0) {
        showMessage("กรุณานำเข้าไฟล์ Excel ก่อนส่งออก");
        return;
      }

      await loadExcelLibrary();

      if (typeof XLSX === "undefined") {
        throw new Error("ไม่พบไลบรารี Excel");
      }

      const summary = getAbsenceSummary();

      const data = [
        ["รหัสพนักงาน", "ชื่อ-นามสกุล", "จำนวนวันที่ขาดงาน", "วันที่ขาดงาน"],
        ...summary.map(employee => [
          employee.code,
          employee.name,
          employee.count,
          employee.dates.map(date => Number(date.split("/")[0])).join(", ") || "-"
        ])
      ];

      const worksheet = XLSX.utils.aoa_to_sheet(data);
      const workbook = XLSX.utils.book_new();

      XLSX.utils.book_append_sheet(
        workbook,
        worksheet,
        "สรุปขาดงาน"
      );

      XLSX.writeFile(
        workbook,
        "Attendance_Absence_Summary.xlsx"
      );

    } catch (error) {
      console.error("Export Error:", error);
      showMessage("ส่งออกไม่สำเร็จ: " + error.message);
    }
  });
}

 
// โหลดไลบรารีสำหรับอ่าน Excel พร้อมแหล่งสำรอง
function loadExcelLibrary() {
  if (window.XLSX) {
    excelReady = true;
    return Promise.resolve();
  }

  // ป้องกันการโหลดซ้ำพร้อมกัน
  if (window.xlsxLoadingPromise) {
    return window.xlsxLoadingPromise;
  }

  const sources = [
    "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js",
    "https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js"
  ];

  window.xlsxLoadingPromise = (async function () {
    for (const src of sources) {
      try {
        await new Promise((resolve, reject) => {
          const oldScript = document.getElementById("xlsxLibrary");

          if (oldScript) oldScript.remove();

          const script = document.createElement("script");
          script.id = "xlsxLibrary";
          script.src = src;
          script.async = true;

          const timeout = setTimeout(() => {
            script.remove();
            reject(new Error("หมดเวลาโหลด Excel"));
          }, 15000);

          script.onload = () => {
            clearTimeout(timeout);

            if (window.XLSX) {
              resolve();
            } else {
              reject(new Error("ไม่พบระบบ XLSX"));
            }
          };

          script.onerror = () => {
            clearTimeout(timeout);
            script.remove();
            reject(new Error("โหลดจากแหล่งนี้ไม่สำเร็จ"));
          };

          document.head.appendChild(script);
        });

        excelReady = true;
        return;
      } catch (error) {
        console.warn("โหลด Excel ไม่สำเร็จ:", src, error.message);
      }
    }

    throw new Error(
      "โหลดระบบอ่าน Excel ไม่สำเร็จ กรุณาตรวจสอบอินเทอร์เน็ต"
    );
  })();

  return window.xlsxLoadingPromise.finally(() => {
    window.xlsxLoadingPromise = null;
  });
}



  // แปลงข้อความหัวตารางให้ค้นหาได้ง่าย
  function normalize(value) {
    return String(value ?? "")
      .trim()
      .toLowerCase()
      .replace(/\s+/g, "")
      .replace(/[\/\\_\-]/g, "");
  }

  // ตรวจสอบว่าค่ามีเวลาสแกนหรือไม่
  function hasTime(value) {
    if (value === null || value === undefined) return false;

    const text = String(value).trim().toLowerCase();

    return ![
      "",
      "-",
      "--",
      "ไม่มี",
      "n/a",
      "na",
      "null",
      "undefined"
    ].includes(text);
  }

  // ป้องกันข้อมูลจาก Excel แสดงเป็น HTML
  function escapeHTML(value) {
    return String(value ?? "").replace(/[&<>"']/g, (char) => {
      const map = {
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "'": "&#039;"
      };
      return map[char];
    });
  }

  function findColumn(headers, keywords) {
    const normalizedHeaders = headers.map(normalize);

    for (const keyword of keywords) {
      const target = normalize(keyword);
      const index = normalizedHeaders.findIndex((header) =>
        header.includes(target)
      );

      if (index !== -1) return index;
    }

    return -1;
  }

  // ค้นหาหัวตารางและจับคู่คอลัมน์
 

function detectColumns(rows) {
  for (let rowIndex = 0; rowIndex < Math.min(rows.length, 20); rowIndex++) {
    const headers = rows[rowIndex].map((item) =>
      String(item ?? "").trim()
    );

    const columns = {
      code: findColumn(headers, ["รหัสพนักงาน"]),
      name: findColumn(headers, ["ชื่อ-นามสกุล", "ชื่อ นามสกุล"]),
      department: findColumn(headers, ["หน่วยงาน"]),
      date: findColumn(headers, ["วันที่ทำงาน", "วันที่"]),
      dayType: findColumn(headers, ["ประเภทวัน"]),
      editStatus: findColumn(headers, ["สถานะแก้ไขเวลา"]),
      editReason: findColumn(headers, ["สาเหตุการแก้ไขเวลา"]),
      leaveDetail: findColumn(headers, ["รายละเอียดการลา"]),
      leaveHours: findColumn(headers, ["จำนวน ชม.ลา"]),
      note: findColumn(headers, ["หมายเหตุ"]),
      scanIn: findColumn(headers, [
        "เวลาสแกนจริงเข้า",
        "สแกนจริงเข้า",
        "เวลาทำงานเข้า"
      ]),

      scanOut: findColumn(headers, [
        "เวลาสแกนจริงออก",
        "สแกนจริงออก",
        "เวลาทำงานออก"
      ]),

      leaveStatus: findColumn(headers, ["สถานะอนุมัติลา"]),
      hide: findColumn(headers, ["ไม่ต้องแสดงในรายงาน"])
    };

console.log("ตรวจสอบคอลัมน์ Excel:", {
  headerRow: rowIndex,
  leaveStatusIndex: columns.leaveStatus,
  leaveStatusHeader: columns.leaveStatus >= 0
    ? headers[columns.leaveStatus]
    : "ไม่พบหัวคอลัมน์สถานะอนุมัติลา"
});
    
    if (columns.scanIn !== -1 && columns.scanOut !== -1) {
      return {
        headerRow: rowIndex,
        columns
      };
    }
  }

  throw new Error(
    "ไม่พบคอลัมน์เวลาเข้าและเวลาออก กรุณาตรวจสอบหัวตาราง Excel"
  );
}

  function getCell(row, index) {
    return index >= 0 ? row[index] ?? "" : "";
  }

  function isHidden(value) {
    return ["1", "true", "ใช่", "yes", "y"].includes(
      String(value ?? "").trim().toLowerCase()
    );
  }

  function isApproved(value) {
    const text = String(value ?? "").trim().toLowerCase();

    return (
      text.includes("อนุมัติ") ||
      text.includes("approved") ||
      text === "ผ่าน"
    ) && !text.includes("ไม่อนุมัติ");
  }
function getRequestAlert(record) {
  const editStatus = String(record.editStatus ?? "").trim();
  const leaveStatus = String(record.leaveStatus ?? "").trim();

  // ตรวจสอบคำขอแก้ไขเวลา
  if (editStatus.startsWith("TIME")) {
    if (editStatus.includes("ไม่อนุมัติ")) {
      return "timeRejected";
    }

    if (editStatus.includes("ยกเลิก")) {
      return "timeCancelled";
    }
  }

  // ตรวจสอบคำขอลา
  if (leaveStatus.startsWith("LV")) {
    if (leaveStatus.includes("ไม่อนุมัติ")) {
      return "leaveRejected";
    }

    if (leaveStatus.includes("ยกเลิก")) {
      return "leaveCancelled";
    }
  }

  return "";
}

  
// ปรับข้อความให้เป็นรูปแบบเดียวกันก่อนเปรียบเทียบ
function normalizeRequestText(value) {
  return String(value ?? "")
    .trim()
    .replace(/\s+/g, " ")
    .toLowerCase();
}

// สร้างตัวตนของคำขอเพื่อใช้ตรวจสอบรายการซ้ำ
function getRequestIdentity(record, type) {
  const detail = type === "time"
    ? record.editReason
    : record.leaveDetail;

  return [
    normalizeRequestText(record.code),
    normalizeRequestText(record.date),
    type,
    normalizeRequestText(detail)
  ].join("|");
}

// กรองคำขอที่มีรายการซ้ำและได้รับอนุมัติแล้ว
function getVisibleRequestAlerts(records) {
  const approvedKeys = new Set();

  records.forEach(record => {
    const editStatus = String(record.editStatus || "");
    const leaveStatus = String(record.leaveStatus || "");

    // ตรวจสอบรายการแก้ไขเวลาที่อนุมัติแล้ว
    if (
      editStatus.startsWith("TIME") &&
      editStatus.includes("อนุมัติ") &&
      !editStatus.includes("ไม่อนุมัติ") &&
      !editStatus.includes("ยกเลิก")
    ) {
      approvedKeys.add(getRequestIdentity(record, "time"));
    }

    // ตรวจสอบรายการลาที่อนุมัติแล้ว
    if (
      leaveStatus.startsWith("LV") &&
      leaveStatus.includes("อนุมัติ") &&
      !leaveStatus.includes("ไม่อนุมัติ") &&
      !leaveStatus.includes("ยกเลิก")
    ) {
      approvedKeys.add(getRequestIdentity(record, "leave"));
    }
  });

  return records.filter(record => {
    const alert = record.requestAlert;

    if (alert === "timeRejected" || alert === "timeCancelled") {
      return !approvedKeys.has(getRequestIdentity(record, "time"));
    }

    if (alert === "leaveRejected" || alert === "leaveCancelled") {
      return !approvedKeys.has(getRequestIdentity(record, "leave"));
    }

    return false;
  });
}

  

function renderRequestAlertTable() {
  const tbody = $("requestAlertTable");
  if (!tbody) return;

  // กรองรายการไม่อนุมัติ / ยกเลิก
  // โดยตัดรายการที่มีรายการซ้ำซึ่งอนุมัติแล้วออก
  const requests = getVisibleRequestAlerts(allRecords);

  if (requests.length === 0) {
    tbody.innerHTML = `
      <tr>
        <td colspan="6" class="empty">
          ไม่มีรายการคำขอไม่อนุมัติหรือยกเลิก
        </td>
      </tr>
    `;
    return;
  }

  tbody.innerHTML = requests.map(record => {
    let type = "แก้ไขเวลา";
    let status = "ไม่อนุมัติ";

    if (record.requestAlert.startsWith("leave")) {
      type = "การลา";
    }

    if (record.requestAlert.endsWith("Cancelled")) {
      status = "ยกเลิก";
    }

    const detail = record.editReason || record.leaveDetail || "-";

    return `
      <tr>
        <td>${escapeHTML(record.code)}</td>
        <td>${escapeHTML(record.name)}</td>
        <td>${escapeHTML(record.date)}</td>
        <td>${escapeHTML(type)}</td>
        <td>${escapeHTML(detail)}</td>
        <td>${escapeHTML(status)}</td>
      </tr>
    `;
  }).join("");
}



// ประเมินสถานะการทำงาน
function getStatus(record) {
  const inExists = hasTime(record.scanIn);
  const outExists = hasTime(record.scanOut);

  const dayType = String(record.dayType ?? "")
    .trim()
    .toUpperCase();

  const editStatus = String(record.editStatus ?? "")
    .trim()
    .toUpperCase();

  const leaveStatus = String(record.leaveStatus ?? "")
    .trim()
    .toUpperCase();

  // รออนุมัติลา
  if (leaveStatus.includes("LV รอ")) {
    return "leavePending";
  }

  // ลาอนุมัติแล้ว
  if (leaveStatus.includes("LV อนุมัติ")) {
    return "leaveApproved";
  }

  // รออนุมัติแก้ไขเวลา
  if (editStatus.includes("TIME รอ")) {
    return "timePending";
  }

  // วันหยุด
  if (dayType === "H") {
    if (!inExists && !outExists) return "holiday";
    if (!inExists) return "noIn";
    if (!outExists) return "noOut";
  }

  // วันลา แต่ยังไม่มีสถานะอนุมัติ
  if (dayType === "L") {
    return "leaveCheck";
  }

  // ไม่มีเวลาเข้าและออก
  if (!inExists && !outExists) return "absent";

  // ไม่มีเวลาเข้า แต่มีเวลาออก
  if (!inExists && outExists) return "noIn";

  // มีเวลาเข้า
  if (inExists) {
    const time = String(record.scanIn).trim();
    const match = time.match(/(\d{1,2})[.:](\d{2})/);

    if (match) {
      const hour = Number(match[1]);
      const minute = Number(match[2]);

     if (hour === 7 && minute >= 1) return "late";
if (hour >= 8 && hour <= 11) return `absent${hour - 6}h`;
if (hour >= 13 && hour <= 14) return `absent${hour - 7}h`;
    }

    // มีเวลาเข้าและออกครบ
    if (outExists) return "normal";

    return "noOut";
  }

  return "normal";
}


 
const statusInfo = {
  normal: {
    label: "ปกติ",
    color: "green"
  },
  late: {
    label: "สาย",
    color: "orange"
  },
  absent: {
    label: "ขาดงาน",
    color: "red"
  },
  absent2h: {
    label: "ขาดงาน 2 ชม.",
    color: "red"
  },
  absent3h: {
    label: "ขาดงาน 3 ชม.",
    color: "red"
  },
  absent4h: {
    label: "ขาดงาน 4 ชม.",
    color: "red"
  },
  absent5h: {
    label: "ขาดงาน 5 ชม.",
    color: "red"
  },
  absent6h: {
    label: "ขาดงาน 6 ชม.",
    color: "red"
  },
  absent7h: {
    label: "ขาดงาน 7 ชม.",
    color: "red"
  },
  noIn: {
    label: "ไม่มีเวลาขาเข้า",
    color: "orange"
  },
  noOut: {
    label: "ไม่มีเวลาขาออก",
    color: "orange"
  },
  timePending: {
    label: "รออนุมัติแก้ไขเวลา",
    color: "yellow"
  },
  leavePending: {
    label: "รออนุมัติลา",
    color: "yellow"
  },
  holiday: {
    label: "วันหยุด",
    color: "blue"
  },
  leaveApproved: {
    label: "ลาอนุมัติ",
    color: "purple"
  },
  leaveCheck: {
    label: "ตรวจสอบสถานะลา",
    color: "yellow"
  }
};
  
function statusBadge(status) {
  // รองรับสถานะเดียวและหลายสถานะ พร้อมตัดค่าซ้ำ
  const statuses = [
    ...new Set(
      (Array.isArray(status) ? status : [status]).filter(Boolean)
    )
  ];

  return statuses.map(item => {
    const info = statusInfo[item] || statusInfo.normal;

    return `<span class="status-badge ${info.color}">${info.label}</span>`;
  }).join(" ");
}




async function sendAttendanceAlerts() {
  const adminPassword = document
    .getElementById("adminPassword")?.value.trim();

  // ตรวจสอบรหัสผู้ดูแล
  if (!adminPassword) {
    alert("กรุณากรอกรหัสผู้ดูแลก่อนส่งการแจ้งเตือน");
    return;
  }

  const allowedStatuses = [
    "absent",
    "absent2h",
    "absent3h",
    "absent4h",
    "absent5h",
    "absent6h",
    "absent7h",
    "noIn",
    "noOut"
  ];

  const statusLabels = {
    absent: "ขาดงาน",
    absent2h: "ขาดงาน 2 ชม.",
    absent3h: "ขาดงาน 3 ชม.",
    absent4h: "ขาดงาน 4 ชม.",
    absent5h: "ขาดงาน 5 ชม.",
    absent6h: "ขาดงาน 6 ชม.",
    absent7h: "ขาดงาน 7 ชม.",
    noIn: "ไม่มีเวลาสแกนเข้า",
    noOut: "ไม่มีเวลาสแกนออก"
  };

  const alertRecords = allRecords
    .filter(record => {
      const editStatus = String(record.editStatus || "")
        .trim().toUpperCase();

      const leaveStatus = String(record.leaveStatus || "")
        .trim().toUpperCase();

      const statuses = [
        record.status,
        ...(Array.isArray(record.extraStatuses)
          ? record.extraStatuses
          : [])
      ];

      const hasAlertStatus = statuses.some(status =>
        allowedStatuses.includes(
  String(status || "").trim()
)
      );

      return (
        hasAlertStatus &&
        !editStatus.includes("TIME รอ") &&
        !leaveStatus.includes("LV รอ") &&
        !leaveStatus.includes("LV อนุมัติ")
      );
    })
    .map(record => {
      const statuses = [
        ...new Set([
          record.status,
          ...(Array.isArray(record.extraStatuses)
            ? record.extraStatuses
            : [])
        ].filter(status => allowedStatuses.includes(status)))
      ];

      return {
  code: String(record.code || "").trim(),
  name: String(record.name || "").trim(),
  date: record.date,
  scanIn: record.scanIn || "",
  scanOut: record.scanOut || "",
  status: statuses[0],
  extraStatuses: statuses.slice(1)
};
    })
    .filter(record =>
      record.code && record.date && record.status
    );

  if (!alertRecords.length) {
    alert("ไม่พบรายการแจ้งเตือน");
    return;
  }

  const details = alertRecords.slice(0, 30).map(record => {
    const statuses = [
      record.status,
      ...record.extraStatuses
    ];

    const labels = statuses
      .map(status => statusLabels[status])
      .join(" + ");

    return `${record.code} | ${record.name || "-"} | ${record.date} | ${labels}`;
  });

  if (alertRecords.length > 30) {
    details.push(`และอีก ${alertRecords.length - 30} รายการ`);
  }

  const confirmed = confirm(
    `พบรายการแจ้งเตือนทั้งหมด ${alertRecords.length} รายการ\n\n` +
    details.join("\n") +
    "\n\nต้องการส่ง LINE แจ้งเตือนหรือไม่?"
  );

  if (!confirmed) return;

  try {
    const response = await fetch(
      "https://attendance-line-bot-rh67.onrender.com/api/admin/send-attendance-alerts",
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "X-Admin-Password": adminPassword
        },
        body: JSON.stringify({
          records: alertRecords
        })
      }
    );

    const result = await response.json();

    if (!response.ok || !result.success) {
      throw new Error(
        result.message || "ไม่สามารถส่งการแจ้งเตือนได้"
      );
    }

    alert(
      "ประมวลผลเรียบร้อย\n\n" +
      `ส่ง LINE สำเร็จ: ${result.sent || 0} รายการ\n` +
      `ข้ามรายการที่เคยส่งแล้ว: ${result.skippedDuplicate || 0} รายการ\n` +
      `ไม่มี LINE User ID: ${result.skippedNoLine || 0} รายการ\n` +
      `ส่งไม่สำเร็จ: ${result.failed || 0} รายการ`
    );

  } catch (error) {
    console.error("Attendance alert error:", error);
    alert(
      "เกิดข้อผิดพลาด\n\n" +
      (error.message || "ไม่สามารถเชื่อมต่อระบบส่ง LINE ได้")
    );
  }
}




// ส่ง LINE แจ้งเตือนคำขอไม่อนุมัติ / ยกเลิก
async function sendRequestAlerts() {
  if (!allRecords || allRecords.length === 0) {
    alert("กรุณานำเข้าไฟล์ Excel ก่อนส่งแจ้งเตือน");
    return;
  }

  // ใช้ตัวกรองเดียวกับตาราง
  const requestRecords = getVisibleRequestAlerts(allRecords)
    .map(record => ({
      code: String(record.code || "").trim(),
      name: String(record.name || "").trim(),
      date: record.date,
      requestAlert: String(record.requestAlert || "").trim(),
      editReason: String(record.editReason || "").trim(),
      leaveDetail: String(record.leaveDetail || "").trim()
    }))
    .filter(record => record.code && record.date);

  if (!requestRecords.length) {
    alert("ไม่พบรายการคำขอไม่อนุมัติหรือยกเลิกที่ต้องแจ้งเตือน");
    return;
  }

  const labels = {
    timeRejected: "ไม่อนุมัติคำขอแก้ไขเวลา",
    timeCancelled: "ยกเลิกคำขอแก้ไขเวลา",
    leaveRejected: "ไม่อนุมัติการลา",
    leaveCancelled: "ยกเลิกการลา"
  };

  const details = requestRecords.slice(0, 30).map(record =>
    `${record.code} | ${record.name} | ${record.date} | ${labels[record.requestAlert]}`
  );

  if (requestRecords.length > 30) {
    details.push(`และอีก ${requestRecords.length - 30} รายการ`);
  }

  const confirmed = confirm(
    `พบรายการคำขอทั้งหมด ${requestRecords.length} รายการ\n\n` +
    details.join("\n") +
    "\n\nต้องการส่ง LINE แจ้งเตือนพนักงานหรือไม่?"
  );

  if (!confirmed) return;

  try {
    const response = await fetch(
      "https://attendance-line-bot-rh67.onrender.com/api/admin/send-request-alerts",
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "X-Admin-Password": window.lineAdminPassword || ""
        },
        body: JSON.stringify({
          records: requestRecords
        })
      }
    );

    const result = await response.json();

    if (!response.ok || !result.success) {
      throw new Error(result.message || "ไม่สามารถส่งการแจ้งเตือนได้");
    }

    alert(
      "ประมวลผลเรียบร้อย\n\n" +
      `ส่ง LINE สำเร็จ: ${result.sent || 0} รายการ\n` +
      `ข้ามรายการที่เคยส่งแล้ว: ${result.skippedDuplicate || 0} รายการ\n` +
      `ไม่มี LINE User ID: ${result.skippedNoLine || 0} รายการ\n` +
      `ส่งไม่สำเร็จ: ${result.failed || 0} รายการ`
    );

  } catch (error) {
    console.error("Request alert error:", error);
    alert(
      "เกิดข้อผิดพลาด\n\n" +
      (error.message || "ไม่สามารถเชื่อมต่อระบบส่ง LINE ได้")
    );
  }
}

  
window.sendRequestAlerts = sendRequestAlerts;

  // อ่านข้อมูล Excel
  
async function importExcel(file) {
  if (!file) return;

  await loadExcelLibrary();

  const data = await file.arrayBuffer();

  const workbook = XLSX.read(data, {
    type: "array",
    cellDates: true
  });

  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];

  const rows = XLSX.utils.sheet_to_json(firstSheet, {
    header: 1,
    defval: "",
    raw: false
  });

  if (!rows.length) {
    throw new Error("ไม่พบข้อมูลในไฟล์ Excel");
  }

  const detected = detectColumns(rows);
  const columns = detected.columns;
  console.log("จำนวนแถว Excel:", rows.length);
console.log("แถวหัวตาราง:", detected.headerRow);
console.log("หัวตารางที่ตรวจพบ:", rows[detected.headerRow]);
console.log("ตำแหน่งคอลัมน์:", columns);
  allRecords = [];

  for (let i = detected.headerRow + 1; i < rows.length; i++) {
    const row = rows[i];

    if (!row || row.every(cell => String(cell).trim() === "")) {
      continue;
    }

    if (isHidden(getCell(row, columns.hide))) {
      continue;
    }

   
const record = {
  code: getCell(row, columns.code),
  name: getCell(row, columns.name),
  department: getCell(row, columns.department),
  date: getCell(row, columns.date),
  dayType: getCell(row, columns.dayType),
  scanIn: getCell(row, columns.scanIn),
  scanOut: getCell(row, columns.scanOut),
  leaveStatus: getCell(row, columns.leaveStatus),
  editStatus: getCell(row, columns.editStatus),
  editReason: getCell(row, columns.editReason),
  leaveDetail: getCell(row, columns.leaveDetail),
  leaveHours: getCell(row, columns.leaveHours),
  note: getCell(row, columns.note),
  requestAlert: getRequestAlert({
  editStatus: getCell(row, columns.editStatus),
  leaveStatus: getCell(row, columns.leaveStatus)
  }),
};
    
console.log("ตรวจสอบสถานะการลา:", {
  code: record.code,
  leaveStatus: record.leaveStatus,
  dayType: record.dayType
});

    record.status = getStatus(record);
record.extraStatuses = [];

const inExists = hasTime(record.scanIn);
const outExists = hasTime(record.scanOut);

if (inExists && !outExists) {
  if (record.status !== "noOut") {
    record.extraStatuses.push("noOut");
  }
}

console.log("ตรวจสอบข้อมูลพนักงาน:", {
  code: record.code,
  name: record.name,
  date: record.date,
  dayType: record.dayType,
  scanIn: record.scanIn,
  scanOut: record.scanOut,
  inExists: hasTime(record.scanIn),
  outExists: hasTime(record.scanOut),
  status: record.status,
rawScanIn: record.scanIn,
rawScanOut: record.scanOut
});
    if (record.status === "absent") {
  console.log("พบพนักงานที่ถูกจัดเป็นขาดงาน:", {
    code: record.code,
    name: record.name,
    date: record.date,
    dayType: record.dayType,
    scanIn: record.scanIn,
    scanOut: record.scanOut,
    inExists: hasTime(record.scanIn),
    outExists: hasTime(record.scanOut)
  });
}
    allRecords.push(record);
    console.log("จำนวนข้อมูลใน allRecords:", allRecords.length);
    if (record.requestAlert) {
  console.log("พบคำขอที่ต้องแจ้งเตือน:", {
    รหัสพนักงาน: record.code,
    ชื่อ: record.name,
    วันที่: record.date,
    ประเภท: record.requestAlert,
    รายละเอียด: record.editReason || record.leaveDetail,
    สถานะเวลา: record.editStatus,
    สถานะลา: record.leaveStatus
  });
}
  }
 
console.log("จำนวนรายชื่อที่นำเข้า:", allRecords.length);
console.log("ตัวอย่างรายชื่อ:", allRecords.slice(0, 3));
  console.log(
  "สถานะแก้ไขเวลาที่พบ:",
  [...new Set(allRecords.map(r =>
    String(r.editStatus ?? "").trim()
  ).filter(Boolean))]
);

console.log(
  "สถานะอนุมัติลาที่พบ:",
  [...new Set(allRecords.map(r =>
    String(r.leaveStatus ?? "").trim()
  ).filter(Boolean))]
);

console.log(
  "ประเภทการลาที่พบ:",
  [...new Set(allRecords.map(r =>
    String(r.leaveDetail ?? "").trim()
  ).filter(Boolean))]
);
  renderDashboard();
  renderAbsenceSummary();
  renderTables();
  await sendAttendanceAlerts();
}


  function showMessage(message) {
    const target = $("alertTable");

    if (target) {
      const container =
        target.tagName === "TABLE"
          ? target.querySelector("tbody") || target
          : target;

      container.innerHTML = `
        <tr>
          <td colspan="8">${escapeHTML(message)}</td>
        </tr>
      `;
    } else {
      console.error(message);
    }
  }



function drawAttendancePieChart(normal, absent, noIn, noOut) {
  const canvas = $("attendancePieChart");
  if (!canvas) return;

  const ctx = canvas.getContext("2d");
  const width = canvas.clientWidth || 300;
  const height = 285;
  const dpr = window.devicePixelRatio || 1;

  canvas.width = width * dpr;
  canvas.height = height * dpr;
  canvas.style.width = "100%";
  canvas.style.height = height + "px";

  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, width, height);

  const data = [
    { label: "ปกติ", value: normal, color: "#22c55e" },
    { label: "ขาดงาน", value: absent, color: "#ef4444" },
    { label: "ไม่มีเวลาเข้า", value: noIn, color: "#f59e0b" },
    { label: "ไม่มีเวลาออก", value: noOut, color: "#3b82f6" }
  ];

  const total = data.reduce((sum, item) => sum + item.value, 0);

  const centerX = width / 2;
  const centerY = 112;
  const radius = Math.min(width * 0.23, 86);
  const lineWidth = 25;

  // วงแหวนพื้นหลัง
  ctx.beginPath();
  ctx.arc(centerX, centerY, radius, 0, Math.PI * 2);
  ctx.strokeStyle = "#edf2f7";
  ctx.lineWidth = lineWidth;
  ctx.stroke();

  // วาดกราฟ
  if (total > 0) {
    let startAngle = -Math.PI / 2;

    data.forEach(item => {
      if (item.value <= 0) return;

      const angle = item.value / total * Math.PI * 2;

      ctx.beginPath();
      ctx.arc(
        centerX,
        centerY,
        radius,
        startAngle,
        startAngle + angle
      );

      ctx.strokeStyle = item.color;
      ctx.lineWidth = lineWidth;
      ctx.lineCap = "round";
      ctx.stroke();

      startAngle += angle;
    });
  }

  // ตัวเลขกลางวง
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";

  ctx.fillStyle = "#94a3b8";
  ctx.font = "12px Arial, Tahoma, sans-serif";
  ctx.fillText("ทั้งหมด", centerX, centerY - 14);

  ctx.fillStyle = "#172b4d";
  ctx.font = "bold 27px Arial, Tahoma, sans-serif";
  ctx.fillText(total.toLocaleString("th-TH"), centerX, centerY + 15);

  if (total === 0) {
    ctx.fillStyle = "#94a3b8";
    ctx.font = "12px Arial, Tahoma, sans-serif";
    ctx.fillText("ยังไม่มีข้อมูล", centerX, centerY + 48);
  }

  // คำอธิบายสีและเปอร์เซ็นต์
  const legendStartY = 235;
  const colWidth = width / 2;

  data.forEach((item, index) => {
    const col = index % 2;
    const row = Math.floor(index / 2);

    const x = col * colWidth + 12;
    const y = legendStartY + row * 27;
    const percent = total > 0
      ? ((item.value / total) * 100).toFixed(1)
      : "0.0";

    ctx.beginPath();
    ctx.arc(x + 6, y - 4, 5, 0, Math.PI * 2);
    ctx.fillStyle = item.color;
    ctx.fill();

    ctx.textAlign = "left";
    ctx.textBaseline = "middle";
    ctx.font = "11px Arial, Tahoma, sans-serif";
    ctx.fillStyle = "#475569";

    ctx.fillText(
      `${item.label} ${item.value.toLocaleString("th-TH")} (${percent}%)`,
      x + 17,
      y - 4
    );
  });
}




function drawAttendanceBarChart(normal, absent, noIn, noOut) {
  const canvas = $("attendanceBarChart");
  if (!canvas) return;

  const ctx = canvas.getContext("2d");
  const width = canvas.clientWidth || 300;
  const height = 285;
  const dpr = window.devicePixelRatio || 1;

  canvas.width = width * dpr;
  canvas.height = height * dpr;
  canvas.style.width = "100%";
  canvas.style.height = height + "px";

  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, width, height);

  const data = [
    { label: "ปกติ", value: normal, color: "#22c55e" },
    { label: "ขาดงาน", value: absent, color: "#ef4444" },
    { label: "ไม่มีเข้า", value: noIn, color: "#f59e0b" },
    { label: "ไม่มีออก", value: noOut, color: "#3b82f6" }
  ];

  const maxValue = Math.max(...data.map(item => item.value), 1);
  const chartTop = 25;
  const chartBottom = 215;
  const chartHeight = chartBottom - chartTop;

  const barWidth = Math.min(52, width * 0.13);
  const gap = (width - barWidth * 4) / 5;

  // เส้นฐานกราฟ
  ctx.beginPath();
  ctx.moveTo(10, chartBottom);
  ctx.lineTo(width - 10, chartBottom);
  ctx.strokeStyle = "#e2e8f0";
  ctx.lineWidth = 1;
  ctx.stroke();

  // วาดแท่งกราฟ
  data.forEach((item, index) => {
    const x = gap + index * (barWidth + gap);
    const barHeight = item.value > 0
      ? Math.max((item.value / maxValue) * (chartHeight - 25), 3)
      : 0;

    const y = chartBottom - barHeight;

    if (barHeight > 0) {
      const radius = Math.min(8, barWidth / 2);

      ctx.beginPath();
      ctx.moveTo(x, chartBottom);
      ctx.lineTo(x, y + radius);
      ctx.quadraticCurveTo(x, y, x + radius, y);
      ctx.lineTo(x + barWidth - radius, y);
      ctx.quadraticCurveTo(
        x + barWidth,
        y,
        x + barWidth,
        y + radius
      );
      ctx.lineTo(x + barWidth, chartBottom);
      ctx.closePath();

      ctx.fillStyle = item.color;
      ctx.fill();
    }

    // ตัวเลขบนแท่ง
    ctx.textAlign = "center";
    ctx.textBaseline = "bottom";
    ctx.fillStyle = "#475569";
    ctx.font = "bold 13px Arial, Tahoma, sans-serif";

    ctx.fillText(
      item.value.toLocaleString("th-TH"),
      x + barWidth / 2,
      Math.max(y - 8, 15)
    );

    // ชื่อสถานะ
    ctx.textBaseline = "middle";
    ctx.fillStyle = "#64748b";
    ctx.font = "12px Arial, Tahoma, sans-serif";

    ctx.fillText(
      item.label,
      x + barWidth / 2,
      240
    );
  });
}


 
// นับจำนวนแต่ละสถานะ
function renderDashboard() {
  const total = allRecords.length;

  const normal = allRecords.filter(
    r => r.status === "normal"
  ).length;

  const absenceStatuses = [
    "absent",
    "absent2h",
    "absent3h",
    "absent4h",
    "absent5h",
    "absent6h",
    "absent7h"
  ];

  const absent = allRecords.filter(r => {
    const statuses = [
      r.status,
      ...(Array.isArray(r.extraStatuses)
        ? r.extraStatuses
        : [])
    ];

    return statuses.some(status =>
      absenceStatuses.includes(status)
    );
  }).length;

  const noIn = allRecords.filter(r =>
    r.status === "noIn" ||
    (r.extraStatuses || []).includes("noIn")
  ).length;

  const noOut = allRecords.filter(r =>
    r.status === "noOut" ||
    (r.extraStatuses || []).includes("noOut")
  ).length;

  const missing = noIn + noOut;

  if ($("totalCount")) $("totalCount").textContent = total;
  if ($("normalCount")) $("normalCount").textContent = normal;
  if ($("absentCount")) $("absentCount").textContent = absent;
  if ($("missingCount")) $("missingCount").textContent = missing;

  if ($("alertAbsent")) $("alertAbsent").textContent = absent;
  if ($("alertNoIn")) $("alertNoIn").textContent = noIn;
  if ($("alertNoOut")) $("alertNoOut").textContent = noOut;

  // วาดกราฟจากข้อมูลจริง
  drawAttendancePieChart(normal, absent, noIn, noOut);
  drawAttendanceBarChart(normal, absent, noIn, noOut);
}




function renderAlertTable() {
  const tbody = getTableBody("alertTable");
  if (!tbody) return;

  const table = tbody.closest("table");
  if (!table) return;

  let pagination = $("alertPagination");

  if (!pagination) {
    pagination = document.createElement("div");
    pagination.id = "alertPagination";
    table.insertAdjacentElement("afterend", pagination);
  }

  pagination.style.cssText = `
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: center;
    gap: 12px;
    padding: 16px 0;
  `;

  const allowedStatuses = [
    "absent",
    "absent2h",
    "absent3h",
    "absent4h",
    "absent5h",
    "absent6h",
    "absent7h",
    "noIn",
    "noOut"
  ];

  const alerts = filteredRecords.filter(r => {
    const statuses = [
      r.status,
      ...(Array.isArray(r.extraStatuses)
        ? r.extraStatuses
        : [])
    ];

    return statuses.some(status =>
      allowedStatuses.includes(status)
    );
  });

  if (!alerts.length) {
    tbody.innerHTML = `
      <tr>
        <td colspan="6">ไม่พบรายการแจ้งเตือน</td>
      </tr>
    `;
    pagination.innerHTML = "";
    alertCurrentPage = 1;
    return;
  }

  // เรียงลำดับข้อมูลแจ้งเตือน
  const sortedAlerts = sortAttendanceRecords(alerts, alertSort);

  const totalRecords = sortedAlerts.length;
  const totalPages = Math.ceil(totalRecords / alertPageSize);

  if (alertCurrentPage > totalPages) {
    alertCurrentPage = totalPages;
  }

  const startIndex = (alertCurrentPage - 1) * alertPageSize;
  const endIndex = Math.min(
    startIndex + alertPageSize,
    totalRecords
  );

  const pageAlerts = sortedAlerts.slice(startIndex, endIndex);

  tbody.innerHTML = pageAlerts.map(r => {
    const statuses = [
      r.status,
      ...(Array.isArray(r.extraStatuses)
        ? r.extraStatuses
        : [])
    ];

    return `
      <tr>
        <td>${escapeHTML(r.code)}</td>
        <td>${escapeHTML(r.name)}</td>
        <td>${escapeHTML(r.date || "-")}</td>
        <td>${escapeHTML(r.scanIn || "-")}</td>
        <td>${escapeHTML(r.scanOut || "-")}</td>
        <td>${statusBadge(statuses)}</td>
      </tr>
    `;
  }).join("");

  pagination.innerHTML = `
    <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">

      <label for="alertSortSelect">เรียงตาม:</label>

      <select id="alertSortSelect" style="padding:8px;border-radius:6px;">
        <option value="dateDesc" ${alertSort === "dateDesc" ? "selected" : ""}>วันที่ล่าสุด</option>
        <option value="dateAsc" ${alertSort === "dateAsc" ? "selected" : ""}>วันที่เก่าสุด</option>
        <option value="codeAsc" ${alertSort === "codeAsc" ? "selected" : ""}>รหัสพนักงาน</option>
        <option value="nameAsc" ${alertSort === "nameAsc" ? "selected" : ""}>ชื่อพนักงาน</option>
        <option value="statusAsc" ${alertSort === "statusAsc" ? "selected" : ""}>สถานะ</option>
      </select>

      <span>แสดง ${startIndex + 1}-${endIndex} จาก ${totalRecords} รายการ</span>

      <select id="alertPageSizeSelect" style="padding:8px;border-radius:6px;">
        <option value="20" ${alertPageSize === 20 ? "selected" : ""}>20 รายการ</option>
        <option value="50" ${alertPageSize === 50 ? "selected" : ""}>50 รายการ</option>
        <option value="100" ${alertPageSize === 100 ? "selected" : ""}>100 รายการ</option>
      </select>
    </div>

    <div style="display:flex;align-items:center;gap:6px;">
      <button type="button" id="alertPrevPage"
        class="btn-export"
        ${alertCurrentPage === 1 ? "disabled" : ""}>
        ก่อนหน้า
      </button>

      <span style="padding:8px;">
        หน้า ${alertCurrentPage} / ${totalPages}
      </span>

      <button type="button" id="alertNextPage"
        class="btn-export"
        ${alertCurrentPage === totalPages ? "disabled" : ""}>
        ถัดไป
      </button>
    </div>
  `;

  $("alertSortSelect").addEventListener("change", function () {
    alertSort = this.value;
    alertCurrentPage = 1;
    renderAlertTable();
  });

  $("alertPageSizeSelect").addEventListener("change", function () {
    alertPageSize = Number(this.value);
    alertCurrentPage = 1;
    renderAlertTable();
  });

  $("alertPrevPage").addEventListener("click", function () {
    if (alertCurrentPage > 1) {
      alertCurrentPage--;
      renderAlertTable();
    }
  });

  $("alertNextPage").addEventListener("click", function () {
    if (alertCurrentPage < totalPages) {
      alertCurrentPage++;
      renderAlertTable();
    }
  });
}





  



function renderRecordTable() {
  const tbody = getTableBody("recordTable");
  if (!tbody) return;

  const table = tbody.closest("table");
  if (!table) return;

  
let pagination = $("recordPagination");

const tableWrapper = table.closest(".table-wrapper");

if (!pagination) {
  pagination = document.createElement("div");
  pagination.id = "recordPagination";
}

if (tableWrapper) {
  tableWrapper.insertAdjacentElement("afterend", pagination);
} else {
  table.insertAdjacentElement("afterend", pagination);
}


  pagination.style.cssText = `
    display:flex;
    flex-wrap:wrap;
    justify-content:space-between;
    align-items:center;
    gap:12px;
    padding:16px 0;
  `;

  if (!filteredRecords.length) {
    tbody.innerHTML = `
      <tr><td colspan="7">ไม่พบข้อมูล</td></tr>
    `;
    pagination.innerHTML = "";
    return;
  }

  // เรียงข้อมูลก่อนแบ่งหน้า
  const sortedRecords = sortAttendanceRecords(
    filteredRecords,
    recordSort
  );

  const totalRecords = sortedRecords.length;
  const totalPages = Math.ceil(totalRecords / pageSize);

  if (currentPage > totalPages) currentPage = totalPages;

  const startIndex = (currentPage - 1) * pageSize;
  const endIndex = Math.min(startIndex + pageSize, totalRecords);

  const pageRecords = sortedRecords.slice(startIndex, endIndex);

  tbody.innerHTML = pageRecords.map((r) => {
    let rowClass = "";

    if (r.status === "holiday") {
      rowClass = "holiday-row";
    } else if (r.status === "leaveApproved") {
      rowClass = "leave-approved-row";
    } else if (r.status === "leaveCheck") {
      rowClass = "leave-check-row";
    }

    return `
      <tr class="${rowClass}">
        <td>${escapeHTML(r.code)}</td>
        <td>${escapeHTML(r.name)}</td>
        <td>${escapeHTML(r.department)}</td>
        <td>${escapeHTML(r.date || "-")}</td>
        <td>${escapeHTML(r.scanIn || "-")}</td>
        <td>${escapeHTML(r.scanOut || "-")}</td>
        <td>${statusBadge([r.status, ...(r.extraStatuses || [])])}</td>
      </tr>
    `;
  }).join("");

  pagination.innerHTML = `
    <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
      <label for="recordSortSelect">เรียงตาม:</label>
      <select id="recordSortSelect" style="padding:8px;border-radius:6px;">
        <option value="dateDesc" ${recordSort === "dateDesc" ? "selected" : ""}>วันที่ล่าสุด</option>
        <option value="dateAsc" ${recordSort === "dateAsc" ? "selected" : ""}>วันที่เก่าสุด</option>
        <option value="codeAsc" ${recordSort === "codeAsc" ? "selected" : ""}>รหัสพนักงาน</option>
        <option value="nameAsc" ${recordSort === "nameAsc" ? "selected" : ""}>ชื่อพนักงาน</option>
        <option value="statusAsc" ${recordSort === "statusAsc" ? "selected" : ""}>สถานะ</option>
      </select>

      <span>แสดง ${startIndex + 1}-${endIndex} จาก ${totalRecords} รายการ</span>

      <select id="pageSizeSelect" style="padding:8px;border-radius:6px;">
        <option value="20" ${pageSize === 20 ? "selected" : ""}>20 รายการ</option>
        <option value="50" ${pageSize === 50 ? "selected" : ""}>50 รายการ</option>
        <option value="100" ${pageSize === 100 ? "selected" : ""}>100 รายการ</option>
      </select>
    </div>

    <div style="display:flex;align-items:center;gap:6px;">
      <button type="button" id="prevPage" class="btn-export"
        ${currentPage === 1 ? "disabled" : ""}>ก่อนหน้า</button>

      <span style="padding:8px;">หน้า ${currentPage} / ${totalPages}</span>

      <button type="button" id="nextPage" class="btn-export"
        ${currentPage === totalPages ? "disabled" : ""}>ถัดไป</button>
    </div>
  `;

  $("recordSortSelect").addEventListener("change", function () {
    recordSort = this.value;
    currentPage = 1;
    renderRecordTable();
  });

  $("pageSizeSelect").addEventListener("change", function () {
    pageSize = Number(this.value);
    currentPage = 1;
    renderRecordTable();
  });

  $("prevPage").addEventListener("click", function () {
    if (currentPage > 1) {
      currentPage--;
      renderRecordTable();
    }
  });

  $("nextPage").addEventListener("click", function () {
    if (currentPage < totalPages) {
      currentPage++;
      renderRecordTable();
    }
  });
}


  // =====================================
  // ระบบสรุปขาดงานรายบุคคล
  // =====================================

  function getAbsenceDateValue(value) {
    if (!value) return 0;

    const text = String(value).trim();
    const match = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);

    if (match) {
      let year = Number(match[3]);
      if (year > 2400) year -= 543;

      return new Date(
        year,
        Number(match[2]) - 1,
        Number(match[1])
      ).getTime();
    }

    return Date.parse(text) || 0;
  }

  
function getAbsenceSummary() {
  const employees = new Map();

  const absenceStatuses = [
    "absent",
    "absent2h",
    "absent3h",
    "absent4h",
    "absent5h",
    "absent6h",
    "absent7h"
  ];

  allRecords.forEach(record => {
    const code = String(record.code || "").trim();
    if (!code) return;

    if (!employees.has(code)) {
      employees.set(code, {
        code: code,
        name: String(record.name || "").trim(),
        dates: new Map()
      });
    }

    const employee = employees.get(code);

    if (!employee.name && record.name) {
      employee.name = String(record.name).trim();
    }

    const statuses = [
      record.status,
      ...(Array.isArray(record.extraStatuses)
        ? record.extraStatuses
        : [])
    ];

    const hasAbsence = statuses.some(status =>
      absenceStatuses.includes(
        String(status || "").trim().toLowerCase()
      )
    );

    if (hasAbsence && record.date) {
      const date = String(record.date).trim();
      const timestamp = getAbsenceDateValue(date);
      const key = timestamp ? String(timestamp) : date;

      if (!employee.dates.has(key)) {
        employee.dates.set(key, date);
      }
    }
  });

  return Array.from(employees.values())
    .map(employee => ({
      code: employee.code,
      name: employee.name || "-",
      count: employee.dates.size,
      dates: Array.from(employee.dates.values())
    }))
    .filter(employee => employee.count > 0)
    .sort((a, b) => b.count - a.count);
}

function renderAbsenceSummary() {
  const tbody = $("absenceSummaryTable");
  const total = $("absenceEmployeeCount");
  const pagination = $("absencePagination");

  if (!tbody) return;

  const summary = getAbsenceSummary();
  const totalEmployees = summary.length;

  const totalPages = Math.max(
    1,
    Math.ceil(totalEmployees / absencePageSize)
  );

  if (absenceCurrentPage > totalPages) {
    absenceCurrentPage = totalPages;
  }

  if (absenceCurrentPage < 1) {
    absenceCurrentPage = 1;
  }

  if (total) {
    total.textContent = totalEmployees;
  }

  if (!totalEmployees) {
    tbody.innerHTML = `
      <tr>
        <td colspan="4">ไม่พบข้อมูลพนักงาน</td>
      </tr>
    `;
    if (pagination) pagination.innerHTML = "";
    return;
  }

  const startIndex =
    (absenceCurrentPage - 1) * absencePageSize;

  const pageData = summary.slice(
    startIndex,
    startIndex + absencePageSize
  );

  tbody.innerHTML = pageData.map(employee => `
    <tr>
      <td>${escapeHTML(employee.code)}</td>
      <td>${escapeHTML(employee.name)}</td>
      <td>${employee.count} วัน</td>
      <td>${escapeHTML(
        employee.dates.map(date =>
          Number(date.split("/")[0])
        ).join(", ") || "-"
      )}</td>
    </tr>
  `).join("");

  if (pagination) {
    pagination.innerHTML = `
      <div class="absence-pagination-controls">
        <button type="button"
          id="absencePrevPage"
          ${absenceCurrentPage === 1 ? "disabled" : ""}>
          ← ก่อนหน้า
        </button>

        <span>
          หน้า ${absenceCurrentPage} / ${totalPages}
          (แสดง ${startIndex + 1}–${Math.min(
            startIndex + absencePageSize,
            totalEmployees
          )} จาก ${totalEmployees} คน)
        </span>

        <button type="button"
          id="absenceNextPage"
          ${absenceCurrentPage === totalPages ? "disabled" : ""}>
          หน้าถัดไป →
        </button>
      </div>
    `;

    const prev = $("absencePrevPage");
    const next = $("absenceNextPage");

    if (prev) {
      prev.addEventListener("click", function () {
        if (absenceCurrentPage > 1) {
          absenceCurrentPage--;
          renderAbsenceSummary();
        }
      });
    }

    if (next) {
      next.addEventListener("click", function () {
        if (absenceCurrentPage < totalPages) {
          absenceCurrentPage++;
          renderAbsenceSummary();
        }
      });
    }
  }
}

  function sortAttendanceRecords(records, sortType) {
  const sorted = [...records];

  switch (sortType) {
    case "dateAsc":
      return sorted.sort((a, b) =>
        getAttendanceDateValue(a.date) -
        getAttendanceDateValue(b.date)
      );

    case "dateDesc":
      return sorted.sort((a, b) =>
        getAttendanceDateValue(b.date) -
        getAttendanceDateValue(a.date)
      );

    case "codeAsc":
      return sorted.sort((a, b) =>
        String(a.code || "").localeCompare(
          String(b.code || ""),
          "th"
        )
      );

    case "nameAsc":
      return sorted.sort((a, b) =>
        String(a.name || "").localeCompare(
          String(b.name || ""),
          "th"
        )
      );

    case "statusAsc":
      return sorted.sort((a, b) =>
        String(a.status || "").localeCompare(
          String(b.status || ""),
          "th"
        )
      );

    default:
      return sorted;
  }
}


function getAttendanceDateValue(date) {
  if (!date) return 0;

  const text = String(date).trim();

  // รองรับวันที่ DD/MM/YYYY หรือ DD-MM-YYYY
  const dmy = text.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);

  if (dmy) {
    const day = Number(dmy[1]);
    const month = Number(dmy[2]);
    let year = Number(dmy[3]);

    if (year > 2400) year -= 543;

    const parsed = new Date(year, month - 1, day);

    if (
      parsed.getFullYear() === year &&
      parsed.getMonth() === month - 1 &&
      parsed.getDate() === day
    ) {
      return parsed.getTime();
    }
  }

  // รองรับวันที่ YYYY-MM-DD
  const iso = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);

  if (iso) {
    let year = Number(iso[1]);
    if (year > 2400) year -= 543;

    return new Date(
      year,
      Number(iso[2]) - 1,
      Number(iso[3])
    ).getTime();
  }

  return 0;
}

 function renderTables() {
  applyFilters();
  renderAlertTable();
}

  // ค้นหาและกรองข้อมูล
  
function applyFilters() {
  const search = $("searchInput");
  const filter = $("statusFilter");
  const dateFrom = $("dateFrom");
  const dateTo = $("dateTo");

  const keyword = search
    ? search.value.trim().toLowerCase()
    : "";

  const selectedStatus = filter ? filter.value : "";

  const fromDate = dateFrom ? dateFrom.value : "";
  const toDate = dateTo ? dateTo.value : "";

  function convertDate(value) {
    if (!value) return "";

    const text = String(value).trim();

    // รูปแบบ DD/MM/YYYY
    const match = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);

    if (match) {
      let year = Number(match[3]);

      // รองรับปี พ.ศ.
      if (year > 2400) year -= 543;

      return `${year}-${String(match[2]).padStart(2, "0")}-${String(match[1]).padStart(2, "0")}`;
    }

    // รูปแบบ YYYY-MM-DD
    const iso = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);

    if (iso) {
      let year = Number(iso[1]);
      if (year > 2400) year -= 543;

      return `${year}-${String(iso[2]).padStart(2, "0")}-${String(iso[3]).padStart(2, "0")}`;
    }

    return "";
  }

  filteredRecords = allRecords.filter((r) => {
    const searchable = [
      r.code,
      r.name,
      r.department,
      r.date
    ].join(" ").toLowerCase();

    const matchesSearch = searchable.includes(keyword);

   const matchesStatus =
  !selectedStatus ||
  (statusInfo[r.status] && statusInfo[r.status].label === selectedStatus);

    const recordDate = convertDate(r.date);

    const matchesFrom =
      !fromDate || (recordDate && recordDate >= fromDate);

    const matchesTo =
      !toDate || (recordDate && recordDate <= toDate);

    return (
      matchesSearch &&
      matchesStatus &&
      matchesFrom &&
      matchesTo
    );
  });
  currentPage = 1;
  renderRecordTable();
}


  
function setupFilters() {
  const search = $("searchInput");
  const filter = $("statusFilter");
  const dateFrom = $("dateFrom");
  const dateTo = $("dateTo");
  const clearButton = $("clearFilters");

  if (search) {
    search.addEventListener("input", applyFilters);
  }

  if (filter) {
    filter.addEventListener("change", applyFilters);
  }

  if (dateFrom) {
    dateFrom.addEventListener("change", applyFilters);
  }

  if (dateTo) {
    dateTo.addEventListener("change", applyFilters);
  }

  if (clearButton) {
    clearButton.addEventListener("click", function () {
      if (search) search.value = "";
      if (filter) filter.value = "";
      if (dateFrom) dateFrom.value = "";
      if (dateTo) dateTo.value = "";

      applyFilters();
    });
  }
}

  // เลือกไฟล์ Excel
 
function setupExcelImport() {
  const input = document.getElementById("excelFile");
  const fileName = document.getElementById("fileName");

  if (!input) {
    console.error("ไม่พบช่องเลือกไฟล์ excelFile");
    return;
  }

  input.addEventListener("change", async function () {
    const file = this.files && this.files[0];

    if (!file) return;

    // แสดงชื่อไฟล์ทันที
    if (fileName) {
      fileName.textContent = "กำลังอ่านไฟล์: " + file.name;
    }

    console.log("เลือกไฟล์แล้ว:", file.name);

    try {
      await importExcel(file);

      if (fileName) {
        fileName.textContent = "นำเข้าสำเร็จ: " + file.name;
      }

      console.log("นำเข้า Excel สำเร็จ");
      renderRequestAlertTable();
    } catch (error) {
      console.error("นำเข้า Excel ไม่สำเร็จ:", error);

      if (fileName) {
        fileName.textContent = "เกิดข้อผิดพลาด: " + error.message;
      }
    }
  });
}




function setupExport() {
  const button = $("exportBtn");

  if (!button) {
    console.warn("ไม่พบปุ่ม exportBtn");
    return;
  }

  button.addEventListener("click", async function () {
    try {
      await loadExcelLibrary();

      // สถานะที่ต้องการส่งออก
      const allowedStatuses = [
        "absent",
        "absent2h",
        "absent3h",
        "absent4h",
        "absent5h",
        "absent6h",
        "absent7h",
        "noIn",
        "noOut"
      ];

      const alerts = filteredRecords.filter(record => {
        const statuses = [
          record.status,
          ...(Array.isArray(record.extraStatuses)
            ? record.extraStatuses
            : [])
        ];

        return statuses.some(status =>
          allowedStatuses.includes(status)
        );
      });

      if (alerts.length === 0) {
        showMessage("ไม่มีรายการแจ้งเตือนสำหรับส่งออก");
        return;
      }

      const data = [
        [
          "รหัสพนักงาน",
          "ชื่อ - นามสกุล",
          "วันที่ทำงาน",
          "เวลาเข้า",
          "เวลาออก",
          "สถานะ"
        ],
        ...alerts.map(record => {
          const statuses = [
            record.status,
            ...(Array.isArray(record.extraStatuses)
              ? record.extraStatuses
              : [])
          ].filter(status =>
            allowedStatuses.includes(status)
          );

          const labels = statuses.map(status =>
            statusInfo[status]?.label || status
          );

          return [
            record.code,
            record.name,
            record.date,
            record.scanIn || "-",
            record.scanOut || "-",
            labels.join(" + ")
          ];
        })
      ];

      const worksheet = XLSX.utils.aoa_to_sheet(data);
      const workbook = XLSX.utils.book_new();

      XLSX.utils.book_append_sheet(
        workbook,
        worksheet,
        "รายการแจ้งเตือน"
      );

      XLSX.writeFile(
        workbook,
        "Attendance_Alerts_Filtered.xlsx"
      );

      showMessage("ส่งออก Excel สำเร็จ");

    } catch (error) {
      console.error(error);
      showMessage("ส่งออกไฟล์ไม่สำเร็จ: " + error.message);
    }
  });
}



  // รองรับทั้งกรณี CodePen โหลด JS ก่อนหรือหลัง HTML
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init, { once: true });
  } else {
    init();
  }

})();

// =====================================
// LINE ADMIN - จัดการคำขอลงทะเบียน
// =====================================

(function () {
  "use strict";

  const LINE_API = "https://attendance-line-bot-rh67.onrender.com";

  let adminPassword = "";
  window.lineAdminPassword = "";

  const $ = (id) => document.getElementById(id);

  function showLineMessage(message) {
    const box = $("lineAdminMessage");
    if (box) box.textContent = message;
  }

  // โหลดคำขอลงทะเบียน
  async function loadLineRequests() {
    if (!adminPassword) {
      showLineMessage("กรุณาเข้าสู่ระบบผู้ดูแลก่อน");
      return;
    }

    showLineMessage("กำลังโหลดคำขอลงทะเบียน...");

    try {
      const response = await fetch(
        LINE_API + "/api/admin/line-requests",
        {
          method: "GET",
          headers: {
            "X-Admin-Password": adminPassword
          }
        }
      );

      const result = await response.json();

      if (!response.ok || !result.success) {
        throw new Error(result.message || "ไม่สามารถโหลดข้อมูลได้");
      }

      renderLineRequests(result.requests || []);

    } catch (error) {
      showLineMessage("เกิดข้อผิดพลาด: " + error.message);
    }
  }

  // แสดงข้อมูลในตาราง
  function renderLineRequests(requests) {
    const tbody = $("lineRequestTable");
    if (!tbody) return;

    tbody.replaceChildren();

    if (requests.length === 0) {
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = 5;
      td.className = "empty";
      td.textContent = "ไม่มีคำขอลงทะเบียน";
      tr.appendChild(td);
      tbody.appendChild(tr);

      showLineMessage("โหลดข้อมูลสำเร็จ");
      return;
    }

    requests.forEach((item) => {
      const tr = document.createElement("tr");

      const values = [
        item.employeeCode || "-",
        item.employeeName || "ไม่พบข้อมูลพนักงาน",
        item.requestDate || "-",
        item.status || "รอตรวจสอบ"
      ];

      values.forEach((value) => {
        const td = document.createElement("td");
        td.textContent = value;
        tr.appendChild(td);
      });

      const actionCell = document.createElement("td");

      if (item.status === "รอตรวจสอบ") {
        const approveBtn = document.createElement("button");
        approveBtn.type = "button";
        approveBtn.textContent = "อนุมัติ";
        approveBtn.className = "btn-export";

        approveBtn.addEventListener("click", () => {
          updateLineRequest(item.rowNumber, "approve");
        });

        const rejectBtn = document.createElement("button");
        rejectBtn.type = "button";
        rejectBtn.textContent = "ปฏิเสธ";
        rejectBtn.className = "btn-export";
        rejectBtn.style.marginLeft = "6px";

        rejectBtn.addEventListener("click", () => {
          updateLineRequest(item.rowNumber, "reject");
        });

        actionCell.append(approveBtn, rejectBtn);
      } else {
        actionCell.textContent = "-";
      }

      tr.appendChild(actionCell);
      tbody.appendChild(tr);
    });

    showLineMessage("โหลดคำขอสำเร็จ " + requests.length + " รายการ");
  }

  // อนุมัติหรือปฏิเสธคำขอ
  async function updateLineRequest(rowNumber, action) {
    const actionText = action === "approve" ? "อนุมัติ" : "ปฏิเสธ";

    if (!confirm("ยืนยันการ" + actionText + "คำขอนี้หรือไม่?")) {
      return;
    }

    showLineMessage("กำลังดำเนินการ...");

    try {
      const response = await fetch(
        LINE_API + "/api/admin/line-requests/" +
          encodeURIComponent(rowNumber) + "/" + action,
        {
          method: "POST",
          headers: {
            "X-Admin-Password": adminPassword
          }
        }
      );

      const result = await response.json();

      if (!response.ok || !result.success) {
        throw new Error(result.message || "ดำเนินการไม่สำเร็จ");
      }

      showLineMessage("ดำเนินการ" + actionText + "สำเร็จ");
      await loadLineRequests();

    } catch (error) {
      showLineMessage("เกิดข้อผิดพลาด: " + error.message);
    }
  }

  // เข้าสู่ระบบผู้ดูแล
function loginLineAdmin() {
  const password = $("adminPassword")?.value.trim();

  if (!password) {
    showLineMessage("กรุณากรอกรหัสผ่านผู้ดูแล");
    return;
  }

  adminPassword = password;
  window.lineAdminPassword = password;

  showLineMessage("เข้าสู่ระบบแล้ว กำลังโหลดข้อมูล...");
  loadLineRequests();
}

 // ผูกปุ่ม ไม่ว่าจะโหลด JS ก่อนหรือหลัง HTML
function initLineAdmin() {
  $("loginLineAdminBtn")?.addEventListener("click", loginLineAdmin);
  $("loadLineRequestsBtn")?.addEventListener("click", loadLineRequests);
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", initLineAdmin, { once: true });
} else {
  initLineAdmin();
}

})();

// =====================================
// ส่งข้อความทดสอบ LINE
// =====================================


(function () {
  "use strict";

  function initTestLine() {
    const sendButton = document.getElementById("sendTestLineBtn");
    const employeeInput = document.getElementById("testEmployeeCode");
    const messageBox = document.getElementById("testLineMessage");

    if (!sendButton || !employeeInput || !messageBox) {
      console.warn("ไม่พบองค์ประกอบสำหรับส่งข้อความทดสอบ LINE");
      return;
    }

    sendButton.addEventListener("click", async function () {
      const employeeCode = employeeInput.value.trim();

      if (!employeeCode) {
        messageBox.textContent = "กรุณากรอกรหัสพนักงาน";
        return;
      }

      const passwordInput = document.getElementById("adminPassword");
      const password = passwordInput?.value.trim();

      if (!password) {
        messageBox.textContent =
          "กรุณากรอกรหัสผ่านผู้ดูแลในส่วนจัดการลงทะเบียน LINE ก่อน";
        return;
      }

      sendButton.disabled = true;
      sendButton.textContent = "กำลังส่ง...";
      messageBox.textContent = "กำลังส่งข้อความไปยัง LINE...";

      try {
        const response = await fetch(
          "https://attendance-line-bot-rh67.onrender.com/api/admin/send-test-message",
          {
            method: "POST",
            headers: {
              "Content-Type": "application/json",
              "X-Admin-Password": password
            },
            body: JSON.stringify({
              employeeCode: employeeCode
            })
          }
        );

        const result = await response.json();

        if (!response.ok || !result.success) {
          throw new Error(result.message || "ส่งข้อความไม่สำเร็จ");
        }

        messageBox.textContent = "✅ " + result.message;

      } catch (error) {
        messageBox.textContent = "❌ " + error.message;
      } finally {
        sendButton.disabled = false;
        sendButton.textContent = "ส่งข้อความทดสอบ";
      }
    });
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", initTestLine, {
      once: true
    });
  } else {
    initTestLine();
  }
})();

