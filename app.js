/* ============================================================
 * 面试预约安排查看器
 * 依赖：SheetJS(xlsx) + jQuery
 * ============================================================ */

/* ------------------------------------------------------------
 * 节假日 / 调休 数据
 * holidayMap: "YYYY-M-D" -> 节假日名称（放假）
 * workMap:    "YYYY-M-D" -> true（周末但需上班的调休日）
 * 如需更新年份，直接在此对象中增删即可。
 * ------------------------------------------------------------ */
const HOLIDAYS = {
  // ===== 2024 =====
  "2024-1-1": "元旦",
  "2024-2-10": "春节", "2024-2-11": "春节", "2024-2-12": "春节",
  "2024-2-13": "春节", "2024-2-14": "春节", "2024-2-15": "春节",
  "2024-2-16": "春节", "2024-2-17": "春节",
  "2024-4-4": "清明", "2024-4-5": "清明", "2024-4-6": "清明",
  "2024-5-1": "劳动节", "2024-5-2": "劳动节", "2024-5-3": "劳动节",
  "2024-5-4": "劳动节", "2024-5-5": "劳动节",
  "2024-6-10": "端午",
  "2024-9-15": "中秋", "2024-9-16": "中秋", "2024-9-17": "中秋",
  "2024-10-1": "国庆", "2024-10-2": "国庆", "2024-10-3": "国庆",
  "2024-10-4": "国庆", "2024-10-5": "国庆", "2024-10-6": "国庆",
  "2024-10-7": "国庆",
  // 2024 调休上班（周末补班）
  "2024-2-4": "班", "2024-2-18": "班", "2024-4-7": "班",
  "2024-4-28": "班", "2024-5-11": "班", "2024-9-14": "班",
  "2024-9-29": "班", "2024-10-12": "班",

  // ===== 2025 =====
  "2025-1-1": "元旦",
  "2025-1-28": "春节", "2025-1-29": "春节", "2025-1-30": "春节",
  "2025-1-31": "春节", "2025-2-1": "春节", "2025-2-2": "春节",
  "2025-2-3": "春节", "2025-2-4": "春节",
  "2025-4-4": "清明", "2025-4-5": "清明", "2025-4-6": "清明",
  "2025-5-1": "劳动节", "2025-5-2": "劳动节", "2025-5-3": "劳动节",
  "2025-5-4": "劳动节", "2025-5-5": "劳动节",
  "2025-5-31": "端午", "2025-6-1": "端午", "2025-6-2": "端午",
  "2025-10-1": "国庆中秋", "2025-10-2": "国庆中秋", "2025-10-3": "国庆中秋",
  "2025-10-4": "国庆中秋", "2025-10-5": "国庆中秋", "2025-10-6": "国庆中秋",
  "2025-10-7": "国庆中秋", "2025-10-8": "国庆中秋",
  // 2025 调休上班
  "2025-1-26": "班", "2025-2-8": "班", "2025-4-27": "班",
  "2025-9-28": "班", "2025-10-11": "班",

  // ===== 2026 =====
  "2026-1-1": "元旦", "2026-1-2": "元旦", "2026-1-3": "元旦",
  "2026-2-15": "春节", "2026-2-16": "春节", "2026-2-17": "春节",
  "2026-2-18": "春节", "2026-2-19": "春节", "2026-2-20": "春节",
  "2026-2-21": "春节", "2026-2-22": "春节",
  "2026-4-4": "清明", "2026-4-5": "清明", "2026-4-6": "清明",
  "2026-5-1": "劳动节", "2026-5-2": "劳动节", "2026-5-3": "劳动节",
  "2026-5-4": "劳动节", "2026-5-5": "劳动节",
  "2026-6-19": "端午", "2026-6-20": "端午", "2026-6-21": "端午",
  "2026-9-25": "中秋", "2026-9-26": "中秋", "2026-9-27": "中秋",
  "2026-10-1": "国庆", "2026-10-2": "国庆", "2026-10-3": "国庆",
  "2026-10-4": "国庆", "2026-10-5": "国庆", "2026-10-6": "国庆",
  "2026-10-7": "国庆",
  // 2026 调休上班
  "2026-2-14": "班", "2026-2-28": "班", "2026-9-19": "班",
  "2026-9-20": "班", "2026-10-10": "班"
};

/* 全局状态 */
let APPOINTMENTS = [];          // 解析后的预约数据
let MONTHS = [];                // 需要展示的月份 [{y, m}]
let currentIndex = 0;           // 当前滚动到的月份索引（用于上/下月按钮）

/* ------------------------------------------------------------
 * 工具函数
 * ------------------------------------------------------------ */
function pad(n) { return n < 10 ? "0" + n : "" + n; }

// 注意：HOLIDAYS 数据中的键使用“不补零”的格式（如 "2024-10-1"），
// 因此 dateKey 也必须返回相同格式，否则节假日/调休无法匹配显示。
function dateKey(y, m, d) { return y + "-" + m + "-" + d; }

// 将 Excel 时间（序列号小数，如 0.5 = 12:00）或字符串格式化为 HH:MM
function formatTime(val) {
  if (val == null) return "—";
  // 数字：Excel 时间小数
  if (typeof val === "number") {
    if (val < 0 || val >= 1) return String(val); // 非时间小数，原样返回
    const totalMinutes = Math.round(val * 24 * 60);
    const hh = Math.floor(totalMinutes / 60);
    const mm = totalMinutes % 60;
    return pad(hh) + ":" + pad(mm);
  }
  const s = String(val).trim();
  if (!s) return "—";
  // 已是 HH:MM(:SS) 或含中文/冒号的时间，原样返回
  if (/^\d{1,2}[:：]\d{1,2}([:：]\d{1,2})?$/.test(s)) return s;
  if (/[时分：:]/.test(s)) return s;
  // 尝试解析为时间
  const t = new Date("1899-12-30T" + s);
  if (!isNaN(t.getTime())) {
    return pad(t.getHours()) + ":" + pad(t.getMinutes());
  }
  return s;
}

// 将 Excel 日期序列号或字符串解析为 Date
function parseDate(val) {
  if (val == null) return null;
  if (typeof val === "number") {
    // Excel 序列号（1900 日期系统）
    const base = new Date(1899, 11, 30);
    base.setDate(base.getDate() + val);
    return base;
  }
  const s = String(val).trim();
  if (!s) return null;
  // 尝试多种格式
  let m = s.match(/^(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})[-/月.](\d{1,2})[-/日.](\d{4})/);
  if (m) return new Date(+m[3], +m[1] - 1, +m[2]);
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function isWeekend(y, m, d) {
  const wd = new Date(y, m - 1, d).getDay();
  return wd === 0 || wd === 6;
}

/* ------------------------------------------------------------
 * 解析 XLSX
 * ------------------------------------------------------------ */
function handleFile(file) {
  const reader = new FileReader();
  reader.onload = function (e) {
    try {
      const wb = XLSX.read(e.target.result, { type: "array" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
      APPOINTMENTS = normalizeRows(rows);
      if (APPOINTMENTS.length === 0) {
        alert("未解析到有效数据，请检查文件列名。");
        return;
      }
      buildMonths();
      render();
    } catch (err) {
      alert("解析文件失败：" + err.message);
      console.error(err);
    }
  };
  reader.readAsArrayBuffer(file);
}

// 将表头映射为统一字段
function normalizeRows(rows) {
  const out = [];
  rows.forEach(r => {
    const keys = Object.keys(r);
    const find = (...names) => {
      const k = keys.find(kk => names.some(n => kk.trim().indexOf(n) >= 0));
      return k ? r[k] : "";
    };
    const company = find("公司名称", "公司");
    const place = find("面试地点", "地点");
    const dateRaw = find("预约日期", "日期");
    const time = find("时间");
    const result = find("面试结果", "结果");
    const d = parseDate(dateRaw);
    if (!d) return;
    out.push({
      company: String(company || "—"),
      place: String(place || "—"),
      date: d,
      time: formatTime(time),
      result: String(result || "—")
    });
  });
  return out;
}

// 根据数据范围确定需要展示的月份
function buildMonths() {
  if (APPOINTMENTS.length === 0) { MONTHS = []; return; }
  let min = APPOINTMENTS[0].date, max = APPOINTMENTS[0].date;
  APPOINTMENTS.forEach(a => {
    if (a.date < min) min = a.date;
    if (a.date > max) max = a.date;
  });
  MONTHS = [];
  let y = min.getFullYear(), m = min.getMonth() + 1;
  const ey = max.getFullYear(), em = max.getMonth() + 1;
  while (y < ey || (y === ey && m <= em)) {
    MONTHS.push({ y: y, m: m });
    m++;
    if (m > 12) { m = 1; y++; }
  }
  currentIndex = 0;
}

/* ------------------------------------------------------------
 * 渲染日历
 * ------------------------------------------------------------ */
function render() {
  const $c = $("#calendars");
  $c.empty();
  if (MONTHS.length === 0) {
    $("#emptyTip").show();
    return;
  }
  $("#emptyTip").hide();
  MONTHS.forEach((mo, idx) => {
    $c.append(buildMonthHTML(mo.y, mo.m, idx));
  });
  bindDayEvents();
}

function buildMonthHTML(y, m, idx) {
  const first = new Date(y, m - 1, 1);
  const startWeekday = first.getDay(); // 0=周日
  const daysInMonth = new Date(y, m, 0).getDate();

  // 计算需要展示的上月补位天数（展示整周）
  const prevDays = startWeekday;
  const prevMonthDays = new Date(y, m - 1, 0).getDate();

  let html = '<div class="calendar" data-idx="' + idx + '">';
  html += '<div class="cal-title">' + y + ' 年 ' + m + ' 月</div>';
  html += '<div class="week-row">';
  ["日", "一", "二", "三", "四", "五", "六"].forEach(w => {
    html += "<div>" + w + "</div>";
  });
  html += "</div><div class='days-grid'>";

  // 上月补位
  for (let i = prevDays - 1; i >= 0; i--) {
    const d = prevMonthDays - i;
    const pm = m - 1 <= 0 ? 12 : m - 1;
    const py = m - 1 <= 0 ? y - 1 : y;
    html += dayCell(py, pm, d, true);
  }
  // 本月
  for (let d = 1; d <= daysInMonth; d++) {
    html += dayCell(y, m, d, false);
  }
  // 下月补位，凑满 6 行（42 格）或至少整周
  const total = prevDays + daysInMonth;
  const nextFill = (7 - (total % 7)) % 7;
  for (let i = 1; i <= nextFill; i++) {
    const nm = m + 1 > 12 ? 1 : m + 1;
    const ny = m + 1 > 12 ? y + 1 : y;
    html += dayCell(ny, nm, i, true);
  }
  html += "</div></div>";
  return html;
}

function dayCell(y, m, d, other) {
  const key = dateKey(y, m, d);
  const weekend = isWeekend(y, m, d);
  const holi = HOLIDAYS[key];
  const isWork = holi === "班";
  const isHoliday = holi && holi !== "班";

  // 判断是否为今天
  const now = new Date();
  const isToday = !other && y === now.getFullYear() && m === now.getMonth() + 1 && d === now.getDate();

  let cls = "day";
  if (other) cls += " other-month";
  if (isToday) cls += " today";
  if (weekend && !isWork) cls += " weekend";
  if (isHoliday) cls += " holiday";
  if (isWork) cls += " workday";

  // 当天预约
  const list = APPOINTMENTS.filter(a =>
    a.date.getFullYear() === y && a.date.getMonth() + 1 === m && a.date.getDate() === d
  );
  if (list.length > 0) cls += " has-appoint";

  let tag = "";
  if (isHoliday) tag = '<span class="tag holiday-tag">' + holi + "</span>";
  else if (isWork) tag = '<span class="tag work-tag">班</span>';

  let badge = list.length > 0 ? '<span class="badge">' + list.length + "</span>" : "";

  const dataAttr = list.length > 0
    ? ' data-key="' + key + '"'
    : "";

  return '<div class="' + cls + '"' + dataAttr + '>' +
    '<span class="date-num">' + d + "</span>" +
    tag + badge +
    "</div>";
}

/* ------------------------------------------------------------
 * 事件绑定：悬浮提示 + 点击弹窗
 * ------------------------------------------------------------ */
function bindDayEvents() {
  // 悬浮提示
  $(".day.has-appoint").off("mouseenter mouseleave mousemove")
    .on("mouseenter", function (e) {
      const key = $(this).data("key");
      showTooltip(key, e);
    })
    .on("mousemove", function (e) {
      const key = $(this).data("key");
      positionTooltip(e);
    })
    .on("mouseleave", function () {
      $("#tooltip").hide();
    })
    .on("click", function () {
      const key = $(this).data("key");
      openModal(key);
    });
}

function getListByKey(key) {
  const [y, m, d] = key.split("-").map(Number);
  return APPOINTMENTS.filter(a =>
    a.date.getFullYear() === y && a.date.getMonth() + 1 === m && a.date.getDate() === d
  );
}

function buildTable(list) {
  let t = "<table><thead><tr>" +
    "<th>公司名称</th><th>面试地点</th><th>时间</th><th>面试结果</th>" +
    "</tr></thead><tbody>";
  list.forEach(a => {
    t += "<tr><td>" + esc(a.company) + "</td><td>" + esc(a.place) +
      "</td><td>" + esc(a.time) + "</td><td>" + esc(a.result) + "</td></tr>";
  });
  t += "</tbody></table>";
  return t;
}

function showTooltip(key, e) {
  const list = getListByKey(key);
  const html = '<div class="tt-title">' + key + " 共 " + list.length + " 场面试</div>" +
    buildTable(list);
  const $t = $("#tooltip");
  $t.html(html).show();
  positionTooltip(e);
}

function positionTooltip(e) {
  const $t = $("#tooltip");
  let x = e.clientX + 14;
  let y = e.clientY + 14;
  const w = $t.outerWidth(), h = $t.outerHeight();
  if (x + w > window.innerWidth) x = e.clientX - w - 14;
  if (y + h > window.innerHeight) y = e.clientY - h - 14;
  $t.css({ left: x, top: y });
}

function openModal(key) {
  const list = getListByKey(key);
  $("#modalTitle").text(key + " 当日面试安排（" + list.length + " 场）");
  let html = buildTable(list);
  html += '<div class="modal-foot">' +
    '<button class="route-btn plan-day-btn" data-key="' + key + '">🚇 规划当天路线（优先地铁）</button>' +
    '</div>';
  $("#modalBody").html(html);
  $("#modalMask").show();
}

function esc(s) {
  const amp = String.fromCharCode(38); // "&"
  const map = { 38: "amp", 60: "lt", 62: "gt", 34: "quot" };
  return String(s).replace(/[&<>"]/g, c => amp + map[c.charCodeAt(0)] + ";");
}

/* ------------------------------------------------------------
 * 初始化
 * ------------------------------------------------------------ */
$(function () {
  $("#fileInput").on("change", function () {
    const f = this.files[0];
    if (!f) return;
    $("#fileName").text(f.name);
    handleFile(f);
  });

  $("#modalClose").on("click", () => $("#modalMask").hide());
  $("#modalMask").on("click", function (e) {
    if (e.target === this) $(this).hide();
  });

  // 上/下月按钮：滚动到对应日历
  $("#prevMonth").on("click", () => scrollToMonth(-1));
  $("#nextMonth").on("click", () => scrollToMonth(1));
});

function scrollToMonth(dir) {
  if (MONTHS.length === 0) return;
  currentIndex += dir;
  if (currentIndex < 0) currentIndex = 0;
  if (currentIndex > MONTHS.length - 1) currentIndex = MONTHS.length - 1;
  const $el = $('.calendar[data-idx="' + currentIndex + '"]');
  if ($el.length) {
    $("html, body").animate({ scrollTop: $el.offset().top - 80 }, 300);
  }
}

/* ============================================================
 * 百度地图路线规划（优先地铁）
 * ============================================================ */
const DEFAULT_START = "湖南省长沙市岳麓区下柏家塘A29栋"; // 默认出发地

let bmapReady = false;     // 百度地图 API 是否加载完成
let map = null;            // BMap.Map 实例
let geocoder = null;       // BMap.Geocoder 实例
let startPoint = null;     // 出发地坐标（BMap.Point）
let currentRouteKey = null;// 当前正在规划哪一天（dateKey）

// 百度地图异步加载完成回调（在 index.html 的 script 标签中指定）
function onBaiduMapLoad() {
  bmapReady = true;
  if ($("#routeMask").is(":visible")) initMap();
}

function initMap() {
  if (map || !bmapReady) return;
  map = new BMap.Map("routeMap");
  geocoder = new BMap.Geocoder();
  map.centerAndZoom(new BMap.Point(112.9388, 28.2282), 12); // 默认中心点：长沙
  map.enableScrollWheelZoom(true);
  map.addControl(new BMap.NavigationControl());
}

// 打开路线规划弹窗（key 为某天的 dateKey，缺省为今天）
function openRoutePlan(key) {
  currentRouteKey = key || todayKey();
  const list = getListByKey(currentRouteKey);
  $("#routeTitle").text(currentRouteKey + " 路线规划（优先地铁）");
  $("#routeMask").show();
  if (bmapReady) initMap();
  if (!$("#startInput").val()) $("#startInput").val(DEFAULT_START);
  if (list.length === 0) {
    $("#routeSteps").html('<p class="hint-text">当天没有面试安排，无法规划路线。</p>');
  } else {
    $("#routeSteps").html('<p class="hint-text">已按面试时间排序（共 ' + list.length +
      ' 场），点击「规划路线」开始。</p>');
  }
}

function todayKey() {
  const n = new Date();
  return dateKey(n.getFullYear(), n.getMonth() + 1, n.getDate());
}

// 将 "HH:MM" 转为分钟，用于排序
function timeToMinutes(t) {
  const m = String(t).match(/(\d{1,2})[:：](\d{1,2})/);
  if (!m) return 9999;
  return (+m[1]) * 60 + (+m[2]);
}

// 地址 -> 坐标
function geocode(address) {
  return new Promise((resolve, reject) => {
    if (!geocoder) geocoder = new BMap.Geocoder();
    geocoder.getPoint(address, function (point) {
      if (point) resolve(point);
      else reject(new Error("地址解析失败：" + address));
    });
  });
}

/* ------------------------------------------------------------
 * 百度路线结果兼容访问器
 * 不同 API 版本 / 模块加载情况下，plan / route / step 可能是
 * “带方法的实例”，也可能是“纯数据对象（含 routes/path 等属性）”。
 * 下面统一做兼容：优先方法，其次原始属性，最后兜底。
 * ------------------------------------------------------------ */
function getPlanRoutes(plan) {
  if (!plan) return [];
  if (Array.isArray(plan)) return plan; // plan 本身即 routes 数组
  if (Array.isArray(plan.vg)) return plan.vg;               // 百度实际字段：分段路线
  if (typeof plan.getRoutes === "function") return plan.getRoutes() || [];
  if (typeof plan.getRouteNum === "function") {
    const n = plan.getRouteNum();
    const arr = [];
    for (let i = 0; i < n; i++) arr.push(plan.getRoute(i));
    return arr;
  }
  if (typeof plan.getNumRoutes === "function") {
    const n = plan.getNumRoutes();
    const arr = [];
    for (let i = 0; i < n; i++) arr.push(plan.getRoute(i));
    return arr;
  }
  if (typeof plan.getRoute === "function") {
    const arr = [];
    for (let i = 0; i < 50; i++) {
      const r = plan.getRoute(i);
      if (!r) break;
      arr.push(r);
    }
    if (arr.length) return arr;
  }
  if (Array.isArray(plan.routes)) return plan.routes;
  if (Array.isArray(plan.route)) return plan.route;
  if (Array.isArray(plan.lines)) return plan.lines;
  if (plan.result && Array.isArray(plan.result.routes)) return plan.result.routes;
  return [];
}
// 将任意坐标（BMap.Point 或 {lng,lat}/{lon,lat}）规范化为 BMap.Point
function toBMapPoint(p) {
  if (!p) return null;
  if (p instanceof BMap.Point) return p;
  const lng = (p.lng != null) ? p.lng : p.lon;
  const lat = (p.lat != null) ? p.lat : p.latitude;
  if (lng == null || lat == null) return null;
  return new BMap.Point(Number(lng), Number(lat));
}

function getPlanPath(plan) {
  if (!plan) return [];
  if (Array.isArray(plan)) {
    // 可能是路径点数组，也可能是 routes 数组
    if (plan.length && (plan[0] instanceof BMap.Point ||
        (plan[0] && (plan[0].lng != null || plan[0].lat != null)))) {
      return plan.map(toBMapPoint).filter(Boolean);
    }
    return [];
  }
  // 百度实际：分段在 plan.vg，每段轨迹在 .Ir
  const routes = getPlanRoutes(plan);
  let arr = [];
  routes.forEach(function (r) { arr = arr.concat(getRoutePath(r)); });
  if (arr.length) return arr.map(toBMapPoint).filter(Boolean);
  if (typeof plan.getPath === "function") arr = plan.getPath() || [];
  else if (Array.isArray(plan.path)) arr = plan.path;
  else if (Array.isArray(plan.points)) arr = plan.points;
  else if (plan.result && Array.isArray(plan.result.path)) arr = plan.result.path;
  return arr.map(toBMapPoint).filter(Boolean);
}
// 递归收集数值（跳过坐标类字段与 BMap.Point），用于自动发现时长/距离字段
function findNumbers(obj, pred, depth, out, key) {
  depth = depth || 0;
  if (obj == null || depth > 6) return;
  if (typeof obj === "number") {
    if (pred(obj, key)) out.push(obj);
    return;
  }
  if (typeof obj !== "object") return;
  if (typeof BMap !== "undefined" && obj instanceof BMap.Point) return;
  if (Array.isArray(obj)) {
    for (let i = 0; i < obj.length; i++) findNumbers(obj[i], pred, depth + 1, out, null);
    return;
  }
  Object.keys(obj).forEach(function (k) {
    if (/^(lng|lat|lon|longitude|latitude|lng0|lat0|x|y|sx|sy|tx|ty)$/i.test(k)) return; // 跳过坐标
    findNumbers(obj[k], pred, depth + 1, out, k);
  });
}
function getPlanDuration(plan) {
  if (!plan) return 0;
  // 优先读取原始数值字段（实测 plan.Hf 为总时长秒数，且 getDuration() 在本版本返回 0，故先取原始字段）
  if (typeof plan.Hf === "number" && plan.Hf >= 30) return plan.Hf;
  if (typeof plan.duration === "number" && plan.duration >= 30) return plan.duration;
  if (typeof plan.totalDuration === "number" && plan.totalDuration >= 30) return plan.totalDuration;
  // 其次尝试方法（部分版本 getDuration 返回 0，故仅在其有正值时采用）
  if (typeof plan.getDuration === "function") { const v = plan.getDuration(); if (v > 0) return v; }
  if (typeof plan.getTotalDuration === "function") { const v = plan.getTotalDuration(); if (v > 0) return v; }
  // 兜底：优先 plan 顶层“秒级”数值（30~72000），否则对分段求和
  let top = [];
  Object.keys(plan).forEach(function (k) {
    if (/^(lng|lat|lon|longitude|latitude)$/i.test(k)) return;
    if (typeof plan[k] === "number" && plan[k] >= 30 && plan[k] <= 72000) top.push(plan[k]);
  });
  if (top.length) return Math.max.apply(null, top);
  let all = [];
  findNumbers(plan, function (n) { return n >= 30 && n <= 72000; }, 0, all);
  if (all.length) {
    const rn = getPlanRoutes(plan).length;
    if (rn > 1 && all.length >= rn) return all.reduce(function (a, b) { return a + b; }, 0);
    return Math.max.apply(null, all);
  }
  return 0;
}
function getPlanDistance(plan) {
  if (!plan) return 0;
  // 优先读取原始数值字段（实测 plan.Zj 为总距离米数，且 getDistance() 在本版本返回 0，故先取原始字段）
  if (typeof plan.Zj === "number" && plan.Zj >= 100) return plan.Zj;
  if (typeof plan.distance === "number" && plan.distance >= 100) return plan.distance;
  if (typeof plan.totalDistance === "number" && plan.totalDistance >= 100) return plan.totalDistance;
  // 其次尝试方法（部分版本 getDistance 返回 0，故仅在其有正值时采用）
  if (typeof plan.getDistance === "function") { const v = plan.getDistance(); if (v > 0) return v; }
  if (typeof plan.getTotalDistance === "function") { const v = plan.getTotalDistance(); if (v > 0) return v; }
  // 兜底：优先 plan 顶层“米级”数值（100~200000），否则对分段求和
  let top = [];
  Object.keys(plan).forEach(function (k) {
    if (/^(lng|lat|lon|longitude|latitude)$/i.test(k)) return;
    if (typeof plan[k] === "number" && plan[k] >= 100 && plan[k] <= 200000) top.push(plan[k]);
  });
  if (top.length) return Math.max.apply(null, top);
  let all = [];
  findNumbers(plan, function (n) { return n >= 100 && n <= 200000; }, 0, all);
  if (all.length) {
    const rn = getPlanRoutes(plan).length;
    if (rn > 1 && all.length >= rn) return all.reduce(function (a, b) { return a + b; }, 0);
    return Math.max.apply(null, all);
  }
  return 0;
}
function getRoutePath(route) {
  if (!route) return [];
  if (typeof route.getPath === "function") return route.getPath() || [];
  if (typeof route.getPoints === "function") return route.getPoints() || [];
  if (Array.isArray(route.Ir)) return route.Ir;             // 百度实际字段：轨迹点
  if (Array.isArray(route.path)) return route.path;
  if (Array.isArray(route.points)) return route.points;
  return [];
}
function getRouteSteps(route) {
  if (!route) return [];
  if (typeof route.getSteps === "function") return route.getSteps() || [];
  if (Array.isArray(route.steps)) return route.steps;
  return [];
}
function getStepText(step) {
  if (!step) return "";
  if (typeof step.getDescription === "function") return stripHtml(step.getDescription());
  if (typeof step.getTitle === "function") return stripHtml(step.getTitle());
  if (typeof step.getInstruction === "function") return stripHtml(step.getInstruction());
  if (step.description) return stripHtml(step.description);
  if (step.title) return stripHtml(step.title);
  if (step.instruction) return stripHtml(step.instruction);
  return "";
}
function getRouteLineTitle(route) {
  if (!route) return "";
  if (typeof route.getLine === "function") {
    const line = route.getLine();
    if (line) {
      if (typeof line.getTitle === "function") return line.getTitle();
      if (line.title) return line.title;
    }
  }
  if (route.line) {
    if (typeof route.line.getTitle === "function") return route.line.getTitle();
    if (route.line.title) return route.line.title;
  }
  if (typeof route.getTitle === "function") return route.getTitle();
  if (route.title) return route.title;
  return "";
}
// 计算一组轨迹点（BMap.Point 或 {lng,lat}）的累计里程（米），依赖已初始化的 map
function pathDistance(points) {
  if (!points || points.length < 2 || !map) return 0;
  let d = 0;
  for (let i = 1; i < points.length; i++) {
    const a = toBMapPoint(points[i - 1]);
    const b = toBMapPoint(points[i]);
    if (a && b) d += map.getDistance(a, b);
  }
  return d;
}
// 取单个分段（IB 元素）的距离（米）：优先原始字段，否则由轨迹点计算
function getItemDistance(item) {
  if (!item) return 0;
  if (typeof item.Zj === "number" && item.Zj > 0) return item.Zj;
  if (typeof item.distance === "number" && item.distance > 0) return item.distance;
  if (typeof item.getDistance === "function") { const v = item.getDistance(); if (v > 0) return v; }
  if (Array.isArray(item.Ir) && item.Ir.length > 1) return pathDistance(item.Ir);
  return 0;
}

// 百度实际：plan.Ec 为乘坐的线路数组（含 title），plan.IB 为有序步骤（步行段/线路段混合）
function getPlanLines(plan) {
  if (!plan) return [];
  if (Array.isArray(plan.Ec)) {
    return plan.Ec.map(function (l) {
      if (!l) return "";
      if (l.title) return l.title;
      if (typeof l.getTitle === "function") return l.getTitle();
      return "";
    }).filter(Boolean);
  }
  return [];
}
// 从站点对象中提取名称（兼容 name / stationName / title / n 等字段）
function getStationName(s) {
  if (!s || typeof s === "function") return "";
  if (typeof s === "string") return s;
  if (s.name) return s.name;
  if (s.stationName) return s.stationName;
  if (s.title) return s.title;
  if (s.n) return s.n;
  return "";
}
// 取某线路段（IB 元素）的上车 / 下车站点（百度实际字段 kj:Array(2)）
function getLineStations(item) {
  if (!item || !Array.isArray(item.kj)) return ["", ""];
  return [getStationName(item.kj[0]), getStationName(item.kj[1])];
}
// 将单个 IB 分段格式化为带“站点 + 距离 + 时长”的明细文本
function formatIBItem(item, prevItem, nextItem) {
  if (!item) return "";
  const dur = (typeof item.Hf === "number" && item.Hf > 0) ? item.Hf : 0;
  const dist = getItemDistance(item);
  if (item.title) {
    // 乘车段（公交/地铁）：显示上车站 → 下车站
    const st = getLineStations(item);
    let s = "🚇 乘坐 <b>" + esc(item.title) + "</b>";
    if (st[0] || st[1]) s += "（" + (st[0] || "—") + " 站 → " + (st[1] || "—") + " 站）";
    if (dist) s += "，行驶 " + formatDistance(dist);
    if (dur) s += "，约 " + formatDuration(dur);
    return s;
  }
  if (Array.isArray(item.Ir) && item.Ir.length) {
    // 步行 / 换乘段：指向下一班车的上车点（含站点名）
    let s = "🚶 步行";
    if (dist) s += " " + formatDistance(dist);
    if (dur) s += "，约 " + formatDuration(dur);
    if (nextItem && nextItem.title) {
      const board = getLineStations(nextItem)[0];
      s += " 至「" + esc(nextItem.title) + "」上车点" + (board ? "（" + board + " 站）" : "");
    } else if (nextItem) {
      s += " 换乘";
    }
    return s;
  }
  return "";
}
function getPlanSteps(plan) {
  if (!plan || !Array.isArray(plan.IB)) return [];
  const out = [];
  let lastLine = null;
  plan.IB.forEach(function (item, idx) {
    const txt = formatIBItem(item, plan.IB[idx - 1], plan.IB[idx + 1]);
    if (txt) out.push(txt);
    if (item && item.title) lastLine = item;
  });
  // 末尾补充“到达目的地站点”
  if (lastLine) {
    const st = getLineStations(lastLine);
    if (st[1]) out.push("🏁 到达目的地站点：<b>" + esc(st[1]) + "</b>");
  }
  return out;
}

// 安全描述任意对象（处理 BMap 对象、循环引用、函数），用于诊断路线结果结构
function safeDescribe(obj, depth) {
  depth = depth || 0;
  if (depth > 3) return "…";
  if (obj == null) return String(obj);
  if (typeof obj !== "object") {
    const s = String(obj);
    return s.length > 80 ? s.slice(0, 80) + "…" : s;
  }
  if (typeof BMap !== "undefined" && obj instanceof BMap.Point) {
    return "Point(" + obj.lng + "," + obj.lat + ")";
  }
  if (Array.isArray(obj)) {
    return "Array(" + obj.length + ")[" +
      obj.slice(0, 3).map(function (v) { return safeDescribe(v, depth + 1); }).join(", ") +
      (obj.length > 3 ? ", …" : "") + "]";
  }
  const keys = Object.keys(obj);
  const parts = keys.slice(0, 40).map(function (k) {
    const v = obj[k];
    if (typeof v === "function") return k + ":fn";
    return k + ":" + safeDescribe(v, depth + 1);
  });
  return "{" + parts.join(", ") + (keys.length > 40 ? ", …" : "") + "}";
}

// 深度扫描：在任意结构中自动发现“轨迹点数组”（元素为 {lng,lat} 或 BMap.Point）
// 返回找到的“最长”点数组，避免误取边界框(2点)等短数组。
function deepFindPoints(obj, depth) {
  depth = depth || 0;
  if (!obj || depth > 5) return null;
  let best = null;
  function consider(arr) {
    if (!arr || arr.length <= 2) return;
    const pts = arr.map(toBMapPoint).filter(Boolean);
    if (pts.length > 2 && (!best || pts.length > best.length)) best = pts;
  }
  if (Array.isArray(obj)) {
    if (obj.length && obj.every(function (e) {
      return e && (e instanceof BMap.Point || (typeof e.lng === "number" && typeof e.lat === "number"));
    })) {
      consider(obj);
      return best;
    }
    for (let i = 0; i < obj.length; i++) {
      const r = deepFindPoints(obj[i], depth + 1);
      if (r && r.length > 2 && (!best || r.length > best.length)) best = r;
    }
    return best;
  }
  if (typeof obj === "object") {
    const keys = Object.keys(obj);
    for (let i = 0; i < keys.length; i++) {
      const r = deepFindPoints(obj[keys[i]], depth + 1);
      if (r && r.length > 2 && (!best || r.length > best.length)) best = r;
    }
  }
  return best;
}

// 深度扫描：在任意结构中自动发现“换乘步骤”文本数组
function deepFindSteps(obj, depth) {
  depth = depth || 0;
  if (!obj || depth > 5) return [];
  if (Array.isArray(obj)) {
    const stepLike = obj.filter(function (e) {
      return e && typeof e === "object" &&
        (e.description || e.instruction || e.title || typeof e.getDescription === "function");
    });
    if (stepLike.length) {
      return stepLike.map(function (s) { return getStepText(s); }).filter(Boolean);
    }
    for (let i = 0; i < obj.length; i++) {
      const r = deepFindSteps(obj[i], depth + 1);
      if (r.length) return r;
    }
    return [];
  }
  if (typeof obj === "object") {
    const keys = Object.keys(obj);
    for (let i = 0; i < keys.length; i++) {
      const r = deepFindSteps(obj[keys[i]], depth + 1);
      if (r.length) return r;
    }
  }
  return [];
}

// 公交/地铁路线检索（优先地铁：采用“最少时间”策略，大城市会优先选用地铁）
function transitSearch(start, end) {
  return new Promise((resolve, reject) => {
    const transit = new BMap.TransitRoute(map, {
      policy: BMAP_TRANSIT_POLICY_RECOMMEND
    });
    let done = false;
    transit.setSearchCompleteCallback(function (results) {
      if (done) return;
      done = true;
      if (transit.getStatus() === BMAP_STATUS_SUCCESS) {
        // 兼容：部分版本回调参数为 TransitRoute 实例，需 getResults() 取结果；
        // 也可能直接是原始数据对象（无 getPlan）。
        let resultObj = results;
        if (resultObj && typeof resultObj.getPlan !== "function" &&
            typeof resultObj.getResults === "function") {
          resultObj = resultObj.getResults();
        }
        let plan = null;
        if (resultObj && typeof resultObj.getPlan === "function") {
          plan = resultObj.getPlan(0);
        } else if (resultObj) {
          plan = resultObj; // 没有 getPlan：resultObj 本身可能就是 plan / 含 routes
        }
        // 轨迹点：优先方案级路径，否则逐段拼接（兼容不同 API 版本 / 纯数据对象）
        let points = getPlanPath(plan);
        const routes = getPlanRoutes(plan);
        let steps = getPlanSteps(plan);
        let lines = getPlanLines(plan);
        routes.forEach(route => {
          if (!points.length) points = points.concat(getRoutePath(route));
          getRouteSteps(route).forEach(s => {
            const d = getStepText(s);
            if (d) steps.push(d);
          });
          const lt = getRouteLineTitle(route);
          if (lt) lines.push(lt);
        });
        // 兜底：若常规访问仍无轨迹点，先深度扫描结果对象自动发现轨迹/步骤，
        // 实在找不到再用起终点直线 + 地图测距估算。
        let estimated = false;
        if (!points.length && start && end) {
          const deep = deepFindPoints(plan) || deepFindPoints(resultObj);
          if (deep && deep.length > 2) {
            points = deep;
            estimated = false;
            const ds = deepFindSteps(plan).concat(deepFindSteps(resultObj));
            if (ds.length) steps = ds;
          } else {
            points = [start, end];
            estimated = true;
          }
        }
        // 始终记录结果结构，便于排查 API 版本差异（无论是否估算）
        try {
          const dump = "【路线结果结构】\n" +
            "results类型: " + (results && results.constructor && results.constructor.name) + "\n" +
            "results键: " + (results ? Object.keys(results).join(",") : "null") + "\n" +
            "resultObj类型: " + (resultObj && resultObj.constructor && resultObj.constructor.name) + "\n" +
            "resultObj键: " + (resultObj ? Object.keys(resultObj).join(",") : "null") + "\n" +
            "plan类型: " + (plan && plan.constructor && plan.constructor.name) + "\n" +
            "plan键: " + (plan ? Object.keys(plan).join(",") : "null") + "\n" +
            "plan详情: " + safeDescribe(plan, 0) + "\n" +
            "resultObj详情: " + safeDescribe(resultObj, 0);
          console.warn(dump);
          window.__routeDump = dump;
        } catch (e) { /* ignore */ }
        let duration = getPlanDuration(plan);
        let distance = getPlanDistance(plan);
        if (estimated) {
          distance = (map && !isNaN(map.getDistance(start, end))) ? map.getDistance(start, end) : 0;
          duration = distance ? Math.round(distance / 25000 * 3600) : 0; // 约 25km/h 估算
        }
        if (isNaN(duration)) duration = 0;
        if (isNaN(distance)) distance = 0;
        resolve({
          points: points,
          steps: steps,
          duration: duration,
          distance: distance,
          lines: lines,
          estimated: estimated
        });
      } else {
        reject(new Error("路线检索失败（状态：" + transit.getStatus() + "）"));
      }
    });
    transit.search(start, end);
    setTimeout(() => {
      if (!done) { done = true; reject(new Error("路线检索超时")); }
    }, 15000);
  });
}

function stripHtml(s) {
  return String(s).replace(/<[^>]+>/g, "").replace(/\s+/g, " ").trim();
}

function formatDuration(sec) {
  sec = Math.round(sec || 0);
  if (sec < 60) return sec + " 秒";
  const m = Math.floor(sec / 60);
  if (m < 60) return m + " 分钟";
  const h = Math.floor(m / 60);
  return h + " 小时 " + (m % 60) + " 分钟";
}

function formatDistance(m) {
  m = Math.round(m || 0);
  if (m < 1000) return m + " 米";
  return (m / 1000).toFixed(1) + " 公里";
}

// 在地图上添加带标签的标记
function addMarker(point, label, title, isStart) {
  const mk = new BMap.Marker(point);
  map.addOverlay(mk);
  const lab = new BMap.Label((isStart ? "🚩 出发 " : "【" + label + "】") + title,
    { offset: new BMap.Size(12, -12) });
  lab.setStyle({ color: isStart ? "#cf1322" : "#1d39c4", fontSize: "12px", border: "1px solid #91b8ff" });
  mk.setLabel(lab);
}

// 主流程：规划当天所有面试地点的路线（按时间顺序）
async function planRoute() {
  if (!bmapReady) { alert("地图组件尚未加载完成，请稍候重试。"); return; }
  initMap();
  const addr = $("#startInput").val().trim();
  if (!addr) { alert("请输入出发地地址。"); return; }

  const list = getListByKey(currentRouteKey).slice()
    .sort((a, b) => timeToMinutes(a.time) - timeToMinutes(b.time));
  if (list.length === 0) { alert("当天没有面试安排。"); return; }

  $("#routeSteps").html('<p class="loading">正在规划路线，请稍候…</p>');
  try {
    startPoint = await geocode(addr);
    map.clearOverlays();
    addMarker(startPoint, "起", addr, true);

    const allPoints = [startPoint];
    let html = "";
    let totalDur = 0, totalDist = 0;

    for (let i = 0; i < list.length; i++) {
      const appt = list[i];
      const to = await geocode(appt.place);
      appt._point = to;
      addMarker(to, String(i + 1), appt.company + "（" + appt.time + "）", false);

      const from = i === 0 ? startPoint : list[i - 1]._point;
      const res = await transitSearch(from, to);
      allPoints.push(to);
      if (res.points && res.points.length) {
        const poly = new BMap.Polyline(res.points,
          { strokeColor: "#4e6ef2", strokeWeight: 5, strokeOpacity: 0.85 });
        map.addOverlay(poly);
      }
      totalDur += (res.duration || 0);
      totalDist += (res.distance || 0);

      const lines = res.lines.length ? res.lines.join(" → ") : "步行 / 其他";
      const estNote = res.estimated ? ' <span class="est-flag">（直线估算，仅供参考）</span>' : '';
      let stepHtml = res.steps.length
        ? '<div class="leg-steps">' + res.steps.map(s => '<div>· ' + s + '</div>').join("") + '</div>'
        : (res.estimated ? '<div class="leg-steps est">未能获取详细换乘步骤，已用直线距离估算。</div>' : '');
      if (window.__routeDump) {
        stepHtml += '<details class="diag" style="margin-top:6px;">' +
          '<summary style="cursor:pointer;color:#ad6800;">路线结果结构（如仍异常请展开复制给开发者）</summary>' +
          '<pre style="white-space:pre-wrap;word-break:break-all;font-size:11px;' +
          'max-height:240px;overflow:auto;background:#fff7e6;padding:6px;border-radius:4px;">' +
          esc(window.__routeDump) + '</pre></details>';
      }
      html += '<div class="leg">' +
        '<div class="leg-head">第 ' + (i + 1) + ' 段：前往 <b>' + esc(appt.company) +
        '</b>（' + esc(appt.time) + '）</div>' +
        '<div class="leg-meta">🚇 交通：' + esc(lines) + estNote + ' ｜ ⏱ ' + formatDuration(res.duration) +
        ' ｜ 📏 ' + formatDistance(res.distance) + '</div>' +
        stepHtml +
        '</div>';
    }

    html = '<div class="total">全程合计：⏱ ' + formatDuration(totalDur) +
      ' ｜ 📏 ' + formatDistance(totalDist) + '（已按面试时间顺序串联）</div>' + html;
    map.setViewport(allPoints);
    $("#routeSteps").html(html);
  } catch (e) {
    $("#routeSteps").html('<p class="error">规划失败：' + esc(e.message) +
      '。请检查地址是否准确，或稍后重试。</p>');
  }
}

// 通过浏览器/百度定位获取当前位置并回填出发地
function locateCurrent() {
  if (!bmapReady) { alert("地图组件尚未加载完成，请稍候重试。"); return; }
  if (!geocoder) geocoder = new BMap.Geocoder();
  const geo = new BMap.Geolocation();
  geo.getCurrentPosition(function (r) {
    if (this.getStatus() === BMAP_STATUS_SUCCESS) {
      startPoint = r.point;
      geocoder.getLocation(r.point, function (rs) {
        const ac = rs.addressComponents;
        const addr = ac ? (ac.province + ac.city + ac.district + ac.street + (ac.streetNumber || "")) : rs.address;
        $("#startInput").val(addr);
      });
      if (map) {
        map.clearOverlays();
        const mk = new BMap.Marker(r.point);
        map.addOverlay(mk);
        map.panTo(r.point);
        const lab = new BMap.Label("当前位置", { offset: new BMap.Size(12, -12) });
        mk.setLabel(lab);
      }
    } else {
      alert("定位失败，请检查浏览器定位权限（需 HTTPS 或 localhost 环境）。状态：" + this.getStatus());
    }
  });
}

/* 路线规划相关事件绑定 */
$(function () {
  $("#todayRouteBtn").on("click", () => openRoutePlan(todayKey()));
  $("#routeClose").on("click", () => $("#routeMask").hide());
  $("#routeMask").on("click", function (e) {
    if (e.target === this) $(this).hide();
  });
  $("#planBtn").on("click", planRoute);
  $("#locateBtn").on("click", locateCurrent);
  // 日历弹窗中的“规划当天路线”按钮（事件委托）
  $(document).on("click", ".plan-day-btn", function () {
    $("#modalMask").hide();
    openRoutePlan($(this).data("key"));
  });
});
