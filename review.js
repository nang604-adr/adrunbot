// ══════════════════════════════════════════════════════════════
// ★ v1.50: แบบประเมินพนักงานประจำปี (Annual peer review) ผ่าน LIFF
//
//   - ใช้ตัวตนจาก LINE ID token (verify กับ LINE) เท่านั้น — ไม่เชื่อ header x-line-user-id
//   - พนักงาน: ประเมินเพื่อน 10 คน + ตัวเอง → เขียนลงแท็บ "คำตอบ <ชื่อเล่น>" ในชีตผลประเมิน
//   - หัวหน้า (เหน่ง, เบส): ให้คะแนน 0–10 ต่อข้อ → เขียนลงแท็บ "คะแนนหัวหน้า"
//   - หน้าติดตาม + ส่งเตือน + ตรวจการผูก LINE: เฉพาะ LINE ID ใน REVIEW_ADMIN_IDS
//   - ไม่มี endpoint ไหนส่งคะแนนกลับไปให้คนกรอก (ยกเว้นหัวหน้าเห็นคะแนนที่ตัวเองให้ไว้)
//
// ENV ที่ต้องตั้งเพิ่มบน Railway:
//   REVIEW_SHEET_ID   = ID ของชีต "ผลแบบประเมินพนักงาน 2026"
//   REVIEW_ADMIN_IDS  = LINE userId ของคนที่ดูหน้าติดตามได้ (คั่นด้วย ,)
//   REVIEW_YEAR       = 2026 (ไม่ใส่ = 2026)
// ══════════════════════════════════════════════════════════════

const YEAR = Number(process.env.REVIEW_YEAR || 2026);
const DUE_TEXT = "ขอความร่วมมือกรอกให้ครบภายใน 15 ธ.ค.";

// ชื่อเล่นที่ใช้ในชีตผลประเมิน ↔ ชื่อในแท็บ Employees ของระบบ OT
const STAFF = [
  ["แจ๋ม", "Jam"], ["แอร์", "Air"], ["ทัช", "Touch"], ["โบว์", "Bow"],
  ["กลอย", "Gloy"], ["อ้น", "Aon"], ["ซีน", "Scene"], ["วุฒิ", "Woot"],
  ["ติณ", "Tinn"], ["เตย", "Teay"], ["ดุ๊ก", "Dook"],
];
const MANAGERS = [["เหน่ง", "Neng"], ["เบส", "Best"]];

const QUESTIONS = [
  "การให้ความร่วมมือต่อผู้ร่วมงานท่านอื่นๆ",
  "ความสามารถในการวางแผนการทำงาน",
  "ความน่าไว้วางใจในการทำงาน",
  "ความรับผิดชอบต่อหน้าที่ ที่ได้รับมอบหมาย",
  "ความรวดเร็วในการตัดสินใจ",
  "ความสามารถในการแก้ปัญหาเฉพาะหน้า",
  "ความวิริยะอุตสาหะ",
  "การทำงานเป็นทีม ความมีน้ำใจ กับเพื่อนร่วมงาน",
  "ความสามารถในการเรียนรู้งานที่ได้รับมอบหมาย",
  "ความปลอดภัยหรือความรอบคอบในการทำงาน",
  "ความตรงต่อเวลา",
  "ความเคารพเพื่อนร่วมงาน",
  "ความเสียสละและอุทิศเวลาเพื่องาน",
  "การรักษาระเบียบวินัย จรรยาบรรณ และกฎเกณฑ์ในการทำงาน",
  "มีใจให้การบริการ",
  "ความร่วมมือในกิจกรรมของส่วนรวม",
  "การมีมนุษย์สัมพันธ์ที่ดีต่อเพื่อนร่วมงาน",
  "ความสามารถทำงานให้บรรลุตามที่ได้รับมอบหมาย",
  "การดูแลรักษาวัสดุ อุปกรณ์ เครื่องมือของทางบริษัท",
  "การคุมค่าใช้จ่ายต่างๆ ที่เกิดขึ้นจากการทำงาน ให้เหมาะสม",
];
const CHOICES = ["ดีมาก", "ดี", "ปานกลาง", "พอใช้", "ต้องปรับปรุง"];
const H_COMMENT = "แสดงความคิดเห็นเพิ่มเติมต่อเพื่อนร่วมงาน";
const H_NAME = "ชื่อผู้ประเมิน";
const MGR_TAB = "คะแนนหัวหน้า";

const STAFF_NICKS = STAFF.map(s => s[0]);
const respTab = nick => `คำตอบ ${nick}`;
const q = tab => `'${tab.replace(/'/g, "''")}'`;

function colLetter(n) { // 1 → A
  let s = "";
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
function nowBangkok() {
  const d = new Date(Date.now() + 7 * 3600 * 1000);
  return d.toISOString().slice(0, 19).replace("T", " ");
}
function reviewAdminIds() {
  return (process.env.REVIEW_ADMIN_IDS || "").split(",").map(s => s.trim()).filter(Boolean);
}

module.exports = function mountReview(app, deps) {
  const { getSheetsClient, getEmployees, verifyLineIdToken, client } = deps;
  const SID = process.env.REVIEW_SHEET_ID;

  // ── cache เล็กๆ กันยิงชีตถี่เกิน ──
  let headerCache = {};          // nick → { cols: {header: index}, width }
  let empCache = { at: 0, list: [] };

  async function employeesCached(sheets) {
    if (Date.now() - empCache.at < 60_000 && empCache.list.length) return empCache.list;
    empCache = { at: Date.now(), list: await getEmployees(sheets) };
    return empCache.list;
  }

  // ── ระบุตัวตน: ต้องมี ID token ที่ verify ผ่านเท่านั้น ──
  async function whoAmI(req, sheets) {
    const auth = req.headers.authorization || "";
    const tok = auth.startsWith("Bearer ") ? auth.slice(7).trim() : "";
    const claims = await verifyLineIdToken(tok);
    if (!claims || !claims.sub) return { error: "ยืนยันตัวตน LINE ไม่ผ่าน กรุณาปิดแล้วเปิดหน้านี้ใหม่", status: 401 };
    const uid = claims.sub;
    const emps = await employeesCached(sheets);
    const emp = emps.find(e => e.userId === uid);
    const otName = emp ? emp.name : "";
    const s = STAFF.find(x => x[1] === otName);
    const m = MANAGERS.find(x => x[1] === otName);
    return {
      uid,
      nick: s ? s[0] : m ? m[0] : "",
      kind: s ? "staff" : m ? "manager" : "",
      isReviewAdmin: reviewAdminIds().includes(uid),
    };
  }

  async function headers(sheets, nick) {
    if (headerCache[nick]) return headerCache[nick];
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: SID, range: `${q(respTab(nick))}!1:1` });
    const row = (r.data.values || [[]])[0] || [];
    const cols = {};
    row.forEach((h, i) => { cols[String(h).trim()] = i; });
    if (cols[H_NAME] === undefined || cols[QUESTIONS[0]] === undefined) {
      throw new Error(`แท็บ ${respTab(nick)} ไม่มีหัวคอลัมน์ที่ต้องใช้`);
    }
    headerCache[nick] = { cols, width: row.length };
    return headerCache[nick];
  }

  // อ่านว่าใครประเมินใครแล้ว (staff) — คืน { targetNick: Set(evaluatorNick) }
  async function staffDoneMap(sheets) {
    const ranges = [];
    for (const t of STAFF_NICKS) {
      const h = await headers(sheets, t);
      const L = colLetter(h.cols[H_NAME] + 1);
      ranges.push(`${q(respTab(t))}!${L}2:${L}`);
    }
    const r = await sheets.spreadsheets.values.batchGet({ spreadsheetId: SID, ranges });
    const map = {};
    STAFF_NICKS.forEach((t, i) => {
      const vals = (r.data.valueRanges[i].values || []).map(v => String(v[0] || "").trim()).filter(Boolean);
      map[t] = new Set(vals);
    });
    return map;
  }

  // อ่านคะแนนหัวหน้า — คืน { mgrNick: { targetNick: [20 ค่า] } }
  async function managerScores(sheets) {
    const lastCol = colLetter(1 + STAFF.length * MANAGERS.length);
    const r = await sheets.spreadsheets.values.get({
      spreadsheetId: SID,
      range: `${q(MGR_TAB)}!A1:${lastCol}${2 + QUESTIONS.length}`,
      valueRenderOption: "UNFORMATTED_VALUE",
    });
    const rows = r.data.values || [];
    const out = {};
    MANAGERS.forEach(([mn], mi) => {
      out[mn] = {};
      STAFF_NICKS.forEach((t, ti) => {
        const c = 1 + ti * MANAGERS.length + mi; // 0-based column
        out[mn][t] = QUESTIONS.map((_, qi) => {
          const v = (rows[2 + qi] || [])[c];
          return typeof v === "number" ? v : (v === "" || v === undefined ? null : Number(v));
        });
      });
    });
    return out;
  }
  const mgrComplete = arr => arr.every(v => typeof v === "number" && !isNaN(v));

  function guard(fn) {
    return async (req, res) => {
      if (!SID) return res.status(503).json({ error: "ยังไม่ได้ตั้ง REVIEW_SHEET_ID" });
      try { await fn(req, res); }
      catch (e) { console.error("review:", e.message); res.status(500).json({ error: e.message }); }
    };
  }

  // ── GET /api/review/me — สถานะของฉัน ──
  app.get("/api/review/me", guard(async (req, res) => {
    const sheets = await getSheetsClient();
    const me = await whoAmI(req, sheets);
    if (me.error) return res.status(me.status).json({ error: me.error });
    if (!me.kind && !me.isReviewAdmin) return res.json({ kind: "" });
    let targets = [];
    if (me.kind === "staff") {
      const done = await staffDoneMap(sheets);
      targets = STAFF_NICKS.map(t => ({ nick: t, self: t === me.nick, done: done[t].has(me.nick) }));
      targets.sort((a, b) => (a.self - b.self));       // ตัวเองไว้ท้ายสุด
    } else if (me.kind === "manager") {
      const ms = await managerScores(sheets);
      targets = STAFF_NICKS.map(t => ({ nick: t, self: false, done: mgrComplete(ms[me.nick][t]) }));
    }
    res.json({
      kind: me.kind, nick: me.nick, isReviewAdmin: me.isReviewAdmin, year: YEAR, due: DUE_TEXT,
      questions: QUESTIONS, choices: CHOICES, targets,
    });
  }));

  // ── GET /api/review/mine?target= — หัวหน้าโหลดคะแนนที่ตัวเองให้ไว้ (เฉพาะของตัวเอง) ──
  app.get("/api/review/mine", guard(async (req, res) => {
    const sheets = await getSheetsClient();
    const me = await whoAmI(req, sheets);
    if (me.error) return res.status(me.status).json({ error: me.error });
    const t = String(req.query.target || "");
    if (me.kind !== "manager" || !STAFF_NICKS.includes(t)) return res.json({ scores: null });
    const ms = await managerScores(sheets);
    res.json({ scores: ms[me.nick][t] });
  }));

  // ── POST /api/review/submit { target, answers[20], comment } ──
  app.post("/api/review/submit", guard(async (req, res) => {
    const sheets = await getSheetsClient();
    const me = await whoAmI(req, sheets);
    if (me.error) return res.status(me.status).json({ error: me.error });
    const { target, answers, comment } = req.body || {};
    if (!STAFF_NICKS.includes(target)) return res.status(400).json({ error: "ไม่พบชื่อผู้ถูกประเมิน" });
    if (!Array.isArray(answers) || answers.length !== QUESTIONS.length) {
      return res.status(400).json({ error: `ต้องตอบให้ครบ ${QUESTIONS.length} ข้อ` });
    }

    if (me.kind === "staff") {
      if (!answers.every(a => CHOICES.includes(a))) return res.status(400).json({ error: "คำตอบไม่ถูกต้อง" });
      const done = await staffDoneMap(sheets);
      if (done[target].has(me.nick)) return res.status(409).json({ error: `ประเมิน ${target} ไปแล้ว` });
      const h = await headers(sheets, target);
      const row = new Array(h.width).fill("");
      row[0] = nowBangkok();
      QUESTIONS.forEach((qq, i) => { row[h.cols[qq]] = answers[i]; });
      if (h.cols[H_COMMENT] !== undefined) row[h.cols[H_COMMENT]] = String(comment || "").slice(0, 1000);
      row[h.cols[H_NAME]] = me.nick;
      await sheets.spreadsheets.values.append({
        spreadsheetId: SID, range: `${q(respTab(target))}!A1`,
        valueInputOption: "USER_ENTERED", insertDataOption: "INSERT_ROWS",
        resource: { values: [row] },
      });
      return res.json({ ok: true });
    }

    if (me.kind === "manager") {
      const nums = answers.map(Number);
      if (!nums.every(n => Number.isInteger(n) && n >= 0 && n <= 10)) {
        return res.status(400).json({ error: "คะแนนต้องเป็น 0–10" });
      }
      const ti = STAFF_NICKS.indexOf(target);
      const mi = MANAGERS.findIndex(m => m[0] === me.nick);
      const L = colLetter(2 + ti * MANAGERS.length + mi);
      await sheets.spreadsheets.values.update({
        spreadsheetId: SID, range: `${q(MGR_TAB)}!${L}3:${L}${2 + QUESTIONS.length}`,
        valueInputOption: "RAW", resource: { values: nums.map(n => [n]) },
      });
      return res.json({ ok: true });
    }

    res.status(403).json({ error: "บัญชีนี้ไม่ได้อยู่ในรายชื่อผู้ประเมิน" });
  }));

  // ── admin: ใครยังไม่ครบ ──
  async function statusAll(sheets) {
    const [done, ms] = await Promise.all([staffDoneMap(sheets), managerScores(sheets)]);
    const people = [];
    STAFF_NICKS.forEach(ev => {
      const missing = STAFF_NICKS.filter(t => !done[t].has(ev)).map(t => (t === ev ? "ตัวเอง" : t));
      people.push({ nick: ev, kind: "staff", total: STAFF_NICKS.length, done: STAFF_NICKS.length - missing.length, missing });
    });
    MANAGERS.forEach(([mn]) => {
      const missing = STAFF_NICKS.filter(t => !mgrComplete(ms[mn][t]));
      people.push({ nick: mn, kind: "manager", total: STAFF_NICKS.length, done: STAFF_NICKS.length - missing.length, missing });
    });
    return people;
  }

  async function requireReviewAdmin(req, res, sheets) {
    const me = await whoAmI(req, sheets);
    if (me.error) { res.status(me.status).json({ error: me.error }); return null; }
    if (!me.isReviewAdmin) { res.status(403).json({ error: "เฉพาะผู้ดูแลการประเมิน" }); return null; }
    return me;
  }

  app.get("/api/review/admin/status", guard(async (req, res) => {
    const sheets = await getSheetsClient();
    if (!(await requireReviewAdmin(req, res, sheets))) return;
    res.json({ people: await statusAll(sheets) });
  }));

  // ── admin: ส่ง LINE เตือนคนที่ยังไม่ครบ (กดเองเท่านั้น) ──
  app.post("/api/review/admin/remind", guard(async (req, res) => {
    const sheets = await getSheetsClient();
    if (!(await requireReviewAdmin(req, res, sheets))) return;
    const want = Array.isArray(req.body?.nicks) ? req.body.nicks : null;
    const people = (await statusAll(sheets)).filter(p => p.missing.length && (!want || want.includes(p.nick)));
    const emps = await employeesCached(sheets);
    const nickToOt = Object.fromEntries([...STAFF, ...MANAGERS]);
    const sent = [], failed = [];
    for (const p of people) {
      const emp = emps.find(e => e.name === nickToOt[p.nick]);
      if (!emp || !emp.userId) { failed.push(p.nick); continue; }
      const text = `📋 แบบประเมินประจำปี ${YEAR}\nคุณ${p.nick} ประเมินแล้ว ${p.done}/${p.total}\nยังขาด: ${p.missing.join(", ")}\n\nเปิดเมนู "ประเมินปี" ในระบบ OT เพื่อกรอกต่อได้เลย\n${DUE_TEXT} ขอบคุณครับ 🙏`;
      try { await client.pushMessage(emp.userId, { type: "text", text }); sent.push(p.nick); }
      catch (e) { console.error("remind push", p.nick, e.message); failed.push(p.nick); }
    }
    res.json({ sent, failed });
  }));

  // ── admin: ตรวจการผูก LINE (ชื่อบัญชี LINE จริงของแต่ละคน) ──
  app.get("/api/review/admin/bindings", guard(async (req, res) => {
    const sheets = await getSheetsClient();
    if (!(await requireReviewAdmin(req, res, sheets))) return;
    const emps = await employeesCached(sheets);
    const out = [];
    for (const [nick, ot] of [...STAFF, ...MANAGERS]) {
      const emp = emps.find(e => e.name === ot);
      let lineName = "";
      if (emp && emp.userId) {
        try { lineName = (await client.getProfile(emp.userId)).displayName || ""; }
        catch (_) { lineName = "(อ่านชื่อไม่ได้ — อาจยังไม่ได้เพิ่มเพื่อน OA)"; }
      }
      out.push({ nick, otName: ot, bound: !!(emp && emp.userId), lineName });
    }
    res.json({ bindings: out });
  }));
};
