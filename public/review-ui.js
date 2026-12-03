// ══════════════════════════════════════════════════════════════
// ★ v1.50: หน้า "ประเมินปี" ใน LIFF (คู่กับ review.js ฝั่ง server)
//   ใช้ helper เดิมใน liff.html: apiFetch, esc, toast, STATE
// ══════════════════════════════════════════════════════════════
const RV = { me: null, target: null, answers: [], comment: "", view: "list", adminSub: "status", remindArm: false };

function rvEl() { return document.getElementById("review-content"); }
function rvAvatar(nick, size) {
  const s = size || 34;
  const c = EMP_COLORS[nick.charCodeAt(0) % EMP_COLORS.length];
  return `<div style="width:${s}px;height:${s}px;border-radius:50%;background:${c}33;color:${c};display:flex;align-items:center;justify-content:center;font-weight:800;font-size:${Math.round(s / 2.6)}px;flex:none">${esc(nick.slice(0, 2))}</div>`;
}
async function rvJson(res) {
  let d = {};
  try { d = await res.json(); } catch (_) {}
  if (!res.ok) throw new Error(d.error || ("HTTP " + res.status));
  return d;
}

// เรียกจาก init() — โชว์แท็บถ้าเป็นผู้ประเมินหรือผู้ดูแลการประเมิน
async function reviewBoot() {
  try {
    const me = await rvJson(await apiFetch("/api/review/me"));
    if (!me.kind && !me.isReviewAdmin) return;
    RV.me = me;
    document.getElementById("tab-review").style.display = "block";
  } catch (e) { console.warn("review boot:", e.message); }
}
if (window.__reviewPending) reviewBoot();

async function loadReview() {
  rvEl().innerHTML = `<div style="padding:24px;text-align:center;color:var(--sub);font-size:13px">กำลังโหลด...</div>`;
  try {
    RV.me = await rvJson(await apiFetch("/api/review/me"));
    RV.view = RV.me.kind ? "list" : "admin";
    rvRender();
  } catch (e) {
    rvEl().innerHTML = `<div class="card"><div class="card-body" style="color:#ef9a9a;font-size:13px">❌ ${esc(e.message)}</div></div>`;
  }
}

function rvRender() {
  if (RV.view === "form") return rvRenderForm();
  if (RV.view === "admin") return rvRenderAdmin();
  return rvRenderList();
}

function rvSwitch() {
  if (!RV.me.isReviewAdmin || !RV.me.kind) return "";
  const b = (v, t) => `<button onclick="RV.view='${v}';${v === 'admin' ? 'rvLoadAdmin()' : 'rvRender()'}" style="flex:1;padding:9px;border:0;border-radius:8px;font-family:inherit;font-size:12px;font-weight:700;cursor:pointer;background:${RV.view === v ? 'var(--card2)' : 'transparent'};color:${RV.view === v ? 'var(--text)' : 'var(--sub)'}">${t}</button>`;
  return `<div style="display:flex;background:#141829;border-radius:10px;padding:3px;margin-bottom:12px;border:1px solid var(--border)">${b("list", "📝 ประเมินของฉัน")}${b("admin", "📊 ติดตาม (Admin)")}</div>`;
}

// ── รายชื่อ ──
function rvRenderList() {
  const me = RV.me, ts = me.targets || [];
  const done = ts.filter(t => t.done).length;
  const pct = ts.length ? Math.round(done / ts.length * 100) : 0;
  const mgr = me.kind === "manager";
  const rows = ts.map(t => `
    <div onclick="rvOpen('${esc(t.nick)}')" style="display:flex;align-items:center;gap:10px;padding:10px 12px;background:var(--card);border:1px solid var(--border);border-radius:12px;margin-bottom:6px;cursor:pointer">
      ${rvAvatar(t.nick)}
      <div style="flex:1;font-size:14px;font-weight:700">${t.self ? "ประเมินตัวเอง" : esc(t.nick)}${t.self ? ` <span style="font-size:11px;color:var(--sub);font-weight:400">(${esc(t.nick)})</span>` : ""}</div>
      ${t.done
        ? `<span style="color:var(--green);font-size:12px;font-weight:700">✓ ${mgr ? "ให้คะแนนแล้ว" : "ส่งแล้ว"}</span>`
        : `<span style="color:var(--yellow);font-size:12px">ยังไม่ประเมิน ›</span>`}
    </div>`).join("");
  rvEl().innerHTML = rvSwitch() + `
    <div class="card"><div class="card-body">
      <div style="display:flex;justify-content:space-between;align-items:baseline">
        <div style="font-size:13px;color:var(--sub)">แบบประเมินประจำปี ${me.year}${mgr ? " · หัวหน้า" : ""}</div>
        <div style="font-size:18px;font-weight:800">${done} / ${ts.length}</div>
      </div>
      <div style="height:6px;background:var(--card2);border-radius:3px;overflow:hidden;margin-top:8px"><div style="height:100%;width:${pct}%;background:var(--green)"></div></div>
      <div style="font-size:11px;color:var(--sub);margin-top:8px;line-height:1.6">${esc(me.due)} · คะแนนเป็นความลับ ไม่มีใครเห็นคำตอบของคุณในระบบนี้${mgr ? "" : " · ประเมินแต่ละคนได้ครั้งเดียว"}</div>
    </div></div>
    ${rows}`;
}

// ── เปิดฟอร์มประเมิน ──
async function rvOpen(nick) {
  const t = (RV.me.targets || []).find(x => x.nick === nick);
  if (!t) return;
  if (t.done && RV.me.kind === "staff") { toast(`ประเมิน ${nick} ไปแล้ว`, "err"); return; }
  RV.target = t;
  RV.answers = new Array(RV.me.questions.length).fill(null);
  RV.comment = "";
  if (RV.me.kind === "manager") {
    try {
      const d = await rvJson(await apiFetch("/api/review/mine?target=" + encodeURIComponent(nick)));
      if (d.scores) RV.answers = d.scores.map(v => (typeof v === "number" ? v : null));
    } catch (_) {}
  }
  RV.view = "form";
  rvRender();
  window.scrollTo(0, 0);
}

function rvPick(i, v) {
  RV.answers[i] = v;
  const g = document.getElementById("rvq" + i);
  if (g) g.querySelectorAll("button").forEach(b => {
    const on = String(b.dataset.v) === String(v);
    b.style.background = on ? "var(--green)" : "var(--card2)";
    b.style.color = on ? "#fff" : "var(--sub)";
  });
  const card = document.getElementById("rvc" + i);
  if (card) card.style.borderColor = "var(--border)";
  const left = RV.answers.filter(a => a === null).length;
  const c = document.getElementById("rvLeft");
  if (c) c.textContent = left ? `เหลืออีก ${left} ข้อ` : "ตอบครบแล้ว";
}

function rvRenderForm() {
  const me = RV.me, t = RV.target, mgr = me.kind === "manager";
  const opts = mgr ? [1, 2, 3, 4, 5, 6, 7, 8, 9, 10] : me.choices;
  const qs = me.questions.map((qq, i) => {
    const btns = opts.map(o => {
      const on = String(RV.answers[i]) === String(o);
      return `<button data-v="${esc(o)}" onclick="rvPick(${i}, ${mgr ? o : `'${esc(o)}'`})" style="flex:1;min-width:${mgr ? "26px" : "52px"};padding:8px 2px;border:0;border-radius:8px;font-family:inherit;font-size:${mgr ? 13 : 11}px;font-weight:700;cursor:pointer;background:${on ? "var(--green)" : "var(--card2)"};color:${on ? "#fff" : "var(--sub)"}">${esc(o)}</button>`;
    }).join("");
    return `<div class="card" id="rvc${i}" style="margin-bottom:8px"><div class="card-body" style="padding:12px">
      <div style="font-size:13px;margin-bottom:8px">${i + 1}. ${esc(qq)}</div>
      <div id="rvq${i}" style="display:flex;gap:4px;flex-wrap:${mgr ? "nowrap" : "wrap"}">${btns}</div>
    </div></div>`;
  }).join("");
  const left = RV.answers.filter(a => a === null).length;
  rvEl().innerHTML = `
    <div onclick="RV.view='list';rvRender()" style="color:var(--sub);font-size:13px;margin-bottom:10px;cursor:pointer">‹ กลับไปหน้ารายชื่อ</div>
    <div style="display:flex;align-items:center;gap:12px;margin-bottom:12px">
      ${rvAvatar(t.nick, 48)}
      <div>
        <div style="font-size:17px;font-weight:800">${t.self ? "ประเมินตัวเอง" : "ประเมิน " + esc(t.nick)}</div>
        <div style="font-size:11px;color:var(--sub)">ผู้ประเมิน: ${esc(me.nick)} (ยืนยันจาก LINE) · ${mgr ? "ให้คะแนน 1–10 ต่อข้อ" : "เลือกข้อละ 1 คำตอบ"}</div>
      </div>
    </div>
    ${qs}
    ${mgr ? "" : `<div class="card"><div class="card-body" style="padding:12px">
      <label style="font-size:12px">ความเห็นเพิ่มเติม (ไม่บังคับ)</label>
      <textarea id="rvComment" maxlength="1000" oninput="RV.comment=this.value">${esc(RV.comment)}</textarea>
    </div></div>`}
    <div id="rvLeft" style="text-align:center;font-size:12px;color:var(--sub);margin:6px 0">${left ? `เหลืออีก ${left} ข้อ` : "ตอบครบแล้ว"}</div>
    <button class="btn btn-green" id="rvSend" onclick="rvSubmit()">${mgr ? "บันทึกคะแนน " : "ส่งการประเมิน "}${t.self ? "ตัวเอง" : esc(t.nick)}</button>
    ${mgr ? `<div style="font-size:11px;color:var(--sub);text-align:center;margin-top:8px">หัวหน้าแก้คะแนนภายหลังได้ เปิดชื่อเดิมแล้วบันทึกใหม่</div>` : `<div style="font-size:11px;color:var(--sub);text-align:center;margin-top:8px">ส่งแล้วแก้ไม่ได้ ตรวจให้เรียบร้อยก่อนส่ง</div>`}`;
}

async function rvSubmit() {
  if (RV.view !== "form" || !RV.target) return;
  const missing = RV.answers.map((a, i) => (a === null ? i : -1)).filter(i => i >= 0);
  if (missing.length) {
    missing.forEach(i => { const c = document.getElementById("rvc" + i); if (c) c.style.borderColor = "var(--red)"; });
    document.getElementById("rvc" + missing[0])?.scrollIntoView({ behavior: "smooth", block: "center" });
    toast(`ยังไม่ได้ตอบ ${missing.length} ข้อ`, "err");
    return;
  }
  const btn = document.getElementById("rvSend");
  btn.disabled = true; btn.textContent = "กำลังส่ง...";
  try {
    await rvJson(await apiFetch("/api/review/submit", {
      method: "POST",
      body: JSON.stringify({ target: RV.target.nick, answers: RV.answers, comment: RV.comment }),
    }));
    toast(RV.me.kind === "manager" ? "บันทึกคะแนนแล้ว" : "ส่งการประเมินแล้ว ขอบคุณครับ");
    await loadReview();
  } catch (e) {
    toast(e.message, "err");
    btn.disabled = false; btn.textContent = "ลองส่งอีกครั้ง";
  }
}

// ── Admin: ติดตาม + ส่งเตือน + ตรวจการผูก LINE ──
async function rvLoadAdmin() {
  RV.view = "admin"; RV.remindArm = false;
  rvEl().innerHTML = rvSwitch() + `<div style="padding:24px;text-align:center;color:var(--sub);font-size:13px">กำลังโหลด...</div>`;
  try {
    if (RV.adminSub === "bind") RV.bind = (await rvJson(await apiFetch("/api/review/admin/bindings"))).bindings;
    else RV.status = (await rvJson(await apiFetch("/api/review/admin/status"))).people;
    rvRenderAdmin();
  } catch (e) {
    rvEl().innerHTML = rvSwitch() + `<div class="card"><div class="card-body" style="color:#ef9a9a;font-size:13px">❌ ${esc(e.message)}</div></div>`;
  }
}

function rvRenderAdmin() {
  if (!RV.status && !RV.bind) return rvLoadAdmin();
  const sub = (v, t) => `<button class="btn btn-sm ${RV.adminSub === v ? "btn-green" : "btn-grey"}" style="margin-right:6px" onclick="RV.adminSub='${v}';rvLoadAdmin()">${t}</button>`;
  let body = "";
  if (RV.adminSub === "bind") {
    body = (RV.bind || []).map(b => `
      <div class="card" style="margin-bottom:6px"><div class="card-body" style="padding:10px 12px;display:flex;align-items:center;gap:10px">
        ${rvAvatar(b.nick, 30)}
        <div style="flex:1"><div style="font-size:13px;font-weight:700">${esc(b.nick)} <span style="color:var(--sub);font-weight:400;font-size:11px">(${esc(b.otName)})</span></div>
        <div style="font-size:12px;color:${b.bound ? "var(--text)" : "var(--red)"}">LINE: ${b.bound ? esc(b.lineName || "-") : "ยังไม่ได้ผูก"}</div></div>
      </div></div>`).join("");
    body = `<div style="font-size:12px;color:var(--sub);margin-bottom:8px;line-height:1.6">ชื่อบัญชี LINE ที่ผูกกับแต่ละคนจริง ถ้าเห็นเป็นบัญชีโทรศัพท์บริษัท ให้คนนั้นผูก LINE ส่วนตัวใหม่ก่อนเริ่มประเมิน</div>` + body;
  } else {
    const ps = RV.status || [];
    const inc = ps.filter(p => p.missing.length);
    const row = p => `
      <div class="card" style="margin-bottom:6px"><div class="card-body" style="padding:10px 12px">
        <div style="display:flex;justify-content:space-between;align-items:center">
          <div style="font-size:13px;font-weight:700">${esc(p.nick)}${p.kind === "manager" ? ' <span style="font-size:10px;color:var(--blue)">หัวหน้า</span>' : ""}</div>
          <div style="font-size:13px;font-weight:800;color:${!p.missing.length ? "var(--green)" : p.done === 0 ? "var(--red)" : "var(--yellow)"}">${p.done}/${p.total}</div>
        </div>
        ${p.missing.length ? `<div style="font-size:11px;color:var(--sub);margin-top:3px">${p.done === 0 ? "ยังไม่เริ่ม" : "ขาด: " + p.missing.map(esc).join(", ")}</div>` : ""}
      </div></div>`;
    body = `
      <div class="card"><div class="card-body" style="display:flex;justify-content:space-around;text-align:center">
        <div><div style="font-size:22px;font-weight:800;color:var(--green)">${ps.length - inc.length}</div><div style="font-size:11px;color:var(--sub)">ครบแล้ว</div></div>
        <div><div style="font-size:22px;font-weight:800;color:var(--yellow)">${inc.length}</div><div style="font-size:11px;color:var(--sub)">ยังไม่ครบ</div></div>
      </div></div>
      ${inc.map(row).join("")}
      ${inc.length ? `<button class="btn btn-green" id="rvRemind" style="background:var(--orange);box-shadow:none;margin:6px 0" onclick="rvRemind()">ส่ง LINE เตือน ${inc.length} คนที่ยังไม่ครบ</button>
        <div id="rvRemindNote" style="font-size:12px;color:var(--sub);text-align:center;margin-bottom:10px"></div>` : `<div style="text-align:center;color:var(--green);font-size:13px;margin:10px 0">ทุกคนประเมินครบแล้ว 🎉</div>`}
      ${ps.filter(p => !p.missing.length).map(row).join("")}
      <div style="font-size:11px;color:var(--sub);text-align:center;margin-top:8px">ดูคะแนนได้ที่ Google Sheet "ผลแบบประเมินพนักงาน" เท่านั้น</div>`;
  }
  rvEl().innerHTML = rvSwitch() + `<div style="margin-bottom:10px">${sub("status", "ใครยังไม่ครบ")}${sub("bind", "ตรวจการผูก LINE")}</div>` + body;
}

async function rvRemind() {
  const inc = (RV.status || []).filter(p => p.missing.length);
  const note = document.getElementById("rvRemindNote");
  const btn = document.getElementById("rvRemind");
  if (!RV.remindArm) {
    RV.remindArm = true;
    note.innerHTML = `จะส่งถึง: <b style="color:var(--text)">${inc.map(p => esc(p.nick)).join(", ")}</b><br>กดปุ่มอีกครั้งเพื่อยืนยันส่ง`;
    btn.textContent = "ยืนยันส่งเตือน";
    return;
  }
  btn.disabled = true; btn.textContent = "กำลังส่ง...";
  try {
    const d = await rvJson(await apiFetch("/api/review/admin/remind", {
      method: "POST", body: JSON.stringify({ nicks: inc.map(p => p.nick) }),
    }));
    RV.remindArm = false;
    btn.textContent = "ส่งแล้ว";
    note.innerHTML = `ส่งแล้ว ${d.sent.length} คน${d.failed.length ? ` · ส่งไม่ได้: ${d.failed.map(esc).join(", ")}` : ""}`;
  } catch (e) {
    toast(e.message, "err");
    btn.disabled = false; btn.textContent = "ลองใหม่"; RV.remindArm = true;
  }
}
