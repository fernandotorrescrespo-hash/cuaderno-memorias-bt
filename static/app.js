let config = null;
let questions = [];
let visible = [];
let answers = JSON.parse(localStorage.getItem("memoriaAnswers") || "{}");
let index = Number(localStorage.getItem("memoriaIndex") || "0");

const els = {
  doneCount: document.getElementById("doneCount"),
  totalCount: document.getElementById("totalCount"),
  projectName: document.getElementById("projectName"),
  blocksNav: document.getElementById("blocksNav"),
  blockName: document.getElementById("blockName"),
  questionCode: document.getElementById("questionCode"),
  questionText: document.getElementById("questionText"),
  questionHelp: document.getElementById("questionHelp"),
  answerArea: document.getElementById("answerArea"),
  prevBtn: document.getElementById("prevBtn"),
  pendingBtn: document.getElementById("pendingBtn"),
  nextBtn: document.getElementById("nextBtn"),
  reviewBtn: document.getElementById("reviewBtn"),
  resetBtn: document.getElementById("resetBtn"),
  finalCard: document.getElementById("finalCard"),
  summary: document.getElementById("summary"),
  generateBtn: document.getElementById("generateBtn"),
  backToQuestionsBtn: document.getElementById("backToQuestionsBtn"),
  openNotebookBtn: document.getElementById("openNotebookBtn"),
  generateResult: document.getElementById("generateResult"),
};

function shouldShow(q) {
  if (!q.mostrar_si) return true;
  return answers[q.mostrar_si.id] === q.mostrar_si.valor;
}

function rebuildVisible() {
  visible = questions.filter(shouldShow);
  if (index >= visible.length) index = Math.max(0, visible.length - 1);
}

function answerIsComplete(q) {
  const value = answers[q.id];
  if (q.tipo === "si_no_detalle") {
    return value && value.value && (value.value === "NO" || (value.detail || "").trim());
  }
  if (q.tipo === "luminarias") {
    return Array.isArray(value) && value.some((row) => row.tipo || row.cantidad || row.potencia);
  }
  return value !== undefined && String(value).trim() !== "";
}

function saveLocal() {
  localStorage.setItem("memoriaAnswers", JSON.stringify(answers));
  localStorage.setItem("memoriaIndex", String(index));
  fetch("/api/save", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ answers }),
  }).catch(() => {});
}

function setAnswer(id, value) {
  answers[id] = value;
  saveLocal();
  rebuildVisible();
  render();
}

function inputText(q, multiline = false) {
  const tag = multiline ? "textarea" : "input";
  const value = answers[q.id] || "";
  els.answerArea.innerHTML = `<${tag} id="mainInput" ${multiline ? "" : 'type="text"'} placeholder="Escribe la respuesta aquí">${multiline ? escapeHtml(value) : ""}</${tag}>`;
  const input = document.getElementById("mainInput");
  if (!multiline) input.value = value;
  input.focus();
  input.addEventListener("input", () => {
    answers[q.id] = input.value;
    saveLocal();
    updateProgress();
  });
}

function inputOptions(q) {
  const current = answers[q.id] || "";
  els.answerArea.innerHTML = `<div class="chips">${q.opciones.map((op) => `<button class="chip ${current === op ? "selected" : ""}" type="button" data-value="${escapeAttr(op)}">${escapeHtml(op)}</button>`).join("")}</div>`;
  els.answerArea.querySelectorAll(".chip").forEach((btn) => {
    btn.addEventListener("click", () => setAnswer(q.id, btn.dataset.value));
  });
}

function inputSiNo(q) {
  const current = answers[q.id] || "";
  els.answerArea.innerHTML = `
    <div class="chips">
      <button class="chip ${current === "SI" ? "selected" : ""}" type="button" data-value="SI">SÍ</button>
      <button class="chip ${current === "NO" ? "selected" : ""}" type="button" data-value="NO">NO</button>
    </div>`;
  els.answerArea.querySelectorAll(".chip").forEach((btn) => {
    btn.addEventListener("click", () => setAnswer(q.id, btn.dataset.value));
  });
}

function inputSiNoDetail(q) {
  const current = answers[q.id] || {};
  const selected = current.value || "";
  els.answerArea.innerHTML = `
    <div class="chips">
      <button class="chip ${selected === "SI" ? "selected" : ""}" type="button" data-value="SI">SÍ</button>
      <button class="chip ${selected === "NO" ? "selected" : ""}" type="button" data-value="NO">NO</button>
    </div>
    <div class="detail-box ${selected === "SI" ? "" : "hidden"}">
      <input id="detailInput" type="text" placeholder="Indica locales o zonas" value="${escapeAttr(current.detail || "")}">
    </div>`;
  els.answerArea.querySelectorAll(".chip").forEach((btn) => {
    btn.addEventListener("click", () => {
      answers[q.id] = { value: btn.dataset.value, detail: current.detail || "" };
      saveLocal();
      render();
    });
  });
  const detail = document.getElementById("detailInput");
  if (detail) {
    detail.addEventListener("input", () => {
      answers[q.id] = { value: "SI", detail: detail.value };
      saveLocal();
      updateProgress();
    });
  }
}

function inputLuminarias(q) {
  const rows = Array.isArray(answers[q.id]) && answers[q.id].length ? answers[q.id] : [{ tipo: "", cantidad: "", potencia: "" }];
  answers[q.id] = rows;
  els.answerArea.innerHTML = `
    <table class="lum-table">
      <thead><tr><th>Tipo</th><th>Nº</th><th>W/unidad</th><th></th></tr></thead>
      <tbody>
        ${rows.map((row, i) => `
          <tr>
            <td><input data-i="${i}" data-k="tipo" value="${escapeAttr(row.tipo || "")}" placeholder="Vial"></td>
            <td><input data-i="${i}" data-k="cantidad" value="${escapeAttr(row.cantidad || "")}" placeholder="20"></td>
            <td><input data-i="${i}" data-k="potencia" value="${escapeAttr(row.potencia || "")}" placeholder="60"></td>
            <td><button class="ghost remove-row" type="button" data-i="${i}">Quitar</button></td>
          </tr>`).join("")}
      </tbody>
    </table>
    <button id="addLum" class="secondary" type="button">Añadir tipo</button>
    <p class="help" id="lumTotal"></p>`;
  els.answerArea.querySelectorAll("input").forEach((input) => {
    input.addEventListener("input", () => {
      answers[q.id][Number(input.dataset.i)][input.dataset.k] = input.value;
      saveLocal();
      updateLumTotal();
      updateProgress();
    });
  });
  els.answerArea.querySelectorAll(".remove-row").forEach((btn) => {
    btn.addEventListener("click", () => {
      answers[q.id].splice(Number(btn.dataset.i), 1);
      if (!answers[q.id].length) answers[q.id].push({ tipo: "", cantidad: "", potencia: "" });
      saveLocal();
      render();
    });
  });
  document.getElementById("addLum").addEventListener("click", () => {
    answers[q.id].push({ tipo: "", cantidad: "", potencia: "" });
    saveLocal();
    render();
  });
  updateLumTotal();
}

function updateLumTotal() {
  const rows = answers.luminarias || [];
  const total = rows.reduce((sum, row) => sum + (parseFloat(String(row.cantidad).replace(",", ".")) || 0) * (parseFloat(String(row.potencia).replace(",", ".")) || 0), 0);
  const el = document.getElementById("lumTotal");
  if (el) el.textContent = `Potencia total calculada: ${formatNumber(total / 1000)} kW (${formatNumber(total)} W)`;
}

function renderAnswer(q) {
  if (q.tipo === "texto_largo") inputText(q, true);
  else if (q.tipo === "opciones") inputOptions(q);
  else if (q.tipo === "si_no") inputSiNo(q);
  else if (q.tipo === "si_no_detalle") inputSiNoDetail(q);
  else if (q.tipo === "luminarias") inputLuminarias(q);
  else inputText(q, false);
}

function updateProgress() {
  rebuildVisible();
  const done = visible.filter(answerIsComplete).length;
  els.doneCount.textContent = done;
  els.totalCount.textContent = visible.length;
  els.projectName.textContent = answers.titulo_proyecto || "Sin título";
  renderBlocks();
}

function renderBlocks() {
  const groups = [];
  visible.forEach((q, i) => {
    let group = groups.find((g) => g.name === q.bloque);
    if (!group) {
      group = { name: q.bloque, total: 0, done: 0, first: i };
      groups.push(group);
    }
    group.total += 1;
    if (answerIsComplete(q)) group.done += 1;
  });
  const currentBlock = visible[index]?.bloque;
  els.blocksNav.innerHTML = groups.map((g) => `
    <button type="button" class="block-link ${g.name === currentBlock ? "active" : ""} ${g.done === g.total ? "complete" : ""}" data-index="${g.first}">
      <span>${escapeHtml(g.name)}</span>
      <span class="count">${g.done}/${g.total}</span>
    </button>`).join("");
  els.blocksNav.querySelectorAll(".block-link").forEach((btn) => {
    btn.addEventListener("click", () => {
      index = Number(btn.dataset.index);
      saveLocal();
      render();
    });
  });
}

function render() {
  rebuildVisible();
  updateProgress();
  els.finalCard.classList.add("hidden");
  document.querySelector(".question-card").classList.remove("hidden");
  const q = visible[index];
  if (!q) {
    showFinal();
    return;
  }
  els.blockName.textContent = q.bloque;
  els.questionCode.textContent = q.id;
  els.questionText.textContent = q.pregunta;
  els.questionHelp.textContent = q.ayuda || "Introduce el dato y avanza. Si no lo sabes todavía, puedes marcarlo como pendiente.";
  els.prevBtn.disabled = index === 0;
  els.nextBtn.textContent = index === visible.length - 1 ? "Revisar" : "Siguiente";
  renderAnswer(q);
}

function next() {
  if (index < visible.length - 1) {
    index += 1;
    saveLocal();
    render();
  } else {
    showFinal();
  }
}

function prev() {
  if (index > 0) {
    index -= 1;
    saveLocal();
    render();
  }
}

function markPending() {
  const q = visible[index];
  if (!q) return;
  if (q.tipo === "si_no_detalle") answers[q.id] = { value: "NO", detail: "" };
  else if (q.tipo === "luminarias") answers[q.id] = [];
  else answers[q.id] = "PENDIENTE";
  saveLocal();
  next();
}

function showFinal() {
  updateProgress();
  document.querySelector(".question-card").classList.add("hidden");
  els.finalCard.classList.remove("hidden");
  els.summary.innerHTML = visible.map((q) => {
    const value = displayValue(q, answers[q.id]);
    return `<div class="summary-row"><strong>${escapeHtml(q.pregunta)}</strong><span class="${value ? "" : "empty-value"}">${escapeHtml(value || "PENDIENTE")}</span></div>`;
  }).join("");
}

function displayValue(q, value) {
  if (value === undefined || value === null || value === "") return "";
  if (q.tipo === "si_no_detalle") {
    return value.value === "SI" ? `SÍ - ${value.detail || ""}` : "NO";
  }
  if (q.tipo === "luminarias") {
    const rows = Array.isArray(value) ? value : [];
    return rows.filter((r) => r.tipo || r.cantidad || r.potencia).map((r) => `${r.tipo || "Tipo"}: ${r.cantidad || "?"} x ${r.potencia || "?"} W`).join("; ");
  }
  return String(value);
}

async function generateWord() {
  els.generateResult.className = "result";
  els.generateResult.textContent = "Generando Word sobre la plantilla original...";
  try {
    const res = await fetch("/api/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ answers }),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "No se ha podido generar.");
    const warning = data.audit && data.audit.leftover_count ? ` Quedan ${data.audit.leftover_count} marcas por revisar.` : "";
    els.generateResult.className = "result ok";
    els.generateResult.innerHTML = `Word generado.${warning}<br><a class="download-link" href="${data.download}">Descargar documento</a>`;
  } catch (err) {
    els.generateResult.className = "result bad";
    els.generateResult.textContent = err.message;
  }
}

function resetNotebook() {
  if (!confirm("¿Quieres vaciar las respuestas y empezar de nuevo?")) return;
  answers = {};
  index = 0;
  localStorage.removeItem("memoriaAnswers");
  localStorage.removeItem("memoriaIndex");
  saveLocal();
  render();
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function escapeAttr(value) {
  return escapeHtml(value).replace(/`/g, "&#96;");
}

function formatNumber(value) {
  if (!Number.isFinite(value)) return "0";
  return value.toLocaleString("es-ES", { maximumFractionDigits: 2 });
}

async function init() {
  const res = await fetch("/api/questions");
  config = await res.json();
  questions = config.preguntas;
  rebuildVisible();
  render();
}

els.prevBtn.addEventListener("click", prev);
els.nextBtn.addEventListener("click", next);
els.pendingBtn.addEventListener("click", markPending);
els.reviewBtn.addEventListener("click", showFinal);
els.backToQuestionsBtn.addEventListener("click", render);
els.openNotebookBtn.addEventListener("click", render);
els.resetBtn.addEventListener("click", resetNotebook);
els.generateBtn.addEventListener("click", generateWord);

init();
