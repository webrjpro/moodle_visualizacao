const palette = ["#276ef1", "#20875a", "#c57517", "#bd3d2a", "#16859a", "#6f55d9", "#6b7b85", "#172026"];

const intro = document.getElementById("intro");
const dropzone = document.getElementById("dropzone");
const fileInput = document.getElementById("fileInput");
const status = document.getElementById("status");
const report = document.getElementById("report");
const dateStartInput = document.getElementById("dateStart");
const dateEndInput = document.getElementById("dateEnd");
let accessChartResizeHandler = null;

dropzone.addEventListener("click", () => fileInput.click());
fileInput.addEventListener("change", (event) => {
  if (event.target.files.length) handleFile(event.target.files[0]);
});

["dragenter", "dragover"].forEach((name) => {
  dropzone.addEventListener(name, (event) => {
    event.preventDefault();
    event.stopPropagation();
    dropzone.classList.add("drag");
    dropzone.classList.remove("error");
  });
});

["dragleave", "drop"].forEach((name) => {
  dropzone.addEventListener(name, (event) => {
    event.preventDefault();
    event.stopPropagation();
    dropzone.classList.remove("drag");
  });
});

dropzone.addEventListener("drop", (event) => {
  const file = event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files[0];
  if (file) handleFile(file);
});

window.addEventListener("dragover", (event) => event.preventDefault());
window.addEventListener("drop", (event) => event.preventDefault());

function setStatus(message, isError = false) {
  status.textContent = message;
  status.classList.toggle("err", isError);
  dropzone.classList.toggle("error", isError);
}

async function handleFile(file) {
  setStatus(`Lendo "${file.name}"...`);
  try {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const sheet = workbook.Sheets["Dados_Moodle"];
    if (!sheet) {
      const sheetNames = workbook.SheetNames.join(", ");
      throw new Error(`Aba "Dados_Moodle" não encontrada. Abas disponíveis: ${sheetNames}`);
    }
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", raw: false });
    const students = parseStudents(rows);
    if (!students.length) throw new Error("Nenhum aluno encontrado na aba Dados_Moodle.");
    const period = { start: dateStartInput.value, end: dateEndInput.value };
    renderReport(students, file.name, period);
  } catch (error) {
    console.error(error);
    setStatus(error.message || "Falha ao ler o arquivo.", true);
  }
}

function normalizeHeader(value) {
  let v = (value == null ? "" : String(value)).trim().toLowerCase();
  v = v.normalize("NFKD").replace(/[̀-ͯ]/g, "");
  v = v.replace(/º/g, "o");
  v = v.replace(/[\/().\-]/g, " ");
  v = v.replace(/\s+/g, " ").trim();
  return v;
}

function toFloat(value) {
  if (value == null || value === "") return null;
  const n = parseFloat(String(value).replace(",", "."));
  return isNaN(n) ? null : n;
}

function findDataTable(rows) {
  for (let i = 0; i < rows.length; i++) {
    const normalized = rows[i].map(normalizeHeader);
    if (normalized.includes("nome sobrenome") && normalized.includes("ultimo acesso ao curso")) {
      return { header: rows[i], data: rows.slice(i + 1) };
    }
  }
  throw new Error("Cabeçalho de dados não encontrado na planilha.");
}

function parseStudents(rows) {
  const { header, data } = findDataTable(rows);
  const headerMap = {};
  header.forEach((value, index) => {
    headerMap[normalizeHeader(value)] = index;
  });

  const get = (row, name) => {
    const idx = headerMap[name];
    if (idx === undefined || idx >= row.length) return "";
    const v = row[idx];
    return (v == null ? "" : String(v)).trim();
  };

  const students = [];
  for (const row of data) {
    const nome = get(row, "nome sobrenome");
    if (!nome) continue;
    students.push({
      numero: get(row, "no"),
      nome,
      papeis: get(row, "papeis"),
      grupos: get(row, "grupos"),
      ultimoAcesso: get(row, "ultimo acesso ao curso"),
      situacao: get(row, "situacao"),
      diasSemAcesso: toFloat(get(row, "dias sem acesso aprox")),
      horasSemAcesso: toFloat(get(row, "horas sem acesso aprox")),
    });
  }
  return students;
}

function accessBucket(student) {
  if (student.ultimoAcesso.trim().toLowerCase() === "nunca") return "Nunca acessaram";
  if (student.diasSemAcesso == null) return "Sem informação";
  if (student.diasSemAcesso <= 7) return "0 a 7 dias";
  if (student.diasSemAcesso <= 15) return "8 a 15 dias";
  if (student.diasSemAcesso <= 30) return "16 a 30 dias";
  if (student.diasSemAcesso <= 45) return "31 a 45 dias";
  if (student.diasSemAcesso <= 60) return "46 a 60 dias";
  return "Mais de 60 dias";
}

function percentage(value, total) {
  if (!total) return "0%";
  return `${(value / total * 100).toFixed(1)}%`;
}

function escapeHtml(value) {
  return String(value == null ? "" : value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function counter(items, key) {
  const map = new Map();
  for (const item of items) {
    const k = key(item);
    map.set(k, (map.get(k) || 0) + 1);
  }
  return map;
}

function formatBrDate(iso) {
  if (!iso) return "";
  const parts = iso.split("-");
  if (parts.length !== 3) return iso;
  return `${parts[2]}/${parts[1]}/${parts[0]}`;
}

function buildPeriodLabel(period) {
  if (!period) return "";
  const start = formatBrDate(period.start);
  const end = formatBrDate(period.end);
  if (start && end) return `Período analisado: ${start} a ${end}`;
  if (start) return `Período analisado: a partir de ${start}`;
  if (end) return `Período analisado: até ${end}`;
  return "";
}

function renderReport(students, sourceName, period) {
  const total = students.length;
  const sequenceNumbers = students
    .map((s) => parseInt(s.numero, 10))
    .filter((n) => !isNaN(n))
    .sort((a, b) => a - b);
  const maxNumber = sequenceNumbers[sequenceNumbers.length - 1] || 0;
  const presentSet = new Set(sequenceNumbers);
  const missingNumbers = [];
  for (let n = 1; n <= maxNumber; n++) if (!presentSet.has(n)) missingNumbers.push(n);

  const neverAccessed = students.filter((s) => s.ultimoAcesso.trim().toLowerCase() === "nunca");
  const accessed = students.filter((s) => s.ultimoAcesso.trim().toLowerCase() !== "nunca");
  const active = students.filter((s) => s.situacao.trim().toLowerCase() === "ativo");
  const withoutGroup = students.filter((s) => {
    const g = s.grupos.trim().toLowerCase();
    return g === "" || g === "nenhum grupo";
  });
  const days = students.map((s) => s.diasSemAcesso).filter((v) => v != null);
  const avgDays = days.length ? (days.reduce((a, b) => a + b, 0) / days.length) : 0;

  const bucketOrder = [
    "Nunca acessaram",
    "0 a 7 dias",
    "8 a 15 dias",
    "16 a 30 dias",
    "31 a 45 dias",
    "46 a 60 dias",
    "Mais de 60 dias",
    "Sem informação",
  ];
  const bucketCounts = counter(students, accessBucket);
  const buckets = bucketOrder.map((label) => ({ label, value: bucketCounts.get(label) || 0 }));

  const statusCounts = counter(students, (s) => s.situacao || "Sem informação");
  const groupCounts = counter(students, (s) => {
    const g = s.grupos.trim().toLowerCase();
    return g === "" || g === "nenhum grupo" ? "Sem grupo" : "Com grupo";
  });
  const roleCounts = counter(students, (s) => s.papeis || "Sem informação");

  const longestAbsences = students
    .filter((s) => s.diasSemAcesso != null)
    .sort((a, b) => b.diasSemAcesso - a.diasSemAcesso)
    .slice(0, 12);

  const metrics = [
    ["Total de registros", String(total), ""],
    ["Nunca acessaram", String(neverAccessed.length), percentage(neverAccessed.length, total)],
    ["Já acessaram", String(accessed.length), percentage(accessed.length, total)],
    ["Alunos ativos", String(active.length), percentage(active.length, total)],
    ["Sem grupo", String(withoutGroup.length), percentage(withoutGroup.length, total)],
    ["Média sem acesso", days.length ? `${avgDays.toFixed(1)} dias` : "0 dias", "somente quem acessou"],
  ];

  const metricCards = metrics.map(([label, value, note]) => `
    <article class="metric">
      <span>${escapeHtml(label)}</span>
      <strong>${escapeHtml(value)}</strong>
      <small>${escapeHtml(note)}</small>
    </article>
  `).join("");

  const qualityMessage = missingNumbers.length
    ? `Numeração com lacunas: ${missingNumbers.join(", ")}.`
    : "Numeração sequencial sem lacunas.";

  const attentionRows = longestAbsences.map((s, i) => `
    <tr>
      <td>${i + 1}</td>
      <td>${escapeHtml(s.nome)}</td>
      <td>${escapeHtml(s.ultimoAcesso)}</td>
      <td>${s.diasSemAcesso.toFixed(2)}</td>
      <td>${escapeHtml(s.situacao)}</td>
    </tr>
  `).join("");

  const allRows = students.map((s, i) => `
    <tr>
      <td>${i + 1}</td>
      <td>${escapeHtml(s.nome)}</td>
      <td>${escapeHtml(s.papeis)}</td>
      <td>${escapeHtml(s.grupos)}</td>
      <td>${escapeHtml(s.ultimoAcesso)}</td>
      <td>${escapeHtml(s.situacao)}</td>
      <td>${s.diasSemAcesso == null ? "" : s.diasSemAcesso.toFixed(2)}</td>
      <td>${s.horasSemAcesso == null ? "" : s.horasSemAcesso.toFixed(0)}</td>
    </tr>
  `).join("");

  const generatedAt = new Date().toLocaleString("pt-BR", {
    day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit",
  });

  const periodLabel = buildPeriodLabel(period);
  const periodHtml = periodLabel
    ? `<span class="period-line">${escapeHtml(periodLabel)}</span>`
    : "";

  report.innerHTML = `
    <header class="report-header">
      <div class="header-inner">
        <div class="header-copy">
          <h1>Relatório Moodle</h1>
          <div class="header-meta">
            ${periodHtml}
          </div>
        </div>
        <div class="header-actions">
          <button class="toolbar-button" type="button" id="printBtn">Imprimir PDF colorido</button>
          <button class="toolbar-button" type="button" id="newFileBtn">Outro arquivo</button>
        </div>
      </div>
    </header>

    <main>
      <div class="metrics">${metricCards}</div>

      <section class="quality">
        <p><strong>Conferência dos dados:</strong> foram lidos ${total} registro(s) reais da aba Dados_Moodle. ${escapeHtml(qualityMessage)}</p>
      </section>

      <div class="grid">
        <section>
          <div class="chart-title">
            <h2>Distribuição por tempo sem acesso</h2>
            <small>${generatedAt}</small>
          </div>
          <div class="bars" id="bucket-chart"></div>
        </section>

        <section>
          <div class="chart-title">
            <h2>Acesso ao curso</h2>
            <small>Total: ${total}</small>
          </div>
          <div class="access-chart">
            <canvas id="access-canvas" class="access-canvas" aria-label="Gráfico 3D de acesso ao curso"></canvas>
            <div class="legend" id="access-legend"></div>
          </div>
        </section>
      </div>

      <div class="grid">
        <section>
          <div class="chart-title">
            <h2>Situação e grupos</h2>
            <small>Visão operacional</small>
          </div>
          <div class="bars" id="status-chart"></div>
          <p class="note">A leitura atual encontrou ${withoutGroup.length} aluno(s) sem grupo informado.</p>
        </section>

        <section>
          <div class="chart-title">
            <h2>Papéis no curso</h2>
            <small>Base Moodle</small>
          </div>
          <div class="bars" id="roles-chart"></div>
        </section>
      </div>

      <section>
        <div class="chart-title">
          <h2>Alunos com maior tempo sem acesso</h2>
          <small>Top ${longestAbsences.length}</small>
        </div>
        <table>
          <thead>
            <tr>
              <th>Item</th><th>Aluno</th><th>Último acesso</th><th>Dias sem acesso</th><th>Situação</th>
            </tr>
          </thead>
          <tbody>${attentionRows}</tbody>
        </table>
      </section>

      <section class="all-students">
        <div class="chart-title">
          <h2>Lista completa de alunos</h2>
          <small>${total} registro(s)</small>
        </div>
        <table>
          <thead>
            <tr>
              <th>Item</th><th>Aluno</th><th>Papel</th><th>Grupo</th><th>Último acesso</th><th>Situação</th><th>Dias</th><th>Horas</th>
            </tr>
          </thead>
          <tbody>${allRows}</tbody>
        </table>
      </section>
    </main>
  `;

  renderBars("bucket-chart", buckets);
  renderBars("status-chart", [
    ...Array.from(statusCounts, ([label, value]) => ({ label, value })),
    ...Array.from(groupCounts, ([label, value]) => ({ label, value })),
  ]);
  renderBars("roles-chart", Array.from(roleCounts, ([label, value]) => ({ label, value })));
  renderAccess(accessed.length, neverAccessed.length);

  document.getElementById("printBtn").addEventListener("click", () => window.print());
  document.getElementById("newFileBtn").addEventListener("click", () => {
    report.hidden = true;
    report.innerHTML = "";
    if (accessChartResizeHandler) {
      window.removeEventListener("resize", accessChartResizeHandler);
      accessChartResizeHandler = null;
    }
    intro.hidden = false;
    fileInput.value = "";
    setStatus("Aguardando arquivo. A planilha precisa ter uma aba chamada \"Dados_Moodle\".");
    dateStartInput.value = "";
    dateEndInput.value = "";
  });

  intro.hidden = true;
  report.hidden = false;
  window.scrollTo({ top: 0 });
}

function renderBars(targetId, items) {
  const target = document.getElementById(targetId);
  if (!target) return;
  const max = Math.max(...items.map((item) => item.value), 1);
  target.innerHTML = items.map((item, index) => {
    const ratio = Math.max(0.02, item.value / max);
    const fillWidth = (ratio * 100).toFixed(2);
    const color = palette[index % palette.length];
    return `
      <div class="bar-row">
        <strong>${escapeHtml(item.label)}</strong>
        <svg class="bar-svg" viewBox="0 0 100 18" preserveAspectRatio="none" aria-hidden="true">
          <rect x="0" y="0" width="100" height="18" rx="9" ry="9" fill="#edf2f5"></rect>
          <rect x="0" y="0" width="${fillWidth}" height="18" rx="9" ry="9" fill="${color}"></rect>
        </svg>
        <span class="bar-value">${item.value}</span>
      </div>
    `;
  }).join("");
}

function renderAccess(accessedCount, neverCount) {
  const accessedColor = "#20875a";
  const neverColor = "#bd3d2a";
  const total = accessedCount + neverCount;

  const legendItems = [
    { label: "Já acessaram", value: accessedCount, color: accessedColor },
    { label: "Nunca acessaram", value: neverCount, color: neverColor },
  ];
  document.getElementById("access-legend").innerHTML = legendItems.map((item) => `
    <div class="legend-item">
      <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true"><circle cx="7" cy="7" r="6" fill="${item.color}"></circle></svg>
      <strong>${escapeHtml(item.label)}</strong>
      <span>${item.value}</span>
    </div>
  `).join("");

  if (accessChartResizeHandler) window.removeEventListener("resize", accessChartResizeHandler);
  accessChartResizeHandler = () => drawAccessCanvas(accessedCount, neverCount);
  window.addEventListener("resize", accessChartResizeHandler);
  requestAnimationFrame(accessChartResizeHandler);
}

function drawAccessCanvas(accessedCount, neverCount) {
  const canvas = document.getElementById("access-canvas");
  if (!canvas) return;

  const width = Math.max(280, Math.floor(canvas.clientWidth || 320));
  const height = Math.max(230, Math.floor(canvas.clientHeight || 250));
  const dpr = window.devicePixelRatio || 1;
  canvas.width = Math.round(width * dpr);
  canvas.height = Math.round(height * dpr);
  const ctx = canvas.getContext("2d");
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
  ctx.clearRect(0, 0, width, height);

  const total = accessedCount + neverCount;
  const slices = [
    { label: "Já acessaram", value: accessedCount, color: "#20875a" },
    { label: "Nunca acessaram", value: neverCount, color: "#bd3d2a" },
  ].filter((slice) => slice.value > 0);

  const cx = width * 0.46;
  const cy = height * 0.47;
  const rx = Math.min(width * 0.3, 118);
  const ry = rx * 0.5;
  const depth = Math.min(34, height * 0.14);
  const startAngle = -Math.PI * 0.68;

  ctx.shadowColor = "rgba(23, 32, 38, 0.18)";
  ctx.shadowBlur = 18;
  ctx.shadowOffsetY = 10;
  drawLayer(ctx, slices, total, cx, cy + depth, rx, ry, startAngle, true);
  ctx.shadowColor = "transparent";

  for (let z = depth; z >= 1; z -= 2) {
    drawLayer(ctx, slices, total, cx, cy + z, rx, ry, startAngle, true);
  }

  drawLayer(ctx, slices, total, cx, cy, rx, ry, startAngle, false);

  drawAccessLabels(ctx, slices, total, cx, cy, rx, ry, startAngle, width);
}

function drawLayer(ctx, slices, total, cx, cy, rx, ry, startAngle, sideLayer) {
  let angle = startAngle;
  for (const slice of slices) {
    const sliceAngle = total ? (slice.value / total) * Math.PI * 2 : 0;
    const endAngle = angle + sliceAngle;
    const midAngle = angle + sliceAngle / 2;
    const offset = sideLayer ? 0 : 4;
    const ox = Math.cos(midAngle) * offset;
    const oy = Math.sin(midAngle) * offset * 0.55;

    ctx.beginPath();
    ctx.moveTo(cx + ox, cy + oy);
    ctx.ellipse(cx + ox, cy + oy, rx, ry, 0, angle, endAngle);
    ctx.closePath();
    ctx.fillStyle = sideLayer ? darken(slice.color, 0.7) : slice.color;
    ctx.fill();

    if (!sideLayer) {
      ctx.strokeStyle = "rgba(255,255,255,0.86)";
      ctx.lineWidth = 2;
      ctx.stroke();
    }
    angle = endAngle;
  }
}

function drawAccessLabels(ctx, slices, total, cx, cy, rx, ry, startAngle, width) {
  let angle = startAngle;
  ctx.font = "700 12px Arial, Helvetica, sans-serif";
  ctx.textBaseline = "middle";

  for (const slice of slices) {
    const sliceAngle = total ? (slice.value / total) * Math.PI * 2 : 0;
    const midAngle = angle + sliceAngle / 2;
    const percent = total ? `${(slice.value / total * 100).toFixed(1)}%` : "0%";
    const edgeX = cx + Math.cos(midAngle) * rx * 1.02;
    const edgeY = cy + Math.sin(midAngle) * ry * 1.02;
    const bendX = cx + Math.cos(midAngle) * rx * 1.22;
    const bendY = cy + Math.sin(midAngle) * ry * 1.36;
    const labelRight = Math.cos(midAngle) >= 0;
    const boxW = 88;
    const boxH = 32;
    let boxX = labelRight ? bendX + 10 : bendX - boxW - 10;
    boxX = Math.max(8, Math.min(width - boxW - 8, boxX));
    const boxY = Math.max(8, bendY - boxH / 2);
    const lineEndX = labelRight ? boxX : boxX + boxW;
    const lineEndY = boxY + boxH / 2;

    ctx.strokeStyle = slice.color;
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(edgeX, edgeY);
    ctx.lineTo(bendX, bendY);
    ctx.lineTo(lineEndX, lineEndY);
    ctx.stroke();

    ctx.fillStyle = slice.color;
    ctx.beginPath();
    ctx.arc(edgeX, edgeY, 3, 0, Math.PI * 2);
    ctx.fill();

    roundRect(ctx, boxX, boxY, boxW, boxH, 7);
    ctx.fillStyle = "#ffffff";
    ctx.fill();
    ctx.strokeStyle = slice.color;
    ctx.lineWidth = 2;
    ctx.stroke();

    ctx.fillStyle = "#172026";
    ctx.textAlign = "center";
    ctx.fillText(percent, boxX + boxW / 2, boxY + boxH / 2);
    angle += sliceAngle;
  }
}

function roundRect(ctx, x, y, width, height, radius) {
  ctx.beginPath();
  ctx.moveTo(x + radius, y);
  ctx.lineTo(x + width - radius, y);
  ctx.quadraticCurveTo(x + width, y, x + width, y + radius);
  ctx.lineTo(x + width, y + height - radius);
  ctx.quadraticCurveTo(x + width, y + height, x + width - radius, y + height);
  ctx.lineTo(x + radius, y + height);
  ctx.quadraticCurveTo(x, y + height, x, y + height - radius);
  ctx.lineTo(x, y + radius);
  ctx.quadraticCurveTo(x, y, x + radius, y);
  ctx.closePath();
}

function darken(hex, factor) {
  const value = hex.replace("#", "");
  const r = Math.round(parseInt(value.slice(0, 2), 16) * factor);
  const g = Math.round(parseInt(value.slice(2, 4), 16) * factor);
  const b = Math.round(parseInt(value.slice(4, 6), 16) * factor);
  return `rgb(${r}, ${g}, ${b})`;
}
