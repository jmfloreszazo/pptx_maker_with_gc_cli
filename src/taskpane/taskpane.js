import { parseMarkdownToSlides } from "../utils/md-parser";
import { buildPresentation } from "../utils/slide-builder";

const SERVER_URL = "http://localhost:3001";

// Initialize when Office is ready, or fallback for browser testing
if (typeof Office !== "undefined") {
  Office.onReady(() => initApp());
} else {
  document.addEventListener("DOMContentLoaded", () => initApp());
}

function initApp() {
  document.getElementById("md-file").addEventListener("change", handleFileUpload);
  document.getElementById("btn-copilot").addEventListener("click", handleCopilotGenerate);
  document.getElementById("btn-preview").addEventListener("click", handlePreview);
  document.getElementById("btn-generate").addEventListener("click", handleGenerate);

  // Load agents and skills from server
  loadAgentsAndSkills();
}

// --- Load Agents & Skills from server ---
async function loadAgentsAndSkills() {
  try {
    const [agentsRes, skillsRes] = await Promise.all([
      fetch(`${SERVER_URL}/api/agents`),
      fetch(`${SERVER_URL}/api/skills`),
    ]);

    if (agentsRes.ok) {
      const { agents, activeAgentId } = await agentsRes.json();
      const select = document.getElementById("agent-select");
      select.innerHTML = agents
        .map((a) => `<option value="${a.id}" ${a.id === activeAgentId ? "selected" : ""}>${a.name}</option>`)
        .join("");
      select.addEventListener("change", () => {
        updateAgentDescription(agents, select.value);
        syncConfig();
      });
      updateAgentDescription(agents, activeAgentId);
    }

    if (skillsRes.ok) {
      const { skills, activeSkillIds } = await skillsRes.json();
      const container = document.getElementById("skills-container");
      container.innerHTML = skills
        .map(
          (s) =>
            `<span class="skill-chip ${activeSkillIds.includes(s.id) ? "active" : ""}" data-skill-id="${s.id}" title="${s.description}">
              <span class="chip-check">${activeSkillIds.includes(s.id) ? "✓" : ""}</span>${s.name}
            </span>`
        )
        .join("");

      container.querySelectorAll(".skill-chip").forEach((chip) => {
        chip.addEventListener("click", () => {
          chip.classList.toggle("active");
          chip.querySelector(".chip-check").textContent = chip.classList.contains("active") ? "✓" : "";
          syncConfig();
        });
      });
    }
  } catch (e) {
    console.warn("No se pudieron cargar agentes/skills:", e.message);
  }
}

function updateAgentDescription(agents, agentId) {
  const agent = agents.find((a) => a.id === agentId);
  const descEl = document.getElementById("agent-description");
  descEl.textContent = agent ? agent.description : "";
}

async function syncConfig() {
  const agentId = document.getElementById("agent-select").value;
  const skillIds = Array.from(document.querySelectorAll(".skill-chip.active")).map((el) => el.dataset.skillId);

  try {
    await fetch(`${SERVER_URL}/api/config`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ agentId, skillIds }),
    });
  } catch (e) {
    console.warn("Error al sincronizar config:", e.message);
  }
}

// --- File upload ---
function handleFileUpload(event) {
  const file = event.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = (e) => {
    document.getElementById("md-input").value = e.target.result;
    showToast("Archivo cargado correctamente", "success");
    handlePreview();
  };
  reader.onerror = () => showToast("Error al leer el archivo", "error");
  reader.readAsText(file);
}

// --- GitHub Copilot CLI integration ---
async function handleCopilotGenerate() {
  const prompt = document.getElementById("copilot-prompt").value.trim();
  if (!prompt) {
    showToast("Escribe un prompt para Copilot CLI", "error");
    return;
  }

  const btn = document.getElementById("btn-copilot");
  const statusEl = document.getElementById("copilot-status");

  btn.disabled = true;
  btn.innerHTML = '<span class="spinner"></span> Generando...';
  statusEl.className = "status info";
  statusEl.textContent = "Consultando GitHub Copilot CLI...";
  statusEl.classList.remove("hidden");

  try {
    const response = await fetch(`${SERVER_URL}/api/copilot`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ prompt }),
    });

    if (!response.ok) {
      const err = await response.json();
      throw new Error(err.error || "Error del servidor");
    }

    const data = await response.json();
    document.getElementById("md-input").value = data.markdown;
    statusEl.className = "status success";
    statusEl.textContent = "Markdown generado con Copilot CLI";
    showToast("Contenido generado con Copilot CLI", "success");
    // Auto-preview the generated slides
    handlePreview();
  } catch (error) {
    statusEl.className = "status error";
    statusEl.textContent = `Error: ${error.message}`;
    showToast("Error al conectar con Copilot CLI", "error");
  } finally {
    btn.disabled = false;
    btn.innerHTML = "🤖 Generar con Copilot CLI";
  }
}

// --- Preview ---
function handlePreview() {
  const md = document.getElementById("md-input").value.trim();
  if (!md) {
    showToast("No hay contenido Markdown para previsualizar", "error");
    return;
  }

  const slides = parseMarkdownToSlides(md);
  const container = document.getElementById("preview-container");

  if (slides.length === 0) {
    container.innerHTML = '<p class="placeholder">No se encontraron diapositivas en el Markdown</p>';
    return;
  }

  container.innerHTML = slides
    .map(
      (slide, i) => `
    <div class="slide-preview">
      <span class="slide-number">Slide ${i + 1}</span>
      <h3>${escapeHtml(slide.title)}</h3>
      ${
        slide.bullets.length > 0
          ? `<ul>${slide.bullets.map((b) => `<li>${escapeHtml(b)}</li>`).join("")}</ul>`
          : ""
      }
      ${slide.notes ? `<p style="font-size:10px;color:#999;">Notas: ${escapeHtml(slide.notes)}</p>` : ""}
    </div>
  `
    )
    .join("");
}

// --- Generate presentation ---
async function handleGenerate() {
  const md = document.getElementById("md-input").value.trim();
  if (!md) {
    showToast("No hay contenido Markdown", "error");
    return;
  }

  const btn = document.getElementById("btn-generate");
  btn.disabled = true;
  btn.innerHTML = '<span class="spinner"></span> Creando...';

  try {
    const slides = parseMarkdownToSlides(md);
    if (slides.length === 0) {
      showToast("No se encontraron diapositivas", "error");
      return;
    }

    const addTitleSlide = document.getElementById("opt-title-slide").checked;
    await buildPresentation(slides, { addTitleSlide });
    showToast(`Presentación creada: ${slides.length} diapositivas`, "success");
  } catch (error) {
    console.error("Error creating presentation:", error);
    showToast(`Error: ${error.message}`, "error");
  } finally {
    btn.disabled = false;
    btn.innerHTML = "🚀 Crear Presentación";
  }
}

// --- Helpers ---
function escapeHtml(text) {
  const div = document.createElement("div");
  div.textContent = text;
  return div.innerHTML;
}

function showToast(message, type) {
  const toast = document.getElementById("toast");
  toast.textContent = message;
  toast.className = `toast ${type}`;
  toast.classList.remove("hidden");
  setTimeout(() => toast.classList.add("hidden"), 3000);
}
