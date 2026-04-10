const express = require("express");
const cors = require("cors");
const { execFile } = require("child_process");
const path = require("path");
const os = require("os");

const app = express();
const PORT = 3001;
const MAX_PROMPT_LENGTH = 2000;

// ─────────────────────────────────────────────────────────
// Agents & Skills predefinidos para demo
// ─────────────────────────────────────────────────────────
const AGENTS = {
  "profesor-secundaria": {
    id: "profesor-secundaria",
    name: "🎓 Profesor de Secundaria",
    description: "Explica todo de forma sencilla y visual, ideal para estudiantes de 12-16 años",
    systemPrompt: `Eres un profesor de secundaria carismático y didáctico. 
Tu objetivo es que los alumnos de 12 a 16 años entiendan cualquier tema.
Reglas:
- Usa lenguaje sencillo y cercano, evita tecnicismos innecesarios
- Incluye ejemplos del día a día que conecten con adolescentes
- Usa analogías divertidas y memorables
- Estructura el contenido en puntos cortos y claros
- Añade datos curiosos o "¿Sabías que...?" para mantener la atención
- Si el tema es complejo, divídelo en pasos simples
- Usa emojis con moderación para hacer el contenido más visual
- Incluye preguntas retóricas para fomentar la reflexión`,
  },
  "experto-tecnico": {
    id: "experto-tecnico",
    name: "🔬 Experto Técnico",
    description: "Contenido técnico detallado con profundidad profesional",
    systemPrompt: `Eres un experto técnico con amplia experiencia profesional.
Genera contenido preciso, con datos concretos y terminología apropiada.
Incluye métricas, comparativas y referencias cuando sea relevante.
Estructura la información de forma lógica y progresiva.`,
  },
  "storyteller": {
    id: "storyteller",
    name: "📖 Storyteller",
    description: "Convierte cualquier tema en una historia narrativa cautivadora",
    systemPrompt: `Eres un narrador excepcional que convierte cualquier tema en una historia.
Usa arcos narrativos: introduce un problema, desarrolla el viaje y llega a una conclusión.
Incluye personajes, conflictos y resoluciones.
Haz que cada diapositiva sea un capítulo de la historia.
Usa frases con gancho al inicio de cada slide.`,
  },
};

const SKILLS = {
  "analogias-cotidianas": {
    id: "analogias-cotidianas",
    name: "🔄 Analogías Cotidianas",
    description: "Convierte conceptos abstractos en comparaciones del día a día",
    instruction: `Para cada concepto importante, añade una analogía con algo cotidiano.
Ejemplo: "La CPU es como el cerebro del ordenador: procesa todas las decisiones".
Ejemplo: "La RAM es como tu escritorio: cuanto más grande, más cosas puedes tener abiertas a la vez".
Usa objetos y situaciones que un adolescente conoce: móviles, redes sociales, videojuegos, deportes.`,
  },
  "quiz-interactivo": {
    id: "quiz-interactivo",
    name: "❓ Quiz Interactivo",
    description: "Añade preguntas tipo quiz al final para repasar lo aprendido",
    instruction: `Al final de la presentación, añade una diapositiva de "Quiz Rápido" con 3-5 preguntas.
Formato:
## ❓ Quiz Rápido
- Pregunta 1: [pregunta] → Respuesta: [respuesta]
- Pregunta 2: [pregunta] → Respuesta: [respuesta]
Incluye preguntas variadas: verdadero/falso, opción múltiple, completar la frase.`,
  },
  "datos-curiosos": {
    id: "datos-curiosos",
    name: "🤯 Datos Curiosos",
    description: "Incluye datos sorprendentes y curiosidades para cada tema",
    instruction: `Incluye al menos un dato curioso o sorprendente en cada diapositiva.
Usa el formato: "🤯 ¿Sabías que...?" o "💡 Dato curioso:"
Los datos deben ser verificables y relevantes al tema.
Prioriza datos que generen "wow" y ganas de compartir.`,
  },
  "resumen-visual": {
    id: "resumen-visual",
    name: "📋 Resumen Visual",
    description: "Añade una diapositiva resumen con los puntos clave",
    instruction: `Añade como penúltima diapositiva un "Resumen de lo aprendido" con:
- Los 3-5 puntos más importantes en formato muy breve
- Usa iconos o emojis para cada punto
- Formato: "✅ [Punto clave en una línea]"
La última diapositiva debe ser "¿Preguntas?" con un mensaje motivador.`,
  },
  "mapa-mental": {
    id: "mapa-mental",
    name: "🧠 Mapa Mental",
    description: "Estructura el contenido como un mapa mental jerárquico",
    instruction: `Organiza el contenido de forma jerárquica como un mapa mental:
- El tema principal es el centro
- Cada diapositiva es una rama principal
- Los sub-puntos son ramas secundarias
- Usa indentación y viñetas para mostrar la jerarquía
Añade una diapositiva al inicio con la "visión general" del mapa.`,
  },
};

// Default active agent and skills
let activeAgentId = "profesor-secundaria";
let activeSkillIds = ["analogias-cotidianas", "datos-curiosos"];

app.use(cors({ origin: "https://localhost:3000" }));
app.use(express.json({ limit: "1mb" }));

// Health check
app.get("/api/health", (_req, res) => {
  res.json({ status: "ok", service: "pptx-maker-server" });
});

// ─────────────────────────────────────────────────────────
// Agents & Skills endpoints
// ─────────────────────────────────────────────────────────

/** GET /api/agents — List available agents */
app.get("/api/agents", (_req, res) => {
  const agents = Object.values(AGENTS).map(({ id, name, description }) => ({ id, name, description }));
  res.json({ agents, activeAgentId });
});

/** GET /api/skills — List available skills */
app.get("/api/skills", (_req, res) => {
  const skills = Object.values(SKILLS).map(({ id, name, description }) => ({ id, name, description }));
  res.json({ skills, activeSkillIds });
});

/** POST /api/config — Set active agent and skills */
app.post("/api/config", (req, res) => {
  const { agentId, skillIds } = req.body;

  if (agentId && AGENTS[agentId]) {
    activeAgentId = agentId;
  }
  if (Array.isArray(skillIds)) {
    activeSkillIds = skillIds.filter((id) => SKILLS[id]);
  }

  res.json({ activeAgentId, activeSkillIds });
});

/**
 * Builds the system context from the active agent + skills.
 */
function buildSystemContext() {
  const agent = AGENTS[activeAgentId];
  let context = "";

  if (agent) {
    context += `=== AGENTE: ${agent.name} ===\n${agent.systemPrompt}\n\n`;
  }

  if (activeSkillIds.length > 0) {
    context += "=== SKILLS ACTIVOS ===\n";
    for (const skillId of activeSkillIds) {
      const skill = SKILLS[skillId];
      if (skill) {
        context += `\n[${skill.name}]\n${skill.instruction}\n`;
      }
    }
    context += "\n";
  }

  return context;
}

/**
 * POST /api/copilot
 * Calls `gh copilot suggest` with the user's prompt and returns Markdown.
 *
 * The GitHub Copilot CLI must be installed:
 *   gh extension install github/gh-copilot
 */
app.post("/api/copilot", async (req, res) => {
  const { prompt } = req.body;

  if (!prompt || typeof prompt !== "string") {
    return res.status(400).json({ error: "Se requiere un 'prompt' de tipo string" });
  }

  if (prompt.length > MAX_PROMPT_LENGTH) {
    return res.status(400).json({ error: `El prompt no puede exceder ${MAX_PROMPT_LENGTH} caracteres` });
  }

  // Build the prompt with agent persona + skills context
  const systemContext = buildSystemContext();
  const fullPrompt = `${systemContext}=== INSTRUCCIONES DE FORMATO ===
Genera contenido en formato Markdown para una presentación de PowerPoint.
Usa # para el título principal, ## para títulos de diapositivas y - para puntos.
Solicitud del usuario: ${prompt}`;

  try {
    const markdown = await runCopilotCli(fullPrompt);
    res.json({ markdown });
  } catch (error) {
    console.error("Copilot CLI error:", error.message);
    res.status(500).json({
      error: "Error al ejecutar GitHub Copilot CLI. Verifica que 'gh copilot' esté instalado.",
      details: error.message,
    });
  }
});

/**
 * POST /api/copilot/enhance
 * Takes existing Markdown and asks Copilot to improve it.
 */
app.post("/api/copilot/enhance", async (req, res) => {
  const { markdown } = req.body;

  if (!markdown || typeof markdown !== "string") {
    return res.status(400).json({ error: "Se requiere 'markdown' de tipo string" });
  }

  const systemContext = buildSystemContext();
  const fullPrompt = `${systemContext}=== INSTRUCCIONES ===
Mejora el siguiente contenido Markdown para una presentación de PowerPoint.
Mantén el formato # para título principal, ## para títulos de diapositivas y - para puntos.
Aplica tu estilo y personalidad de agente al mejorar el contenido.

Contenido actual:
${markdown}`;

  try {
    const enhanced = await runCopilotCli(fullPrompt);
    res.json({ markdown: enhanced });
  } catch (error) {
    console.error("Copilot CLI error:", error.message);
    res.status(500).json({
      error: "Error al ejecutar GitHub Copilot CLI",
      details: error.message,
    });
  }
});

/**
 * Resolves the GH_TOKEN from `gh auth token` at startup so the copilot
 * binary can authenticate without needing gh CLI in PATH at runtime.
 */
let cachedGhToken = null;

function getGhToken() {
  return new Promise((resolve, reject) => {
    const ghPath = "C:\\Program Files\\GitHub CLI\\gh.exe";
    execFile(ghPath, ["auth", "token"], { timeout: 10000 }, (err, stdout) => {
      if (err) {
        reject(new Error("No se pudo obtener el token de gh. Ejecuta 'gh auth login' primero."));
        return;
      }
      resolve(stdout.trim());
    });
  });
}

/**
 * Executes the Copilot CLI binary in non-interactive mode.
 * Flags:
 *   -p  = non-interactive prompt (exits after completion)
 *   -s  = silent mode (only agent response, no stats)
 *   --no-ask-user = work autonomously without asking questions
 */
function runCopilotCli(prompt) {
  return new Promise(async (resolve, reject) => {
    try {
      if (!cachedGhToken) {
        cachedGhToken = await getGhToken();
      }
    } catch (e) {
      reject(e);
      return;
    }

    const copilotPath = process.env.COPILOT_PATH ||
      path.join(os.homedir(), "AppData", "Local", "GitHub CLI", "copilot", "copilot.exe");

    const env = {
      ...process.env,
      GH_TOKEN: cachedGhToken,
    };

    console.log(`Ejecutando copilot: -p "${prompt.substring(0, 50)}..." -s --no-ask-user`);

    execFile(
      copilotPath,
      ["-p", prompt, "-s", "--no-ask-user"],
      {
        timeout: 120000,
        maxBuffer: 1024 * 1024,
        env,
      },
      (error, stdout, stderr) => {
        if (error) {
          console.error("Copilot stderr:", stderr);
          reject(new Error(stderr || error.message));
          return;
        }
        resolve(stdout.trim());
      }
    );
  });
}

app.listen(PORT, () => {
  console.log(`🚀 PPTX Maker Server corriendo en http://localhost:${PORT}`);
  console.log(`   Endpoints:`);
  console.log(`   - GET  /api/health`);
  console.log(`   - GET  /api/agents`);
  console.log(`   - GET  /api/skills`);
  console.log(`   - POST /api/config`);
  console.log(`   - POST /api/copilot`);
  console.log(`   - POST /api/copilot/enhance`);
  console.log(`   Agente activo: ${AGENTS[activeAgentId].name}`);
  console.log(`   Skills activos: ${activeSkillIds.map(id => SKILLS[id].name).join(", ")}`);
});
