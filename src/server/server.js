const express = require("express");
const cors = require("cors");
const { execFile } = require("child_process");
const path = require("path");
const os = require("os");

const app = express();
const PORT = 3001;
const MAX_PROMPT_LENGTH = 2000;

app.use(cors({ origin: "https://localhost:3000" }));
app.use(express.json({ limit: "1mb" }));

// Health check
app.get("/api/health", (_req, res) => {
  res.json({ status: "ok", service: "pptx-maker-server" });
});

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

  // Build the prompt for Copilot CLI to generate Markdown for slides
  const fullPrompt = `Genera contenido en formato Markdown para una presentación de PowerPoint. 
Usa ## para títulos de diapositivas y - para puntos. 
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

  const fullPrompt = `Mejora el siguiente contenido Markdown para una presentación de PowerPoint. 
Hazlo más profesional, agrega puntos relevantes si es necesario, y mantén el formato ## para títulos y - para puntos.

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
  console.log(`   - POST /api/copilot`);
  console.log(`   - POST /api/copilot/enhance`);
});
