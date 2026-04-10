const express = require("express");
const cors = require("cors");
const { execFile } = require("child_process");
const path = require("path");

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
 * Executes `gh copilot suggest` safely using execFile (no shell injection).
 */
function runCopilotCli(prompt) {
  return new Promise((resolve, reject) => {
    const ghPath = process.platform === "win32" ? "gh.exe" : "gh";

    execFile(
      ghPath,
      ["copilot", "suggest", "-t", "gh", prompt],
      {
        timeout: 60000,
        maxBuffer: 1024 * 1024,
        env: { ...process.env },
      },
      (error, stdout, stderr) => {
        if (error) {
          // Try alternative: gh copilot explain (for older versions)
          execFile(
            ghPath,
            ["copilot", "explain", prompt],
            {
              timeout: 60000,
              maxBuffer: 1024 * 1024,
              env: { ...process.env },
            },
            (error2, stdout2, stderr2) => {
              if (error2) {
                reject(new Error(stderr2 || stderr || error2.message || error.message));
                return;
              }
              resolve(stdout2.trim());
            }
          );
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
