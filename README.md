# 📊 PPTX Maker with GitHub Copilot CLI

Plugin de PowerPoint que crea presentaciones a partir de archivos Markdown, con integración de GitHub Copilot CLI para generar contenido con IA.

## Requisitos previos

- **Node.js** 18+
- **Microsoft PowerPoint** (desktop, Windows o Mac)
- **GitHub CLI** con extensión Copilot (opcional, para generación con IA):
  ```bash
  gh extension install github/gh-copilot
  ```

## Instalación

```bash
npm install
```

## Uso

### 1. Levantar el proyecto

```bash
npm run dev
```

Esto inicia dos servicios:
| Servicio | Puerto | Descripción |
|----------|--------|-------------|
| Webpack Dev Server | `https://localhost:3000` | Sirve el Add-in (taskpane) |
| Backend API | `http://localhost:3001` | Proxy a GitHub Copilot CLI |

### 2. Cargar el Add-in en PowerPoint

**Opción recomendada — Sideload con debugging (abre PowerPoint automáticamente):**
```bash
npx office-addin-debugging start manifest.xml
```
Este comando:
- Registra el add-in para debugging
- Abre PowerPoint automáticamente con el add-in ya cargado
- El panel lateral (taskpane) aparece listo para usar

> **Nota:** La primera vez puede pedir permisos de administrador para la excepción de loopback. Si falla, el add-in suele cargarse de todas formas.

Para detener el debugging:
```bash
npx office-addin-debugging stop manifest.xml
```

**Opción alternativa — Sideload manual:**
1. Abre PowerPoint
2. Ve a **Insertar → Obtener complementos → Cargar mi complemento**
3. Selecciona el archivo `manifest.xml` de este proyecto

### 3. Crear una presentación desde Markdown

1. Haz clic en el botón **PPTX Maker** en la pestaña Inicio
2. En el panel lateral:
   - **Carga un archivo `.md`** o **pega el contenido** directamente
   - Haz clic en **👁 Vista previa** para ver las diapositivas
   - Haz clic en **🚀 Crear Presentación** para generar las slides

### 4. Usar GitHub Copilot CLI (opcional)

1. En la sección "GitHub Copilot CLI", escribe un prompt. Ejemplo:
   ```
   Genera 5 diapositivas sobre inteligencia artificial para una audiencia técnica
   ```
2. Haz clic en **🤖 Generar con Copilot CLI**
3. El Markdown generado aparecerá en el editor
4. Revísalo, ajusta lo que necesites, y crea la presentación

## Formato Markdown soportado

```markdown
# Título de la presentación     → Diapositiva de título

## Nombre de la diapositiva     → Nueva diapositiva

### Sub-sección                 → Sub-título dentro de la slide

- Punto uno                     → Viñeta
- Punto dos                     → Viñeta
* También funciona con *        → Viñeta

1. Elemento numerado            → Viñeta numerada
2. Otro elemento                → Viñeta numerada

> Texto en blockquote           → Notas del presentador

![alt](url)                     → Imagen

---                             → Separador de diapositiva
```

## Ejemplo

Ve el archivo `examples/demo.md` para un ejemplo completo. Puedes cargarlo directamente en el plugin.

## Estructura del proyecto

```
├── manifest.xml              ← Manifiesto del Add-in de Office
├── webpack.config.js         ← Configuración de build
├── src/
│   ├── server/server.js      ← Backend (proxy a gh copilot)
│   ├── taskpane/
│   │   ├── taskpane.html     ← Interfaz del panel lateral
│   │   ├── taskpane.css      ← Estilos
│   │   └── taskpane.js       ← Lógica principal
│   └── utils/
│       ├── md-parser.js      ← Parser de Markdown → slides
│       └── slide-builder.js  ← Constructor de slides (pptxgenjs)
└── examples/
    └── demo.md               ← Markdown de ejemplo
```

## Scripts disponibles

| Comando | Descripción |
|---------|-------------|
| `npm run dev` | Levanta webpack + servidor backend |
| `npm run build` | Build de producción |
| `npm run start:server` | Solo el servidor backend |
| `npm run start:addin` | Solo el webpack dev server |
| `npm run sideload` | Instala certificados y carga el add-in |
| `npx office-addin-debugging start manifest.xml` | **Recomendado:** Abre PowerPoint con el add-in cargado |
| `npx office-addin-debugging stop manifest.xml` | Detiene el debugging del add-in |

## API del servidor

| Método | Endpoint | Descripción |
|--------|----------|-------------|
| GET | `/api/health` | Health check |
| POST | `/api/copilot` | Genera Markdown desde un prompt |
| POST | `/api/copilot/enhance` | Mejora Markdown existente |

### Ejemplo de llamada

```bash
curl -X POST http://localhost:3001/api/copilot \
  -H "Content-Type: application/json" \
  -d '{"prompt": "3 diapositivas sobre cloud computing"}'
```
