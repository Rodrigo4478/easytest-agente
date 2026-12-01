# EasyTest — agente de evaluaciones para Claude Code (y Codex)

EasyTest crea evaluaciones escritas inéditas (certámenes, pruebas, controles) a partir de las evaluaciones pasadas del docente. Entrega por cada sección una **Prueba** y una **Pauta** en Word (.docx), con las ecuaciones escritas como ecuaciones nativas de Word.

- **Anti-repetición:** compara cada pregunta nueva con el historial del curso.
- **Historial por cliente:** cada evaluación lleva un código de cliente (`meta.cliente`, por defecto `propio`); un certamen se compara solo con el historial del mismo cliente y curso, y nunca usa material de otro cliente.
- **Versiones por sección:** equivalentes en dificultad, cada una con su pauta.
- **Aprobación obligatoria:** nada se exporta en limpio sin el «apruebo» del docente.
- **La Prueba nunca contiene la pauta:** el exportador lo comprueba y borra el archivo si detecta una fuga.
- **Envío por correo (opcional):** con el conector de Gmail, solo a los destinatarios que escribe el docente y tras su confirmación.

## Requisitos

- [Claude Code](https://claude.com/claude-code) (terminal o app de escritorio).
- Python 3.11 o superior.
- Windows con Microsoft Word, para la revisión visual de los documentos (`revision_visual.py`). Sin Word, el resto funciona, pero la revisión visual queda sin hacer.

## Instalación

```powershell
git clone https://github.com/Rodrigo4478/easytest-agente.git easytest
cd easytest
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Luego abre la carpeta `easytest` en Claude Code.

## Uso

En Claude Code, escribe `/easytest` con lo que necesitas y adjunta al menos una evaluación pasada (PDF de la prueba o pauta). Por ejemplo:

> /easytest Crea el Certamen 2 de Cálculo para las secciones 1 y 2. Profesor: …, Ayudante: …, Fecha: …

El agente:

1. Lee las evaluaciones pasadas y las guarda en `historial\`.
2. Genera la evaluación nueva y comprueba cada resultado dos veces.
3. Revisa que no repita preguntas del historial.
4. Te muestra un borrador para que lo revises.
5. Exporta los .docx finales solo cuando lo apruebas.

Los datos de la portada (institución, facultad, carrera, sede) se pueden cambiar en el campo `meta` de cada evaluación; pídeselo al agente.

## Uso en Codex

Codex lee [`AGENTS.md`](AGENTS.md), que remite a las mismas instrucciones de la skill. Pídele la evaluación en lenguaje natural (no hay comando `/easytest`). En Windows, el sandbox de Codex no puede ejecutar un Python instalado solo para tu usuario: instala Python «para todos los usuarios» o usa el permiso de acceso completo mientras trabajas. El envío por correo y la revisión visual dependen de las herramientas disponibles en Codex; si faltan, el agente lo dice y entrega las rutas de los archivos. Detalles en `AGENTS.md`.

## Estructura

| Carpeta | Contenido |
|---|---|
| `.claude\skills\easytest\SKILL.md` | Instrucciones del agente |
| `AGENTS.md` | Punto de entrada para Codex y otros agentes |
| `herramientas\` | Scripts de Python: esquema, historial, exportación a Word, revisión visual, adjuntos |
| `historial\` | Evaluaciones pasadas en JSON (las tuyas; no se suben al repositorio) |
| `datos\` | Base SQLite con el historial y el estado de cada trabajo (local) |
| `salidas\` | Pruebas y pautas generadas (local) |

`historial\`, `datos\` y `salidas\` están en `.gitignore`: tus pruebas y pautas no se publican.
