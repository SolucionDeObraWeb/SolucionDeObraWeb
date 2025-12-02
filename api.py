import os
import json
from datetime import datetime
from io import BytesIO

from fastapi import FastAPI, UploadFile, File, Form
from pydantic import BaseModel
from fastapi.responses import HTMLResponse, StreamingResponse, JSONResponse

from core_solucion_de_obra import optimizar_desde_texto

from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.drawing.image import Image as XLImage
from PIL import Image as PILImage

app = FastAPI(title="Solución de Obra API", version="0.5.0")

# Carpetas para guardar cosas en el servidor
PROJECTS_DIR = "proyectos"
LOGOS_DIR = "logos"
os.makedirs(PROJECTS_DIR, exist_ok=True)
os.makedirs(LOGOS_DIR, exist_ok=True)

LOGO_EMPRESA = os.path.join(LOGOS_DIR, "logo_empresa.png")


class DatosOptimizar(BaseModel):
    barra: int
    kerf: int
    texto_piezas: str


class DatosGuardarProyecto(BaseModel):
    nombre: str
    barra: int
    kerf: int
    texto_piezas: str


def slugify(nombre: str) -> str:
    """
    Convierte un nombre de obra en algo apto como nombre de archivo:
    'Obra Casa 1' -> 'obra_casa_1'
    """
    valido = []
    for ch in nombre.lower():
        if ch.isalnum():
            valido.append(ch)
        else:
            valido.append("_")
    slug = "".join(valido).strip("_")
    return slug or "obra_sin_nombre"


def ruta_proyecto(slug: str) -> str:
    return os.path.join(PROJECTS_DIR, f"{slug}.json")


# -----------------------------
# EXCEL PARA VERSIÓN WEB
# -----------------------------
def generar_excel_web(
    barras_json,
    bar_length: int,
    tipo_perfil: str,
    obra: str,
    propietario: str,
    profesional: str,
    encargado: str,
):
    wb = Workbook()
    ws = wb.active
    ws.title = "Plan de corte"

    titulo = "PLAN DE CORTE"
    if tipo_perfil:
        titulo += f" - {tipo_perfil}"

    ws["A1"] = "SOLUCIÓN DE OBRA - OPTIMIZACIÓN DE CORTES"
    ws["A2"] = titulo
    ws["A3"] = f"Obra: {obra}"
    ws["A4"] = f"Propietario: {propietario}"
    ws["A5"] = f"Profesional a cargo: {profesional}"
    ws["A6"] = f"Encargado de optimización: {encargado}"
    ws["A7"] = f"Fecha de generación: {datetime.now().strftime('%d/%m/%Y %H:%M')}"

    ws.merge_cells("A1:H1")
    ws.merge_cells("A2:H2")
    ws["A1"].style = "Title"

    # Logo de empresa si existe
    try:
        if os.path.exists(LOGO_EMPRESA):
            xl_logo = XLImage(LOGO_EMPRESA)
            xl_logo.height = 70
            xl_logo.width = 180
            xl_logo.anchor = "I1"
            ws.add_image(xl_logo)
    except Exception:
        pass

    ws.append([])
    ws.append([])

    ws.append(["Barra", "Cantidad", "Perfil", "Largo (mm)", "Sobrante barra (mm)"])

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 20

    # barras_json viene del core: [{"numero", "sobrante", "items":[{perfil,largo,cantidad}]}]
    for b in barras_json:
        numero = b["numero"]
        sobrante = b["sobrante"]
        items = b["items"]

        # Ordenamos por largo descendente
        items_ordenados = sorted(items, key=lambda it: it["largo"], reverse=True)

        primera_fila = True
        for it in items_ordenados:
            perfil = it["perfil"]
            largo = it["largo"]
            cant = it["cantidad"]
            if primera_fila:
                ws.append([numero, cant, perfil, largo, sobrante])
                primera_fila = False
            else:
                ws.append([numero, cant, perfil, largo, ""])

    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    gray_fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")

    last_bar = None
    current_fill = white_fill

    # las filas de datos empiezan en la fila 10 (1-7 header, 8-9 blank, 10 títulos)
    for row in range(10, ws.max_row + 1):
        barra = ws.cell(row=row, column=1).value
        if barra != last_bar:
            current_fill = gray_fill if current_fill == white_fill else white_fill
            last_bar = barra

        for col in range(1, ws.max_column + 1):
            ws.cell(row=row, column=col).fill = current_fill

    return wb


# -----------------------------
# ENDPOINTS API
# -----------------------------
@app.post("/optimizar")
def endpoint_optimizar(datos: DatosOptimizar):
    resultado = optimizar_desde_texto(datos.barra, datos.kerf, datos.texto_piezas)
    return resultado


@app.post("/proyecto/guardar")
def guardar_proyecto(datos: DatosGuardarProyecto):
    slug = slugify(datos.nombre)
    path = ruta_proyecto(slug)

    contenido = {
        "nombre": datos.nombre,
        "slug": slug,
        "barra": datos.barra,
        "kerf": datos.kerf,
        "texto_piezas": datos.texto_piezas,
        "modificado": datetime.now().isoformat(timespec="seconds")
    }

    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                viejo = json.load(f)
            contenido["creado"] = viejo.get("creado", contenido["modificado"])
        except Exception:
            contenido["creado"] = contenido["modificado"]
    else:
        contenido["creado"] = contenido["modificado"]

    with open(path, "w", encoding="utf-8") as f:
        json.dump(contenido, f, ensure_ascii=False, indent=2)

    return {"ok": True, "slug": slug, "nombre": datos.nombre}


@app.get("/proyectos")
def listar_proyectos():
    proyectos = []
    for fname in os.listdir(PROJECTS_DIR):
        if not fname.endswith(".json"):
            continue
        full = os.path.join(PROJECTS_DIR, fname)
        try:
            with open(full, "r", encoding="utf-8") as f:
                data = json.load(f)
            proyectos.append({
                "nombre": data.get("nombre", fname[:-5]),
                "slug": data.get("slug", fname[:-5]),
                "creado": data.get("creado", ""),
                "modificado": data.get("modificado", "")
            })
        except Exception:
            continue

    proyectos.sort(key=lambda p: p.get("modificado", ""), reverse=True)
    return {"ok": True, "proyectos": proyectos}


@app.get("/proyecto/{slug}")
def obtener_proyecto(slug: str):
    path = ruta_proyecto(slug)
    if not os.path.exists(path):
        return {"ok": False, "error": "Proyecto no encontrado."}

    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return {"ok": True, "proyecto": data}
    except Exception as e:
        return {"ok": False, "error": f"No se pudo leer el proyecto: {e}"}


@app.post("/logo")
async def subir_logo(file: UploadFile = File(...)):
    try:
        contents = await file.read()
        img = PILImage.open(BytesIO(contents))
        img = img.convert("RGBA")
        img.save(LOGO_EMPRESA, format="PNG")
        return JSONResponse({"ok": True})
    except Exception as e:
        return JSONResponse({"ok": False, "error": str(e)})


@app.post("/exportar_excel")
async def exportar_excel(
    barra: int = Form(...),
    kerf: int = Form(...),
    texto_piezas: str = Form(...),
    obraNombre: str = Form(""),
    tipo_perfil: str = Form(""),
    propietario: str = Form(""),
    profesional: str = Form(""),
    encargado: str = Form(""),
):
    resultado = optimizar_desde_texto(barra, kerf, texto_piezas)
    if not resultado["ok"]:
        return HTMLResponse(f"<html><body><h3>Error: {resultado['error']}</h3></body></html>", status_code=400)

    barras = resultado["barras"]

    wb = generar_excel_web(
        barras_json=barras,
        bar_length=barra,
        tipo_perfil=tipo_perfil,
        obra=obraNombre,
        propietario=propietario,
        profesional=profesional,
        encargado=encargado,
    )

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    safe_perfil = (tipo_perfil or "sin_tipo").replace(" ", "_")
    safe_obra = (obraNombre or "sin_obra").replace(" ", "_")
    filename = f"optimizado_{safe_perfil}_de_{safe_obra}.xlsx"

    headers = {
        "Content-Disposition": f'attachment; filename="{filename}"'
    }

    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers=headers
    )


# -----------------------------
# FRONTEND HTML
# -----------------------------
@app.get("/", response_class=HTMLResponse)
def home():
    return """
    <!DOCTYPE html>
    <html lang="es">
    <head>
        <meta charset="UTF-8" />
        <title>Solución de Obra - Web</title>
        <meta name="viewport" content="width=device-width, initial-scale=1.0" />
        <style>
            :root {
                --bg: #121212;
                --bg-panel: #1e1e1e;
                --bg-panel-soft: #262626;
                --accent: #ff8c00;
                --accent-soft: #ffa733;
                --text: #ffffff;
                --muted: #b0b0b0;
                --radius: 8px;
            }
            * {
                box-sizing: border-box;
            }
            body {
                background-color: var(--bg);
                color: var(--text);
                font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
                margin: 0;
                padding: 0;
            }
            .container {
                max-width: 1100px;
                margin: 0 auto;
                padding: 16px;
            }
            header {
                text-align: center;
                margin-bottom: 16px;
            }
            h1 {
                color: var(--accent);
                font-size: 1.6rem;
                margin: 0;
            }
            .subtitle {
                font-size: 0.9rem;
                color: var(--muted);
            }
            .grid {
                display: grid;
                grid-template-columns: 1.2fr 1fr;
                gap: 16px;
            }
            @media (max-width: 800px) {
                .grid {
                    grid-template-columns: 1fr;
                }
            }
            .panel {
                background-color: var(--bg-panel);
                border-radius: var(--radius);
                padding: 12px;
                box-shadow: 0 0 0 1px #00000080;
            }
            .panel h2 {
                font-size: 1rem;
                margin-top: 0;
                margin-bottom: 8px;
                color: var(--accent);
            }
            label {
                display: block;
                margin-top: 8px;
                font-size: 0.85rem;
            }
            input, textarea, select {
                width: 100%;
                padding: 6px;
                margin-top: 4px;
                border-radius: 4px;
                border: none;
                background-color: #2b2b2b;
                color: var(--text);
                font-family: Consolas, monospace;
                font-size: 0.8rem;
            }
            textarea {
                resize: vertical;
                min-height: 160px;
            }
            .row {
                display: flex;
                gap: 8px;
                align-items: center;
            }
            .row > div {
                flex: 1;
            }
            button {
                margin-top: 10px;
                padding: 9px 18px;
                border: none;
                border-radius: 999px;
                background-color: var(--accent);
                color: #000;
                font-weight: 600;
                cursor: pointer;
                font-size: 0.9rem;
            }
            button:hover {
                background-color: var(--accent-soft);
            }
            button.secondary {
                background-color: #444;
                color: var(--text);
            }
            button.secondary:hover {
                background-color: #666;
            }
            button.small {
                padding: 6px 12px;
                font-size: 0.8rem;
            }
            #resumen, #detalle {
                background-color: var(--bg-panel-soft);
                border-radius: 6px;
                padding: 8px;
                font-family: Consolas, monospace;
                font-size: 0.8rem;
                white-space: pre-wrap;
            }
            .hint {
                font-size: 0.7rem;
                color: var(--muted);
            }
        </style>
    </head>
    <body>
        <div class="container">
            <header>
                <h1>Solución de Obra</h1>
                <div class="subtitle">Optimizador de cortes · Versión Web Demo</div>
            </header>

            <div class="grid">
                <!-- PANEL IZQUIERDO: DATOS -->
                <div class="panel">
                    <h2>Datos de optimización</h2>

                    <form id="excelForm" action="/exportar_excel" method="post">
                        <div class="row">
                            <div>
                                <label>Nombre de obra:</label>
                                <input id="obraNombre" name="obraNombre" type="text" placeholder="Ej: Vivienda Calle Falsa 123" />
                            </div>
                        </div>

                        <div class="row">
                            <div>
                                <label>Tipo de perfil:</label>
                                <input id="tipoPerfil" name="tipo_perfil" type="text" placeholder="Ej: PGC 100x0,9" />
                            </div>
                        </div>

                        <div class="row">
                            <div>
                                <label>Propietario:</label>
                                <input id="propietario" name="propietario" type="text" />
                            </div>
                        </div>

                        <div class="row">
                            <div>
                                <label>Profesional a cargo:</label>
                                <input id="profesional" name="profesional" type="text" />
                            </div>
                        </div>

                        <div class="row">
                            <div>
                                <label>Encargado de optimización:</label>
                                <input id="encargado" name="encargado" type="text" />
                            </div>
                        </div>

                        <div class="row">
                            <div>
                                <label>Largo de barra (mm):</label>
                                <input id="barra" name="barra" type="number" value="6000" />
                            </div>
                            <div>
                                <label>Kerf (mm):</label>
                                <input id="kerf" name="kerf" type="number" value="2" />
                            </div>
                        </div>

                        <label>Listado de piezas:</label>
                        <textarea id="texto" name="texto_piezas" placeholder="Ejemplo:
6 PEX 101 de 1083
4 PIN 110 de 2985
1 SLAB 1 de 2000
2 TECHO 200 de 3500"></textarea>

                        <button type="button" onclick="optimizar()">OPTIMIZAR</button>
                        <button type="button" class="secondary" onclick="limpiar()">LIMPIAR</button>

                        <hr style="margin: 12px 0; border: none; border-top: 1px solid #333;" />

                        <h2>Obras guardadas</h2>
                        <div class="row">
                            <div>
                                <label>Lista de obras:</label>
                                <select id="listaObras"></select>
                            </div>
                        </div>
                        <div class="row">
                            <button type="button" class="secondary small" onclick="actualizarLista()">ACTUALIZAR LISTA</button>
                            <button type="button" class="secondary small" onclick="cargarSeleccionada()">CARGAR OBRA</button>
                            <button type="button" class="secondary small" onclick="guardarObra()">GUARDAR OBRA</button>
                        </div>

                        <hr style="margin: 12px 0; border: none; border-top: 1px solid #333;" />

                        <h2>Logo de empresa / profesional</h2>
                        <input type="file" id="logoArchivo" accept="image/*" />
                        <button type="button" class="secondary small" onclick="subirLogo()">SUBIR LOGO</button>
                        <div id="logoMsg" class="hint"></div>

                        <hr style="margin: 12px 0; border: none; border-top: 1px solid #333;" />

                        <button type="submit" class="secondary small">GENERAR EXCEL</button>
                        <div class="hint">El Excel incluirá obra, tipo de perfil, propietario, profesional, encargado y el logo cargado.</div>
                    </form>
                </div>

                <!-- PANEL DERECHO: RESULTADOS -->
                <div class="panel">
                    <h2>Resumen</h2>
                    <div id="resumen">Sin datos. Completá el listado y presioná OPTIMIZAR.</div>

                    <h2 style="margin-top: 12px;">Detalle por barra</h2>
                    <div id="detalle">Sin datos.</div>
                </div>
            </div>
        </div>

        <script>
            async function actualizarLista() {
                const sel = document.getElementById('listaObras');
                sel.innerHTML = "";
                try {
                    const res = await fetch('/proyectos');
                    const data = await res.json();
                    if (!data.ok) {
                        sel.innerHTML = "<option value=''>Error al cargar</option>";
                        return;
                    }
                    if (data.proyectos.length === 0) {
                        sel.innerHTML = "<option value=''>No hay obras guardadas</option>";
                        return;
                    }
                    for (const p of data.proyectos) {
                        const opt = document.createElement('option');
                        opt.value = p.slug;
                        opt.textContent = p.nombre;
                        sel.appendChild(opt);
                    }
                } catch (e) {
                    sel.innerHTML = "<option value=''>Error de conexión</option>";
                }
            }

            async function guardarObra() {
                const nombre = document.getElementById('obraNombre').value.trim();
                const barra = parseInt(document.getElementById('barra').value);
                const kerf = parseInt(document.getElementById('kerf').value);
                const texto = document.getElementById('texto').value.trim();

                if (!nombre) {
                    alert("Poné un nombre para la obra antes de guardar.");
                    return;
                }
                if (!texto) {
                    alert("No hay piezas para guardar.");
                    return;
                }

                const payload = {
                    nombre: nombre,
                    barra: barra,
                    kerf: kerf,
                    texto_piezas: texto
                };

                try {
                    const res = await fetch('/proyecto/guardar', {
                        method: 'POST',
                        headers: {'Content-Type': 'application/json'},
                        body: JSON.stringify(payload)
                    });
                    const data = await res.json();
                    if (data.ok) {
                        alert("Obra guardada: " + data.nombre);
                        actualizarLista();
                    } else {
                        alert("No se pudo guardar la obra.");
                    }
                } catch (e) {
                    alert("Error de conexión al guardar la obra.");
                }
            }

            async function cargarSeleccionada() {
                const sel = document.getElementById('listaObras');
                const slug = sel.value;
                if (!slug) {
                    alert("Seleccioná una obra de la lista.");
                    return;
                }
                try {
                    const res = await fetch('/proyecto/' + slug);
                    const data = await res.json();
                    if (!data.ok) {
                        alert("No se pudo cargar la obra: " + data.error);
                        return;
                    }
                    const p = data.proyecto;
                    document.getElementById('obraNombre').value = p.nombre || "";
                    document.getElementById('barra').value = p.barra || 6000;
                    document.getElementById('kerf').value = p.kerf || 2;
                    document.getElementById('texto').value = p.texto_piezas || "";
                    document.getElementById('resumen').innerText = "Obra cargada. Presioná OPTIMIZAR para ver el resumen.";
                    document.getElementById('detalle').innerText = "Sin datos.";
                } catch (e) {
                    alert("Error de conexión al cargar la obra.");
                }
            }

            function limpiar() {
                document.getElementById('texto').value = "";
                document.getElementById('resumen').innerText = "Sin datos. Completá el listado y presioná OPTIMIZAR.";
                document.getElementById('detalle').innerText = "Sin datos.";
            }

            async function optimizar() {
                const barra = parseInt(document.getElementById('barra').value);
                const kerf = parseInt(document.getElementById('kerf').value);
                const texto = document.getElementById('texto').value.trim();

                if (!texto) {
                    document.getElementById('resumen').innerText = "Por favor, cargá al menos una pieza.";
                    document.getElementById('detalle').innerText = "Sin datos.";
                    return;
                }

                const payload = {
                    barra: barra,
                    kerf: kerf,
                    texto_piezas: texto
                };

                let res;
                try {
                    res = await fetch('/optimizar', {
                        method: 'POST',
                        headers: {
                            'Content-Type': 'application/json'
                        },
                        body: JSON.stringify(payload)
                    });
                } catch (e) {
                    document.getElementById('resumen').innerText = "No se pudo conectar con la API.";
                    document.getElementById('detalle').innerText = "";
                    return;
                }

                const data = await res.json();
                if (!data.ok) {
                    document.getElementById('resumen').innerText = "ERROR:\\n" + data.error;
                    document.getElementById('detalle').innerText = "";
                    return;
                }

                const r = data.resumen;
                let txtResumen = "";
                txtResumen += "Total de barras:   " + r.total_barras + "\\n";
                txtResumen += "Total de piezas:   " + r.total_piezas + "\\n";
                txtResumen += "Metros usados:     " + r.metros_usados.toFixed(2) + " m\\n";
                txtResumen += "Desperdicio:       " + r.desperdicio_mm + " mm (" + r.desperdicio_porcentaje.toFixed(2) + " %)\\n";
                txtResumen += "\\nPor tipo de perfil:\\n";
                for (const t of r.por_tipo) {
                    txtResumen += "  " + t.tipo.padEnd(6, ' ') + " - Piezas: " + String(t.piezas).padStart(4, ' ') +
                                  " | Metros: " + t.metros.toFixed(2) + " m\\n";
                }

                document.getElementById('resumen').innerText = txtResumen;

                let txtDetalle = "";
                for (const b of data.barras) {
                    txtDetalle += "Barra " + b.numero + "  (sobrante " + b.sobrante + " mm):\\n";
                    for (const it of b.items) {
                        txtDetalle += "  - " + it.cantidad + " x " + it.perfil + " de " + it.largo + " mm\\n";
                    }
                    txtDetalle += "\\n";
                }

                document.getElementById('detalle').innerText = txtDetalle.trim();
            }

            async function subirLogo() {
                const input = document.getElementById('logoArchivo');
                const msg = document.getElementById('logoMsg');
                if (!input.files.length) {
                    alert("Elegí un archivo de logo.");
                    return;
                }
                const formData = new FormData();
                formData.append("file", input.files[0]);
                try {
                    const res = await fetch('/logo', {
                        method: 'POST',
                        body: formData
                    });
                    const data = await res.json();
                    if (data.ok) {
                        msg.innerText = "Logo actualizado correctamente.";
                    } else {
                        msg.innerText = "Error al actualizar logo: " + (data.error || "");
                    }
                } catch (e) {
                    msg.innerText = "Error de conexión al subir logo.";
                }
            }

            // cargar lista al entrar
            actualizarLista();
        </script>
    </body>
    </html>
    """
