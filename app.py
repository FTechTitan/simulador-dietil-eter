"""GUI del simulador (Certamen 3, parte B) — Streamlit, versión visual.

Ejecutar:  streamlit run app.py   (o en el navegador con stlite: index.html)
Lee las entradas iniciales desde el Excel del simulador (hoja «Simulador», B5:B10)
o desde un Excel que suba el usuario, y reproduce sus fórmulas en Python (modelo.py).
"""
from dataclasses import asdict
from io import BytesIO
from pathlib import Path

import altair as alt
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl import load_workbook

from modelo import (COMPONENTES, CORRIENTES, NOMBRE_CORRIENTE, Parametros, escenarios,
                    resolver, tablas, verificar)

EXCEL = Path(__file__).with_name("Certamen3-Simulador-Eter.xlsx")
if not EXCEL.exists():
    EXCEL = Path(__file__).parent.parent / "Certamen3-Simulador-Eter.xlsx"

COLOR = {"Ácido sulfúrico": "#F59E0B", "Agua": "#38BDF8", "Etanol": "#10B981", "Dietil éter": "#8B5CF6"}
CORTO = {"Ácido sulfúrico": "H₂SO₄", "Agua": "H₂O", "Etanol": "EtOH", "Dietil éter": "Éter"}
NAVY = "#0F172A"

st.set_page_config(page_title="Simulador dietil éter · USM", page_icon="⚗️", layout="wide")

st.markdown("""
<style>
.block-container {padding-top: 1.2rem; max-width: 1400px;}
.hero {background: linear-gradient(120deg,#0F172A 0%,#1E3A8A 55%,#0EA5E9 100%); color:#fff; border-radius:18px;
       padding:26px 32px; margin-bottom:18px; box-shadow:0 10px 30px rgba(15,23,42,.25);}
.hero h1 {color:#fff; font-size:2.1rem; margin:0 0 6px 0; line-height:1.15;}
.hero p {color:#CBD5E1; margin:0; font-size:1rem;}
.pill {display:inline-block; background:rgba(255,255,255,.14); border:1px solid rgba(255,255,255,.25); color:#fff;
       padding:4px 12px; border-radius:999px; margin:10px 8px 0 0; font-size:.85rem;}
.kpis {display:grid; grid-template-columns:repeat(5,1fr); gap:14px; margin:6px 0 14px;}
.kpi {background:#fff; border-radius:16px; padding:16px 18px; box-shadow:0 4px 18px rgba(15,23,42,.08);
      border-top:5px solid var(--c);}
.kpi .t {color:#64748B; font-size:.8rem; text-transform:uppercase; letter-spacing:.04em;}
.kpi .v {color:#0F172A; font-size:1.65rem; font-weight:800; margin-top:4px;}
.kpi .s {color:#475569; font-size:.8rem; margin-top:2px;}
.card {background:#fff; border-radius:16px; padding:16px 18px; box-shadow:0 4px 18px rgba(15,23,42,.08);}
.esc {border-radius:16px; padding:16px; color:#fff; text-align:center;}
.esc .x {font-size:2rem; font-weight:800;} .esc .l {opacity:.85; font-size:.85rem;}
.leyenda span {display:inline-block; margin-right:14px; font-size:.85rem; color:#334155;}
.leyenda i {display:inline-block; width:12px; height:12px; border-radius:3px; margin-right:5px; vertical-align:-1px;}
@media (max-width: 900px) {.kpis {grid-template-columns:repeat(2,1fr);}}
</style>
""", unsafe_allow_html=True)


def leer_excel(fuente) -> Parametros:
    ws = load_workbook(fuente, data_only=False)["Simulador"]
    return Parametros(*[float(ws[f"B{r}"].value) for r in range(5, 11)])


def fmt(x, d=1):
    return f"{x:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def df_tabla(d: dict, pct: bool) -> pd.DataFrame:
    df = pd.DataFrame({f"Corriente {c}": d[c] for c in CORRIENTES}, index=COMPONENTES)
    if not pct:
        df.loc["Total"] = df.sum()
    return df


SECCIONES = ["🏭 Planta en vivo", "🔀 Flujos (Sankey)", "📈 Escenarios y decisión",
             "📋 Tablas", "✅ Verificación", "ℹ️ Cómo se hizo"]
PASOS_TOUR = (
    (0, "1. Lo que puedes cambiar", "Mira el panel de la izquierda. Producción es cuántos kg de éter quieres fabricar por hora. "
     "Conversión es qué porcentaje del etanol reacciona en una pasada. Las purezas indican composición en peso. "
     "Por ahora deja los valores tal como están; el tour no los modifica."),
    (0, "2. Lo que calcula la planta", "Mira las cinco tarjetas superiores. Etanol fresco y ácido fresco son compras. "
     "Reciclo es material recuperado que vuelve. La mezcla m8 suma etanol fresco y reciclo; el ácido entra aparte. "
     "El costo usa los precios supuestos del panel izquierdo."),
    (0, "3. Sigue el recorrido", "En el diagrama de abajo, empieza por el etanol fresco (2), sigue la mezcla (8) hasta "
     "el reactor y después los separadores. El éter sale por 3; el ácido diluido por 4. La corriente 7 vuelve a la mezcla. "
     "El grosor indica caudal y los colores indican componentes."),
    (2, "4. Entiende los tres escenarios", "Baja hasta las tres tarjetas de colores. A producción y purezas iguales, "
     "compara 70 %, tu conversión actual y 95 %. Lee la explicación debajo de cada tarjeta. "
     "Al subir la conversión, reacciona más etanol por pasada y vuelve menos reciclo. La compra de etanol fresco permanece igual."),
    (2, "5. Haz tu primera prueba", "En el panel izquierdo, cambia solo la conversión de 85 % a 95 %. "
     "Con los demás valores base, el reciclo baja de 352,9 a 105,3 kg/h. Mira la tarjeta central y las curvas. "
     "Puedes mover el control durante el tour. Menos reciclo no demuestra por sí solo el menor costo total: falta el costo extra del reactor."),
    (1, "6. Sigue un componente", "En el Sankey de abajo, sigue una banda verde de etanol y pasa el cursor para ver kg/h. "
     "El ancho indica cantidad. El reciclo aparece al inicio y al final para dibujar su vuelta: es la misma corriente, "
     "no una compra adicional. En el reactor el etanol se transforma en éter y agua."),
    (3, "7. Lee un número en las tablas", "Busca la columna Corriente 7: es el reciclo. En flujo másico, la fila Total "
     "muestra sus kg/h y las otras filas muestran cuánto corresponde a cada componente. Después mira porcentaje en peso. "
     "No confundas kg/h con kmol/h ni porcentaje molar con porcentaje en peso."),
    (4, "8. Comprueba las cuentas", "Mira Estado y Residuo máximo. Cerrado y un residuo casi cero significan que los balances "
     "cuadran, considerando la reacción. La conversión recalculada debe coincidir con tu control. "
     "Aquí puedes descargar el Excel con las entradas y resultados que estás viendo."),
    (5, "9. Ya puedes explorar", "Aquí están el origen del modelo y las ecuaciones. Para seguir estudiando, "
     "vuelve a Escenarios y cambia una sola entrada a la vez: primero conversión, después producción y luego purezas. "
     "Pregúntate qué cambia, qué permanece igual y por qué. Puedes repetir este tour cuando quieras."),
)


def mover_tour(destino):
    if destino is None:
        st.session_state.pop("tour_paso", None)
        return
    paso = max(0, min(destino, len(PASOS_TOUR) - 1))
    st.session_state["tour_paso"] = paso
    st.session_state["tour_minimizado"] = False
    st.session_state["seccion_activa"] = SECCIONES[PASOS_TOUR[paso][0]]


# ---------------- Entradas ----------------
with st.sidebar:
    st.markdown("## ⚙️ Panel de control")
    st.caption("Cambia un valor a la vez: los resultados se actualizan automáticamente, sin botón de calcular.")
    subido = st.file_uploader("Cargar entradas desde un Excel del simulador", type="xlsx")
    try:
        base = leer_excel(subido if subido else EXCEL)
        origen = subido.name if subido else EXCEL.name
    except Exception as e:
        base, origen = Parametros(), f"valores de clase ({e})"
    st.caption(f"Valores iniciales: **{origen}**")
    st.caption("Cargar un Excel es opcional. Ya está cargado el caso base del trabajo.")
    st.markdown("### 🏭 Producción y reactor")
    prod = st.number_input("Dietil éter producido, corriente 3 (kg/h)", 1.0, 100000.0, base.eter_kg_h, 10.0)
    st.caption('Es la meta de producción, no la cantidad de etanol que compras. kg/h significa kilogramos por hora. El caso base fabrica 1.480 kg de éter cada hora.')
    conv = st.slider("Conversión por paso X (%)", 1.0, 100.0, base.conversion * 100, 0.5)
    st.caption('Porcentaje del etanol que reacciona en una pasada por el reactor. A 85 %, reaccionan 85 de cada 100 moles; el resto se separa y vuelve como reciclo.')
    st.markdown("### 🧪 Composiciones (% en peso)")
    w2 = st.slider("Etanol en alimentación fresca (2)", 50.0, 100.0, base.etanol_fresco * 100, 0.5)
    st.caption('Es la pureza del etanol que compras. Al 95 % en peso, cada 100 kg de solución contienen 95 kg de etanol y 5 kg de agua.')
    w7 = st.slider("Etanol en el reciclo (7)", 50.0, 100.0, base.etanol_reciclo * 100, 0.5)
    st.caption('Es la pureza de la mezcla recuperada que vuelve a entrar. Al 92 %, cada 100 kg contienen 92 kg de etanol y 8 kg de agua.')
    w1 = st.slider("Ácido sulfúrico de entrada (1)", 51.0, 100.0, base.acido_entrada * 100, 0.5)
    st.caption('Concentración del ácido fresco que ingresa por la corriente 1. Al 93 %, cada 100 kg contienen 93 kg de ácido y 7 kg de agua.')
    w4 = st.slider("Ácido sulfúrico de salida (4)", 1.0, 99.0, base.acido_salida * 100, 0.5)
    st.caption('Concentración requerida del ácido que sale diluido por la corriente 4. Al 50 %, contiene igual masa de ácido y de agua. Debe ser menor que la concentración de entrada.')
    st.markdown("### 💲 Supuestos económicos")
    st.caption("No vienen del enunciado: son supuestos editables para comparar escenarios.")
    c_rec = st.number_input("Procesar 1 kg recirculado (US$/kg)", 0.0, 10.0, 0.02, 0.01)
    st.caption('Costo supuesto de separar y bombear cada kilogramo de mezcla recirculada. No incluye el costo adicional de mejorar la conversión del reactor.')
    c_et = st.number_input("Etanol fresco (US$/kg)", 0.0, 10.0, 0.80, 0.05)
    st.caption('Precio supuesto por kilogramo de solución de etanol fresco comprada, con la pureza seleccionada.')
    c_ac = st.number_input("Solución de ácido fresco (US$/kg)", 0.0, 10.0, 0.15, 0.01)
    st.caption('Precio supuesto por kilogramo de solución de ácido comprada. El valor de referencia corresponde al ácido al 93 %; ajústalo si cambias su pureza.')

p = Parametros(prod, conv / 100, w2 / 100, w1 / 100, w4 / 100, w7 / 100)

st.markdown(f"""
<div class="hero">
  <h1>⚗️ Simulador de planta: dietil éter con reciclo de etanol</h1>
  <p>Procesos Industriales II · USM · Certamen 3 — mueve los controles de la izquierda y la planta se recalcula al instante.</p>
  <span class="pill">2 C₂H₅OH → (C₂H₅)₂O + H₂O</span><span class="pill">Catalizador: H₂SO₄</span>
  <span class="pill">X = (n<sub>et</sub><sup>8</sup> − n<sub>et</sub><sup>5</sup>) / n<sub>et</sub><sup>8</sup> = {conv:.1f} %</span>
</div>""", unsafe_allow_html=True)

try:
    r = resolver(p)
except ValueError as e:
    st.error(f"Entradas inválidas: {e}")
    st.stop()

st.button("📍 Tomar tour", on_click=mover_tour, args=(0,),
          help="Recorre el simulador en nueve pasos. Puedes volver, avanzar y seguir moviendo los controles.")

t = tablas(r)
v = verificar(p, r)
m = r["masa"]
tot = {c: sum(m[c]) for c in CORRIENTES}
costo = tot[7] * c_rec + tot[2] * c_et + tot[1] * c_ac

kpis = [
    ("#10B981", "Etanol fresco · m2", f"{fmt(tot[2])} kg/h", f"pureza {w2:.1f} %"),
    ("#F59E0B", "Ácido fresco · m1", f"{fmt(tot[1])} kg/h", f"sale diluido a {w4:.0f} %"),
    ("#EF4444", "Reciclo · m7", f"{fmt(tot[7])} kg/h", f"{100 * tot[7] / tot[2]:.1f} % del etanol fresco"),
    ("#6366F1", "Etanol + reciclo al reactor · m8", f"{fmt(tot[8])} kg/h", f"salida reactor {fmt(tot[5])} kg/h"),
    ("#0EA5E9", "Costo variable", f"US$ {fmt(costo, 0)}/h", "✅ balance cerrado" if v["ok"] else "❌ balance no cierra"),
]
st.markdown('<div class="kpis">' + "".join(
    f'<div class="kpi" style="--c:{c}"><div class="t">{a}</div><div class="v">{b}</div><div class="s">{s}</div></div>'
    for c, a, b, s in kpis) + "</div>", unsafe_allow_html=True)


# ---------------- Diagrama SVG animado ----------------
def svg_planta() -> str:
    mx = max(tot.values())
    w = {c: 3 + 20 * tot[c] / mx for c in CORRIENTES}
    dom = {c: COLOR[COMPONENTES[max(range(4), key=lambda j: m[c][j])]] for c in CORRIENTES}

    def barra(c, x, y):
        out, acc = [], 0.0
        for j, comp in enumerate(COMPONENTES):
            f = m[c][j] / tot[c] if tot[c] > 0 else 0
            if f > 0.002:
                out.append(f'<rect x="{x + 96 * acc:.1f}" y="{y}" width="{96 * f:.1f}" height="9" fill="{COLOR[comp]}"/>')
            acc += f
        return f'<rect x="{x - 2}" y="{y - 2}" width="100" height="13" rx="4" fill="#fff" stroke="#CBD5E1"/>' + "".join(out)

    def etiqueta(c, x, y, ancla="middle"):
        dx = {"middle": -50, "start": 0, "end": -100}[ancla]
        return (f'<g><circle cx="{x + dx + 50 - 62 if ancla == "middle" else x + dx - 12}" cy="{y - 5}" r="10" fill="{NAVY}"/>'
                f'<text x="{x + dx + 50 - 62 if ancla == "middle" else x + dx - 12}" y="{y - 1}" fill="#fff" font-size="11" '
                f'text-anchor="middle" font-weight="700">{c}</text>'
                f'<text x="{x + dx}" y="{y}" font-size="13" font-weight="700" fill="{NAVY}">{fmt(tot[c])} kg/h</text>'
                + barra(c, x + dx, y + 6) + "</g>")

    def tubo(c, d, color=None):
        col = color or dom[c]
        return (f'<path d="{d}" fill="none" stroke="#E2E8F0" stroke-width="{w[c] + 6:.1f}" stroke-linecap="round" stroke-linejoin="round"/>'
                f'<path d="{d}" fill="none" stroke="{col}" stroke-width="{w[c]:.1f}" stroke-linecap="round" stroke-linejoin="round" opacity=".9"/>'
                f'<path class="flujo" d="{d}" fill="none" stroke="#fff" stroke-width="{max(1.5, w[c] / 4):.1f}" '
                f'stroke-linecap="round" stroke-linejoin="round" opacity=".75" marker-end="url(#fl)"/>')

    def equipo(x, y, ww, hh, titulo, sub, g):
        return (f'<rect x="{x}" y="{y}" width="{ww}" height="{hh}" rx="16" fill="url(#{g})" filter="url(#sh)"/>'
                f'<text x="{x + ww / 2}" y="{y + hh / 2 - 4}" text-anchor="middle" fill="#fff" font-size="17" font-weight="800">{titulo}</text>'
                f'<text x="{x + ww / 2}" y="{y + hh / 2 + 17}" text-anchor="middle" fill="#E0F2FE" font-size="12">{sub}</text>')

    rec_txt = f'<text x="590" y="388" text-anchor="middle" fill="#DC2626" font-size="13" font-weight="800">♻ Reciclo de etanol</text>'
    return f"""
<svg viewBox="0 0 1210 410" style="width:100%;height:auto;background:linear-gradient(180deg,#F8FAFC,#EEF2FF);border-radius:18px">
<defs>
 <linearGradient id="gR" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#4F46E5"/><stop offset="1" stop-color="#7C3AED"/></linearGradient>
 <linearGradient id="gS" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#0369A1"/><stop offset="1" stop-color="#0EA5E9"/></linearGradient>
 <linearGradient id="gM" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#047857"/><stop offset="1" stop-color="#10B981"/></linearGradient>
 <filter id="sh" x="-20%" y="-20%" width="140%" height="150%"><feDropShadow dx="0" dy="6" stdDeviation="6" flood-color="#0F172A" flood-opacity=".25"/></filter>
 <marker id="fl" viewBox="0 0 10 10" refX="6" refY="5" markerWidth="4" markerHeight="4" orient="auto"><path d="M0,0 L10,5 L0,10 z" fill="#0F172A"/></marker>
</defs>
<style>.flujo{{stroke-dasharray:10 14;animation:corre 1.1s linear infinite}}@keyframes corre{{to{{stroke-dashoffset:-24}}}}</style>
{tubo(2, "M30,200 L200,200")}
{tubo(8, "M270,200 L370,200")}
{tubo(1, "M450,40 L450,140")}
{tubo(5, "M530,200 L650,200")}
{tubo(3, "M730,140 L730,40")}
{tubo(6, "M810,200 L920,200")}
{tubo(4, "M1080,200 L1195,200")}
{tubo(7, "M1000,260 L1000,355 L235,355 L235,235", "#EF4444")}
<circle cx="235" cy="200" r="36" fill="url(#gM)" filter="url(#sh)"/>
<text x="235" y="205" text-anchor="middle" fill="#fff" font-size="14" font-weight="800">Mezcla</text>
{equipo(370, 140, 160, 120, "Reactor", f"X = {conv:.1f} %", "gR")}
{equipo(650, 140, 160, 120, "Separador 1", "sale el éter", "gS")}
{equipo(920, 140, 160, 120, "Separador 2", "ácido / etanol", "gS")}
{etiqueta(2, 110, 168)}
{etiqueta(8, 320, 168)}
{etiqueta(1, 470, 52, "start")}
{etiqueta(5, 590, 168)}
{etiqueta(3, 750, 52, "start")}
{etiqueta(6, 865, 168)}
{etiqueta(4, 1104, 246, "start")}
{etiqueta(7, 640, 340)}
{rec_txt}
<text x="30" y="232" font-size="11" fill="#475569">Etanol fresco</text>
<text x="462" y="30" font-size="11" fill="#475569">Ácido fresco</text>
<text x="742" y="30" font-size="11" fill="#475569">Producto: dietil éter</text>
<text x="1100" y="186" font-size="11" fill="#475569">Ácido diluido</text>
</svg>"""


st.info("**Empieza aquí:** deja la producción en 1.480 kg/h y cambia solo la conversión de 85 a 95 %. "
        "El reciclo baja aproximadamente de 352,9 a 105,3 kg/h, manteniendo las purezas del caso base. "
        "Se necesita recircular menos para fabricar la misma cantidad de éter.")
with st.expander("📖 Qué significa cada resultado y cómo usar las pestañas", expanded=False):
    st.markdown("""
**Izquierda: lo que eliges. Arriba: lo que calcula la planta.** Las cifras son cantidades por hora en estado estacionario; la animación muestra el recorrido, no una evolución en el tiempo.

| Resultado | Cómo interpretarlo |
|---|---|
| **Etanol fresco · m2** | Solución de etanol que debes comprar por hora, incluida el agua que contiene. |
| **Ácido fresco · m1** | Solución de ácido sulfúrico que debe ingresar por hora. |
| **Reciclo · m7** | Mezcla recuperada de etanol y agua que vuelve al proceso; no es una compra adicional. |
| **Carga al reactor · m8** | Etanol fresco más reciclo. El ácido entra por la corriente 1, por separado: la alimentación total al reactor es m1 + m8. |
| **Costo variable** | Compra de etanol + compra de ácido + procesamiento del reciclo, según los precios supuestos. No incluye inversión, todos los gastos ni el costo de mejorar el reactor. |

**Qué puedes explorar en cada pestaña:**

- **Planta en vivo:** sigue las flechas y los números de las corrientes. Mezclar junta materiales; el reactor transforma etanol en éter y agua; los separadores recuperan producto y etanol.
- **Flujos (Sankey):** sigue cada componente; el ancho representa la cantidad que circula.
- **Escenarios y decisión:** compara conversiones manteniendo la misma meta de producción y purezas. Menos reciclo reduce la carga de separación y bombeo; el gráfico de costos no determina por sí solo la conversión óptima.
- **Tablas:** columnas = corrientes, filas = componentes. kg/h mide masa; kmol/h mide cantidad de sustancia; % en peso y % molar expresan composiciones distintas.
- **Verificación:** un residuo cercano a cero indica que los balances cierran. No demuestra que las condiciones sean óptimas o que una planta real alcance esa conversión. Aquí también puedes descargar los resultados en Excel.
- **Cómo se hizo:** consulta la plataforma, el procedimiento y las ecuaciones usadas.

**Números del diagrama:** 1 ácido fresco · 2 etanol fresco · 3 éter producido · 4 ácido diluido · 5 salida del reactor · 6 salida del primer separador hacia el segundo · 7 reciclo · 8 mezcla de etanol fresco y reciclo.

**Dos pruebas sencillas:** sube la conversión para ver bajar el reciclo; después vuelve al 85 % y aumenta la producción para ver crecer los flujos necesarios. Cambia un control a la vez para entender su efecto.
""")


def alternar_panel_tour(campo):
    st.session_state[campo] = not st.session_state.get(campo, False)


if "tour_paso" in st.session_state:
    paso = st.session_state["tour_paso"]
    _, titulo_paso, explicacion_paso = PASOS_TOUR[paso]
    minimizado = st.session_state.get("tour_minimizado", False)
    izquierda = st.session_state.get("tour_izquierda", False)
    lado = "left: 1rem; right: auto;" if izquierda else "right: 1rem; left: auto;"
    st.markdown(f"""
<style>
.st-key-tour_flotante {{
    position: fixed !important; bottom: 1rem; {lado}
    width: min(420px, calc(100vw - 2rem)) !important;
    max-height: calc(100dvh - 6rem); overflow-y: auto;
    z-index: 999990; background: #ffffff; color: #0f172a;
    border: 2px solid #4f46e5 !important; border-radius: 16px;
    box-shadow: 0 10px 40px rgba(15,23,42,.28); padding: 1rem;
}}
.st-key-tour_flotante p {{font-size: 1rem; line-height: 1.5; color: #0f172a;}}
.st-key-tour_flotante h4 {{margin: 0; color: #312e81;}}
.st-key-tour_flotante button {{min-height: 2.4rem;}}
@media (max-width: 600px) {{
    .st-key-tour_flotante {{max-height: 52dvh; bottom: .5rem;}}
}}
</style>
""", unsafe_allow_html=True)
    with st.container(key="tour_flotante", border=True):
        st.markdown(f"#### 📍 {titulo_paso}")
        reducir, mover, cerrar = st.columns(3)
        reducir.button("Ampliar" if minimizado else "Minimizar", key="tour_reducir",
                       on_click=alternar_panel_tour, args=("tour_minimizado",))
        mover.button("A la derecha →" if izquierda else "← A la izquierda", key="tour_mover",
                     on_click=alternar_panel_tour, args=("tour_izquierda",))
        cerrar.button("Cerrar ×", key="tour_cerrar", on_click=mover_tour, args=(None,))
        if not minimizado:
            st.progress((paso + 1) / len(PASOS_TOUR), text=f"Paso {paso + 1} de {len(PASOS_TOUR)}")
            st.markdown(explicacion_paso)
            anterior, siguiente = st.columns(2)
            anterior.button("← Anterior", on_click=mover_tour, args=(paso - 1,), disabled=paso == 0)
            ultimo = paso == len(PASOS_TOUR) - 1
            siguiente.button("Terminar ✓" if ultimo else "Siguiente →", type="primary",
                             on_click=mover_tour, args=(None if ultimo else paso + 1,))
            st.caption("Puedes desplazar la página y cambiar controles mientras lees. Mueve o minimiza esta guía si tapa algo.")

seccion_activa = st.radio("Explora el simulador", SECCIONES, horizontal=True, key="seccion_activa")

# Los resultados descargables incluyen todos los escenarios, estés en la sección que estés.
xs = sorted(set([x / 100 for x in range(50, 101, 5)] + [p.conversion]))
esc = pd.DataFrame(escenarios(p, xs))
esc["Costo variable (US$/h)"] = (esc["Reciclo m7 (kg/h)"] * c_rec + esc["Etanol fresco m2 (kg/h)"] * c_et
                                 + esc["Ácido fresco m1 (kg/h)"] * c_ac)

if seccion_activa == SECCIONES[0]:
    st.info("Sigue las flechas: el etanol fresco (2) se une al reciclo (7), formando la mezcla (8). "
            "El ácido entra aparte (1). En el reactor se forman éter y agua; los separadores recuperan "
            "el éter (3), retiran ácido diluido (4) y devuelven el etanol sin reaccionar (7). "
            "La animación muestra el recorrido del material, no una planta evolucionando en el tiempo.")
    st.markdown(svg_planta(), unsafe_allow_html=True)
    st.markdown('<div class="leyenda">' + "".join(f'<span><i style="background:{COLOR[c]}"></i>{c}</span>' for c in COMPONENTES)
                + '<span>· El grosor de cada cañería es proporcional al flujo; la barra bajo cada número es su composición en peso.</span></div>',
                unsafe_allow_html=True)
    st.markdown("#### Composición de cada corriente")
    st.caption("Cada círculo representa una corriente: el número central es su caudal total en kg/h "
               "y los sectores indican cuántos kilogramos de cada componente hay por cada 100 kg de mezcla.")
    cols = st.columns(4)
    for i, c in enumerate([1, 2, 5, 6, 7, 8, 4, 3]):
        with cols[i % 4]:
            pres = [j for j in range(4) if m[c][j] > 1e-9]
            fig = go.Figure(go.Pie(labels=[CORTO[COMPONENTES[j]] for j in pres], values=[m[c][j] for j in pres], hole=.62, sort=False,
                                   marker=dict(colors=[COLOR[COMPONENTES[j]] for j in pres]), textinfo="percent",
                                   textfont_size=11, hovertemplate="%{label}: %{value:,.1f} kg/h<extra></extra>"))
            fig.update_layout(height=210, margin=dict(l=5, r=5, t=34, b=5), showlegend=False,
                              title=dict(text=f"<b>{c}</b> · {NOMBRE_CORRIENTE[c]}", font_size=12, x=.5),
                              annotations=[dict(text=f"<b>{fmt(tot[c], 0)}</b><br>kg/h", showarrow=False, font_size=13)])
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

if seccion_activa == SECCIONES[1]:
    st.info("Lee de izquierda a derecha. Cada color representa un componente y el ancho de la banda "
            "indica su caudal en kg/h. Pasa el cursor para ver el valor exacto. El etanol se transforma "
            "en éter y agua en el reactor. El reciclo aparece en dos extremos para dibujar su regreso: "
            "es la misma corriente 7, no dos alimentaciones nuevas.")
    st.markdown("#### ¿Por dónde viaja cada componente?")
    nodos = ["Etanol fresco (2)", "Ácido fresco (1)", "Mezcla", "Reactor", "Separador 1", "Separador 2",
             "Éter producto (3)", "Ácido diluido (4)", "♻ Reciclo que vuelve (7)", "♻ Reciclo a recircular (7)"]
    idx = {n: i for i, n in enumerate(nodos)}
    links = []
    xi = r["avance_kmol_h"]

    def agrega(a, b, c):
        for j, comp in enumerate(COMPONENTES):
            if m[c][j] > 1e-6:
                links.append((idx[a], idx[b], m[c][j], comp, f"Corriente {c}"))
    agrega("Etanol fresco (2)", "Mezcla", 2)
    agrega("Mezcla", "Reactor", 8)
    agrega("Ácido fresco (1)", "Reactor", 1)
    agrega("Separador 1", "Éter producto (3)", 3)
    agrega("Separador 1", "Separador 2", 6)
    agrega("Separador 2", "Ácido diluido (4)", 4)
    agrega("Separador 2", "♻ Reciclo a recircular (7)", 7)
    agrega("♻ Reciclo que vuelve (7)", "Mezcla", 7)
    # El reactor transforma: entra etanol, salen éter y agua. Se muestra pasando por el nodo «Reacción».
    for j, comp in enumerate(COMPONENTES):
        if m[5][j] > 1e-6:
            links.append((idx["Reactor"], idx["Separador 1"], m[5][j], comp, "Corriente 5"))
    rgba = {k: "rgba({},{},{},0.55)".format(*(int(v.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))) for k, v in COLOR.items()}
    fig = go.Figure(go.Sankey(
        arrangement="snap",
        node=dict(label=nodos, pad=22, thickness=22, color=["#10B981", "#F59E0B", "#047857", "#4F46E5", "#0284C7",
                                                            "#0284C7", "#8B5CF6", "#B45309", "#EF4444", "#EF4444"]),
        link=dict(source=[l[0] for l in links], target=[l[1] for l in links], value=[l[2] for l in links],
                  color=[rgba[l[3]] for l in links], customdata=[f"{l[4]} · {l[3]}" for l in links],
                  hovertemplate="%{customdata}: %{value:,.1f} kg/h<extra></extra>")))
    fig.update_layout(height=520, margin=dict(l=10, r=10, t=10, b=10), font_size=13)
    st.plotly_chart(fig, use_container_width=True)
    st.markdown('<div class="leyenda">' + "".join(f'<span><i style="background:{COLOR[c]}"></i>{c}</span>' for c in COMPONENTES)
                + f'<span>· En el reactor se consumen {fmt(2 * 46 * xi)} kg/h de etanol y se forman {fmt(74 * xi)} kg/h de éter y {fmt(18 * xi)} kg/h de agua.</span></div>',
                unsafe_allow_html=True)

if seccion_activa == SECCIONES[2]:
    st.info(f"Aquí mantenemos la producción en {fmt(prod)} kg/h de éter y las mismas purezas. "
            "Solo cambiamos qué proporción del etanol reacciona en cada pasada. "
            "Más conversión significa menos etanol sin reaccionar y, por tanto, menos mezcla que recuperar y recircular.")
    g1, g2, g3 = st.columns(3)
    for col, val, tit, maxv, colr in [(g1, conv, "Conversión por paso (%)", 100, "#4F46E5"),
                                      (g2, 100 * tot[7] / tot[2], "Reciclo / etanol fresco (%)", 110, "#EF4444"),
                                      (g3, tot[8], "Etanol + reciclo · m8 (kg/h)", float(esc["Alim. reactor m8 (kg/h)"].max()), "#0EA5E9")]:
        with col:
            fig = go.Figure(go.Indicator(mode="gauge+number", value=val, title=dict(text=tit, font_size=14),
                                         number=dict(valueformat=",.1f", font=dict(size=30, color="#0F172A")),
                                         gauge=dict(axis=dict(range=[0, maxv]), bar=dict(color=colr),
                                                    bgcolor="#F1F5F9", borderwidth=0)))
            fig.update_layout(height=250, margin=dict(l=30, r=30, t=60, b=10))
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

    st.markdown("#### Compara tres escenarios de conversión")
    st.markdown("**Cómo leer las tarjetas:** conversión = porcentaje del etanol que reacciona por pasada; "
                "reciclo = mezcla recuperada que vuelve; carga m8 = etanol fresco + reciclo. "
                "El ácido entra por la corriente 1 y se suma aparte para obtener toda la alimentación del reactor.")
    comparaciones = [("Referencia 70 %", 0.70), ("Tu selección actual", p.conversion), ("Referencia 95 %", 0.95)]
    cs = st.columns(3)
    for col, (nombre, x), grad in zip(cs, comparaciones, ["#F97316,#EF4444", "#4F46E5,#7C3AED", "#059669,#10B981"]):
        d = escenarios(p, [x])[0]
        reciclo = d["Reciclo m7 (kg/h)"]
        carga = d["Alim. reactor m8 (kg/h)"]
        col.markdown(f"""<div class="esc" style="background:linear-gradient(135deg,{grad})">
          <div class="l">{nombre}</div>
          <div class="l">Conversión por pasada</div><div class="x">{fmt(100 * x)} %</div>
          <div class="l">Mezcla que vuelve · reciclo</div><div style="font-size:1.3rem;font-weight:700">{fmt(reciclo)} kg/h</div>
          <div class="l">Etanol fresco + reciclo · m8</div><div style="font-size:1.3rem;font-weight:700">{fmt(carga)} kg/h</div>
        </div>""", unsafe_allow_html=True)
        col.markdown(f"De cada **100 moles de etanol** que entran, reaccionan **{fmt(100 * x)}** "
                     f"y quedan **{fmt(100 * (1 - x))}** sin reaccionar. Ese etanol se recupera y vuelve con la pureza seleccionada.")
        col.caption(f"La mezcla que vuelve tiene {fmt(w7)} % de etanol en peso. "
                    f"Carga m8: {fmt(tot[2])} de etanol fresco + {fmt(reciclo)} de reciclo "
                    f"= {fmt(carga)} kg/h. Ácido aparte: {fmt(tot[1])} kg/h.")
    referencia = {x: escenarios(p, [x])[0] for x in (0.70, 0.85, 0.95)}
    reduccion = 100 * (1 - referencia[0.95]["Reciclo m7 (kg/h)"] / referencia[0.85]["Reciclo m7 (kg/h)"])
    st.success(f"Qué demuestra la comparación: fabricas los mismos {fmt(prod)} kg/h de éter. "
               f"Al pasar de 85 % a 95 %, el reciclo baja de {fmt(referencia[0.85]['Reciclo m7 (kg/h)'])} "
               f"a {fmt(referencia[0.95]['Reciclo m7 (kg/h)'])} kg/h: {fmt(reduccion)} % menos. "
               f"El etanol fresco permanece en {fmt(tot[2])} kg/h porque, en este modelo sin pérdidas de etanol, "
               "lo que no reacciona se recupera y termina reaccionando tras volver a circular.")
    st.caption("Menos circulación reduce el caudal que deben manejar bombas y separadores. "
               "Para decidir si conviene, falta comparar ese ahorro con el costo de conseguir mayor conversión en el reactor.")

    st.markdown("#### Curvas de operación")
    st.caption("Eje horizontal: conversión por pasada. Eje vertical: caudal en kg/h. "
               "Cada curva representa una corriente; no se suman entre sí. "
               "La línea vertical marca tu selección actual. m8 es etanol fresco más reciclo; m5 es toda la salida del reactor.")
    largo = esc.melt("Conversión %", ["Reciclo m7 (kg/h)", "Alim. reactor m8 (kg/h)", "Salida reactor m5 (kg/h)"],
                     var_name="Corriente", value_name="kg/h")
    area = alt.Chart(largo).mark_area(opacity=.18, line=True, point=True, interpolate="monotone").encode(
        x=alt.X("Conversión %:Q", scale=alt.Scale(domain=[50, 100])), y=alt.Y("kg/h:Q", stack=None),
        color=alt.Color("Corriente:N", scale=alt.Scale(range=["#6366F1", "#EF4444", "#0EA5E9"]),
                        legend=alt.Legend(orient="top")),
        tooltip=["Conversión %", "Corriente", alt.Tooltip("kg/h:Q", format=",.1f")])
    regla = alt.Chart(pd.DataFrame({"x": [conv]})).mark_rule(color="#0F172A", strokeDash=[6, 4], size=2).encode(x="x:Q")
    st.altair_chart((area + regla).properties(height=360), use_container_width=True)

    st.markdown("**Costo del gráfico:** compra de etanol fresco + compra de ácido fresco + "
                "costo supuesto de procesar el reciclo. Los precios se cambian a la izquierda. "
                "No incluye todos los costos de la planta ni el costo extra de aumentar la conversión; "
                "la barra más baja no demuestra por sí sola el óptimo económico.")
    a, b = st.columns([1, 1])
    with a:
        costo_c = alt.Chart(esc).mark_bar(cornerRadiusTopLeft=6, cornerRadiusTopRight=6).encode(
            x=alt.X("Conversión %:O", title="Conversión %"), y=alt.Y("Costo variable (US$/h):Q"),
            color=alt.condition(alt.datum["Conversión %"] == round(conv, 2), alt.value("#0F172A"), alt.value("#38BDF8")),
            tooltip=[alt.Tooltip("Costo variable (US$/h):Q", format=",.2f")])
        st.altair_chart(costo_c.properties(height=280, title="Costo variable (supuestos de la barra lateral)"),
                        use_container_width=True)
    with b:
        st.markdown(f"""<div class="card">
<b>🧭 Lectura para decidir</b><br><br>
• A producción fija, <b>lo que se compra no depende de X</b>: m1 = {fmt(tot[1])} y m2 = {fmt(tot[2])} kg/h.<br>
• X cambia el <b>tamaño interno</b> de la planta: más reciclo = separadores, bombas y energía mayores.<br>
• Subir X conviene si el costo extra del reactor es menor que el ahorro en separación.<br>
• Etanol fresco menos puro ⇒ entra más agua ⇒ se necesita <b>más ácido</b> para absorberla.
</div>""", unsafe_allow_html=True)

    st.markdown("#### Sensibilidad a la producción")
    st.caption("Aquí cambia la cantidad de éter que quieres fabricar, manteniendo tu conversión y purezas. "
               "Las barras muestran cuánto ácido fresco, etanol fresco y reciclo exige cada producción. "
               "A diferencia de la comparación anterior, aquí sí aumenta la materia prima al aumentar la producción.")
    filas = []
    for f in [0.6, 0.8, 1.0, 1.2, 1.4]:
        mm = resolver(Parametros(**{**asdict(p), "eter_kg_h": prod * f}))["masa"]
        for c, n in [(1, "Ácido fresco m1"), (2, "Etanol fresco m2"), (7, "Reciclo m7")]:
            filas.append({"Producción (kg/h)": round(prod * f), "Corriente": n, "kg/h": sum(mm[c])})
    st.altair_chart(alt.Chart(pd.DataFrame(filas)).mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4).encode(
        x=alt.X("Producción (kg/h):O"), xOffset="Corriente:N", y="kg/h:Q",
        color=alt.Color("Corriente:N", scale=alt.Scale(range=["#F59E0B", "#10B981", "#EF4444"]), legend=alt.Legend(orient="top")),
        tooltip=["Corriente", alt.Tooltip("kg/h:Q", format=",.1f")]).properties(height=300), use_container_width=True)
    with st.expander("Ver tabla de escenarios"):
        st.dataframe(esc, use_container_width=True, hide_index=True)

if seccion_activa == SECCIONES[3]:
    st.info("Cada columna es una de las ocho corrientes y cada fila es un componente. "
            "Busca primero la corriente en el diagrama y después lee su columna. "
            "kg/h indica masa por hora; kmol/h indica cantidad de sustancia por hora. "
            "El porcentaje en peso y el porcentaje molar pueden ser distintos porque las moléculas tienen masas diferentes.")
    for titulo, clave, pct, f in [("Tabla 1 — Flujo másico (kg/h)", "masa", False, "{:,.2f}"),
                                  ("Tabla 2 — Flujo molar (kmol/h)", "mol", False, "{:,.4f}"),
                                  ("Tabla 3 — Composición molar (%)", "pct_molar", True, "{:.2f}"),
                                  ("Tabla 4 — Composición en peso (%)", "pct_peso", True, "{:.2f}")]:
        st.markdown(f"#### {titulo}")
        st.caption({
            "masa": "Ejemplo: 100 kg/h de etanol significa que pasan 100 kg de etanol cada hora. La fila Total suma todos los componentes de esa corriente.",
            "mol": "Un kmol equivale a 1.000 moles. Se obtiene dividiendo kg/h por la masa molar en kg/kmol: para etanol, 46; agua, 18; éter, 74; ácido, 98.",
            "pct_molar": "De cada 100 moles de la corriente, cuántos corresponden a cada componente. Los porcentajes de cada columna suman aproximadamente 100 %.",
            "pct_peso": "De cada 100 kg de la corriente, cuántos corresponden a cada componente. Por ejemplo, 95 % de etanol en peso significa 95 kg de etanol y 5 kg de agua por cada 100 kg de mezcla.",
        }[clave])
        df = df_tabla(t[clave], pct)
        sty = df.style.format(f, na_rep="—")
        filas_c = list(COMPONENTES)
        for comp in COMPONENTES:
            sty = sty.bar(subset=pd.IndexSlice[[comp], :], color=COLOR[comp] + "66", vmin=0,
                          vmax=100 if pct else float(df.loc[filas_c].max().max()))
        st.dataframe(sty, use_container_width=True)

if seccion_activa == SECCIONES[4]:
    st.info("Esta pestaña comprueba las cuentas. Residuo significa la diferencia que queda al hacer "
            "el balance de cada componente en cada equipo, considerando la reacción. Debe ser cercano a cero. "
            "Un valor como 1e-12 es 0,000000000001: una diferencia diminuta de redondeo numérico. "
            "Cerrado significa que la materia está contabilizada; no demuestra que una planta real alcance esas condiciones.")
    st.caption("Conversión recalculada: se calcula desde el etanol que entra y sale del reactor, y debe coincidir "
               "con tu control de conversión. Descarga el Excel para guardar las entradas y resultados actuales.")
    res = pd.DataFrame(v["residuos"], index=COMPONENTES)
    c1, c2, c3 = st.columns(3)
    c1.metric("Residuo máximo", f"{v['max_residuo']:.1e} kg/h")
    c2.metric("Conversión recalculada", f"{100 * v['conversion']:.4f} %")
    c3.metric("Estado", "✅ Cerrado" if v["ok"] else "❌ No cierra")
    st.markdown("Residuos por equipo y componente (kg/h); todos deben ser ≈ 0:")
    st.dataframe(res.style.format("{:.2e}"), use_container_width=True)
    salida = BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl") as xw:
        pd.DataFrame([asdict(p)]).T.rename(columns={0: "valor"}).to_excel(xw, sheet_name="Entradas")
        for nombre, clave in [("Flujo masico", "masa"), ("Flujo molar", "mol"), ("Pct molar", "pct_molar"), ("Pct peso", "pct_peso")]:
            df_tabla(t[clave], "pct" in clave).to_excel(xw, sheet_name=nombre)
        esc.to_excel(xw, sheet_name="Escenarios", index=False)
    st.download_button("⬇️ Descargar los resultados de este escenario (Excel)", salida.getvalue(),
                       f"resultados_X{conv:.0f}_P{prod:.0f}.xlsx", type="primary")

if seccion_activa == SECCIONES[5]:
    st.info("El punto de partida es el balance del Excel. Las mismas ecuaciones se escribieron en Python "
            "para recalcular al mover los controles. Lee las fórmulas así: m indica kg/h de una corriente; "
            "w es una fracción en peso, por ejemplo 95 % = 0,95; X es la conversión, por ejemplo 85 % = 0,85; "
            "ξ es el avance de reacción en kmol/h. Los números identifican las corrientes del diagrama.")
    st.markdown("""
**Plataforma:** Streamlit (Python), publicada como página web con stlite (Streamlit ejecutado en el navegador).
Gráficos con Plotly y Altair, tablas con pandas y lectura del Excel con openpyxl.

**Procedimiento (de Excel a GUI):**
1. Se construyó el simulador en Excel (hoja «Simulador») con entradas en amarillo y fórmulas de balance.
2. Se entregó a una IA (Claude) el Excel y el enunciado; tradujo cada fórmula a Python (`modelo.py`).
3. Se verificó que Python y Excel dieran lo mismo celda a celda (diferencia 0,0 kg/h en las 32 celdas de flujo).
4. Se pidió a la IA la interfaz (`app.py`): panel de control, diagrama animado, Sankey, escenarios, tablas y verificación.
5. La app lee los valores iniciales del Excel; si se sube otro Excel con las mismas celdas, toma sus entradas.

**Ecuaciones (base 1 h):** ξ = m₃/74; etanol consumido = 2·46·ξ; m₂ = consumido / w₂;
m₁ = (agua de m₂ + 18·ξ)/(w₁/w₄ − 1); m₄ = m₁·w₁/w₄; etanol en 7 = consumido·(1−X)/X; m₇ = etanol₇/w₇;
8 = 2 + 7; 5 = 1 + 8 + ν·PM·ξ; 6 = 5 − 3.
""")
