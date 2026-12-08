"""GUI del simulador (Certamen 3, parte B) — Streamlit.

Ejecutar:  streamlit run app.py
Lee las entradas por defecto desde el Excel del simulador (hoja «Simulador», B5:B10)
o desde un Excel que suba el usuario, y reproduce sus fórmulas en Python.
"""
from dataclasses import asdict
from io import BytesIO
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st
from openpyxl import load_workbook

from modelo import (COMPONENTES, CORRIENTES, NOMBRE_CORRIENTE, Parametros, escenarios,
                    resolver, tablas, verificar)

EXCEL = Path(__file__).with_name("Certamen3-Simulador-Eter.xlsx")
if not EXCEL.exists():
    EXCEL = Path(__file__).parent.parent / "Certamen3-Simulador-Eter.xlsx"

st.set_page_config(page_title="Simulador dietil éter · USM", page_icon="⚗️", layout="wide")


def leer_excel(fuente) -> Parametros:
    ws = load_workbook(fuente, data_only=False)["Simulador"]
    vals = [ws[f"B{r}"].value for r in range(5, 11)]
    return Parametros(*[float(v) for v in vals])


def df_tabla(d: dict, fmt: str) -> pd.DataFrame:
    df = pd.DataFrame({f"C{c}": d[c] for c in CORRIENTES}, index=COMPONENTES)
    if fmt != "pct":
        df.loc["Total"] = df.sum()
    return df


# ---------- Entradas ----------
st.sidebar.title("⚙️ Entradas")
subido = st.sidebar.file_uploader("Cargar entradas desde un Excel del simulador", type="xlsx")
try:
    base = leer_excel(subido if subido else EXCEL)
    origen = subido.name if subido else EXCEL.name
except Exception as e:  # Excel ausente o con otra estructura
    base, origen = Parametros(), f"valores de clase (no se pudo leer el Excel: {e})"
st.sidebar.caption(f"Valores iniciales tomados de: **{origen}**")

prod = st.sidebar.number_input("Producción de dietil éter, corriente 3 (kg/h)", 1.0, 100000.0,
                               base.eter_kg_h, 10.0)
conv = st.sidebar.slider("Conversión por paso de etanol X (%)", 1.0, 100.0, base.conversion * 100, 0.5)
w2 = st.sidebar.slider("Etanol en alimentación fresca, corriente 2 (% peso)", 50.0, 100.0,
                       base.etanol_fresco * 100, 0.5)
w1 = st.sidebar.slider("Ácido sulfúrico en corriente 1 (% peso)", 51.0, 100.0, base.acido_entrada * 100, 0.5)
w4 = st.sidebar.slider("Ácido sulfúrico en corriente 4 (% peso)", 1.0, 99.0, base.acido_salida * 100, 0.5)
w7 = st.sidebar.slider("Etanol en el reciclo, corriente 7 (% peso)", 50.0, 100.0, base.etanol_reciclo * 100, 0.5)

st.sidebar.markdown("---")
st.sidebar.subheader("💲 Supuestos económicos (opcionales)")
st.sidebar.caption("No vienen del enunciado: son supuestos editables para comparar escenarios.")
costo_recirc = st.sidebar.number_input("Costo de procesar 1 kg recirculado (US$/kg)", 0.0, 10.0, 0.02, 0.01)
costo_etanol = st.sidebar.number_input("Precio del etanol fresco (US$/kg)", 0.0, 10.0, 0.80, 0.05)
costo_acido = st.sidebar.number_input("Precio del ácido sulfúrico 93 % (US$/kg)", 0.0, 10.0, 0.15, 0.01)

p = Parametros(prod, conv / 100, w2 / 100, w1 / 100, w4 / 100, w7 / 100)

# ---------- Encabezado ----------
st.title("⚗️ Simulador: producción de dietil éter con reciclo de etanol")
st.markdown("**Procesos Industriales II · USM · Certamen 3** — 2 C₂H₅OH → (C₂H₅)₂O + H₂O. "
            "Conversión por paso X = (n_et⁸ − n_et⁵)/n_et⁸.")

try:
    r = resolver(p)
except ValueError as e:
    st.error(f"Entradas inválidas: {e}")
    st.stop()

t = tablas(r)
v = verificar(p, r)
m = r["masa"]
tot = {c: sum(m[c]) for c in CORRIENTES}

c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Etanol fresco m2", f"{tot[2]:,.1f} kg/h")
c2.metric("Ácido fresco m1", f"{tot[1]:,.1f} kg/h")
c3.metric("Reciclo m7", f"{tot[7]:,.1f} kg/h", f"{100 * tot[7] / tot[2]:.1f} % del fresco", delta_color="off")
c4.metric("Carga al reactor m8", f"{tot[8]:,.1f} kg/h")
c5.metric("Balance", "✅ cerrado" if v["ok"] else "❌ revisar", f"residuo máx. {v['max_residuo']:.1e} kg/h",
          delta_color="off")

tab1, tab2, tab3, tab4 = st.tabs(["📋 Tablas", "📈 Escenarios y decisión", "🔎 Verificación", "ℹ️ Cómo se hizo"])

with tab1:
    st.subheader("Diagrama de corrientes")
    st.graphviz_chart(f"""
    digraph G {{ rankdir=LR; node [shape=box, style="rounded,filled", fillcolor="#DDEBF7", fontname=Arial];
      F1 [label="Ácido fresco\\n(1)", shape=plaintext, fillcolor=white];
      F2 [label="Etanol fresco\\n(2)", shape=plaintext, fillcolor=white];
      P3 [label="Dietil éter\\n(3)", shape=plaintext, fillcolor=white];
      P4 [label="Ácido diluido\\n(4)", shape=plaintext, fillcolor=white];
      M [label="Mezcla", shape=circle]; R [label="Reactor\\nX={conv:.1f}%"]; S1 [label="Separador 1"]; S2 [label="Separador 2"];
      F2 -> M [label="{tot[2]:,.0f}"]; M -> R [label="8: {tot[8]:,.0f}"]; F1 -> R [label="{tot[1]:,.0f}"];
      R -> S1 [label="5: {tot[5]:,.0f}"]; S1 -> P3 [label="{tot[3]:,.0f}"]; S1 -> S2 [label="6: {tot[6]:,.0f}"];
      S2 -> P4 [label="{tot[4]:,.0f}"]; S2 -> M [label="7: {tot[7]:,.0f}", color="#C00000", fontcolor="#C00000"];
    }}""")
    st.caption("Flujos totales en kg/h. En rojo, el reciclo.")
    a, b = st.columns(2)
    with a:
        st.markdown("**Tabla 1 — Flujo másico (kg/h)**")
        st.dataframe(df_tabla(t["masa"], "num").style.format("{:,.2f}"), use_container_width=True)
        st.markdown("**Tabla 3 — Composición molar (%)**")
        st.dataframe(df_tabla(t["pct_molar"], "pct").style.format("{:.2f}", na_rep="—"), use_container_width=True)
    with b:
        st.markdown("**Tabla 2 — Flujo molar (kmol/h)**")
        st.dataframe(df_tabla(t["mol"], "num").style.format("{:,.4f}"), use_container_width=True)
        st.markdown("**Tabla 4 — Composición en peso (%)**")
        st.dataframe(df_tabla(t["pct_peso"], "pct").style.format("{:.2f}", na_rep="—"), use_container_width=True)
    st.markdown("**Flujo másico por corriente y componente**")
    largo = pd.DataFrame([{"Corriente": f"{c} · {NOMBRE_CORRIENTE[c]}", "Componente": n, "kg/h": m[c][j]}
                          for c in CORRIENTES for j, n in enumerate(COMPONENTES)])
    st.altair_chart(alt.Chart(largo).mark_bar().encode(
        x=alt.X("Corriente:N", sort=None, axis=alt.Axis(labelAngle=-30)), y="kg/h:Q", color="Componente:N",
        tooltip=["Corriente", "Componente", alt.Tooltip("kg/h:Q", format=",.2f")]), use_container_width=True)

with tab2:
    st.subheader("¿Qué pasa si cambia la conversión del reactor?")
    xs = [x / 100 for x in range(50, 101, 5)]
    if p.conversion not in xs:
        xs = sorted(xs + [p.conversion])
    esc = pd.DataFrame(escenarios(p, xs))
    esc["Costo variable (US$/h)"] = (esc["Reciclo m7 (kg/h)"] * costo_recirc
                                     + esc["Etanol fresco m2 (kg/h)"] * costo_etanol
                                     + esc["Ácido fresco m1 (kg/h)"] * costo_acido)
    largo = esc.melt("Conversión %", ["Reciclo m7 (kg/h)", "Alim. reactor m8 (kg/h)", "Salida reactor m5 (kg/h)"],
                     var_name="Corriente", value_name="kg/h")
    linea = alt.Chart(largo).mark_line(point=True).encode(
        x=alt.X("Conversión %:Q", scale=alt.Scale(domain=[50, 100])), y="kg/h:Q", color="Corriente:N",
        tooltip=["Conversión %", "Corriente", alt.Tooltip("kg/h:Q", format=",.1f")])
    regla = alt.Chart(pd.DataFrame({"x": [conv]})).mark_rule(color="red", strokeDash=[4, 4]).encode(x="x:Q")
    st.altair_chart(linea + regla, use_container_width=True)
    st.caption("La línea roja marca la conversión elegida en la barra lateral.")
    st.dataframe(esc.style.format({c: "{:,.1f}" for c in esc.columns if c != "Razón reciclo/fresco"}
                                  | {"Razón reciclo/fresco": "{:.3f}"}), use_container_width=True, hide_index=True)

    st.subheader("Lectura para la toma de decisiones")
    x_lo = escenarios(p, [0.70])[0]
    st.markdown(f"""
- A producción fija, **las alimentaciones frescas no dependen de X**: m1 = {tot[1]:,.1f} kg/h y m2 = {tot[2]:,.1f} kg/h,
  porque todo el etanol que entra termina reaccionando gracias al reciclo.
- Lo que cambia con X es la **carga interna**: con X = {conv:.1f} % el reactor recibe {tot[8]:,.1f} kg/h y se recirculan
  {tot[7]:,.1f} kg/h; con X = 70 % serían {x_lo['Alim. reactor m8 (kg/h)']:,.1f} y {x_lo['Reciclo m7 (kg/h)']:,.1f} kg/h.
  Más reciclo implica equipos más grandes y más energía de separación.
- Subir X reduce el reciclo, pero exige más tiempo de residencia o temperatura en el reactor. El óptimo económico necesita
  cinética y costos reales; con los supuestos de la barra lateral, el costo variable a la X elegida es
  **US$ {float(esc.loc[(esc['Conversión %'] - conv).abs().idxmin(), 'Costo variable (US$/h)']):,.2f}/h**.
- Si se diluye el ácido de salida (menor % en corriente 4) se necesita **menos ácido fresco**; si el etanol fresco es
  menos puro, entra más agua y sube el ácido requerido para absorberla.
""")
    st.subheader("Sensibilidad a la producción")
    prods = [0.6, 0.8, 1.0, 1.2, 1.4]
    sens = pd.DataFrame([{"Producción éter (kg/h)": prod * f,
                          **{f"m{c} (kg/h)": sum(resolver(Parametros(**{**asdict(p), 'eter_kg_h': prod * f}))['masa'][c])
                             for c in (1, 2, 4, 7, 8)}} for f in prods])
    st.dataframe(sens.style.format("{:,.1f}"), use_container_width=True, hide_index=True)

with tab3:
    st.subheader("Residuos de balance por equipo (kg/h)")
    st.dataframe(pd.DataFrame(v["residuos"], index=COMPONENTES).style.format("{:.2e}"), use_container_width=True)
    st.write(f"Conversión recalculada desde las corrientes: **{100 * v['conversion']:.6f} %** "
             f"(entrada: {conv:.4f} %).")
    if v["ok"]:
        st.success("Balance cerrado: todos los residuos < 1e-6 kg/h.")
    else:
        st.error("El balance no cierra.")

    salida = BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl") as xw:
        pd.DataFrame([asdict(p)]).T.rename(columns={0: "valor"}).to_excel(xw, sheet_name="Entradas")
        for nombre, clave in [("Flujo masico", "masa"), ("Flujo molar", "mol"), ("Pct molar", "pct_molar"),
                              ("Pct peso", "pct_peso")]:
            df_tabla(t[clave], "pct" if "pct" in clave else "num").to_excel(xw, sheet_name=nombre)
        esc.to_excel(xw, sheet_name="Escenarios", index=False)
    st.download_button("⬇️ Descargar resultados de este escenario (Excel)", salida.getvalue(),
                       f"resultados_X{conv:.0f}_P{prod:.0f}.xlsx")

with tab4:
    st.markdown("""
**Plataforma:** Streamlit (Python), publicada como app web. Gráficos con Altair, tablas con pandas y lectura del Excel
con openpyxl.

**Procedimiento (de Excel a GUI):**
1. Se construyó el simulador en Excel (hoja «Simulador») con entradas en amarillo y fórmulas de balance.
2. Se le entregó a una IA (Claude) el Excel y el enunciado, y se le pidió traducir cada fórmula a una función Python
   (`modelo.py`), manteniendo los mismos nombres de corrientes.
3. Se verificó que Python y Excel dieran lo mismo celda a celda (diferencia 0,0 kg/h en las 32 celdas de flujo).
4. Se pidió a la IA la interfaz (`app.py`): barra lateral con entradas, cuatro tablas, diagrama, escenarios y verificación.
5. La app lee los valores iniciales del Excel; si se sube otro Excel con las mismas celdas, toma sus entradas.

**Ecuaciones usadas (base 1 h):** ξ = m₃/74; etanol consumido = 2·46·ξ; m₂ = consumido / w₂;
m₁ = (agua de m₂ + 18·ξ)/(w₁/w₄ − 1); m₄ = m₁·w₁/w₄; etanol en 7 = consumido·(1−X)/X; m₇ = etanol₇/w₇;
8 = 2 + 7; 5 = 1 + 8 + ν·PM·ξ; 6 = 5 − 3.
""")
