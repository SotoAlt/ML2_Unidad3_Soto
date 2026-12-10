"""Genera soto_trabajoU3.docx sobre la plantilla de la universidad usando results_u3.json y figs/."""
import json, copy, re, sys, subprocess
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

R = json.load(open('results_u3.json'))
PAGES = json.load(open('toc_pages.json')) if len(sys.argv) > 1 and sys.argv[1] == 'final' else {}

def n(x, d=3): return f'{x:,.{d}f}'.replace(',', 'X').replace('.', ',').replace('X', '.')
def pc(x, d=1): return n(100 * x, d) + ' %'
def usd(x): return 'USD ' + n(x, 0)

d = Document('plantilla.docx')
body = d.element.body
P = d.paragraphs

# ---------- portada ----------
def set_text(p, label, value):
    r0 = p.runs[0]; r0.text = label + ' ' + value if label else value
    for r in p.runs[1:]: r.text = ''
set_text(P[9], '', 'Auditoría, interpretabilidad y puesta en producción de un modelo de detección de fraude con tarjeta de crédito')
P[9].runs[0].font.size = Pt(18)
set_text(P[11], 'Carrera:', 'Ingeniería en Inteligencia Artificial')
set_text(P[12], 'Asignatura:', 'Machine Learning II – Unidad 3')
set_text(P[24], 'Profesor:', 'Danilo Gómez')
set_text(P[25], 'Fecha de envío:', '10 de diciembre de 2026')
set_text(P[26], 'Nombre(s) de estudiante(s):', 'Rodrigo Soto')

# punto de inserción: antes del último párrafo vacío y sectPr; reutilizamos el Heading 1 vacío como primer título
sect = body.find(qn('w:sectPr'))
anchor_h1 = P[31]
# borra párrafos vacíos posteriores a la portada (excepto el salto de página y el heading)
for p in P[27:]:
    if p._p is not anchor_h1._p: body.remove(p._p)
body.remove(anchor_h1._p)

FONT = 'Calibri'
def _run(p, text, bold=False, italic=False, size=10, mono=False, color=None):
    r = p.add_run(text); r.bold = bold; r.italic = italic; r.font.size = Pt(size)
    r.font.name = 'Consolas' if mono else FONT
    r._r.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), r.font.name)
    if color: r.font.color.rgb = RGBColor.from_string(color)
    return r
def _new_p(style=None):
    p = d.add_paragraph(style=style); body.remove(p._p); sect.addprevious(p._p); return p
def rich(p, text, size=10, mono=False):
    for i, part in enumerate(re.split(r'\*\*(.+?)\*\*', text)):
        if part: _run(p, part, bold=(i % 2 == 1), size=size, mono=mono)
def para(text, size=10, after=6, align='j', indent=None):
    p = _new_p(); rich(p, text, size)
    pf = p.paragraph_format; pf.space_after = Pt(after); pf.space_before = Pt(0); pf.line_spacing = 1.12
    if align == 'j': p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent: pf.left_indent = Cm(indent)
    return p
def bullet(text):
    p = para('•  ' + text, after=3, indent=0.6); p.paragraph_format.first_line_indent = Cm(-0.4); return p
HEADS = []
def H(text, lvl=1, new_page=False):
    p = _new_p('Heading %d' % lvl); p.add_run(text)
    if new_page: p.paragraph_format.page_break_before = True
    if lvl == 1: HEADS.append(text)
    return p
def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr(); sh = OxmlElement('w:shd'); sh.set(qn('w:val'), 'clear'); sh.set(qn('w:fill'), hexcolor); tcPr.append(sh)
def table(rows, widths, caption=None, size=8.5, header=True):
    if caption:
        c = para(caption, size=9, after=3, align='l'); c.runs[0].bold = True; c.paragraph_format.keep_with_next = True
    t = d.add_table(rows=len(rows), cols=len(rows[0])); body.remove(t._tbl); sect.addprevious(t._tbl)
    t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for i, row in enumerate(rows):
        tr = t.rows[i]._tr; trPr = tr.get_or_add_trPr(); cs = OxmlElement('w:cantSplit'); trPr.append(cs)
        for j, val in enumerate(row):
            cell = t.cell(i, j); cell.width = Cm(widths[j]); cell.text = ''
            p = cell.paragraphs[0]; p.paragraph_format.space_after = Pt(1); p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.keep_with_next = i < len(rows) - 1
            rich(p, str(val), size=size)
            if header and i == 0:
                shade(cell, '1F3864')
                for r in p.runs: r.bold = True; r.font.color.rgb = RGBColor(255, 255, 255)
            if j > 0 and not (header and i == 0): p.alignment = WD_ALIGN_PARAGRAPH.CENTER if len(str(val)) < 22 else WD_ALIGN_PARAGRAPH.LEFT
    sp = para('', after=4); return t
def fig(path, width, caption):
    p = _new_p(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.keep_with_next = True; p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(path, width=Cm(width))
    c = para(caption, size=9, after=8, align='l'); c.alignment = WD_ALIGN_PARAGRAPH.CENTER; c.runs[0].italic = True
def code(text, size=7.5):
    for line in text.strip('\n').split('\n'):
        p = _new_p(); p.paragraph_format.space_after = Pt(0); p.paragraph_format.left_indent = Cm(0.3)
        _run(p, line if line else ' ', size=size, mono=True)
        pPr = p._p.get_or_add_pPr(); sh = OxmlElement('w:shd'); sh.set(qn('w:val'), 'clear'); sh.set(qn('w:fill'), 'F2F2F2'); pPr.append(sh)
    para('', after=4)

# ---------- índice (manual, con números de página de la 2ª pasada) ----------
IDX_TITLE = H('Índice', 1); HEADS.pop()
toc_slot = _new_p()      # marcador; se reemplaza más abajo
toc_entries_placeholder = toc_slot

# ======================= CONTENIDO =======================
b, c5, cc = R['base'], R['cm_05'], R['cm_cost']
H('1. Introducción', 1, True)
para(f'Este informe continúa el trabajo de la Unidad 2, donde se entrenó y justificó un modelo de detección de fraude con tarjeta de crédito sobre el dataset público *Credit Card Fraud Detection* (284.807 transacciones, 492 fraudes, 0,172 %). El objetivo de la Unidad 3 no es mejorar el desempeño sino **auditar, explicar, documentar y preparar para producción** ese mismo modelo. Se aborda el ciclo completo que exige la unidad: evaluación integral con análisis de error por segmento, interpretabilidad global (importancia por impureza y por permutación, PDP e ICE) y local (SHAP), Model Card, ética aplicada, operacionalización y monitoreo de deriva con PSI.'.replace('*', ''))
para('Todos los resultados provienen del código adjunto (soto_codigoU3.ipynb), que reproduce el entrenamiento con la misma semilla, la misma partición y los mismos hiperparámetros de la Unidad 2, y exporta sus cifras a un archivo JSON desde el cual se genera este informe. Los umbrales y costos de decisión son los definidos en la Unidad 2.')

H('2. Modelo y datos de partida', 1)
para(f'**Modelo.** XGBoost (400 árboles, profundidad máxima 6, tasa de aprendizaje 0,05, submuestreo de filas y columnas de 0,8, método hist, crecimiento por niveles, semilla 42), que fue el modelo con mejor AUC-PR en la Unidad 2 y el recomendado para producción. Como no se conservó el modelo serializado, se **reentrenó con el mismo código e hiperparámetros** y con la misma partición de la Unidad 2: 80 % entrenamiento / 20 % prueba estratificado (semilla 42), y dentro del entrenamiento un 20 % de validación. Igual que en la sección de calibración y umbral de la Unidad 2, el modelo de producción se ajusta solo con el sub-train ({n(R['n_fit'],0)} transacciones, {R['fraudes_fit']} fraudes), dejando la validación libre para verificar el umbral. El pipeline resultante contiene un paso de preprocesamiento (identidad, porque el modelo usa las 30 variables sin escalar) y el clasificador.')
para(f'**Conjunto de prueba.** {n(b["n_test"],0)} transacciones, de las cuales {b["fraudes_test"]} son fraudes ({pc(b["tasa"],3)}). El modelo reentrenado obtiene AUC-ROC = {n(b["auc_roc"])} y AUC-PR = {n(b["auc_pr"])} en este conjunto.')
para(f'**Umbral de costo.** En la Unidad 2 se definió una matriz de costos con USD {n(R["C_FN"],2)} por fraude no detectado (falso negativo; es el monto promedio de un fraude en el dataset) y USD 10 por falsa alarma (falso positivo; supuesto del equipo). La regla de Bayes t = C_FP / (C_FP + C_FN) da un umbral de **{n(R["thr_u2"],4)} (≈ 0,076)** en lugar de 0,5. Como verificación independiente, el umbral que minimiza el costo empírico en el conjunto de validación (que el modelo no vio) es {n(R["thr_val_check"],2)}: la curva de costo es plana entre 0,05 y 0,08, por lo que ambos son equivalentes en la práctica y se mantiene el umbral de la Unidad 2.')
para(f'**Consistencia con la Unidad 2.** Con este modelo y estos parámetros se reproducen exactamente los costos del informe anterior: {usd(c5["costo"])} con umbral 0,5 y {usd(cc["costo"])} con el umbral de costo (USD 2.514 y USD 2.013 en la Unidad 2), de modo que los resultados de esta unidad son directamente comparables.')

H('3. Evaluación integral y análisis de error', 1)
H('3.1 Matrices de confusión: umbral 0,5 vs. umbral de costo', 2)
table([['Umbral', 'VN', 'FP', 'FN', 'VP', 'Recall', 'Precisión', 'FNR', 'Costo (USD)'],
       ['0,5 (por defecto)', n(c5['tn'],0), c5['fp'], c5['fn'], c5['tp'], pc(c5['recall']), pc(c5['precision']), pc(c5['fnr']), n(c5['costo'],0)],
       ['0,076 (costo, U2)', n(cc['tn'],0), cc['fp'], cc['fn'], cc['tp'], pc(cc['recall']), pc(cc['precision']), pc(cc['fnr']), n(cc['costo'],0)]],
      [3.3, 1.5, 1.0, 1.0, 1.0, 1.7, 1.8, 1.5, 2.0], 'Tabla 1. Matriz de confusión en el conjunto de prueba (98 fraudes).')
para(f'**Lectura de negocio.** Bajar el umbral de 0,5 a 0,076 permite detectar {cc["tp"]-c5["tp"]} fraudes adicionales (de {c5["tp"]} a {cc["tp"]}) a cambio de {cc["fp"]-c5["fp"]} falsas alarmas adicionales (de {c5["fp"]} a {cc["fp"]}). En términos de costo, se evitan {usd(c5["costo"]-cc["costo"])} en un conjunto de prueba equivalente a 56.962 transacciones. La precisión baja de {pc(c5["precision"])} a {pc(cc["precision"])}: de cada 100 alertas, unas {round(100*(1-cc["precision"]))} serían clientes legítimos molestados. Como cada falso positivo cuesta una fracción pequeña de un fraude perdido, el banco prefiere esa asimetría; aun así, el umbral debería revisarse si el costo real de una falsa alarma (llamada al cliente, tarjeta bloqueada, abandono) fuera mayor al supuesto de USD 10. Con el umbral de costo todavía se pierden {cc["fn"]} fraudes ({pc(cc["fnr"])} del total), lo que indica que el modelo no debe operar como única barrera.')

H('3.2 Desempeño por segmento', 2)
para('Se segmentó el conjunto de prueba por dos variables derivadas del dataset: el **monto** de la transacción (Amount, en cinco tramos) y la **hora del día** (derivada de Time, que mide segundos desde la primera transacción del período de dos días; hora = (Time ÷ 3600) mod 24). Para cada segmento se reporta la tasa de fraude real, el recall y la tasa de falsos negativos (FNR = 1 − recall) con ambos umbrales.')
def segrows(key):
    rows = [['Segmento', 'N', 'Fraudes', 'Tasa fraude', 'Recall 0,5', 'FNR 0,5', 'Recall 0,076', 'FNR 0,076']]
    for s in R[key]:
        rows.append([s['segmento'], n(s['n'],0), s['fraudes'], pc(s['tasa_fraude'],2), pc(s['recall_05'],0), pc(s['fnr_05'],0), pc(s['recall_cost'],0), pc(s['fnr_cost'],0)])
    return rows
table(segrows('seg_amount'), [2.6, 1.8, 1.5, 2.0, 1.9, 1.7, 2.1, 1.9], 'Tabla 2. Análisis de error por tramo de monto (USD).')
table(segrows('seg_hora'), [2.6, 1.8, 1.5, 2.0, 1.9, 1.7, 2.1, 1.9], 'Tabla 3. Análisis de error por hora del día.')
fig('figs/fig1_fnr_segmentos.png', 14.5, 'Figura 1. Tasa de falsos negativos por segmento con cada umbral.')
sa = R['seg_amount']; sh = R['seg_hora']
para(f'**Hallazgos.** (i) La tasa de fraude no es uniforme: es máxima en las transacciones de menos de USD 10 ({pc(sa[0]["tasa_fraude"],2)}, patrón típico de "pruebas de tarjeta") y mínima entre USD 10 y 50 ({pc(sa[1]["tasa_fraude"],2)}); por hora, la madrugada (00–06 h) concentra la mayor tasa ({pc(sh[0]["tasa_fraude"],2)}, casi 4 veces la de la tarde). (ii) El FNR varía entre segmentos —con el umbral de costo va de {pc(min(s["fnr_cost"] for s in sa),0)} a {pc(max(s["fnr_cost"] for s in sa),0)} por monto y de {pc(min(s["fnr_cost"] for s in sh),0)} a {pc(max(s["fnr_cost"] for s in sh),0)} por hora—, y el umbral de costo mejora el recall sobre todo en el tramo USD 10–50 (de {pc(sa[1]["recall_05"],0)} a {pc(sa[1]["recall_cost"],0)}) y en la madrugada. (iii) **Advertencia estadística:** varios segmentos tienen muy pocos fraudes (11 en USD 10–50, 1 en ≥ USD 1.000), de modo que una diferencia de un solo fraude detectado mueve el recall en 9 a 100 puntos porcentuales. Las diferencias entre segmentos deben leerse como indicios, no como efectos comprobados; en el segmento ≥ USD 1.000 el FNR de 0 % no es evidencia de buen desempeño.')

H('4. Interpretabilidad global', 1)
H('4.1 Importancia por impureza y por permutación', 2)
para('Para XGBoost, el análogo de la importancia por impureza (MDI) es la **ganancia** (gain) acumulada de las divisiones de cada variable, normalizada a 1. La importancia por permutación se calculó sobre el conjunto de prueba (todos los fraudes más 8.000 transacciones legítimas), con 5 repeticiones y como métrica el AUC-PR: mide cuánto cae el desempeño al barajar una variable.')
rows = [['Variable', 'Gain', 'Ranking gain', 'Permutación (Δ AUC-PR)', 'Ranking perm.']]
for v in R['imp_top'][:8]: rows.append([v['var'], n(v['gain'],3), v['rank_gain'], f"{n(v['perm'],4)} ± {n(v['perm_std'],4)}", v['rank_perm']])
table(rows, [2.5, 2.3, 2.8, 4.8, 2.8], 'Tabla 4. Variables más importantes según permutación (con su ganancia por impureza).')
fig('figs/fig2_importancias.png', 14.5, 'Figura 2. Importancia por impureza (gain) y por permutación.')
AM = next(v for v in R['imp_top'] if v['var']=='Amount')
para(f'Ambos métodos coinciden en que **V14 domina**: concentra {pc(R["imp_top_gain"][0]["gain"],0)} de la ganancia total y su permutación reduce el AUC-PR en {n(R["imp_top"][0]["perm"],3)}. Más allá de la primera posición los rankings difieren (correlación de Spearman entre ambos = {n(R["spearman_imp"],2)}, baja): V10 y V12 son importantes por ganancia pero su efecto marginal sobre el desempeño es menor, V4 es segunda por permutación aunque cuarta por ganancia, y Amount es la variable {AM["rank_gain"]} por ganancia pero la {AM["rank_perm"]} por permutación. Esto es esperable: la ganancia se computa sobre el entrenamiento y se reparte arbitrariamente entre variables correlacionadas (en los fraudes, V10, V12, V14, V16 y V17 están fuertemente correlacionadas entre sí, como se vio en la Unidad 2), mientras que la permutación mide la contribución sobre datos no vistos y subestima variables redundantes (si dos variables llevan la misma información, barajar una pierde poco porque la otra compensa). Por eso conviene reportar ambas y no tratar ninguna como ranking definitivo. Las variables V1–V28 son componentes PCA anónimos, por lo que no admiten interpretación de negocio directa; ')

H('4.2 PDP e ICE de la variable más relevante (V14)', 2)
fig('figs/fig3_pdp_ice.png', 10.5, 'Figura 3. Dependencia parcial (rojo) y curvas ICE individuales (azul) de V14, en espacio de probabilidad.')
ice = R['ice']
para(f'El PDP de V14 muestra un efecto promedio **pequeño y casi plano** sobre la probabilidad de fraude (rango de {n(ice["rango_pdp"],3)}), lo que a primera vista sugeriría que V14 importa poco, contradiciendo su dominio en los rankings. Las curvas ICE resuelven la paradoja: el efecto es **fuertemente heterogéneo**. El {pc(ice["pct_curvas_planas"],0)} de las transacciones muestreadas tiene una curva prácticamente plana (la probabilidad no cambia más de 0,01 al variar V14), porque son transacciones claramente legítimas cuya probabilidad sigue cerca de 0 sin importar V14; en cambio, para un {pc(ice["pct_efecto_fuerte"],0)} de las transacciones la probabilidad varía en más de 0,2 al recorrer V14 (cae abruptamente a medida que V14 aumenta desde valores muy negativos), y la dispersión media entre curvas ({n(ice["sd_media_entre_curvas"],2)}) es unas 4 veces el rango del PDP. Es decir, V14 actúa como un interruptor para un subconjunto de transacciones (valores muy negativos empujan hacia fraude, lo que es coherente con lo visto en SHAP) y el promedio del PDP diluye ese efecto. La conclusión práctica es que la interacción de V14 con otras variables es relevante y que un PDP sin ICE habría llevado a subestimar su papel.')

H('5. Interpretabilidad local con SHAP', 1)
H('5.1 Resumen global (beeswarm)', 2)
para(f'Se calcularon valores SHAP con TreeExplainer sobre una muestra del conjunto de prueba (1.500 transacciones legítimas y 100 fraudes; los fraudes están sobrerrepresentados a propósito para que el gráfico muestre su comportamiento, de modo que la magnitud absoluta de los valores no es comparable con la de una muestra aleatoria). Los valores se expresan en log-odds, y el valor base es {n(R["shap_base"],2)} (equivalente a una probabilidad de ≈ 0,15 %, del orden de la prevalencia de fraude).')
fig('figs/fig4_shap_beeswarm.png', 12.5, 'Figura 4. Resumen SHAP (beeswarm) de las 12 variables con mayor contribución media absoluta.')
st = R['shap_top']
para(f'Por contribución media absoluta, las variables principales son {", ".join(list(st)[:4])}. Los puntos rojos (valores altos de la variable) de V4 empujan hacia fraude, mientras que valores bajos (azules) de V14, V10 y V12 empujan hacia fraude, lo que es consistente con la dirección de los efectos hallada en la sección 4. Que V4 aparezca primero aquí y no en los rankings anteriores se debe a la muestra enriquecida en fraudes.')
H('5.2 Explicación local (waterfall) y verificación de aditividad', 2)
sl = R['shap_local']
fig('figs/fig5_shap_waterfall.png', 12.5, f'Figura 5. Explicación SHAP de la transacción {sl["idx"]} (fraude con probabilidad {n(sl["prob"],4)}).')
tops = '; '.join(f'{v} = {n(x,2)} aporta {n(phi,2)}' for v, phi, x in sl['top'][:4])
para(f'La transacción {sl["idx"]} del dataset (fraude real) recibe del modelo una probabilidad de {n(sl["prob"],4)}. Las contribuciones más grandes son: {tops} (log-odds). **Verificación de aditividad:** el valor base ({n(sl["base"],4)}) más la suma de los φᵢ ({n(sl["suma_phi"],4)}) da {n(sl["reconstruido"],4)}, mientras que la salida del modelo en log-odds es f(x) = {n(sl["margen"],4)}; el error absoluto es {sl["error_abs"]:.1e} (precisión de punto flotante de 32 bits). En toda la muestra de 1.600 transacciones el error máximo es {R["shap_additivity_max_err"]:.1e}, lo que confirma la propiedad f(x) = φ₀ + Σφᵢ. Aplicando la función logística a {n(sl["margen"],3)} se recupera la probabilidad reportada.')
H('5.3 SHAP vs. LIME', 2)
para('Ambos métodos explican una predicción individual con un modelo aditivo local, pero difieren en el fundamento. **LIME** (Ribeiro et al., 2016) genera perturbaciones alrededor de la instancia, pondera las muestras por cercanía y ajusta un modelo lineal sustituto; es agnóstico al modelo y rápido, pero sus resultados dependen del kernel, del tamaño de la vecindad y del muestreo aleatorio (dos corridas pueden dar explicaciones distintas) y no garantiza que las contribuciones sumen la predicción. **SHAP** (Lundberg & Lee, 2017) calcula los valores de Shapley de la teoría de juegos cooperativos: la contribución de cada variable es su aporte marginal promedio sobre todas las coaliciones posibles, lo que garantiza eficiencia (aditividad), simetría y consistencia; para árboles, TreeExplainer los calcula de forma exacta y en tiempo polinomial. Preferiríamos SHAP en este caso: el modelo es un ensamble de árboles, se necesita una explicación reproducible y con garantías (auditoría, reclamos de clientes) y las contribuciones deben cuadrar con la probabilidad entregada. LIME sería preferible cuando el modelo no es de árboles y SHAP model-agnostic resulta demasiado costoso, o cuando se desea una explicación rápida y simple en una vecindad muy local, aceptando su inestabilidad.')

H('6. Ética aplicada', 1)
H('6.1 ¿Es la asimetría por segmento un problema de equidad?', 2)
para('La asimetría observada en la sección 3.2 (FNR distinto según monto y hora) debe separarse en dos causas posibles. **(a) Diferencia que responde a una diferencia real de riesgo:** la tasa de fraude real sí varía entre segmentos (más alta en montos bajos y de madrugada). Con tasas base distintas, un clasificador bien calibrado tendrá métricas distintas por segmento sin ser "injusto": por ejemplo, con pocas transacciones fraudulentas en un tramo, la precisión será mecánicamente menor allí. Que la madrugada tenga más alertas que la tarde refleja riesgo real, no sesgo. **(b) Artefacto evitable del modelo o del umbral:** habría un problema si el FNR fuese mayor en segmentos con **igual o mayor** riesgo, o si la diferencia proviniera del diseño de la decisión. Aquí hay un candidato claro: el umbral único de 0,076 se derivó con un costo constante de USD 122,21 por fraude no detectado, aunque la pérdida real de un fraude depende de su monto. Con costo constante, el modelo no tiene incentivo para ser más sensible en los tramos de monto alto (donde cada fraude perdido es más caro), y el tramo de USD 200–1.000 resulta ser el de mayor FNR con el umbral de costo ({pc(R["seg_amount"][3]["fnr_cost"],0)}). Esa asimetría es evitable: un costo dependiente del monto, o umbrales por tramo, la corregirían.'.replace('{pc(R["seg_amount"][3]["fnr_cost"],0)}', pc(R['seg_amount'][3]['fnr_cost'], 0)))
para('Importa además un matiz sobre quiénes soportan el costo de cada error. Monto y hora no son atributos protegidos, y el dataset no incluye variables demográficas, por lo que **no es posible auditar equidad entre personas o grupos**. El riesgo ético real está en los falsos positivos: si las alertas se concentran en clientes que compran de madrugada (trabajadores nocturnos, otras zonas horarias) o en compras pequeñas, esos clientes cargarán con más bloqueos injustificados. Se recomienda medir la tasa de falsos positivos por segmento en producción, y —si existiera información sensible en el sistema real— hacer la auditoría de equidad con esas variables aunque no entren al modelo (evitando que actúen como proxies, por ejemplo mediante la ubicación o el tipo de comercio). Todas estas conclusiones se apoyan en pocos fraudes por segmento, por lo que las diferencias requieren intervalos de confianza y más datos antes de actuar.')
H('6.2 Privacidad sobre datos ya anonimizados', 2)
para('Que las variables V1–V28 sean componentes PCA no libera al equipo de sus responsabilidades. La anonimización por PCA **no es irreversible ni sinónimo de anonimato**: la transformación es lineal y, si se conoce o se puede estimar la matriz de rotación, se puede reconstruir parcialmente el espacio original; además, Time y Amount se entregan sin transformar y, combinados con unas pocas variables, pueden permitir la reidentificación o el ataque de inferencia de pertenencia (saber si una transacción concreta estuvo en el entrenamiento). Siguen siendo responsabilidad del equipo:')
bullet('**Minimización:** usar solo las variables necesarias para el objetivo y conservar los datos el tiempo mínimo; en producción, no registrar en los logs de scoring la transacción completa, solo la probabilidad, la versión del modelo y un identificador seudónimo.')
bullet('**Anonimización / seudonimización:** tratar el dataset como dato personal potencialmente reidentificable; no cruzarlo con otras fuentes que permitan reconstruir identidades, y no publicar el modelo con ejemplos de entrenamiento incrustados.')
bullet('**Control de acceso:** restringir por rol quién puede ver los datos de entrenamiento, el modelo y los registros de predicciones, con trazabilidad de accesos; versionar y proteger los artefactos del model registry.')
bullet('**Propósito y transparencia:** usar los datos solo para detección de fraude (limitación de finalidad), y mantener explicaciones disponibles (SHAP) para que un cliente afectado por una decisión automatizada pueda impugnarla.')

H('7. Operacionalización', 1)
H('7.1 Empaquetado del pipeline y model registry', 2)
para('El preprocesamiento y el modelo se empaquetan como un único objeto `Pipeline` de scikit-learn (paso de preprocesamiento + XGBClassifier) y se serializan con joblib en un solo archivo (artefactos/fraud_pipeline_v1.joblib, ' + n(R['registry']['tam_mb'], 1) + ' MB). Así se evita el desajuste entre el preprocesamiento de entrenamiento y el de producción (training-serving skew): quien consume el artefacto no puede olvidar aplicar una transformación. Para esta versión, el model registry debería registrar:'.replace('`', ''))
reg = R['registry']
table([['Campo', 'Valor / contenido'],
       ['Nombre y versión', f'{reg["nombre"]}, versión {reg["version"]}'],
       ['Artefacto y huella', f'fraud_pipeline_v1.joblib, SHA-256 {reg["sha256"]}…'],
       ['Código y datos', 'Commit de Git del entrenamiento; hash/versión del dataset y de la partición (semilla 42, 80/20 estratificado)'],
       ['Hiperparámetros', '400 árboles, max_depth 6, lr 0,05, subsample 0,8, colsample 0,8, hist, depthwise'],
       ['Entorno', f'Python, scikit-learn {reg["sklearn"]}, xgboost {reg["xgboost"]} (versiones fijadas)'],
       ['Métricas de validación', f'AUC-ROC {n(b["auc_roc"])}, AUC-PR {n(b["auc_pr"])}; matriz de confusión y costo con ambos umbrales; métricas por segmento'],
       ['Decisión', 'Umbral 0,0756 y matriz de costos (FN USD 122,21, FP USD 10) con su justificación'],
       ['Distribución de referencia', 'Histogramas de las variables de entrada (para el PSI de monitoreo)'],
       ['Estado y gobierno', 'Etapa (staging/producción), responsable, fecha de aprobación, Model Card y artefactos de explicabilidad enlazados']],
      [4.0, 11.6], 'Tabla 5. Información que debe registrar el model registry para esta versión.')
H('7.2 Endpoint de predicción en tiempo real', 2)
para(f'A continuación se muestra el endpoint (FastAPI) implementado en el archivo api_endpoint.py. Valida el esquema de entrada (30 variables numéricas), aplica el pipeline y devuelve la probabilidad y la decisión con el umbral de costo. Fue probado con transacciones reales del dataset: la transacción de fraude de la sección 5 devuelve probabilidad {n(R["shap_local"]["prob"],4)} y una entrada incompleta es rechazada con HTTP 422.')
code('''
FEATURES = ["Time"] + [f"V{i}" for i in range(1, 29)] + ["Amount"]
THRESHOLD = 10 / (10 + 122.21)                      # umbral de costo de la U2 = 0,0756
pipe = joblib.load("artefactos/fraud_pipeline_v1.joblib")   # preprocesamiento + modelo
Transaction = create_model("Transaction", **{f: (float, ...) for f in FEATURES})  # validación

@app.post("/predict", response_model=Prediction)
def predict(tx: Transaction):
    x = pd.DataFrame([tx.model_dump()])[FEATURES]   # mismo orden de columnas que en entrenamiento
    p = float(pipe.predict_proba(x)[0, 1])
    return Prediction(fraud_probability=p, is_fraud=p >= THRESHOLD,
                      threshold=THRESHOLD, model_version=MODEL_VERSION, latency_ms=ms)
''')
para(f'La latencia medida de inferencia para una transacción es de aproximadamente {n(R["latencia_ms"],1)} ms dentro del proceso (sin red), compatible con una autorización en línea.')
H('7.3 ¿API en tiempo real, procesamiento por lotes o ambos?', 2)
para('Conviene **ambos**, según el escenario. La **API en tiempo real** es necesaria en el momento de la autorización de la compra: la decisión (aprobar, rechazar o pedir verificación adicional) debe tomarse en milisegundos y antes de que el dinero se mueva, y la latencia medida lo permite. El **procesamiento por lotes** es adecuado para (i) reevaluar periódicamente transacciones ya aprobadas y detectar fraude de baja señal con modelos más pesados o información agregada por cliente, (ii) alimentar la cola de revisión de analistas, (iii) recalcular métricas de monitoreo, PSI y desempeño cuando llegan las etiquetas confirmadas (que demoran días o semanas) y (iv) reentrenar. Un diseño razonable es un modelo en línea liviano con el umbral de costo y un proceso nocturno de lotes para monitoreo y reentrenamiento, compartiendo el mismo artefacto versionado.')

H('8. Monitoreo de deriva con PSI', 1)
para('Se simuló un escenario de deriva progresiva en **Amount** durante 18 meses: a partir de una muestra de 6.000 transacciones de prueba, cada mes el monto de todas las transacciones se multiplica por (1 + 0,04·mes) y, además, una fracción creciente de transacciones (1,5 % por mes) pasa a tener montos entre 3 y 8 veces mayores, imitando un aumento de ticket promedio y la aparición de compras grandes (inflación, cambio de mix de comercios). El Population Stability Index se calculó contra la distribución de entrenamiento con 10 intervalos definidos por deciles del entrenamiento: PSI = Σ (pᵢ,actual − pᵢ,ref) · ln(pᵢ,actual / pᵢ,ref).')
rows = [['Mes', 'PSI', 'Monto medio (USD)', 'Estado']]
for r in R['psi']:
    if r['mes'] in (0, 3, 6, 7, 8, 10, 12, 14, 15, 18):
        est = 'Estable' if r['psi'] < 0.10 else ('Alerta' if r['psi'] < 0.25 else 'Reentrenar')
        rows.append([r['mes'], n(r['psi'],3), n(r['media_monto'],0), est])
table(rows, [2.0, 3.0, 4.0, 3.5], 'Tabla 6. PSI mensual de Amount frente a la distribución de entrenamiento (meses seleccionados).')
fig('figs/fig6_psi.png', 11.5, 'Figura 6. Evolución del PSI y umbrales convencionales.')
ma, mr = R['mes_alerta'], R['mes_reentreno']
pa = {r['mes']: r['psi'] for r in R['psi']}
para(f'El PSI cruza el umbral de **alerta (0,10) en el mes {ma}** (de {n(pa[ma-1],3)} a {n(pa[ma],3)}) y el de **reentrenamiento (0,25) en el mes {mr}** (de {n(pa[mr-1],3)} a {n(pa[mr],3)}); entre ambos meses el monto medio de la población pasa de USD {n(R["psi"][ma]["media_monto"],0)} a USD {n(R["psi"][mr]["media_monto"],0)}. Dos observaciones. Primero, la proporción de transacciones marcadas como fraude con el umbral 0,076 se mantiene prácticamente constante (≈ 0,12 %) durante todo el escenario: el modelo depende poco de Amount (puesto {AM["rank_perm"]} por permutación), de modo que **la deriva de la entrada no se habría visto en la tasa de alertas**, y las métricas de desempeño solo se conocen con retraso al llegar las etiquetas. Por eso el monitoreo de entradas con PSI es un indicador temprano útil, aunque no suficiente: un PSI alto en una variable poco influyente no implica que el modelo haya empeorado, y un PSI bajo no garantiza que no haya deriva de concepto (cambios en cómo se comete el fraude). Segundo, los umbrales 0,10 y 0,25 son convencionales; se sugiere activar la alerta con 0,10 (revisión de analistas y del desempeño con etiquetas recientes) y disparar reentrenamiento con 0,25 solo si, además, el AUC-PR o el recall sobre fraudes confirmados cae por debajo de lo aceptado, monitoreando el PSI de todas las variables más importantes (V14, V4, V10, V12) y no solo de Amount.')

H('9. Control de versiones y trabajo en equipo', 1)
para('El trabajo se desarrolló de forma **individual** (autor: Rodrigo Soto), igual que la Unidad 2, por lo que todos los roles —análisis, modelado, interpretabilidad, documentación y operacionalización— recayeron en un solo integrante y no existe distribución de aportes que evidenciar. El código y el informe se mantuvieron en un repositorio Git (https://github.com/SotoAlt/ML2_Unidad3_Soto), cuyo historial de commits evidencia el aporte. Las prácticas utilizadas fueron: (i) rama principal (main) estable y desarrollo en una rama de trabajo, integrada a main solo con el script ejecutándose de punta a punta; (ii) commits pequeños y con mensajes descriptivos en imperativo, uno por entregable (código y resultados, API de scoring, informe y generador del informe), por ejemplo "Agrega análisis de error, SHAP y PSI sobre el XGBoost de la U2"; (iii) semilla fija y versiones de librerías registradas para reproducibilidad; y (iv) revisión de código mediante relectura propia antes de integrar, dado que no hubo un segundo integrante; en un equipo se habría exigido pull request con al menos una revisión.')

H('10. Conclusiones', 1)
bullet(f'El modelo de la Unidad 2 mantiene un desempeño alto (AUC-PR {n(b["auc_pr"],2)}), y el umbral de costo mejora el balance económico respecto al umbral por defecto ({usd(cc["costo"])} vs. {usd(c5["costo"])}), a costa de más falsas alarmas. Aun así, deja pasar {cc["fn"]} de 98 fraudes.')
bullet('El análisis por segmento muestra tasas de fraude distintas y FNR heterogéneos, pero con muy pocos fraudes por segmento; la asimetría observada es en parte explicable por riesgo real y en parte atribuible a un costo constante por fraude que conviene reemplazar por uno dependiente del monto.')
bullet('V14 es la variable dominante por impureza y por permutación, pero su efecto es heterogéneo (ICE) y los rankings divergen más allá del primer puesto; ninguna medida de importancia debe usarse sola. SHAP permite explicar casos individuales con aditividad verificada numéricamente.')
bullet('Se documentó el modelo (Model Card), se diseñó su empaquetado, registro y un endpoint probado, y se propuso un esquema de monitoreo con PSI que alerta en el mes 8 y gatilla reentrenamiento en el mes 15 del escenario simulado.')
bullet('Limitaciones: el modelo se entrenó con datos de solo dos días de septiembre de 2013 en Europa; la partición es aleatoria y no temporal; las variables son componentes anonimizados; y el costo de falsa alarma es un supuesto. Cualquier uso real exigiría validación temporal y recalibración con datos propios.')

H('Referencias', 1, True)
refs = [
 'Chen, T., & Guestrin, C. (2016). XGBoost: A scalable tree boosting system. En Proceedings of the 22nd ACM SIGKDD International Conference on Knowledge Discovery and Data Mining (pp. 785–794). ACM. https://doi.org/10.1145/2939672.2939785',
 'Dal Pozzolo, A., Caelen, O., Johnson, R. A., & Bontempi, G. (2015). Calibrating probability with undersampling for unbalanced classification. En 2015 IEEE Symposium Series on Computational Intelligence (pp. 159–166). IEEE. https://doi.org/10.1109/SSCI.2015.33',
 'Friedman, J. H. (2001). Greedy function approximation: A gradient boosting machine. The Annals of Statistics, 29(5), 1189–1232. https://doi.org/10.1214/aos/1013203451',
 'Goldstein, A., Kapelner, A., Bleich, J., & Pitkin, E. (2015). Peeking inside the black box: Visualizing statistical learning with plots of individual conditional expectation. Journal of Computational and Graphical Statistics, 24(1), 44–65. https://doi.org/10.1080/10618600.2014.907095',
 'Lundberg, S. M., & Lee, S.-I. (2017). A unified approach to interpreting model predictions. Advances in Neural Information Processing Systems, 30, 4765–4774.',
 'Lundberg, S. M., Erion, G., Chen, H., DeGrave, A., Prutkin, J. M., Nair, B., Katz, R., Himmelfarb, J., Bansal, N., & Lee, S.-I. (2020). From local explanations to global understanding with explainable AI for trees. Nature Machine Intelligence, 2(1), 56–67. https://doi.org/10.1038/s42256-019-0138-9',
 'Mitchell, M., Wu, S., Zaldivar, A., Barnes, P., Vasserman, L., Hutchinson, B., Spitzer, E., Raji, I. D., & Gebru, T. (2019). Model cards for model reporting. En Proceedings of the Conference on Fairness, Accountability, and Transparency (pp. 220–229). ACM. https://doi.org/10.1145/3287560.3287596',
 'Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., Grisel, O., … Duchesnay, É. (2011). Scikit-learn: Machine learning in Python. Journal of Machine Learning Research, 12, 2825–2830.',
 'Ribeiro, M. T., Singh, S., & Guestrin, C. (2016). "Why should I trust you?": Explaining the predictions of any classifier. En Proceedings of the 22nd ACM SIGKDD International Conference on Knowledge Discovery and Data Mining (pp. 1135–1144). ACM. https://doi.org/10.1145/2939672.2939778',
 'Siddiqi, N. (2006). Credit risk scorecards: Developing and implementing intelligent credit scoring. John Wiley & Sons.',
 'Machine Learning Group – ULB. (s. f.). Credit Card Fraud Detection [Conjunto de datos]. Kaggle. https://www.kaggle.com/datasets/mlg-ulb/creditcardfraud',
]
for r_ in refs:
    p = para(r_, size=9.5, after=4); p.paragraph_format.left_indent = Cm(1.0); p.paragraph_format.first_line_indent = Cm(-1.0)

# ---------- Anexo: Model Card ----------
H('Anexo A. Model Card', 1, True)
def mc(title, text):
    p = para(f'**{title}.** {text}', size=9, after=3)
mc('1. Detalles del modelo', f'Modelo "fraud-xgb" v1.0.0, clasificador XGBoost (gradient boosting de árboles, 400 estimadores, profundidad 6, lr 0,05, subsample 0,8, colsample 0,8, semilla 42) empaquetado en un Pipeline de scikit-learn. Desarrollado por Rodrigo Soto (Universidad Mayor, Machine Learning II) en diciembre de 2026. Entrada: 30 variables (Time, V1–V28, Amount). Salida: probabilidad de fraude; decisión por umbral 0,076. Licencia/uso: académico.')
mc('2. Uso previsto', 'Apoyar la detección de transacciones fraudulentas con tarjeta de crédito en un contexto académico, priorizando transacciones para revisión o verificación adicional. Usuarios previstos: analistas de riesgo y equipos de ciencia de datos, siempre con supervisión humana.')
mc('3. Uso fuera de alcance', 'Decisiones automáticas irreversibles sobre personas (cierre de cuentas, denegación sostenida de crédito) sin revisión humana; uso en otras épocas, regiones, redes de pago o tipos de comercio distintos de los del dataset; uso para elaborar perfiles de clientes; scoring de crédito; cualquier despliegue real sin validación temporal y recalibración con datos propios.')
mc('4. Datos de entrenamiento', f'Dataset Credit Card Fraud Detection (ULB/Worldline): 284.807 transacciones de titulares europeos durante dos días de septiembre de 2013, con 492 fraudes (0,172 %). Variables V1–V28 son componentes PCA anonimizados; Time y Amount sin transformar. Partición estratificada 80/20 (semilla 42): el modelo se ajusta con {n(R["n_fit"],0)} transacciones (sub-train), se valida con {n(R["n_val"],0)} y se prueba con 56.962 (98 fraudes).')
mc('5. Métricas de desempeño (conjunto de prueba)', f'AUC-ROC {n(b["auc_roc"])}; AUC-PR {n(b["auc_pr"])}. Umbral 0,5: recall {pc(c5["recall"])}, precisión {pc(c5["precision"])}, {c5["fp"]} FP y {c5["fn"]} FN. Umbral de costo 0,076: recall {pc(cc["recall"])}, precisión {pc(cc["precision"])}, {cc["fp"]} FP y {cc["fn"]} FN (costo {usd(cc["costo"])}). Por segmento (umbral 0,076), el FNR va de {pc(min(s["fnr_cost"] for s in sa),0)} a {pc(max(s["fnr_cost"] for s in sa),0)} según monto y de {pc(min(s["fnr_cost"] for s in sh),0)} a {pc(max(s["fnr_cost"] for s in sh),0)} según hora, con 1 a 49 fraudes por segmento (ver Tablas 2 y 3).')
mc('6. Explicabilidad', 'Variables más influyentes: V14 (dominante), V4, V10 y V12. Explicaciones locales con SHAP (TreeExplainer, aditividad verificada); efectos heterogéneos de V14 según ICE. Las variables V1–V28 no tienen interpretación de negocio directa.')
mc('7. Consideraciones éticas', 'Las diferencias de FNR entre segmentos no pueden auditarse por atributos de personas porque el dataset no los contiene; el costo constante por fraude puede subponderar fraudes de monto alto; los falsos positivos pueden afectar más a clientes que compran de madrugada o con montos pequeños. Los datos, aunque anonimizados con PCA, deben tratarse como potencialmente reidentificables (minimización, control de acceso, finalidad limitada).')
mc('8. Advertencias y limitaciones', 'Solo 98 fraudes en prueba: las métricas por segmento son muy inciertas. Partición aleatoria, no temporal; datos de 2013 y de una región; el costo de falsa alarma (USD 10) es un supuesto; sensibilidad a la deriva no evaluada para variables PCA; no robusto frente a fraudistas que adapten su comportamiento. Se recomienda monitoreo con PSI (alerta 0,10, reentrenamiento 0,25), recalibración periódica y revisión humana de los casos cercanos al umbral.')

# ---------- construir índice ----------
def toc_line(text, page, lvl=1):
    p = _new_p(); p.paragraph_format.space_after = Pt(3)
    pPr = p._p.get_or_add_pPr(); tabs = OxmlElement('w:tabs'); tab = OxmlElement('w:tab')
    tab.set(qn('w:val'), 'right'); tab.set(qn('w:leader'), 'dot'); tab.set(qn('w:pos'), '8500'); tabs.append(tab); pPr.append(tabs)
    _run(p, text, size=10.5); _run(p, '\t' + str(page), size=10.5); return p
lines = []
for h in HEADS: lines.append(toc_line(h, PAGES.get(h, '0')))
anchor = toc_slot._p
for ln in lines: anchor.addprevious(ln._p)
body.remove(anchor)
# el título "Índice" empieza en página nueva (después de la portada ya hay salto de página)
out = 'soto_trabajoU3.docx'
d.save(out); json.dump(HEADS, open('heads.json', 'w'), ensure_ascii=False); print('saved', out)
