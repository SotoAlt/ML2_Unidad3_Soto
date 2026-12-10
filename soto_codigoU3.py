# %% [markdown]
# # Machine Learning II – Unidad 3: auditoría, interpretabilidad y operacionalización
# Modelo: XGBoost de la Unidad 2 (detección de fraude, dataset *Credit Card Fraud Detection*).
# Requiere `creditcard.csv` en la misma carpeta. Todos los resultados numéricos se guardan en `results_u3.json`.

# %% 0. Setup
import json, time, warnings
import numpy as np, pandas as pd
import matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt
import joblib, shap
from sklearn.model_selection import train_test_split
from sklearn.metrics import (confusion_matrix, recall_score, precision_score, roc_auc_score,
                             average_precision_score)
from sklearn.inspection import permutation_importance, PartialDependenceDisplay
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import FunctionTransformer
from xgboost import XGBClassifier
warnings.filterwarnings('ignore')
SEED = 42
np.random.seed(SEED)
RES = {}
FIG = 'figs/'
import os; os.makedirs(FIG, exist_ok=True)

# %% 1. Datos y modelo de la Unidad 2 (mismo código e hiperparámetros)
df = pd.read_csv('creditcard.csv')
X = df.drop(columns='Class'); y = df['Class']
# Partición idéntica a la U2: 80/20 estratificado, semilla 42
X_tr, X_te, y_tr, y_te = train_test_split(X, y, test_size=0.2, stratify=y, random_state=SEED)
X_fit, X_val, y_fit, y_val = train_test_split(X_tr, y_tr, test_size=0.2, stratify=y_tr, random_state=SEED)

HP = dict(n_estimators=400, max_depth=6, learning_rate=0.05, subsample=0.8, colsample_bytree=0.8,
          tree_method='hist', grow_policy='depthwise', eval_metric='aucpr', n_jobs=-1, random_state=SEED)
# Pipeline = preprocesamiento + modelo en un único artefacto (el preprocesamiento es la identidad:
# el XGBoost de la U2 usa las 30 variables crudas, sin escalar). Se deja explícito para producción.
pipe = Pipeline([('prep', FunctionTransformer(validate=False)), ('clf', XGBClassifier(**HP))])
# Igual que en la U2 (sección de calibración y umbral): el modelo de producción se entrena con el sub-train (X_fit)
# y el conjunto de validación queda libre para verificar el umbral; el test no se toca hasta la evaluación final.
pipe.fit(X_fit, y_fit)
model = pipe.named_steps['clf']
p_te = pipe.predict_proba(X_te)[:, 1]
RES['base'] = dict(n_test=len(y_te), fraudes_test=int(y_te.sum()), tasa=float(y_te.mean()),
                   auc_roc=roc_auc_score(y_te, p_te), auc_pr=average_precision_score(y_te, p_te))
print(RES['base'])

# Umbral de costo de la U2 (regla de Bayes, Elkan 2001): t = C_FP / (C_FP + C_FN)
C_FN = float(df.loc[df.Class == 1, 'Amount'].mean())   # costo FN = monto promedio de un fraude (USD 122,21)
C_FP = 10.0                                            # costo FP = supuesto del equipo (USD 10)
THR_U2 = C_FP / (C_FP + C_FN)                          # = 0,0756
RES['C_FN'] = C_FN; RES['C_FP'] = C_FP
# Verificación en validación (el modelo no vio X_val): umbral que minimiza el costo empírico
pv = pipe.predict_proba(X_val)[:, 1]
grid = np.linspace(0.005, 0.99, 198)
cost_v = [C_FN * ((pv < t) & (y_val == 1)).sum() + C_FP * ((pv >= t) & (y_val == 0)).sum() for t in grid]
RES['thr_val_check'] = float(grid[int(np.argmin(cost_v))])
RES['thr_u2'] = THR_U2
RES['n_fit'] = len(y_fit); RES['n_val'] = len(y_val); RES['n_train'] = len(y_tr); RES['fraudes_fit'] = int(y_fit.sum())
print('Umbral óptimo empírico en validación:', RES['thr_val_check'], '| umbral de costo (U2):', THR_U2)

# %% 2. Evaluación integral y análisis de error por segmento
def cm_stats(yt, p, t):
    pred = (p >= t).astype(int)
    tn, fp, fn, tp = confusion_matrix(yt, pred, labels=[0, 1]).ravel()
    return dict(tn=int(tn), fp=int(fp), fn=int(fn), tp=int(tp),
                recall=tp / max(tp + fn, 1), precision=tp / max(tp + fp, 1), fnr=fn / max(tp + fn, 1),
                costo=float(C_FN * fn + C_FP * fp))
RES['cm_05'] = cm_stats(y_te, p_te, 0.5)
RES['cm_cost'] = cm_stats(y_te, p_te, THR_U2)
print(RES['cm_05']); print(RES['cm_cost'])

te = X_te.copy(); te['y'] = y_te.values; te['p'] = p_te
te['hora'] = (te['Time'] // 3600) % 24
def seg_table(col, bins, labels):
    te['seg'] = pd.cut(te[col], bins=bins, labels=labels, right=False)
    rows = []
    for s, g in te.groupby('seg', observed=True):
        r = dict(segmento=str(s), n=len(g), fraudes=int(g.y.sum()), tasa_fraude=g.y.mean())
        for nm, t in [('05', 0.5), ('cost', THR_U2)]:
            nf = g.y.sum(); tp = ((g.p >= t) & (g.y == 1)).sum()
            r[f'recall_{nm}'] = tp / nf if nf else np.nan
            r[f'fnr_{nm}'] = 1 - tp / nf if nf else np.nan
        rows.append(r)
    return rows
RES['seg_amount'] = seg_table('Amount', [0, 10, 50, 200, 1000, 1e9], ['< 10', '10–50', '50–200', '200–1.000', '≥ 1.000'])
RES['seg_hora'] = seg_table('hora', [0, 6, 12, 18, 24], ['00–06 h', '06–12 h', '12–18 h', '18–24 h'])
print(pd.DataFrame(RES['seg_amount']).round(3)); print(pd.DataFrame(RES['seg_hora']).round(3))

fig, ax = plt.subplots(1, 2, figsize=(11, 3.8))
for a, key, t in [(ax[0], 'seg_amount', 'Monto (USD)'), (ax[1], 'seg_hora', 'Hora del día')]:
    d = pd.DataFrame(RES[key]); x = np.arange(len(d)); w = .38
    a.bar(x - w/2, d.fnr_05, w, label='Umbral 0,5'); a.bar(x + w/2, d.fnr_cost, w, label=f'Umbral costo ({THR_U2})')
    a.set_xticks(x); a.set_xticklabels(d.segmento, fontsize=8); a.set_ylabel('FNR'); a.set_title(f'FNR por segmento: {t}'); a.legend(fontsize=8)
plt.tight_layout(); plt.savefig(FIG + 'fig1_fnr_segmentos.png', dpi=150); plt.close()

# %% 3. Interpretabilidad global: importancia por impureza (gain), por permutación, PDP + ICE
feats = list(X.columns)
gain = pd.Series(model.get_booster().get_score(importance_type='gain')).reindex(feats).fillna(0)
gain = gain / gain.sum()
rng = np.random.RandomState(SEED)
# Submuestra de test para permutación: todos los fraudes + 8.000 legítimas (evita costo excesivo)
idx = np.r_[np.where(y_te.values == 1)[0], rng.choice(np.where(y_te.values == 0)[0], 8000, replace=False)]
Xp, yp = X_te.iloc[idx], y_te.iloc[idx]
pi = permutation_importance(pipe, Xp, yp, scoring='average_precision', n_repeats=5, random_state=SEED, n_jobs=1)
perm = pd.Series(pi.importances_mean, index=feats)
imp = pd.DataFrame({'gain': gain, 'perm': perm, 'perm_std': pi.importances_std})
imp['rank_gain'] = imp.gain.rank(ascending=False).astype(int); imp['rank_perm'] = imp.perm.rank(ascending=False).astype(int)
RES['imp_top'] = imp.sort_values('perm', ascending=False).head(10).reset_index().rename(columns={'index': 'var'}).to_dict('records')
RES['imp_top_gain'] = imp.sort_values('gain', ascending=False).head(10).reset_index().rename(columns={'index': 'var'}).to_dict('records')
RES['spearman_imp'] = float(imp.gain.corr(imp.perm, method='spearman'))
print(imp.sort_values('perm', ascending=False).head(10).round(4))
top = imp.perm.idxmax(); RES['top_var'] = top
fig, ax = plt.subplots(1, 2, figsize=(11, 4.2))
g10 = imp.gain.sort_values().tail(10); ax[0].barh(g10.index, g10.values, color='tab:blue'); ax[0].set_title('Importancia por impureza (gain)')
p10 = imp.perm.sort_values().tail(10); ax[1].barh(p10.index, p10.values, color='tab:orange'); ax[1].set_title('Importancia por permutación (Δ AUC-PR)')
plt.tight_layout(); plt.savefig(FIG + 'fig2_importancias.png', dpi=150); plt.close()

# PDP + ICE de la variable más relevante (sobre muestra con fraudes y legítimas)
samp = Xp.sample(1500, random_state=SEED)
samp = pd.concat([samp, X_te[y_te == 1].sample(min(100, int(y_te.sum())), random_state=SEED)])
fig, ax = plt.subplots(figsize=(6.5, 4.2))
disp = PartialDependenceDisplay.from_estimator(pipe, samp, [top], kind='both', subsample=150, random_state=SEED,
                                               ice_lines_kw=dict(alpha=.12, color='tab:blue'), pd_line_kw=dict(color='red', lw=2.5), ax=ax)
ax.set_title(f'PDP (rojo) e ICE (azul) – {top}'); plt.tight_layout(); plt.savefig(FIG + 'fig3_pdp_ice.png', dpi=150); plt.close()
ice = disp.pd_results[0]['individual'][0]          # (n_ice, n_grid)
RES['ice'] = dict(var=top, sd_media_entre_curvas=float(ice.std(axis=0).mean()),
                  rango_pdp=float(np.ptp(disp.pd_results[0]['average'][0])),
                  pct_curvas_monotonas_decrec=float(np.mean(np.all(np.diff(ice, axis=1) <= 1e-6, axis=1))),
                  pct_curvas_planas=float(np.mean(np.ptp(ice, axis=1) < 0.01)),
                  pct_efecto_fuerte=float(np.mean(np.ptp(ice, axis=1) > 0.2)))
print(RES['ice'])

# %% 4. SHAP (TreeExplainer)
expl = shap.TreeExplainer(model)
S = pd.concat([X_te[y_te == 0].sample(1500, random_state=SEED), X_te[y_te == 1].sample(min(100, int(y_te.sum())), random_state=SEED)])
sv = expl(S)                                            # explicación en espacio log-odds (margen)
RES['shap_base'] = float(np.ravel(sv.base_values)[0])
plt.figure(); shap.plots.beeswarm(sv, max_display=12, show=False); plt.tight_layout()
plt.savefig(FIG + 'fig4_shap_beeswarm.png', dpi=150, bbox_inches='tight'); plt.close()
shap_imp = pd.Series(np.abs(sv.values).mean(0), index=feats).sort_values(ascending=False)
RES['shap_top'] = shap_imp.head(8).to_dict()
# Transacción fraude de alta confianza
pS = model.predict_proba(S)[:, 1]
cand = np.where((S.index.isin(X_te[y_te == 1].index)))[0]
i_star = cand[np.argmax(pS[cand])]
plt.figure(); shap.plots.waterfall(sv[i_star], max_display=10, show=False); plt.tight_layout()
plt.savefig(FIG + 'fig5_shap_waterfall.png', dpi=150, bbox_inches='tight'); plt.close()
margin = float(model.predict(S.iloc[[i_star]], output_margin=True)[0])
recon = float(sv.base_values[i_star] + sv.values[i_star].sum())
RES['shap_local'] = dict(idx=int(S.index[i_star]), prob=float(pS[i_star]), margen=margin, base=float(sv.base_values[i_star]),
                         suma_phi=float(sv.values[i_star].sum()), reconstruido=recon, error_abs=abs(margin - recon),
                         top=[(feats[j], float(sv.values[i_star][j]), float(S.iloc[i_star][feats[j]])) for j in np.argsort(-np.abs(sv.values[i_star]))[:5]])
# aditividad en toda la muestra
margins = model.predict(S, output_margin=True)
RES['shap_additivity_max_err'] = float(np.max(np.abs(margins - (sv.base_values + sv.values.sum(1)))))
print(RES['shap_local']); print('error máx aditividad:', RES['shap_additivity_max_err'])

# %% 5. Operacionalización: serialización del pipeline y registro de versión
os.makedirs('artefactos', exist_ok=True)
joblib.dump(pipe, 'artefactos/fraud_pipeline_v1.joblib')
import hashlib, sklearn, xgboost
sha = hashlib.sha256(open('artefactos/fraud_pipeline_v1.joblib', 'rb').read()).hexdigest()
RES['registry'] = dict(nombre='fraud-xgb', version='1.0.0', sha256=sha[:16], tam_mb=round(os.path.getsize('artefactos/fraud_pipeline_v1.joblib')/1e6, 2),
                       sklearn=sklearn.__version__, xgboost=xgboost.__version__, semilla=SEED, umbral=THR_U2, hp=HP)
# Latencia de inferencia (una transacción)
x1 = X_te.iloc[[0]]; t0 = time.time()
for _ in range(200): pipe.predict_proba(x1)
RES['latencia_ms'] = (time.time() - t0) / 200 * 1000
print(RES['registry'], 'latencia ms:', RES['latencia_ms'])

# %% 6. Monitoreo: deriva simulada de Amount y PSI mensual
def psi(ref, cur, bins=10):
    qs = np.unique(np.quantile(ref, np.linspace(0, 1, bins + 1))); qs[0], qs[-1] = -np.inf, np.inf
    a = np.histogram(ref, qs)[0] / len(ref); b = np.histogram(cur, qs)[0] / len(cur)
    a, b = np.clip(a, 1e-6, None), np.clip(b, 1e-6, None)
    return float(np.sum((b - a) * np.log(b / a)))
ref = X_tr['Amount'].values
base_prod = X_te.sample(6000, random_state=SEED).copy()
rows = []
for m in range(0, 19):
    # deriva progresiva: el monto se multiplica por (1 + 0,04·m) y 3·m % de transacciones pasa a ser de monto alto
    cur = base_prod['Amount'].values * (1 + 0.04 * m)
    k = int(len(cur) * 0.03 * m / 1.0 * 0.5); sel = rng.choice(len(cur), k, replace=False)
    cur[sel] = cur[sel] * rng.uniform(3, 8, k)
    Xm = base_prod.copy(); Xm['Amount'] = cur
    pm = pipe.predict_proba(Xm)[:, 1]
    rows.append(dict(mes=m, psi=psi(ref, cur), media_monto=float(cur.mean()), pct_alertas=float((pm >= THR_U2).mean())))
mon = pd.DataFrame(rows); RES['psi'] = rows
RES['mes_alerta'] = next((int(r.mes) for r in mon.itertuples() if r.psi >= 0.10), None)
RES['mes_reentreno'] = next((int(r.mes) for r in mon.itertuples() if r.psi >= 0.25), None)
print(mon.round(3))
fig, ax = plt.subplots(figsize=(6.5, 3.8)); ax.plot(mon.mes, mon.psi, 'o-')
ax.axhline(.10, color='orange', ls='--', label='Alerta (0,10)'); ax.axhline(.25, color='red', ls='--', label='Reentrenamiento (0,25)')
ax.set_xlabel('Mes de simulación'); ax.set_ylabel('PSI (Amount)'); ax.legend(); ax.set_title('PSI mensual de Amount vs. entrenamiento')
plt.tight_layout(); plt.savefig(FIG + 'fig6_psi.png', dpi=150); plt.close()

# %% 7. Exportar resultados
def clean(o):
    if isinstance(o, dict): return {str(k): clean(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)): return [clean(v) for v in o]
    if isinstance(o, (np.floating, float)): return None if np.isnan(o) else float(o)
    if isinstance(o, (np.integer,)): return int(o)
    return o
json.dump(clean(RES), open('results_u3.json', 'w'), ensure_ascii=False, indent=1)
print('OK')
