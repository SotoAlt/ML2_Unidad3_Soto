# ML II – Unidad 3: auditoría e interpretabilidad del modelo de fraude

Continuación de la Unidad 2 (XGBoost, dataset *Credit Card Fraud Detection*).

- `soto_codigoU3.ipynb` / `soto_codigoU3.py`: análisis de error, importancias, PDP/ICE, SHAP, serialización y PSI.
- `api_endpoint.py`: endpoint FastAPI de scoring en tiempo real.
- `build_report.py`: genera el informe Word desde `results_u3.json`.

Datos: descargar `creditcard.csv` de Kaggle (mlg-ulb/creditcardfraud) y dejarlo junto al notebook.
Ejecución: `python soto_codigoU3.py && python api_endpoint.py` (ver docstring) y `python build_report.py final`.
