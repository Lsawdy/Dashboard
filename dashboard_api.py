from fastapi import FastAPI, File, HTTPException, UploadFile

from dashboard_backend import (
    build_data_quality_checks,
    build_dataset_specific_insights,
    build_executive_summary,
    build_management_decision_summary,
    build_po_bridge,
    build_po_summary,
    build_po_validation,
    build_priority_table,
    build_share_payload,
    load_file,
    load_po_data,
    compute_metrics,
)


app = FastAPI(
    title="KTT Project Costing API",
    description=(
        "Backend ringan untuk analisis dataset costing proyek. "
        "Endpoint ini memudahkan sharing hasil analisis ke finance, accounting, "
        "project control, atau integrasi ke aplikasi internal."
    ),
    version="1.0.0",
)


@app.get("/health")
def health():
    return {"status": "ok", "message": "KTT dashboard backend is running"}


@app.post("/analyze")
async def analyze_project(file: UploadFile = File(...)):
    if not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="File harus berformat .xlsx")

    try:
        file_bytes = await file.read()
        df_all = load_file(file_bytes)
        po_data = load_po_data(file_bytes)
        df_fin = df_all[df_all["Tipe_Item"].isin(["Item Satuan", "Item Sepaket"])].copy()
        df_scope = df_all[df_all["Tipe_Item"] == "Komponen Sepaket"].copy()
        metrics = compute_metrics(df_fin, df_scope)
        quality_checks, quality_score = build_data_quality_checks(df_all)
        priority = build_priority_table(df_fin).head(20)
        project_name = file.filename.replace(".xlsx", "").replace("_", " ").title()
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Gagal memproses file: {exc}") from exc

    payload = build_share_payload(project_name, df_fin, metrics)
    payload["health"] = {
        "data_quality_score": quality_score,
        "row_count": int(len(df_all)),
        "finance_rows": int(len(df_fin)),
        "scope_rows": int(len(df_scope)),
    }
    if not po_data.empty:
        payload["po_summary"] = build_po_summary(po_data).fillna(0).to_dict(orient="records")
        payload["po_bridge"] = build_po_bridge(df_fin, po_data).fillna(0).to_dict(orient="records")
        payload["po_validation"] = build_po_validation(df_fin, po_data)
    payload["dataset_specific_insights"] = build_dataset_specific_insights(project_name, df_fin, metrics)
    payload["management_decision_summary"] = build_management_decision_summary(project_name, df_fin, metrics, quality_score)
    payload["executive_summary"] = build_executive_summary(project_name, df_fin, metrics)
    payload["quality_checks"] = quality_checks
    payload["top_priority_items"] = priority[
        [
            c
            for c in [
                "Deskripsi",
                "Kategori",
                "Jenis",
                "Ket",
                "Ext_BP",
                "Ext_Actual",
                "Ext_Unit_Price",
                "Priority_Level",
                "Priority_Score",
                "Priority_Reason",
                "Recommended_Owner",
            ]
            if c in priority.columns
        ]
    ].fillna(0).to_dict(orient="records")

    return payload
