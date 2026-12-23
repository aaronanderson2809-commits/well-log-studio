"""Web App Well Log Komposit Generator (FastAPI + Matplotlib).

Jalankan:
    python app.py
Lalu buka http://127.0.0.1:8055 di browser.
"""
from __future__ import annotations

import base64
import json
import os
import socket
import sys
from pathlib import Path
from typing import Any

from fastapi import FastAPI, HTTPException
from fastapi.responses import HTMLResponse, JSONResponse, Response
from pydantic import BaseModel
import uvicorn

BASE_DIR = Path(__file__).resolve().parent
SCRIPT_DIR = BASE_DIR / "4_script"
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from plot_komposit import (  # noqa: E402
    compute_analysis_summary,
    export_excel_bytes,
    export_pdf_bytes,
    generate_template_excel,
    load_well_data,
    render_composite_png,
    render_correlation_png,
)
from analisis_welllog import hitung, qc, ringkas  # noqa: E402

app = FastAPI(title="Well Log Composite PNG Generator")


class GenerateRequest(BaseModel):
    well_name: str = "Sumur 15/9-19 A"
    depth_unit: str = "m"
    layout: str = "classic"  # "classic" | "full"
    depth_min: float | None = None
    depth_max: float | None = None
    zones: list[list[Any]] | None = None
    params: dict[str, Any] | None = None
    filename: str | None = None
    content_base64: str | None = None
    core_filename: str | None = None
    core_base64: str | None = None
    use_sample: bool = False
    dpi: int = 200


@app.get("/", response_class=HTMLResponse)
def index() -> HTMLResponse:
    html_path = BASE_DIR / "web" / "index.html"
    return HTMLResponse(html_path.read_text(encoding="utf-8"))


def _load_from_request(req: GenerateRequest):
    if req.use_sample:
        excel_path = BASE_DIR / "Perhitungan_Well_Log.xlsx"
        if excel_path.exists():
            file_bytes = excel_path.read_bytes()
            filename = excel_path.name
            core_bytes = None
            core_filename = None
        else:
            csv_path = BASE_DIR / "2_data_input" / "15_9-19.csv"
            core_path = BASE_DIR / "2_data_input" / "15_9-19A-CORE.csv"
            file_bytes = csv_path.read_bytes()
            filename = csv_path.name
            core_bytes = core_path.read_bytes() if core_path.exists() else None
            core_filename = core_path.name if core_path.exists() else None
    else:
        if not req.content_base64 or not req.filename:
            raise HTTPException(status_code=400, detail="Silakan upload file Excel/CSV/LAS terlebih dahulu.")
        b64 = req.content_base64.split(",")[-1]
        file_bytes = base64.b64decode(b64)
        filename = req.filename
        core_bytes = None
        core_filename = req.core_filename
        if req.core_base64:
            core_bytes = base64.b64decode(req.core_base64.split(",")[-1])

    df, core_df = load_well_data(file_bytes, filename, core_bytes, core_filename)
    param_path = SCRIPT_DIR / "parameter.json"
    params = json.loads(param_path.read_text(encoding="utf-8")) if param_path.exists() else {}
    if req.params:
        for k, v in req.params.items():
            if v is not None:
                params[k] = v
    if req.zones:
        params["zona"] = req.zones
    return df, core_df, filename, params


@app.post("/api/generate")
def generate_plot(req: GenerateRequest) -> JSONResponse:
    try:
        df, core_df, filename, params = _load_from_request(req)
        wname = req.well_name or Path(filename).stem

        png_bytes = render_composite_png(
            df=df,
            core_df=core_df,
            well_name=wname,
            depth_unit=req.depth_unit or "m",
            layout=req.layout,
            depth_min=req.depth_min,
            depth_max=req.depth_max,
            zones=req.zones,
            params=params,
            dpi=min(max(req.dpi, 100), 300),
        )
        analysis = compute_analysis_summary(
            df=df,
            zones=req.zones,
            params=params,
            depth_min=req.depth_min,
            depth_max=req.depth_max,
        )

        # Simpan salinan terbaru ke 3_grafik/output_web.png
        out_dir = BASE_DIR / "3_grafik"
        out_dir.mkdir(parents=True, exist_ok=True)
        out_file = out_dir / "output_web.png"
        out_file.write_bytes(png_bytes)

        summary = {
            "rows": int(len(df)),
            "depth_min": round(float(df["DEPTH"].min()), 2),
            "depth_max": round(float(df["DEPTH"].max()), 2),
            "curves": [c for c in df.columns if c != "DEPTH" and df[c].notna().any()],
            "core_rows": int(len(core_df)) if core_df is not None else 0,
            "saved_to": str(out_file),
        }

        return JSONResponse({
            "image_base64": base64.b64encode(png_bytes).decode("ascii"),
            "summary": summary,
            "analysis": analysis,
        })
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/export/excel")
def export_excel(req: GenerateRequest) -> Response:
    try:
        df, _, filename, params = _load_from_request(req)
        wname = req.well_name or Path(filename).stem
        xlsx_bytes = export_excel_bytes(
            df=df, zones=req.zones, params=params, well_name=wname,
            depth_min=req.depth_min, depth_max=req.depth_max,
        )
        safe_name = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in wname)
        return Response(
            content=xlsx_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{safe_name}_petrofisika.xlsx"'},
        )
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/export/pdf")
def export_pdf(req: GenerateRequest) -> Response:
    try:
        df, core_df, filename, params = _load_from_request(req)
        wname = req.well_name or Path(filename).stem
        pdf_bytes = export_pdf_bytes(
            df=df, core_df=core_df, well_name=wname, depth_unit=req.depth_unit or "m",
            layout=req.layout, depth_min=req.depth_min, depth_max=req.depth_max,
            zones=req.zones, params=params,
        )
        safe_name = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in wname)
        return Response(
            content=pdf_bytes,
            media_type="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{safe_name}_laporan.pdf"'},
        )
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


class CorrelationWellItem(BaseModel):
    name: str
    filename: str | None = None
    content_base64: str | None = None
    use_sample: bool = False


class CorrelationRequest(BaseModel):
    wells: list[CorrelationWellItem]
    curve: str = "GR"
    depth_unit: str = "m"


@app.post("/api/correlate")
def correlate_wells(req: CorrelationRequest) -> JSONResponse:
    try:
        loaded: list[tuple[str, Any]] = []
        for idx, item in enumerate(req.wells):
            if item.use_sample:
                p = BASE_DIR / "Perhitungan_Well_Log.xlsx"
                if p.exists():
                    wdf, _ = load_well_data(p.read_bytes(), p.name)
                else:
                    p_csv = BASE_DIR / "2_data_input" / "15_9-19.csv"
                    wdf, _ = load_well_data(p_csv.read_bytes(), p_csv.name)
            else:
                if not item.content_base64 or not item.filename:
                    continue
                b = base64.b64decode(item.content_base64.split(",")[-1])
                wdf, _ = load_well_data(b, item.filename)
            loaded.append((item.name or f"Sumur {idx + 1}", wdf))
        png_bytes = render_correlation_png(loaded, curve=req.curve, depth_unit=req.depth_unit)
        return JSONResponse({"image_base64": base64.b64encode(png_bytes).decode("ascii")})
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/template/{kind}")
def download_template(kind: str) -> Response:
    k = "core" if kind == "core" else "log"
    data = generate_template_excel(k)
    fname = "Template_Data_Core.xlsx" if k == "core" else "Template_Well_Log.xlsx"
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


@app.get("/manifest.json")
def pwa_manifest() -> Response:
    return Response(
        content=(BASE_DIR / "web" / "manifest.json").read_bytes(),
        media_type="application/manifest+json",
    )


@app.get("/sw.js")
def pwa_sw() -> Response:
    return Response(
        content=(BASE_DIR / "web" / "sw.js").read_bytes(),
        media_type="application/javascript",
    )


@app.get("/icon-{size}.png")
def pwa_icon(size: str) -> Response:
    fname = "icon-512.png" if size == "512" else "icon-192.png"
    return Response(
        content=(BASE_DIR / "web" / fname).read_bytes(),
        media_type="image/png",
    )


@app.get("/api/network-info")
def network_info() -> JSONResponse:
    ip = "127.0.0.1"
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
    except Exception:
        pass
    return JSONResponse({"local_url": "http://127.0.0.1:8055", "lan_url": f"http://{ip}:8055"})


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8055"))
    uvicorn.run(app, host="0.0.0.0", port=port)
