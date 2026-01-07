from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import FileResponse
import service
import os, uuid, shutil

app = FastAPI()


BASE_DIR = os.path.dirname(__file__)
TMP_DIR = os.path.join(BASE_DIR, "tmp")
os.makedirs(TMP_DIR, exist_ok=True)

@app.get("/ping")
def ping():
    return { "message": "Pong!" }


@app.post("/converter")
def convert_pptx_to_pdf(file: UploadFile = File(...)):
    if not file.filename.lower().endswith(".pptx"):
        raise HTTPException(status_code=400, detail="Only .pptx is supported")
    
    uid = str(uuid.uuid4())
    input_path = os.path.join(TMP_DIR, f"{uid}.pptx")
    output_path = os.path.join(TMP_DIR, f"{uid}.pdf")

    with open(input_path, "wb") as f:
        shutil.copyfileobj(file.file, f)

    try:
        service.pptx_to_pdf(input_path, output_path)
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
    finally:
        if os.path.exists(input_path):
            os.remove(input_path)

    return FileResponse(
        output_path,
        media_type="application/pdf",
        filename=file.filename.replace(".pptx", ".pdf")
    )
