import os
import shutil
from pathlib import Path
from dotenv import load_dotenv
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from google import genai
from google.genai import types

load_dotenv()

app = FastAPI()
app.add_middleware(
    CORSMiddleware,
    allow_origins=["https://localhost:3000"],  # set to your add-in origin
    allow_methods=["POST"],
    allow_headers=["*"],
)

STAGING_DIR = Path("./staging").resolve()
STAGING_DIR.mkdir(parents=True, exist_ok=True)
client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])

class AnalyzeRequest(BaseModel):
    prompt: str
    sheet_name: str
    address: str
    values: list[list]
    formulas: list[list]
    staged_workbook: str | None = None

@app.post("/agent/analyze")
def analyze(req: AnalyzeRequest):
    if req.staged_workbook:
        src = Path(req.staged_workbook).resolve()
        if not src.exists():
            raise HTTPException(status_code=400, detail="Staged workbook not found.")
        shutil.copy2(src, STAGING_DIR / "work_copy.xlsx")

    schema = types.Schema(
        type=types.Type.OBJECT,
        properties={
            "summary": types.Schema(type=types.Type.STRING),
            "updates": types.Schema(
                type=types.Type.ARRAY,
                items=types.Schema(
                    type=types.Type.OBJECT,
                    properties={
                        "address": types.Schema(type=types.Type.STRING),
                        "kind": types.Schema(type=types.Type.STRING),  # "values" | "formulas"
                        "data": types.Schema(
                            type=types.Type.ARRAY,
                            items=types.Schema(
                                type=types.Type.ARRAY,
                                items=types.Schema(type=types.Type.STRING),
                            ),
                        ),
                    },
                    required=["address", "kind", "data"],
                ),
            ),
        },
        required=["summary", "updates"],
    )

    resp = client.models.generate_content(
        model="gemini-3.5-flash",
        contents=(
            f"Task: {req.prompt}\nSheet: {req.sheet_name}\nRange: {req.address}\n"
            f"Values: {req.values}\nFormulas: {req.formulas}"
        ),
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=schema,
            temperature=0.1,
        ),
    )
    return {"plan": resp.text, "staging_dir": str(STAGING_DIR)}
