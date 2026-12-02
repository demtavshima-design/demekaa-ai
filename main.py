import os
import io
import json
import pandas as pd
from google import genai
from pydantic import BaseModel
from fastapi import FastAPI, UploadFile, File, HTTPException
from supabase import create_client, Client

app = FastAPI(
    title="Demekaa AI Data Analyst",
    description="AI-powered data analysis assistant",
    version="1.0.0"
)

def get_supabase() -> Client:
    url = os.getenv("SUPABASE_URL")
    key = os.getenv("SUPABASE_KEY")

    if not url or not key:
        raise HTTPException(
            status_code=500,
            detail="Supabase credentials are missing"
        )

    return create_client(url, key)


@app.get("/")
def home():
    return {
        "message": "Demekaa AI Data Analyst is running!",
        "status": "success"
    }


@app.get("/health")
def health():
    return {"status": "healthy"}


@app.get("/db-check")
def database_check():
    try:
        supabase = get_supabase()
        result = supabase.table("datasets").select("id").limit(1).execute()

        return {
            "status": "connected",
            "message": "Supabase database connection successful"
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/upload")
async def upload_dataset(file: UploadFile = File(...)):
    filename = file.filename or "uploaded_file"
    extension = filename.lower().split(".")[-1]

    if extension not in ["csv", "xlsx"]:
        raise HTTPException(
            status_code=400,
            detail="Please upload a CSV or XLSX file"
        )

    try:
        contents = await file.read()

        if extension == "csv":
            df = pd.read_csv(io.BytesIO(contents))
        else:
            df = pd.read_excel(io.BytesIO(contents), header=3)

        df = df.dropna(how="all")

        if "Month" in df.columns:
            summary_labels = [
                "Summary",
                "Latest total active subscriptions",
                "Earliest total active subscriptions (Jan-23)",
                "Peak in series",
                "Trough in series"
            ]
            df = df[~df["Month"].astype(str).str.strip().isin(summary_labels)]
        records = json.loads(
            df.to_json(orient="records", date_format="iso")
        )

        supabase = get_supabase()

        result = supabase.table("datasets").insert({
            "name": filename,
            "file_type": extension,
            "columns": list(df.columns),
            "row_count": len(df),
            "data": records
        }).execute()

        return {
            "message": "Dataset uploaded successfully",
            "dataset": result.data[0]
        }

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/analyze/{dataset_id}")
def analyze_dataset(dataset_id: str):
    try:
        supabase = get_supabase()

        response = (
            supabase.table("datasets")
            .select("*")
            .eq("id", dataset_id)
            .limit(1)
            .execute()
        )

        if not response.data:
            raise HTTPException(
                status_code=404,
                detail="Dataset not found"
            )

        dataset = response.data[0]
        df = pd.DataFrame(dataset["data"])

        numeric_df = df.apply(pd.to_numeric, errors="coerce")
        numeric_df = numeric_df.dropna(axis=1, how="all")

        analysis = {
            "dataset_name": dataset["name"],
            "row_count": len(df),
            "columns": list(df.columns),
            "missing_values": df.isnull().sum().to_dict(),
            "numeric_summary": (
                json.loads(numeric_df.describe().round(2).to_json())
                if len(numeric_df.columns) > 0
                else {}
            )
        }

        supabase.table("analysis_reports").insert({
            "dataset_id": dataset_id,
            "question": "Basic dataset analysis",
            "result": analysis
        }).execute()

        return {
            "message": "Analysis completed successfully",
            "analysis": analysis
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

class ChatRequest(BaseModel):
    dataset_id: str
    message: str


@app.post("/chat")
def chat_with_dataset(request: ChatRequest):
    try:
        supabase = get_supabase()

        response = (
            supabase.table("datasets")
            .select("*")
            .eq("id", request.dataset_id)
            .limit(1)
            .execute()
        )

        if not response.data:
            raise HTTPException(status_code=404, detail="Dataset not found")

        dataset = response.data[0]

        client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])

        prompt = f"""
        You are Demekaa AI Data Analyst.
        Answer the user's question using only the dataset provided.
        If the answer is not available, say so clearly.
        Explain findings in simple language.

        Dataset:
        {json.dumps(dataset["data"])}

        User question:
        {request.message}
        """

        result = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt
        )

        return {
            "message": "Chat response generated successfully",
            "answer": result.text
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
