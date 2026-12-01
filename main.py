from fastapi import FastAPI

app = FastAPI(
    title="Demekaa AI Data Analyst",
    description="An AI-powered data analysis assistant",
    version="1.0.0"
)

@app.get("/")
def home():
    return {
        "message": "Demekaa AI Data Analyst is running!",
        "status": "success"
    }

@app.get("/health")
def health():
    return {"status": "healthy"}
