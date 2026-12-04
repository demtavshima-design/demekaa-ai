import os
import io
import json
import pandas as pd
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from google import genai
from pydantic import BaseModel
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse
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
        file.file.seek(0)

        if extension == "csv":
            df = pd.read_csv(file.file)
        else:
            df = pd.read_excel(
                file.file,
                header=3,
                engine="openpyxl"
            )

        df = df.dropna(how="all")

        if "Month" in df.columns:
            summary_labels = [
                "Summary",
                "Latest total active subscriptions",
                "Earliest total active subscriptions (Jan-23)",
                "Peak in series",
                "Trough in series"
            ]

            df = df[
                ~df["Month"].astype(str).str.strip().isin(summary_labels)
            ]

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

    except HTTPException:
        raise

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
    history: list[dict] = []

class ChartRequest(BaseModel):
    dataset_id: str
    message: str

class CleaningRequest(BaseModel):
    dataset_id: str
    remove_duplicates: bool = True
    missing_strategy: str = "none"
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
        Previous conversation:
{json.dumps(request.history)}


        Answer the user's question using only the dataset provided.
        If the answer is not available, say so clearly.
        Explain findings in simple language.
        

        IMPORTANT CHART INSTRUCTIONS:
        If the user requests a chart, graph, plot, or visualisation, do not say you are unable to generate charts.
        Chart rendering is handled separately by the application's chart feature.
        Briefly acknowledge the requested chart and explain what it will show.
        Do not claim that the chart has been generated unless the application confirms it.
        For yearly analysis using monthly data, explain that the monthly records can be grouped by year.
        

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

@app.post("/chart")
def generate_chart(request: ChartRequest):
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
        df = pd.DataFrame(dataset["data"])

        client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])

        prompt = f"""
        You are an expert data analyst.

        User request: {request.message}

        Dataset columns: {list(df.columns)}

        Follow the user's explicitly requested chart type.
        - If the user requests a pie chart, return "pie".
        - If the user requests a bar chart, return "bar".
        - If the user requests a line chart, return "line".
        - If no chart type is specified, choose the most suitable type.

        Use a date or month column for x_column when analysing trends over time.
        Use a numeric column for y_column.
        For pie charts, use meaningful categories. If the user requests a distribution by year and the dataset has monthly dates, use the month column as x_column so the data can be grouped by year.

        Return ONLY valid JSON in this format:
        {{
            "chart_type": "pie",
            "x_column": "Month",
            "y_column": "Total Active Subscriptions",
            "title": "Total Active Subscriptions by Year"
        }}
        """

        result = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=prompt
        )

        chart_config = json.loads(result.text.strip().replace("```json", "").replace("```", ""))
        
        
        user_message = request.message.lower()
        

        if "pie" in user_message:
            chart_config["chart_type"] = "pie"
        elif "bar" in user_message:
            chart_config["chart_type"] = "bar"
        elif "line" in user_message:
            chart_config["chart_type"] = "line"
            
        x_column = chart_config["x_column"]
        y_column = chart_config["y_column"]
        
        if "by year" in request.message.lower() and "Month" in df.columns:
            x_column = "Month"
            
        if "total active subscriptions" in request.message.lower() and "Total Active Subscriptions" in df.columns:
            y_column = "Total Active Subscriptions"
            
        if x_column not in df.columns or y_column not in df.columns:
            raise HTTPException(status_code=400, detail="Chart columns not found")

        if chart_config["chart_type"] == "pie":
            if "month" in x_column.lower() or "date" in x_column.lower() or x_column.lower() == "month":
                dates = pd.to_datetime(df[x_column], format="%b-%y", errors="coerce")
                                

                chart_df = pd.DataFrame({
                    "Year": dates.dt.year,
                    "Value": pd.to_numeric(df[y_column], errors="coerce")
                }).dropna()

                chart_df = chart_df.groupby("Year")["Value"].sum().reset_index()

                labels = chart_df["Year"].astype(int).astype(str).tolist()
                values = chart_df["Value"].tolist()

            else:
                chart_df = pd.DataFrame({
                    "Category": df[x_column],
                    "Value": pd.to_numeric(df[y_column], errors="coerce")
                }).dropna()

                chart_df = chart_df.groupby("Category")["Value"].sum().reset_index()

                labels = chart_df["Category"].astype(str).tolist()
                values = chart_df["Value"].tolist()

        else:
            labels = df[x_column].fillna("").astype(str).tolist()
            values = pd.to_numeric(df[y_column], errors="coerce").astype(object).where(
                pd.notna(pd.to_numeric(df[y_column], errors="coerce")), None
            ).tolist()

        return {
            "chart_type": chart_config["chart_type"],
            "title": chart_config["title"],
            "labels": labels,
            "values": values
        }
            

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/cleaning-report/{dataset_id}")
def cleaning_report(dataset_id: str):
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

        missing_values = {
            column: int(df[column].isna().sum())
            for column in df.columns
        }

        blank_cells = {
            column: int(
                df[column].astype("string").str.strip().eq("").sum()
            )
            for column in df.columns
        }

        duplicate_rows = int(df.duplicated().sum())

        mixed_type_columns = {}

        for column in df.columns:
            types = (
                df[column]
                .dropna()
                .map(lambda value: type(value).__name__)
                .unique()
                .tolist()
            )

            if len(types) > 1:
                mixed_type_columns[column] = types

        date_issues = {}

        for column in df.columns:
            if "date" in column.lower() or "month" in column.lower():
                values = df[column].dropna().astype(str).str.strip()
                values = values[values != ""]

                if len(values) > 0:
                    parsed = pd.to_datetime(
                        values,
                        errors="coerce",
                        format="mixed"
                    )

                    invalid_count = int(parsed.isna().sum())

                    if invalid_count > 0:
                        date_issues[column] = invalid_count

        return {
            "message": "Dataset inspection completed",
            "dataset_name": dataset["name"],
            "row_count": len(df),
            "column_count": len(df.columns),
            "missing_values": missing_values,
            "blank_cells": blank_cells,
            "duplicate_rows": duplicate_rows,
            "mixed_type_columns": mixed_type_columns,
            "date_issues": date_issues
        }

    except HTTPException:
        raise

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
@app.post("/clean-dataset")
def clean_dataset(request: CleaningRequest):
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
            raise HTTPException(
                status_code=404,
                detail="Dataset not found"
            )

        dataset = response.data[0]
        df = pd.DataFrame(dataset["data"])

        original_rows = len(df)

        # Treat blank cells as missing values
        df = df.replace(r"^\s*$", pd.NA, regex=True)

        missing_before = int(df.isna().sum().sum())
        duplicates_found = int(df.duplicated().sum())

        # Remove duplicate rows
        if request.remove_duplicates:
            df = df.drop_duplicates()

        duplicates_removed = (
            duplicates_found if request.remove_duplicates else 0
        )

        # Handle missing values
        strategy = request.missing_strategy.lower()

        if strategy == "drop":
            df = df.dropna()

        elif strategy in ["mean", "median", "mode"]:
            for column in df.columns:
                if strategy == "mean" and pd.api.types.is_numeric_dtype(df[column]):
                    fill_value = df[column].mean()

                elif strategy == "median" and pd.api.types.is_numeric_dtype(df[column]):
                    fill_value = df[column].median()

                else:
                    modes = df[column].mode()
                    fill_value = modes.iloc[0] if not modes.empty else None

                if fill_value is not None and pd.notna(fill_value):
                    df[column] = df[column].fillna(fill_value)

        elif strategy != "none":
            raise HTTPException(
                status_code=400,
                detail="Choose none, drop, mean, median or mode"
            )

        # Prepare cleaned data
        cleaned_records = json.loads(
            df.to_json(orient="records", date_format="iso")
        )

        cleaned_name = "Cleaned_" + dataset["name"]

        # Save cleaned dataset separately
        saved = supabase.table("datasets").insert({
            "name": cleaned_name,
            "file_type": dataset["file_type"],
            "columns": list(df.columns),
            "row_count": len(df),
            "data": cleaned_records
        }).execute()

        if not saved.data:
            raise HTTPException(
                status_code=500,
                detail="Could not save cleaned dataset"
            )

        return {
            "message": "Dataset cleaned and saved successfully",
            "original_dataset_id": request.dataset_id,
            "cleaned_dataset_id": saved.data[0]["id"],
            "original_rows": original_rows,
            "cleaned_rows": len(df),
            "duplicates_found": duplicates_found,
            "duplicates_removed": duplicates_removed,
            "missing_cells_before": missing_before,
            "missing_cells_after": int(df.isna().sum().sum()),
            "cleaned_dataset_name": cleaned_name
        }

    except HTTPException:
        raise

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/download-cleaned/{dataset_id}")
def download_cleaned_dataset(dataset_id: str, file_format: str = "csv"):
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
            raise HTTPException(status_code=404, detail="Dataset not found")

        dataset = response.data[0]
        df = pd.DataFrame(dataset["data"])

        if file_format == "csv":
            content = df.to_csv(index=False)
            media_type = "text/csv"
            filename = dataset["name"].rsplit(".", 1)[0] + ".csv"

        elif file_format == "xlsx":
            output = io.BytesIO()

            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="Cleaned Data")

                if not df.empty:
                    data_sheet = writer.sheets["Cleaned Data"]
                    chart_sheet = writer.book.create_sheet("Visualisations")

                    numeric_columns = df.select_dtypes(include="number").columns.tolist()

                    if numeric_columns:
                        numeric_column = numeric_columns[0]
                        numeric_index = df.columns.get_loc(numeric_column) + 1

                        data = Reference(
                            data_sheet,
                            min_col=numeric_index,
                            min_row=1,
                            max_row=len(df) + 1
                        )

                        categories = Reference(
                            data_sheet,
                            min_col=1,
                            min_row=2,
                            max_row=len(df) + 1
                        )

                        bar_chart = BarChart()
                        bar_chart.title = f"{numeric_column} - Bar Chart"
                        bar_chart.add_data(data, titles_from_data=True)
                        bar_chart.set_categories(categories)
                        chart_sheet.add_chart(bar_chart, "A1")

                        line_chart = LineChart()
                        line_chart.title = f"{numeric_column} - Trend"
                        line_chart.add_data(data, titles_from_data=True)
                        line_chart.set_categories(categories)
                        chart_sheet.add_chart(line_chart, "J1")

                        pie_chart = PieChart()
                        pie_chart.title = f"{numeric_column} - Pie Chart"
                        pie_chart.add_data(data, titles_from_data=True)
                        pie_chart.set_categories(categories)
                        chart_sheet.add_chart(pie_chart, "A20")

            content = output.getvalue()
            media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            filename = dataset["name"].rsplit(".", 1)[0] + ".xlsx"

        else:
            raise HTTPException(
                status_code=400,
                detail="Choose csv or xlsx"
            )

        from fastapi.responses import Response

        return Response(
            content=content,
            media_type=media_type,
            headers={
                "Content-Disposition": f'attachment; filename="{filename}"'
            }
        )

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/app", response_class=HTMLResponse)
def chat_page():
    return """
    <!DOCTYPE html>
    <html>
    <head>
        <title>Demekaa AI Data Analyst</title>
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <style>
            body {
                font-family: Arial, sans-serif;
                background: #f4f6f8;
                margin: 0;
                padding: 20px;
            }
            .container {
                max-width: 650px;
                margin: 30px auto;
                background: white;
                padding: 20px;
                border-radius: 12px;
            }
            h2 { color: #183b56; }
            input, button {
                width: 100%;
                box-sizing: border-box;
                padding: 13px;
                margin: 8px 0;
                border-radius: 7px;
                font-size: 15px;
            }
            input { border: 1px solid #ccc; }
            button {
                background: #183b56;
                color: white;
                border: none;
                cursor: pointer;
            }
            #chat {
                min-height: 220px;
                padding: 12px;
                background: #f4f6f8;
                border-radius: 8px;
                white-space: pre-wrap;
                overflow-wrap: anywhere;
            }
            .user { color: #183b56; margin: 12px 0; }
            .ai { color: #187044; margin: 12px 0; }
        </style>
    </head>
    <body>
        <div class="container">
            <h2>Demekaa AI Data Analyst</h2>
            <p>Ask questions about your uploaded dataset.</p>

            <label>Upload your dataset</label>
<input type="file" id="file" accept=".csv,.xlsx">
<input type="hidden" id="dataset">
<button onclick="uploadFile()">Upload Dataset</button>
<hr>
<h3>Dataset Cleaning</h3>

<button onclick="inspectDataset()">Inspect Dataset</button>

<div id="cleaning-report"></div>

<label>How should missing values be handled?</label>
<select id="missing-strategy">
    <option value="none">Leave them unchanged</option>
    <option value="drop">Remove rows with missing values</option>
    <option value="mean">Fill with mean</option>
    <option value="median">Fill with median</option>
    <option value="mode">Fill with mode</option>
</select>

<button onclick="cleanDataset()">Clean Dataset</button>

<div id="cleaning-result"></div>
<hr>
            <div id="chat">Your AI assistant is ready. Ask a question.</div>
<div id="chart-container" style="position: relative; width: 100%; max-width: 600px; height: 350px; margin: 20px auto;">
    <canvas id="chart"></canvas>
</div>
            <textarea id="message" placeholder="Ask a question about your data..." rows="3"></textarea>
            <button onclick="sendMessage()">Send Message</button>
        </div>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
        <script>
        let history = [];
        let chartInstance = null;
         async function uploadFile() {
    const fileInput = document.getElementById("file");
    const datasetInput = document.getElementById("dataset");

    if (!fileInput.files.length) {
        alert("Please select an Excel or CSV file.");
        return;
    }

    const formData = new FormData();
    formData.append("file", fileInput.files[0]);

    try {
        const response = await fetch("/upload", {
            method: "POST",
            body: formData
        });

        const responseText = await response.text();
let result;

try {
    result = JSON.parse(responseText);
} catch {
    throw new Error(
        `Server returned an invalid response. HTTP status: ${response.status}. Details: ${responseText.slice(0, 200)}`
    );
}

        if (!response.ok) {
            throw new Error(result.detail || "Upload failed");
        }

        datasetInput.value = result.dataset.id;
        history = [];
document.getElementById("chat").textContent = "New dataset uploaded. Ask your first question.";
        alert("Dataset uploaded successfully. You can now ask questions.");
    } catch (error) {
        alert("Upload error: " + error.message);
    }
}   
            
      async function sendMessage() {
                const dataset_id = document.getElementById("dataset").value.trim();
                const message = document.getElementById("message").value.trim();
                const chat = document.getElementById("chat");

                if (!dataset_id || !message) {
    alert("Please upload a dataset and enter your question.");
    return;
}
                

                chat.innerHTML += "\\n\\nYou: ";
                const userText = document.createElement("span");
                userText.textContent = message;
                chat.appendChild(userText);

                document.getElementById("message").value = "";
                chat.innerHTML += "\\n\\nAI: Thinking...";

                try {
                    const response = await fetch("/chat", {
                        method: "POST",
                        headers: {"Content-Type": "application/json"},
                        body: JSON.stringify({
                            dataset_id: dataset_id,
                            message: message,
                            history: history
                        })
                    });

                    const responseText = await response.text();
let result;

try {
    result = JSON.parse(responseText);
} catch {
    throw new Error(
        `Server returned an invalid response. HTTP status: ${response.status}. Details: ${responseText.slice(0, 200)}`
    );
}

                    if (!response.ok) {
                        throw new Error(result.detail || "Request failed");
                    }

                    
                    history.push({ role: "user", content: message });
history.push({ role: "assistant", content: result.answer });
                    chat.textContent = chat.textContent.replace("AI: Thinking...", "AI: " + result.answer);
                    if (/\\b(chart|plot|graph|visuali[sz]e)\\b/i.test(message)) {
    try {
        const chartResponse = await fetch("/chart", {
            method: "POST",
            headers: {"Content-Type": "application/json"},
            body: JSON.stringify({
                dataset_id: dataset_id,
                message: message
            })
        });

        const chartData = await chartResponse.json();

        if (!chartResponse.ok) {
            throw new Error(chartData.detail || "Chart generation failed");
        }
document.getElementById("chart").parentElement.style.display = "block";
document.getElementById("chart").parentElement.style.width = "100%";
        const ctx = document.getElementById("chart").getContext("2d");

        if (chartInstance) {
            chartInstance.destroy();
        }

        chartInstance = new Chart(ctx, {
            type: chartData.chart_type,
            data: {
                labels: chartData.labels,
                datasets: [{
                    label: chartData.title,
                    data: chartData.values
                }]
            },
            options: {
    responsive: true,
    maintainAspectRatio: false,
    aspectRatio: chartData.chart_type === "pie" ? 1 : 2,
    plugins: {
        title: {
            display: true,
            text: chartData.title
        },
        legend: {
            display: true,
            position: "bottom"
        }
    }
}
        });

    } catch (chartError) {
        chat.textContent += "\\n\\nChart error: " + chartError.message;
    }
}
                } catch (error) {
                    chat.textContent = chat.textContent.replace("AI: Thinking...", "AI error: " + error.message);
                }
            }
async function inspectDataset() {
    const datasetId = document.getElementById("dataset").value;
    const reportDiv = document.getElementById("cleaning-report");

    if (!datasetId) {
        alert("Please upload a dataset first.");
        return;
    }

    reportDiv.innerHTML = "Inspecting dataset...";

    try {
        const response = await fetch(`/cleaning-report/${datasetId}`);
        const report = await response.json();

        if (!response.ok) {
            throw new Error(report.detail || "Inspection failed");
        }

        reportDiv.innerHTML = `
            <h4>Dataset Inspection Report</h4>
            <p>Rows: ${report.row_count}</p>
            <p>Columns: ${report.column_count}</p>
            <p>Missing values: ${JSON.stringify(report.missing_values)}</p>
            <p>Blank cells: ${JSON.stringify(report.blank_cells)}</p>
            <p>Duplicate rows: ${report.duplicate_rows}</p>
            <p>Mixed-type columns: ${JSON.stringify(report.mixed_type_columns)}</p>
            <p>Date issues: ${JSON.stringify(report.date_issues)}</p>
        `;

    } catch (error) {
        reportDiv.innerHTML = "Inspection error: " + error.message;
    }
}

async function cleanDataset() {
    const datasetId = document.getElementById("dataset").value;
    const strategy = document.getElementById("missing-strategy").value;
    const resultDiv = document.getElementById("cleaning-result");

    if (!datasetId) {
        alert("Please upload a dataset first.");
        return;
    }

    resultDiv.innerHTML = "Cleaning dataset...";

    try {
        const response = await fetch("/clean-dataset", {
            method: "POST",
            headers: {
                "Content-Type": "application/json"
            },
            body: JSON.stringify({
                dataset_id: datasetId,
                remove_duplicates: true,
                missing_strategy: strategy
            })
        });

        const result = await response.json();

        if (!response.ok) {
            throw new Error(result.detail || "Cleaning failed");
        }

        resultDiv.innerHTML = `
            <h4>Cleaning Completed</h4>
            <p>Original rows: ${result.original_rows}</p>
            <p>Cleaned rows: ${result.cleaned_rows}</p>
            <p>Duplicates found: ${result.duplicates_found}</p>
            <p>Duplicates removed: ${result.duplicates_removed}</p>
            <p>Missing cells before: ${result.missing_cells_before}</p>
            <p>Missing cells after: ${result.missing_cells_after}</p>
            <button onclick="window.location.href='/download-cleaned/${result.cleaned_dataset_id}?file_format=csv'">Download CSV</button>
<button onclick="window.location.href='/download-cleaned/${result.cleaned_dataset_id}?file_format=xlsx'">Download Excel</button>
        `;

    } catch (error) {
        resultDiv.innerHTML = "Cleaning error: " + error.message;
    }
}

                        document.getElementById("message").addEventListener("keydown", function(event) {
                if (event.key === "Enter" && !event.shiftKey) {
                    event.preventDefault();
                    sendMessage();
                }
            });
        </script>
    </body>
    </html>
    """
