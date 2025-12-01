# Récap Generator (FastAPI)

🚀 **Production-ready FastAPI application** that transforms Excel `2024` sheets into formatted `Récap` summaries with automatic mapping, styling, and preview.

## ✨ Features

- ✅ **Automatic grouping** by `LIB_DETAIL` with counts and percentages
- ✅ **Smart mapping** with built-in default rules for common categories
- ✅ **Excel formatting** (borders, colors, alignment, column widths)
- ✅ **Live preview** in browser before download
- ✅ **Drag & drop** file upload
- ✅ **Docker support** for easy deployment
- ✅ **Fully tested** with pytest

---

## 🚀 Quick Start (Local)

### Windows (PowerShell)

```powershell
# Clone the repository
git clone <your-repo-url>
cd bna_app

# Create virtual environment and install dependencies
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt

# Run the server
uvicorn app.main:app --reload --port 8000 --host 127.0.0.1

# Open http://127.0.0.1:8000 in your browser
```

### Linux/Mac

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
uvicorn app.main:app --reload --port 8000 --host 127.0.0.1
```

---

## 🐳 Docker Deployment (Recommended for Production)

```powershell
# Build the Docker image
docker build -t recap-generator:latest .

# Run the container
docker run -d -p 8000:8000 --name recap-app recap-generator:latest

# Access at http://localhost:8000
```

**Stop/Remove:**
```powershell
docker stop recap-app
docker rm recap-app
```

---

## 📖 Usage

1. **Open** http://127.0.0.1:8000 in your browser
2. **Upload** your Excel file containing the `2024` sheet
3. **Click** "Generate Récap"
4. **Preview** the results in the browser
5. **Download** the generated `generated_recap.xlsx` file

### Input Requirements

- Excel file (`.xlsx`, `.xls`, `.xlsm`)
- Must contain a sheet named `2024` with a `LIB_DETAIL` column
- Optional: Include a `Récap` sheet for custom mapping (overrides defaults)

### Output

- Formatted Excel file with:
  - Grouped and counted `LIB_DETAIL` values
  - Percentages calculated
  - Action columns filled (Upload Justificatif, Paiement en ligne, Action SI, Détail Action)
  - Professional styling (borders, colors, alignment)
  - Total row at the bottom

---

## 📁 Project Structure

```
bna_app/
├── app/
│   ├── main.py              # FastAPI endpoints
│   ├── transform.py         # Core transformation logic
│   └── frontend/
│       ├── index.html       # Upload UI
│       └── script.js        # Frontend logic
├── tests/
│   └── test_transform.py    # Unit tests
├── Dockerfile               # Docker configuration
├── requirements.txt         # Python dependencies
└── README.md               # This file
```

---

## 🧪 Running Tests

```powershell
# Install test dependencies
pip install pytest

# Run tests
pytest -v

# Run with coverage
pip install pytest-cov
pytest --cov=app tests/
```

---

## 🔧 Configuration

### Default Mapping

The app includes built-in mapping for common `LIB_DETAIL` categories. To customize:

1. Edit `app/transform.py` → `get_default_mapping()` function
2. Or include a `Récap` sheet in your uploaded Excel file

### Port Configuration

Change the port in the startup command:
```powershell
uvicorn app.main:app --port 9000
```

---

## 📊 API Endpoints

### `GET /`
Serves the web UI

### `POST /generate-recap`
Generates the recap file

**Parameters:**
- `file`: Excel file (multipart/form-data)
- `as_json`: Optional query param (returns JSON with base64 file + preview data)

**Response:**
- Excel file download or JSON with preview data

---

## 🚢 Deployment to Production

### Option 1: Docker (Recommended)

```bash
docker build -t recap-generator:latest .
docker run -d -p 80:8000 --restart unless-stopped recap-generator:latest
```

### Option 2: Cloud Platform

**AWS/Azure/GCP:**
- Deploy using Docker container
- Or use platform-specific Python app services

**Heroku:**
```bash
heroku create your-app-name
git push heroku main
```

---

## 🐛 Troubleshooting

**Issue: "Could not find sheet 2024"**
- Ensure your Excel file has a sheet named `2024` (case-insensitive)

**Issue: Empty action columns**
- Check that `LIB_DETAIL` values match the default mapping
- Or include a `Récap` sheet with your custom mapping

**Issue: Port already in use**
- Change the port: `uvicorn app.main:app --port 8001`

---

## 📝 License

Internal use only - BNA Project

---

## 👤 Contact

For questions or issues, contact the development team.
