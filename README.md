
# Police Data Viewer

## 📌 Overview
**Police Data Viewer** is a modern desktop GUI application built with **Python** and **TTKBootstrap** for managing and viewing police personnel data fetched from a remote API.  
It features a **dark-themed interface**, **advanced search filters**, and **multi-format export options** (CSV, TXT, HTML, DOCX, PDF with Sinhala font support).

---

## ✨ Features
- **Modern Dark Theme** using `ttkbootstrap`
- **Real-time API Data Fetching**
- **Advanced Search** with filter options (Name, ID, Reg No, Rank, Position, etc.)
- **Officer Detail View** (Double-click to view details in a popup)
- **Right-click Context Menu** for quick actions (Copy ID, Copy Reg No, etc.)
- **Data Export Options**:
  - CSV
  - TXT
  - HTML
  - DOCX (Word)
  - PDF (with Sinhala font support using Iskoola Pota)
- **Automatic Export Location** inside `Documents/Police_Database_Exports`
- **Responsive Layout** with scrolling and resizable window

---

## 🛠 Installation

### 1. **Clone or Download**
```bash
git clone https://github.com/your-repo/police-data-viewer.git
cd police-data-viewer
```

### 2. **Install Python Dependencies**
```bash
pip install -r requirements.txt
```

**Required packages:**
- `ttkbootstrap`
- `pandas`
- `requests`
- `python-docx` *(optional: for Word export)*
- `reportlab` *(optional: for PDF export with Sinhala font support)*

Example:
```bash
pip install ttkbootstrap pandas requests
pip install python-docx reportlab
```

---

## ▶ Usage
Run the application:
```bash
python police_data_viewer.py
```

The main window will load with officer data from the remote API.

---

## 📄 Exporting Data
1. **CSV Export** – Saves the entire filtered dataset.
2. **Detailed Officer Export** – Open an officer’s detail view and export as:
   - `.txt` – Simple text format
   - `.html` – Web viewable table
   - `.docx` – Microsoft Word (requires `python-docx`)
   - `.pdf` – PDF file (requires `reportlab` and Sinhala font)

Exports are saved in:
```
Documents/Police_Database_Exports
```

---

## ⚙ Configuration
- **API URL** is defined in `self.api_url` inside `ModernPoliceDataViewer`.
- **Sinhala Font Path** for PDF export is set to:
```
C:/Windows/Fonts/iskpota.ttf
```
You can change it if your system stores Sinhala fonts elsewhere.

---

## 🖼 Screenshots
*(Add screenshots of the main window, search, and export dialogs here)*

---

## 💻 Requirements
- Python 3.8+
- Windows/Linux/MacOS (Tested on Windows 10/11)
- Internet connection (for fetching data from API)

---

## 📜 License
This project is licensed under the MIT License.
