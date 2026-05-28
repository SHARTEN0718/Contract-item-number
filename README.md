# 合約品號對照表自動化分析工具 (Contract Item Number)

這是一個基於 Python 開發的合約與報價單 PDF 自動化解析工具。它能自動分析凌群、精誠、新世紀等合作廠商報價單/合約 PDF 中的品名、品號以及成本，並將結果自動彙整至 Excel 對照表中，極大地提昇了財務與採購對帳的效率。

## 🌟 功能特點

- **自動解析 PDF**：智慧讀取不同格式的 PDF 報價單。
  - **凌群**：解析 Description 欄位中的品名與品號，並自動換算成本（單價 × 1.05）。
  - **精誠**：對照產品名稱與年單價。
  - **新世紀**：比對 Part Number 品號與 Product Description 品名，智慧換算年單價。
- **Excel 自動彙整**：將多個廠商的分析數據整合到同一個對照表 Excel，保留格式並自動合併儲存格。
- **GUI 圖形化操作介面**：提供簡單易用的圖形化視窗介面，無需使用終端機指令即可輕鬆操作。
- **資料衝突警示**：若同一品號在不同 PDF 中出現不同價格，會自動在日誌中輸出警示，方便核對。

---

## 📁 目錄結構

```
合約品號對照表/
├── 01-報價客戶/                   # [需自行建立] 放置各廠商 PDF 的目錄
│   ├── 凌群/
│   ├── 精誠/
│   └── 新世紀/
├── scripts/                      # Python 核心程式碼
│   ├── contract_mapping_gui.py   # GUI 介面程式碼
│   └── update_contract_mapping.py# PDF 解析與 Excel 寫入核心邏輯
├── 合約品號對照表_template.xlsx     # 乾淨的 Excel 對照表範本
├── start_contract_mapping_gui.bat# Windows 一鍵啟動批次檔
└── README.md                     # 本說明文件
```

---

## 🚀 快速上手

### 1. 準備工作

1. 安裝 Python 3.10+。
2. 安裝必要的 Python 套件：
   ```bash
   pip install openpyxl pypdf
   ```
3. 複製 `合約品號對照表_template.xlsx` 並重新命名為 `合約品號對照表.xlsx` 放置於根目錄。
4. 建立 `01-報價客戶` 資料夾，並依廠商名稱建立 `凌群`、`精誠`、`新世紀` 子資料夾，將對應的 PDF 報價單放入。

### 2. 執行工具

#### 方法 A：使用圖形介面 (GUI)
雙擊執行專案根目錄下的 `start_contract_mapping_gui.bat`；或是在終端機執行：
```bash
python scripts/contract_mapping_gui.py
```

#### 方法 B：使用命令列 (CLI)
直接執行核心腳本進行分析與寫入：
```bash
python scripts/update_contract_mapping.py
```
- 可以加上 `--dry-run` 參數進行預覽，只在終端機輸出結果而不寫入 Excel。
  ```bash
  python scripts/update_contract_mapping.py --dry-run
  ```

---

## ⚠️ 安全與隱私聲明

為了防範商業機密外洩，**本專案的 `.gitignore` 已設定排除 `01-報價客戶/` 與含有真實數據的 `合約品號對照表.xlsx`**。

請在提交程式碼至公開的 GitHub 倉庫時，確保**不要**手動強行上傳真實客戶的 PDF 與含有商業價格的 Excel 對照表。專案中已隨附 `合約品號對照表_template.xlsx` 供部署與參考使用。
