# AI Excel 自動化產表系統設計（中文）

## 1. 目標
建立一個可把「自然語言想法／需求」轉成 Excel 成品的程式，並具備：
- 自動建立工作表、欄位、格式、公式。
- 自動驗證公式與資料一致性。
- 自動執行除錯檢查並回報可修復建議。

## 2. 使用者輸入範例
使用者可輸入：
- 「我要一份每月營收報表，含各產品營收、小計、年增率與圖表。」
- 「資料在 sales.csv，請做 KPI 儀表板，顯示本月與去年同期比較。」

## 3. 系統架構

### 3.1 元件
1. **需求解析器（NL Parser）**
   - 把自然語言轉成結構化規格（JSON Spec）。
2. **規格驗證器（Spec Validator）**
   - 檢查欄位命名、公式參照、資料來源是否完整。
3. **Excel 產生器（Workbook Builder）**
   - 依規格生成 xlsx（openpyxl / xlsxwriter）。
4. **公式驗證器（Formula Checker）**
   - 做靜態檢查（語法、引用範圍、循環依賴）。
5. **資料測試器（Data Test Runner）**
   - 以測試資料執行斷言，確認計算結果正確。
6. **自動修復器（Auto Fixer）**
   - 針對常見錯誤提出或直接套用修正。
7. **報告器（QA Reporter）**
   - 產出檢查結果、風險、修正紀錄。

### 3.2 流程
1. 使用者輸入需求。
2. 解析為 JSON Spec。
3. 先做 Spec 驗證，失敗則要求補充。
4. 產生 Excel。
5. 進行公式與資料測試。
6. 若失敗，啟動 Auto Fixer。
7. 重新驗證，成功後輸出檔案與 QA 報告。

## 4. JSON Spec 建議

```json
{
  "workbook_name": "monthly_revenue_report",
  "sheets": [
    {
      "name": "Data",
      "columns": ["date", "product", "revenue", "cost"],
      "source": "sales.csv"
    },
    {
      "name": "Summary",
      "tables": [
        {
          "name": "kpi",
          "start_cell": "A1",
          "metrics": [
            {"label": "Total Revenue", "formula": "=SUM(Data!C:C)"},
            {"label": "Total Cost", "formula": "=SUM(Data!D:D)"},
            {"label": "Gross Margin", "formula": "=B1-B2"}
          ]
        }
      ],
      "charts": [
        {
          "type": "line",
          "title": "Revenue Trend",
          "x_range": "Data!A2:A9999",
          "y_range": "Data!C2:C9999"
        }
      ]
    }
  ],
  "validation_rules": {
    "non_negative": ["Data!C:C", "Data!D:D"],
    "required_columns": ["date", "product", "revenue", "cost"]
  }
}
```

## 5. Bug 與公式錯誤檢查策略

### 5.1 靜態檢查
- 公式語法是否合法。
- 是否引用不存在的 sheet / cell / named range。
- 是否有循環參照風險。
- 固定範圍（例如 A1:A100）是否應改為動態範圍。

### 5.2 動態檢查
- 注入測試資料（含邊界值：0、負值、空值、極大值）。
- 驗證 KPI 結果是否符合預期。
- 抽樣比對 Python 計算結果與 Excel 公式結果。

### 5.3 品質門檻（Quality Gates）
- Gate 1：Spec 驗證 100% 通過。
- Gate 2：公式檢查 0 錯誤（可允許低風險 warning）。
- Gate 3：測試案例通過率 >= 95%。
- Gate 4：輸出檔可正常開啟、圖表渲染成功。

## 6. 技術選型建議

### 後端
- Python 3.11+
- FastAPI（API 服務）
- Pydantic（Spec schema 驗證）
- openpyxl（讀寫與樣式）
- xlsxwriter（進階圖表）
- pandas（資料整理）

### AI / LLM
- 將自然語言轉成 JSON Spec。
- 採「先生成、再用 schema 驗證、再回饋修正」迴圈。

### 測試
- pytest
- hypothesis（屬性測試，檢查公式在多種資料分佈下的穩定性）

## 7. API 草案

### POST /generate
輸入：需求文字 + 選填資料檔
輸出：Spec + 預覽 + 任務 ID

### POST /build/{task_id}
輸入：確認後的 Spec
輸出：xlsx 檔案路徑

### POST /qa/{task_id}
輸入：產出的 xlsx
輸出：
- `passed: bool`
- `errors: []`
- `warnings: []`
- `auto_fixes: []`

## 8. 最小可行版本（MVP）
1. 支援單一資料表 + 單一 Summary 工作表。
2. 支援 10 種常見公式（SUM/AVERAGE/IF/VLOOKUP/XLOOKUP 等）。
3. 支援 3 種圖表（line/bar/pie）。
4. 完成基本 QA：
   - 公式語法檢查
   - 參照檢查
   - 3 組測試資料驗算

## 9. 實作里程碑
- M1（1~2 週）：需求解析 + Spec schema + 基本 Excel 產生。
- M2（2~3 週）：公式檢查器 + 測試資料驗算。
- M3（1~2 週）：Auto Fixer + QA 報告。
- M4（1 週）：部署與使用者回饋優化。

## 10. 風險與對策
- **風險：** 使用者描述模糊導致規格錯誤。
  - **對策：** 問答澄清步驟 + Spec 預覽確認。
- **風險：** 複雜跨表公式難以一次生成正確。
  - **對策：** 先生成簡版，逐步展開（progressive enhancement）。
- **風險：** Excel 與 Python 計算邏輯差異。
  - **對策：** 建立對照測試與容差設定。

## 11. 開發建議
- 優先將「需求 -> JSON Spec」標準化，避免直接由自然語言生成 Excel。
- 每次生成 Excel 都保留：
  1) 輸入需求
  2) 最終 Spec
  3) QA 報告
  4) 修正紀錄
  以便追蹤與除錯。

---

如果要直接進入開發，可先做一個 CLI 版本：
`python app.py --prompt "建立每月銷售報表" --data sales.csv --out report.xlsx`，
待流程穩定後再包成 Web 服務。


## 12. 如何使用這份文件（實際操作）

建議把這份文件當成「需求到交付」的操作手冊，按以下步驟執行：

1. **先填需求草稿**
   - 先用第 2 節的輸入範例整理你的需求描述（資料來源、要看哪些 KPI、是否要圖表）。
2. **把需求轉成 Spec**
   - 依第 4 節 JSON Spec 模板建立第一版規格，不要直接寫 Excel 細節程式。
3. **先過規格驗證**
   - 用第 3 節流程中的 Spec Validator 檢查欄位、資料來源、公式參照是否完整。
4. **產生第一版 Excel**
   - 用第 3 節 Workbook Builder 依 Spec 產出 xlsx。
5. **執行 QA 檢查**
   - 依第 5 節做公式靜態檢查、測試資料動態檢查，並套用 Quality Gates。
6. **錯誤就修復再重跑**
   - 若有錯誤，走 Auto Fixer，再重跑 QA，直到通過。
7. **對外發布前確認 MVP 範圍**
   - 先對齊第 8 節 MVP，避免一開始做太大。
8. **按里程碑推進**
   - 依第 9 節 M1~M4 排程開發與驗收。

### 建議的最小落地方式
- 先做 CLI：`python app.py --prompt "建立每月銷售報表" --data sales.csv --out report.xlsx`
- 穩定後再包成 API（參考第 7 節）。

### 你可以這樣和工程師協作
- 你提供：需求文字 + 範例資料（CSV/Excel）。
- 工程師產出：
  1) JSON Spec
  2) Excel 成品
  3) QA 報告（錯誤、警告、自動修復）
- 你只要驗收：報表欄位、公式結果、圖表是否符合決策需求。
