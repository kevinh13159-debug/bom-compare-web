// py-worker.mjs
import { loadPyodide } from "https://cdn.jsdelivr.net/pyodide/v0.29.0/full/pyodide.mjs";

const postLog = (message, level="info") => self.postMessage({ type: "log", message, level });

let pyReady;
async function ensurePyodide() {
  if (!pyReady) {
    postLog("正在載入 Pyodide…");
    const pyodide = await loadPyodide({ indexURL: "https://cdn.jsdelivr.net/pyodide/v0.29.0/full/" });
    postLog("正在載入 pandas…");
    await pyodide.loadPackage("pandas");           // 內建套件（WebAssembly 版本）由 Pyodide 提供 [1](https://pyodide.org/en/stable/usage/webworker.html)
    postLog("正在載入 micropip…");
    await pyodide.loadPackage("micropip");         // 先載入 micropip 才能安裝 PyPI 套件 [1](https://pyodide.org/en/stable/usage/webworker.html)
    postLog("正在安裝 openpyxl（供 .xlsx 讀寫）…");
    const micropip = pyodide.pyimport("micropip");
    await micropip.install("openpyxl");            // 由瀏覽器端從 PyPI 抓取純 Python wheel 安裝 [1](https://pyodide.org/en/stable/usage/webworker.html)
    postLog("Python 環境就緒。");
    pyReady = pyodide;
  }
  return pyReady;
}

self.onmessage = async (e) => {
  const msg = e.data || {};
  if (msg.type !== "analyze") return;

  try {
    const pyodide = await ensurePyodide();

    // 寫入上傳檔案到 Pyodide 虛擬檔案系統
    const u8 = new Uint8Array(msg.buffer);
    pyodide.FS.writeFile("/input.xlsx", u8, { encoding: "binary" });
    postLog("✅ 檔案已載入 Python 虛擬檔案系統。", "ok");
    postLog("開始分析（讀取 Go / Data、挑選 FAIL、彙整 A/B 差異）…");

    // —— Python 腳本：維持 N/A 不轉 NaN、輸出 BOM difference.xlsx ——
    const pyCode = `
import pandas as pd, re
from collections import defaultdict

WB_PATH    = "/input.xlsx"
GO_SHEET   = "Go"
DATA_SHEET = "Data"

COL_FAIL_TAG = "判斷料號數量是否相同"
COL_ALL_PART = "所有資料料號"
COL_A_PART   = "資料A料號"
COL_A_POS    = "資料A元件位置"
COL_B_PART   = "資料B料號"
COL_B_POS    = "資料B元件位置"

FAIL_VALUES = {"fail","FAIL","Fail","不相同","不同","FAIL "}

def split_positions(v):
    if v is None: return []
    s = str(v).strip()
    if not s: return []
    toks = re.split(r"[，,\\s]+", s)
    return [t for t in toks if t]

def read_excel_dual(path, sheet):
    try:
        # 保留字面 'N/A'（避免變 NaN）
        df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl",
                           dtype=str, keep_default_na=False)
        df.columns = [str(c).strip() for c in df.columns]
        return df
    except Exception as e:
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb[sheet]
        rows = list(ws.values)
        if not rows: raise e
        header = [str(h).strip() if h is not None else "" for h in rows[0]]
        data   = rows[1:]
        df = pd.DataFrame(data, columns=header)
        for c in df.columns: df[c] = df[c].astype(str)
        df.columns = [str(c).strip() for c in df.columns]
        return df

go   = read_excel_dual(WB_PATH, GO_SHEET)
data = read_excel_dual(WB_PATH, DATA_SHEET)

fail_col  = go[COL_FAIL_TAG].fillna("").str.strip().str.lower()
fail_mask = fail_col.isin({s.lower() for s in FAIL_VALUES})
fail_parts = set(go.loc[fail_mask, COL_ALL_PART].fillna("").str.strip())

posA = defaultdict(set)
posB = defaultdict(set)

if COL_A_PART in data.columns and COL_A_POS in data.columns:
    for _, r in data[[COL_A_PART, COL_A_POS]].iterrows():
        part = (r[COL_A_PART] or "").strip()
        if not part: continue
        for p in split_positions(r[COL_A_POS]): posA[part].add(p)

if COL_B_PART in data.columns and COL_B_POS in data.columns:
    for _, r in data[[COL_B_PART, COL_B_POS]].iterrows():
        part = (r[COL_B_PART] or "").strip()
        if not part: continue
        for p in split_positions(r[COL_B_POS]): posB[part].add(p)

rows = []
for part in sorted(fail_parts):
    if not part:  # 忽略真的空白料號
        continue
    a_only = sorted(posA.get(part, set()) - posB.get(part, set()))
    b_only = sorted(posB.get(part, set()) - posA.get(part, set()))
    rows.append({"料號": part,
                 "僅A有的元件位置": ", ".join(a_only),
                 "僅B有的元件位置": ", ".join(b_only)})

out_df   = pd.DataFrame(rows, columns=["料號","僅A有的元件位置","僅B有的元件位置"])
OUT_PATH = "/BOM difference.xlsx"
out_df.to_excel(OUT_PATH, index=False, engine="openpyxl")
OUT_PATH
    `;

    const outPath = await pyodide.runPythonAsync(pyCode);
    postLog("✅ 分析完成，準備回傳結果…", "ok");

    const outBytes = pyodide.FS.readFile(outPath, { encoding: "binary" }); // Uint8Array
    // 回傳時使用 Transferable（零拷貝）
    self.postMessage({ type: "done", bytes: outBytes.buffer }, [outBytes.buffer]);

  } catch (err) {
    self.postMessage({ type: "error", message: String(err), detail: err?.stack });
  }
};