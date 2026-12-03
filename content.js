// 章節定義與共用工具（網站與 PPT 匯出共用）
export const SECS = [
  ['s01', '執行摘要', 'Executive Summary', '建議最後完成。用一頁說清楚：要解決什麼問題、產品是什麼、目標客群、怎麼賺錢、三年營收目標、團隊亮點。'],
  ['s02', '市場痛點與機會', 'Pain Points & Opportunity', '列出 2–3 個具體痛點（誰、在什麼情境、遇到什麼困難），再說明元宇宙／XR 技術為何能解決、為什麼是現在。'],
  ['s03', '市場規模', 'Market Size', '以 TAM／SAM／SOM 三層估算：總市場、可服務市場、可取得市場。每個數字都要註明資料來源與年份。'],
  ['s04', '台灣市場潛在客群數統計', 'Target Customers in Taiwan', '引用政府或研究機構統計（如內政部、主計總處、交通部觀光署、資策會 MIC），寫出計算式：母體 × 比例 = 潛在客群數。'],
  ['s05', '營收目標', 'Revenue Targets', '列出第 1–3 年目標：用戶數、付費轉換率、客單價、年營收，並說明成長假設。'],
  ['s06', '商業模式', 'Business Model', '價值主張、目標客群、通路、顧客關係、關鍵夥伴與資源、成本結構（可貼商業模式圖九宮格）。'],
  ['s07', '產品與技術開發', 'Product & Technology', '核心功能、使用流程、技術架構（裝置、Unity／Unreal 等引擎、平台），以及 MVP 與後續版本規劃。'],
  ['s08', '軟硬體設備', 'Hardware & Software', '列出品項、規格、數量、單價、小計；區分開發用與營運用，最後加總。'],
  ['s09', '行銷通路方案', 'Marketing & Channels', '線上／線下通路、合作夥伴、推廣活動與預算、上市前三個月的行銷時程。'],
  ['s10', '收費模式', 'Pricing Model', '定價方案（訂閱、單次、授權、廣告、B2B 專案等）與各方案內容價格，並與競品比較。'],
  ['s11', '收入來源', 'Revenue Streams', '各收入來源的預估金額與占比，說明主要與次要收入。'],
  ['s12', '團隊組織', 'Team', '組員姓名、職稱、負責工作、專長；外部顧問或合作夥伴也一併列出。'],
  ['s13', '實施進程', 'Roadmap', '以季或月列出里程碑：開發、測試、上市、擴展（可貼甘特圖截圖）。'],
].map(([k, t, en, h]) => ({ k, t, en, h }));

export const DEFAULT_GROUPS = ['VR歷史文化體驗', '漫遊精靈', '次元穿界', '花蓮永續行', 'DanceVerse VR', '視界展台', 'MotoGP', '互動手錶ORBI', '虛擬共創平台', '虛擬鋼琴家', '海底', '虛擬探診', '全齡互動跨代共樂遊', '視力合一', '元境旅遊', '重獲新生', '海陸探索']
  .map((name, i) => ({ id: 'g' + String(i + 1).padStart(2, '0'), name }));

export const MAX_IMGS = 12;

export const BULLET = /^\s*[-•・●▪*‧◆■]\s*/;

// 把文字拆成段落與表格（從 Excel／Google 試算表複製的 Tab 分隔內容會變成表格）
export function parseBlocks(text) {
  const lines = String(text || '').replace(/\r\n?/g, '\n').split('\n');
  const out = [];
  let i = 0;
  const isTab = (l) => l != null && l.includes('\t');
  while (i < lines.length) {
    if (isTab(lines[i]) && isTab(lines[i + 1])) {
      let j = i;
      while (j < lines.length && isTab(lines[j])) j++;
      const rows = lines.slice(i, j).map((l) => l.split('\t').map((c) => c.trim()));
      const n = Math.max(...rows.map((r) => r.length));
      out.push({ type: 'table', rows: rows.map((r) => r.concat(Array(n - r.length).fill(''))) });
      i = j;
      continue;
    }
    const buf = [];
    let j = i;
    while (j < lines.length && lines[j].trim() !== '' && !(isTab(lines[j]) && isTab(lines[j + 1]))) { buf.push(lines[j]); j++; }
    if (buf.length) out.push({ type: 'p', lines: buf });
    i = j === i ? i + 1 : j;
  }
  return out;
}

// 該章是否已有內容：新版看 filled 旗標，舊版資料看 sections 內的文字；圖片數量存在 sections.<章>.img
export const hasContent = (plan, k) => {
  if (!plan) return false;
  const s = (plan.sections && plan.sections[k]) || {};
  const f = plan.filled && plan.filled[k];
  const t = f !== undefined ? f : !!(s.text && s.text.trim());
  return !!(t || s.img > 0);
};
