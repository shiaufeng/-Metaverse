// ① 到 Firebase 主控台 → 專案設定 → 一般 → 你的應用程式（網頁），把設定貼在這裡
export const firebaseConfig = {
  apiKey: "AIzaSyA3rdZST9fYcMCzWCJkTySmsy0WiylYAIo",
  authDomain: "metaverse-7319d.firebaseapp.com",
  projectId: "metaverse-7319d",
  storageBucket: "metaverse-7319d.firebasestorage.app",
  messagingSenderId: "892295622356",
  appId: "1:892295622356:web:f69cf3250967d760641541"
};

// ② 老師（管理者）的 Email，可放多位。記得 firestore.rules 裡的名單也要一起改成一樣
export const ADMIN_EMAILS = ['shiaufeng68@gmail.com'];

// ③ 課程名稱（會出現在網站與 PPT 封面）
export const COURSE = { title: '115 元宇宙期末專題', subtitle: '商業計畫書' };
