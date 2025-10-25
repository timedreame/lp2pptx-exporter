// ====== utils ======
const text = (x) => {
  if (!x) return "";
  if (typeof x === "string") return x.trim();
  return (x.textContent || "").trim();
};
const $$  = (sel, root=document) => Array.from(root.querySelectorAll(sel));

// デバッグ（必要な時だけ）
function dbg(...a){ try{ console.log('[LP2PPTX]', ...a); }catch{} }

// ====== フォーラム名の抽出 ======
function getForumNameFromDetail() {
  try {
    const rows = document.querySelectorAll('.forum-detail tr');
    for (const tr of rows) {
      const th = tr.querySelector('th');
      const td = tr.querySelector('td');
      if (!th || !td) continue;
      const label = th.textContent.replace(/\s+/g, '').trim();
      if (label.includes('フォーラム名')) {
        // inner text を素直に取得（改行/全角空白を整形）
        return td.textContent.replace(/\s+/g, ' ').replace(/\u3000/g, ' ').trim();
      }
    }
  } catch(_) {}
  return '';
}

// ====== 協賛3区分抽出（厳密） ======
function parseSponsors() {
  const rows = Array.from(document.querySelectorAll('tr.forum-detail-wrap'));
  const row = rows.find(tr => text(tr.querySelector('.forum-detail-title')?.textContent||'').includes('協賛'));
  if (!row) return { special: [], normal: [], exhibition: [] };
  const html = row.querySelector('.forum-detail-text')?.innerHTML || '';
  // <br> で区切って 「特別協賛：…」「協賛：…」「資料展示：…」を拾う
  const parts = html.split(/<br\s*\/?>/i).map(s => s.replace(/<\/?[^>]+>/g,'').trim()).filter(Boolean);
  const out = { special: [], normal: [], exhibition: [] };
  for (const line of parts) {
    if (line.startsWith('特別協賛：')) {
      out.special = line.replace('特別協賛：','').split('／').map(s=>s.trim()).filter(Boolean);
    } else if (line.startsWith('協賛：')) {
      out.normal = line.replace('協賛：','').split('／').map(s=>s.trim()).filter(Boolean);
    } else if (line.startsWith('資料展示：')) {
      out.exhibition = line.replace('資料展示：','').split('／').map(s=>s.trim()).filter(Boolean);
    }
  }
  return out;
}

// ====== 複数セミナー判定 ======
function detectEventType() {
  const entry = document.querySelector('div.forum.--l-tri.--r-tri.js-forum-entry[data-anchor="forum-entry"]');
  const title = entry?.querySelector('.forum-entry-title');
  return title ? "multi" : "single";
}

// ====== 講演（タイトル／肩書・会社／氏名） ======
function parseSessions() {
  const sessions = [];
  document.querySelectorAll('.forum-timetable').forEach((block) => {
    // タイトル
    const title = (
       block.querySelector('.forum-timetable-author-title') ||
       block.querySelector('.js-forum-author-text') || // 念のため
       {}
     ).textContent?.trim() || '';

    // 講演者
    const speakers = [];
    block.querySelectorAll('.forum-timetable-author, .forum-timetable-author-cont, .js-forum-author-cont')
      .forEach(node => {
        // author 要素の直下に author-cont がある/ない の両方を吸収
        const cont = node.matches('.forum-timetable-author-cont, .js-forum-author-cont')
          ? node
          : (node.querySelector('.forum-timetable-author-cont') || node);
        
        // 対談など：cont 内に複数の “author-cont-inner > author-inner” が並ぶ
        const innerBlocks = cont.querySelectorAll(
          '.forum-timetable-author-cont-inner .forum-timetable-author-inner, .forum-timetable-author-inner'
        );
         const targets = innerBlocks.length ? innerBlocks : [cont];
        
        const norm = (s='') => s.replace(/\s+/g,' ').trim(); // 空白正規化
        targets.forEach(t => {
          const company  = norm(t.querySelector('.forum-timetable-author-affiliation')?.textContent || '');
          const position = norm(t.querySelector('.forum-timetable-author-position')?.textContent || '');
          const displayName = norm(t.querySelector('.forum-timetable-author-name-inner')?.textContent || '');
          if (displayName) speakers.push({ displayName, company, position });
        });
      });

    // 重複除去
    const uniq = [];
    const seen = new Set();
    for (const sp of speakers) {
      const key = [sp.displayName, sp.company, sp.position]
        .map(s => s.replace(/[ \u3000]+/g,' ').trim()) // 全角/半角空白を統一
        .join('｜');
      if (!seen.has(key)) { seen.add(key); uniq.push(sp); }
    }

    if (title || uniq.length) sessions.push({ title, speakers: uniq });
  });
  return sessions;
}

// タイトル（H1）候補：ヒーロー帯の img alt、もしくは <title>
function getH1(){
  const heroAlt = document.querySelector('.forum-main-image-inner img')?.getAttribute('alt') || '';
  const introTitle = document.querySelector('.forum-title.--introduction')?.textContent || '';
  return text(heroAlt || introTitle || document.title || '');
}

// ===== メインハンドラ =====
chrome.runtime.onMessage.addListener((m, _s, sendResponse) => {
  if (m?.type === 'EXTRACT_LP') {
    try{
      const data = {
        url: location.href,
        title: (document.querySelector('h1')?.textContent || document.title || '').trim(),
        forumName: getForumNameFromDetail(),
        h1: getH1(),
        sponsors: parseSponsors(),
        sessions: parseSessions(),
        capturedAt: new Date().toISOString(),
        isMultiSeminar: (detectEventType() === 'multi')
      };
      sendResponse({ ok:true, data });
    }catch(e){
      console.error(e);
      sendResponse({ ok:false, error:String(e?.message||e) });
    }
    return true;
  }
});

// ===== 進捗オーバーレイ =====
let __lp2pptx_overlay = null;
function showOverlay(text) {
  if (!__lp2pptx_overlay) {
    const div = document.createElement('div');
    div.id = '__lp2pptx__overlay';
    Object.assign(div.style, {
      position: 'fixed', inset: '0', zIndex: 2147483647,
      background: 'rgba(0,0,0,0.35)', display: 'flex',
      alignItems: 'center', justifyContent: 'center',
      fontFamily: '"Yu Gothic", "游ゴシック", sans-serif',
    });
    const box = document.createElement('div');
    Object.assign(box.style, {
      minWidth: '420px', padding: '20px 28px', borderRadius: '10px',
      background: '#fff', color: '#111', fontWeight: '700', fontSize: '20px',
      boxShadow: '0 10px 30px rgba(0,0,0,.25)', textAlign: 'center'
    });
    box.innerHTML = `<div id="__lp2pptx_msg">処理中...</div>`;
    div.appendChild(box);
    document.documentElement.appendChild(div);
    __lp2pptx_overlay = div;
  }
  const msg = __lp2pptx_overlay.querySelector('#__lp2pptx_msg');
  if (msg) msg.textContent = text;
}
function hideOverlay() {
  __lp2pptx_overlay?.remove();
  __lp2pptx_overlay = null;
}

chrome.runtime.onMessage.addListener((m) => {
  if (m?.type === 'LP2PPTX_STATUS') {
    if (m.phase === 'extracting')      showOverlay('LP情報を抽出しています…');
    else if (m.phase === 'building')   showOverlay('PowerPointを作成中です…');
    else if (m.phase === 'done')       { showOverlay('完了！ダウンロードを開始します'); setTimeout(hideOverlay, 1500); }
    else if (m.phase === 'error')      { showOverlay('エラー：' + (m.message || '不明なエラー')); setTimeout(hideOverlay, 3000); }
  }
});

