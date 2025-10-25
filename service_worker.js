importScripts(chrome.runtime.getURL('pptxgen.bundle.js'));

// ===== 共通：cm→in 変換（PowerPoint座標＝cm基準をそのまま） =====
const CM2IN = 0.3937007874; // 1cm ≒ 0.19685inch（10in/50.8cm）
const cm = (v) => +(v * CM2IN).toFixed(4);

// 行間
const LSM = { lineSpacingMultiple: 1.0, paraSpaceBefore: 0, paraSpaceAfter: 0 };

// ===== 文字関連 =====
const JP_B = { fontFace: '游ゴシック', bold: true };
const SES_TITLE = { ...JP_B, fontSize: 72, color: '0070C0', ...LSM };  // タイトル
const POS_TXT   = { ...JP_B, fontSize: 36, color: '262626', ...LSM };  // 肩書
const NAME_TXT  = { ...JP_B, fontSize: 88, color: '262626', ...LSM };  // 氏名
const TITLE_H1 = { ...JP_B, fontSize: 60, color: '262626', ...LSM };
const SMALL_ST = { ...JP_B, fontSize: 14, color: '262626', ...LSM };

// 段落ユーティリティ（行間=1.0：lineSpacing に fontSize と同値を入れる）
const P = (t, size, color = "262626") => ({
  text: (t && t.length) ? t : " ",        // 空行はスペースで段落化
  options: { ...JP_B, fontSize: size, lineSpacing: size, color, align: "center", breakLine: true }
});

// ===== 進行状況表示 =====
async function setBadge(text, color = '#4285F4') {
  try {
    await chrome.action.setBadgeText({ text });
    await chrome.action.setBadgeBackgroundColor({ color });
  } catch {}
}

// ===== sendMessageヘルパー =====
async function trySend(tabId, payload) {
  try { await chrome.tabs.sendMessage(tabId, payload); } catch(_) {}
}

// ===== 対象外URLガード =====
function isContentScriptAllowed(url="") {
  return /^https?:\/\//i.test(url); // chrome:// や拡張内、PDF等を弾く
}

async function extractFromTab(tabId) {
  // content.js が未注入なら注入してから実行
  try {
    // content.js が既に入っていればこの sendMessage が成功
    const res = await chrome.tabs.sendMessage(tabId, { type: "EXTRACT_LP" });
    if (res?.ok && res.data) return res.data;
    throw new Error("抽出失敗");
  } catch (_) {
    // 失敗時は content.js を注入してから再トライ（他拡張と競合しても安全）
    await chrome.scripting.executeScript({
      target: { tabId },
      files: ["content.js"]
    });
    // 再トライ
    const res2 = await chrome.tabs.sendMessage(tabId, { type: "EXTRACT_LP" });
    if (res2?.ok && res2.data) return res2.data;
    throw new Error("抽出に失敗しました");
  }
}

// 名前クリーンアップ（氏・様を除去）
const cleanName = (s="") => s
  .replace(/[ \u3000]*氏$/,"")
  .replace(/[ \u3000]*様$/,"")
  .trim();

// ファイル名に使えるよう軽くサニタイズ
function sanitizeFilename(s='') {
  return s.replace(/[\\/:*?"<>|]/g, '').replace(/\s+/g, ' ').trim();
}

// 「／」の直前で改行禁止、直後で改行許可
function wrapAfterSlashOnly(str) {
  // 全角スラッシュだけを対象。半角'/'も必要なら置換を追加
  return (str || '').replace(/／/g, '\u2060／\u200B');
}

// 指定幅で1行の最大文字数をざっくり決めて、"／"でのみ改行を入れる
// ※フォント20pt/全幅(50.8cm)前提で 70〜90 くらいで調整する
function splitBySlashForWidth(s, maxCharsPerLine = 90) {
  const parts = (s || '').split('／').filter(Boolean);
  const lines = [];
  let line = '';
  for (const p of parts) {
    const chunk = (line ? '／' : '') + p;
    if ((line + chunk).length > maxCharsPerLine) {
      if (line) lines.push(line);
      line = p;  // 新しい行を開始
    } else {
      line += chunk;
    }
  }
  if (line) lines.push(line);
  return lines;
}

// クリック→抽出→PPTX生成→DL
chrome.action.onClicked.addListener(async (tab) => {
  if (!tab?.id || !isContentScriptAllowed(tab.url || "")) {
    await setBadge('ERR', '#DB4437');
    console.error('This page cannot run content scripts:', tab?.url);
    return;
  }
  try {
    await setBadge('RUN');

    // 先に抽出（ここで content.js を注入＆再トライ）
    const data = await extractFromTab(tab.id);

    // 以降はステータスを送る
    await trySend(tab.id, { type: 'LP2PPTX_STATUS', phase: 'building' });

    await buildPptx(data);

    await trySend(tab.id, { type: 'LP2PPTX_STATUS', phase: 'done' });
    await setBadge('OK', '#0F9D58');
  } catch (err) {
    console.error(err);
    await trySend(tab.id, { type: 'LP2PPTX_STATUS', phase: 'error', message: String(err?.message || err) });
    await setBadge('ERR', '#DB4437');
  }
});

// ===== 画像読み込み／背景 =====
async function getAssetB64(path) {
  const url = chrome.runtime.getURL(`assets/${path}`);
  const res = await fetch(url); const blob = await res.blob();
  const buf = await blob.arrayBuffer(); let bin = "";
  const bytes = new Uint8Array(buf), step = 0x8000;
  for (let i=0;i<bytes.length;i+=step) bin += String.fromCharCode.apply(null, bytes.subarray(i, i+step));
  return `data:${blob.type||"image/png"};base64,` + btoa(bin);
}

const b64raw = (dataUrl) => dataUrl.replace(/^data:image\/[a-zA-Z]+;base64,/, '');

// マスタースライド設定
async function setupMasters(pptx) {
  const bgCover = await getAssetB64("background.png");
  const bgMain  = await getAssetB64("background1.png");
  const bgThx   = await getAssetB64("background2.png");

  pptx.defineSlideMaster({ title: "BG_COVER",   background: { data: bgCover } });
  pptx.defineSlideMaster({ title: "BG_MAIN",    background: { data: bgMain  } });
  pptx.defineSlideMaster({ title: "BG_THANKS",  background: { data: bgThx   } });
}

// ===== スライド1（空：背景のみ） =====
async function slide1(pptx) {
  pptx.addSlide({ masterName: "BG_COVER" });
}

// ===== スライド2（主催ロゴ＋協賛ブロック均等配置） =====
async function slide2_Host(pptx, sponsors) {
  const s = pptx.addSlide({ masterName: "BG_MAIN"  });

  // ロゴ位置：x=14.56cm, y=18.4cm（サイズは画像の比率保持でcontain）
  {
    const data = await getAssetB64("logo.png");
    s.addImage({ data, x: cm(14.56), y: cm(18.4), w: cm(21.67), h: cm(1.99), sizing:{type:"contain", w: cm(21.67), h: cm(1.99)} });
  }

  // 協賛ボックス：20.39cm〜26.49cm（高さ6.1cm）で 1～3 個を均等配置、中央揃え
  const groups = [
    ["特別協賛", sponsors?.special || []],
    ["協賛",     sponsors?.normal  || []],
    ["資料展示", sponsors?.exhibition || []]
  ].filter(([,arr]) => arr.length > 0);
  
  if (!groups.length) return;
  
  const top = 20.39, height = 6.10, gap = cm(0.60);
  const W = cm(50.8);                     // 幅=スライド幅
  const N = groups.length;
  
  // 各ボックスの行を事前に作り、高さ見積もり
  const LINE_H = 1.11; // 1行の高さ
  const blocks = groups.map(([label, arr]) => {
    const bodyRaw = arr.join('／');                 // 1行に連結
    const bodyWrapped = splitBySlashForWidth(bodyRaw, 90); // "／"でのみ手動改行
    const lines = bodyWrapped.length ? bodyWrapped : ['']; // 最低1行
    const text = `［${label}］　${lines[0]}` + (lines.slice(1).length ? '\n' + lines.slice(1).join('\n') : '');
    const h = LINE_H * (1 /*先頭行(ラベル+本文)*/ + (lines.length - 1)); // 行数に比例
    return { text: wrapAfterSlashOnly(text), h };
  });
  
  // 全高 = 各h + GAP*(N-1)
  const totalH = blocks.reduce((a,b)=>a+b.h, 0) + gap * (blocks.length - 1);
  const offset = Math.max(0, (height - totalH) / 2);
  let cursorY = top + offset;

   // 描画
  for (const b of blocks) {
    s.addText(b.text, {
      x: cm(0), y: cm(cursorY), w: W, h: cm(b.h),
      ...JP_B, fontSize: 20, align: "center", valign: 'top', ...LSM, color: "262626"
    });
    cursorY += b.h + gap;
  }
}

// ===== スライド3（固定文面） =====
async function slide3_Fixed(pptx) {
  const s = pptx.addSlide({ masterName: "BG_MAIN"  });
  const text =
`本セミナーを視聴できるのは 
事前の登録をいただいた方のみとなります。

視聴URLは複数名での共有が​
できませんので、​ご注意ください。`;
  s.addText(text, {
    x: cm(0), y: cm(6.96), w: cm(50.8), h: cm(14.65),
    ...JP_B, fontSize: 54, align: "center", valign: "middle", lineSpacingMultiple: 1.20, color: "262626"
  });
}

// ===== スライド4（カメラロゴ＋注意文） =====
async function slide4_Camera(pptx) {
  const s = pptx.addSlide({ masterName: "BG_MAIN"  });
  const data = await getAssetB64("logo_camera.png");
  s.addImage({ data, x: cm(20.53), y: cm(6.58), w: cm(9.32), h: cm(9.32), sizing:{type:"contain", w: cm(9.32), h: cm(9.32)} });

  const note = "無断での録画・録音・撮影・スクリーンショットは、\nお断りさせていただきます。";
  s.addText(note, { x: cm(0), y: cm(18.65), w: cm(50.8), h: cm(4.0), ...JP_B, fontSize: 30, align: "center", lineSpacingMultiple: 1.20, color: "262626" });
}

// ===== スライド5（アンケート） =====
async function slide5_Survey(pptx, isMultiSeminar=false) {
  const s = pptx.addSlide({ masterName: "BG_MAIN"  });
  const L = (t,size,color="262626")=>({t,size,color});
  
  // 単独セミナー
  const LINES_SINGLE = [
    L("アンケートにご協力をお願いいたします。",66),
    L("",36),
    L("全画面表示中の方は、一度、全画面表示を終了し、ご回答ください。",36,"FF0000"),
    L("",30),
    L("ご回答いただいた方の中から抽選で10名様に",30),
    L("QUOカードPay500円分をプレゼントさせていただきます。",30),
    L("",30),
    L("ご本人様確認のため、本セミナーの参加登録時に",30),
    L("ご入力いただきましたものと同じメールアドレスにてご回答くださいませ。",30),
    L("",30),
    L("ご当選された方にはご登録いただいたメールアドレス宛てに",30),
    L("QUOカードPayを送らせていただきます。",30),
  ];

  // 併催セミナー
  const LINES_MULTI = [
    L("アンケートにご協力をお願いいたします。",66),
    L("",36),
    L("全画面表示中の方は、一度、全画面表示を終了し、ご回答ください。",36,"FF0000"),
    L("",30),
    L("ご回答いただいた方の中からセミナーごとに抽選で10名様に",30),
    L("QUOカードPay500円分をプレゼントさせていただきます。",30),
    L("",30),
    L("ご本人様確認のため、本セミナーの参加登録時に",30),
    L("ご入力いただきましたものと同じメールアドレスにてご回答くださいませ。",30),
    L("",30),
    L("ご当選された方にはご登録いただいたメールアドレス宛てに",30),
    L("QUOカードPayを送らせていただきます。",30),
  ];

  const lines = isMultiSeminar ? LINES_MULTI : LINES_SINGLE;

    // 各行ごとにフォントサイズと色だけを明示
  const runs = lines.map(({ t, size, color }, i) => ({
    text: i < lines.length - 1 ? t + "\n" : t,
    options: {
      ...JP_B,
      fontSize: size,
      color,
    },
  }));
  
  // 配置・寸法
  s.addText(runs, {
    x: cm(0.00),            // 左 0.00cm
    y: cm(4.12),           // 上 4.12cm
    w: cm(50.8),            // 幅 50.8cm
    h: cm(20.34),            // 高さ 20.34cm

    // 行間・段落間隔
    align: "center",
    lineSpacingMultiple: 1.20,
    paraSpaceBefore: 0,
    paraSpaceAfter: 0,
  });
}

// 講演者数に応じて “同率で” 縮小しつつ、はみ出し防止のクランプをかける
function getSpeakerFonts(n) {
  const POS1 = 36, NAME1 = 88;        // 1名時の基準
  const rPos = 28 / 36;                // 2名時の指定から逆算した比率 ≒ 0.7778
  const rName = 80 / 88;               // 2名時の指定から逆算した比率 ≒ 0.9091

  let pos  = Math.round(POS1  * Math.pow(rPos,  n - 1));
  let name = Math.round(NAME1 * Math.pow(rName, n - 1));

  // 実運用の見栄え&収まりを担保（幅が狭くなるほど厳しめに）
  if (n === 3) {
    name = Math.min(name, 60);  // 3分割の氏名は最大60
  } else if (n === 4) {
    pos  = Math.max(pos, 18);   // 4分割の肩書は最少18（潰れ防止）
    name = Math.min(name, 48);  // 4分割の氏名は最大48（はみ出し防止）
  }
  return { posBase: pos, nameBase: name };
}

// ===== 講演スライド（タイトル＋肩書＋氏名、4分割まで対応） =====
function addSpeakers(slide, speakers){
  const n = Math.min(4, Math.max(1, speakers.length));
  const Wcm = 50.8 / n;

  const yTitle = 7.41, yPos = 18.01, yName = 21.51; // 固定
  
  const marginObj = {
   left:  cm(0.29), right: cm(0.29),
   top:   cm(0.14), bottom: cm(0.14),
  };

  const { posBase, nameBase } = getSpeakerFonts(n);

  for (let i=0; i<n; i++){
    const xcm = i * Wcm;
    const sp  = speakers[i] || {};
    const posLines = [sp.company, sp.position].filter(Boolean).join('\n') || ' ';
    const name = cleanName(sp.displayName || sp.name || "");
    const nameText = `${name} 様`;
    
    // 肩書（下揃え）
    slide.addText(posLines, {
      x: cm(xcm), y: cm(yPos), w: cm(Wcm), h: cm(3.37),
      ...JP_B, fontSize: posBase, align:'center',
      ...LSM, valign: 'bottom', margin: marginObj, color: "262626", autoFit: false
    });
    // 氏名（下揃え）
    slide.addText(nameText, {
      x: cm(xcm), y: cm(yName), w: cm(Wcm), h: cm(4.05),
      ...JP_B, fontSize: nameBase, align:'center',
      ...LSM, valign: 'bottom', margin: marginObj, color: "262626", autoFit: false
    });
  }
}

async function slideSession(pptx, session) {
  const s = pptx.addSlide({ masterName: "BG_MAIN" });
  
  // 講演タイトル（上揃え＋左右0.29/上下0.14）
  s.addText(session.title, {
    x: cm(0), y: cm(7.41), w: cm(50.8), h: cm(5.93),
    ...SES_TITLE, align:"center", valign:'top',
    margin: { left:cm(0.29), right:cm(0.29), top:cm(0.14), bottom:cm(0.14) }
  });

  // 話者 1〜4を1ページ。5人目以降は次ページを自動挿入
  for (let i=0; i<session.speakers.length; i+=4) {
    if (i===0) {
      addSpeakers(s, session.speakers.slice(i, i+4));
    } else {
      const s2 = pptx.addSlide({ masterName: "BG_MAIN" });
      s2.addText(session.title, { x: cm(0), y: cm(7.41), w: cm(50.8), h: cm(3.5), ...SES_TITLE, align:"center" });
      addSpeakers(s2, session.speakers.slice(i, i+4));
    }
  }
}

// ===== ラスト2枚 =====
async function slideThanks(pptx) {
  const s = pptx.addSlide({ masterName: "BG_THANKS"});
  s.addText("ご視聴、ありがとうございました", { x: cm(0), y: cm(12.41), w: cm(50.8), h: cm(3.0), ...JP_B, fontSize: 81, align:"center" });
}
async function slideLast(pptx) {
  const s = pptx.addSlide({ masterName: "BG_COVER" });
}

// ===== ビルド =====
async function buildPptx(data) {
  // 16:9 の 20in x 11.25in（= 50.8cm x 28.575cm）
  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: 'JIR_20x11_25', width: 20, height: 11.25 });
  pptx.layout = 'JIR_20x11_25';

  // スライド生成ロジック
  await setupMasters(pptx);
  await slide1(pptx);
  await slide2_Host(pptx, data.sponsors);
  await slide3_Fixed(pptx);
  await slide4_Camera(pptx);

  // 講演スライド → 直後にアンケート（スライド5）を必ず挿入
  const sessions = data.sessions || [];
  for (const ses of sessions) {
    await slideSession(pptx, ses);
    await slide5_Survey(pptx, data.isMultiSeminar);
  }

  await slideThanks(pptx);
  await slideLast(pptx);

  const baseName =
    sanitizeFilename(data.forumName) ||
    sanitizeFilename(data.h1 || data.title || 'スライド');
  const fileName = `${baseName}.pptx`;
  // SW では createObjectURL が使えないため base64 データURLで保存
  const b64 = await pptx.write('base64');
  const url = 'data:application/vnd.openxmlformats-officedocument.presentationml.presentation;base64,' + b64;
  await chrome.downloads.download({
    url,
    filename: fileName,        // 例: 第n回 xxイノベーションフォーラム.pptx
    saveAs: false,             // ダイアログを出さず保存
    conflictAction: 'uniquify' // 同名なら自動で (1) を付与
  });
}
