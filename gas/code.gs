// 어린이조선일보 学習アプリ用 GAS（BBCアプリと同じ Gemini モデルを使う）
// スプレッドシートの「拡張機能 > Apps Script」にこのファイル全体を貼り付ける。
// スクリプトプロパティに GEMINI_API_KEY を設定すること（BBC側と同じキーでよい）。

const SHEET_NAME = 'articles';
const EXPLANATIONS_SHEET_NAME = 'explanations';
const BOOKMARKS_SHEET_NAME = 'bookmarks';
const GEMINI_MODEL = 'gemini-3.5-flash-lite';

const ARTICLES_HEADERS = [
  'id', 'ko_url', 'title', 'status', 'ko_sentences', 'ja_sentences',
  'created_at', 'note', 'title_ja', 'published_at', 'studied_at'
];

function getArticlesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(ARTICLES_HEADERS);
  return sh;
}

function getExplanationsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(EXPLANATIONS_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(EXPLANATIONS_SHEET_NAME);
    sh.appendRow([
      'article_id', 'sentence_index', 'sentence_hash',
      'vocab_json', 'grammar_json', 'created_at'
    ]);
  }
  return sh;
}

function getBookmarksSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(BOOKMARKS_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(BOOKMARKS_SHEET_NAME);
    sh.appendRow(['article_id', 'sentence_index', 'sentence_hash', 'created_at']);
  }
  return sh;
}

function listBookmarks_() {
  const sh = getBookmarksSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  return sh.getRange(2, 1, lastRow - 1, 4).getValues()
    .filter(r => r[0] !== '' && r[1] !== '')
    .map(r => ({
      article_id: String(r[0]),
      sentence_index: Number(r[1]),
      sentence_hash: String(r[2] || ''),
      created_at: String(r[3] || '')
    }));
}

function setBookmark_(articleId, sentenceIndex, sentenceText, bookmarked) {
  const artId = String(articleId || '').trim();
  const idx = Number(sentenceIndex);
  if (!artId || !Number.isFinite(idx) || idx < 0) {
    throw new Error('article_id and sentence_index are required');
  }
  const sh = getBookmarksSheet_();
  const lastRow = sh.getLastRow();
  // 1記事1ブックマーク。既存行をすべて消してから、必要な場合だけ1行入れる
  if (lastRow >= 2) {
    const rows = sh.getRange(2, 1, lastRow - 1, 2).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][0]) === artId) {
        sh.deleteRow(i + 2);
      }
    }
  }
  if (bookmarked) {
    const hash = sentenceText ? hashSentence_(sentenceText) : '';
    sh.appendRow([artId, idx, hash, new Date().toISOString()]);
  }
  return { bookmarked: Boolean(bookmarked), article_id: artId, sentence_index: idx };
}

function toggleBookmark_(articleId, sentenceIndex, sentenceText) {
  const artId = String(articleId || '').trim();
  const idx = Number(sentenceIndex);
  const sh = getBookmarksSheet_();
  const lastRow = sh.getLastRow();
  let exists = false;
  if (lastRow >= 2) {
    const rows = sh.getRange(2, 1, lastRow - 1, 2).getValues();
    exists = rows.some(r => String(r[0]) === artId && Number(r[1]) === idx);
  }
  return setBookmark_(artId, idx, sentenceText, !exists);
}

function deleteRowsByArticleId_(sh, articleId) {
  const targetId = String(articleId || '').trim();
  if (!targetId) return;
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return;
  const ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === targetId) sh.deleteRow(i + 2);
  }
}

function hashSentence_(text) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(text || '').trim(),
    Utilities.Charset.UTF_8
  );
  return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('').slice(0, 16);
}

function isErrorExplanation_(exp) {
  if (!exp) return true;
  const vocab = Array.isArray(exp.vocab) ? exp.vocab : [];
  const grammar = Array.isArray(exp.grammar)
    ? exp.grammar
    : (exp.grammar ? [String(exp.grammar)] : []);
  return /APIキー未設定|解説の取得に失敗しました|エラー:/.test(vocab.concat(grammar).join(' '));
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'list';
  if (action === 'bookmarks') {
    return jsonResponse({ ok: true, bookmarks: listBookmarks_() });
  }
  const sheet = getArticlesSheet_();
  const rows = sheet.getDataRange().getValues();
  if (!rows.length) return jsonResponse({ ok: true, items: [] });
  const headers = rows[0];
  const items = rows.slice(1).filter(r => r[0] !== '').map(r => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = r[i]);
    return obj;
  });
  if (action === 'detail') {
    const id = String(e.parameter.id || '');
    return jsonResponse({ ok: true, item: items.find(x => String(x.id) === id) || null });
  }
  return jsonResponse({ ok: true, items });
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || '{}');
    const action = String(payload.action || 'create');

    if (action === 'set_bookmark') {
      const result = setBookmark_(
        payload.article_id ?? payload.id,
        payload.sentence_index,
        payload.sentence || '',
        payload.bookmarked === true
      );
      return jsonResponse({ ok: true, ...result, bookmarks: listBookmarks_() });
    }

    if (action === 'toggle_bookmark') {
      const result = toggleBookmark_(
        payload.article_id ?? payload.id,
        payload.sentence_index,
        payload.sentence || ''
      );
      return jsonResponse({ ok: true, ...result, bookmarks: listBookmarks_() });
    }

    if (action === 'explain_sentence') {
      const sentence = String(payload.sentence || '').trim();
      const contextJa = String(payload.context_ja || '').trim();
      const articleId = String(payload.article_id ?? payload.id ?? '').trim();
      const sentenceIndex = payload.sentence_index !== undefined && payload.sentence_index !== null
        ? Number(payload.sentence_index)
        : -1;
      if (!sentence) return jsonResponse({ ok: false, error: 'sentence is required' });

      const sentenceHash = hashSentence_(sentence);
      const expSheet = getExplanationsSheet_();
      const lastRow = expSheet.getLastRow();
      if (articleId && sentenceIndex >= 0 && lastRow >= 2) {
        const rows = expSheet.getRange(2, 1, lastRow - 1, 6).getValues();
        for (const row of rows) {
          const [rowArtId, rowIdx, rowHash, vocabJson, grammarJson] = row;
          if (String(rowArtId) === articleId && Number(rowIdx) === sentenceIndex
              && String(rowHash) === sentenceHash) {
            try {
              const vocab = JSON.parse(vocabJson || '[]');
              const grammar = JSON.parse(grammarJson || '[]');
              const cachedExp = {
                vocab: Array.isArray(vocab) ? vocab.map(String) : [],
                grammar: Array.isArray(grammar) ? grammar.map(String) : []
              };
              if (!isErrorExplanation_(cachedExp)) {
                return jsonResponse({ ok: true, explanation: cachedExp, cached: true });
              }
            } catch (_) {
              // 破損行は無視して再生成
            }
          }
        }
      }

      const explanation = explainSentenceWithGemini_(sentence, contextJa);
      if (articleId && sentenceIndex >= 0 && !isErrorExplanation_(explanation)) {
        expSheet.appendRow([
          articleId, sentenceIndex, sentenceHash,
          JSON.stringify(Array.isArray(explanation.vocab) ? explanation.vocab : []),
          JSON.stringify(Array.isArray(explanation.grammar) ? explanation.grammar : []),
          new Date().toISOString()
        ]);
      }
      return jsonResponse({ ok: true, explanation, cached: false });
    }

    const sheet = getArticlesSheet_();

    if (action === 'delete') {
      const targetId = String(payload.id || '');
      if (!targetId) return jsonResponse({ ok: false, error: 'id is required' });
      const data = sheet.getDataRange().getValues();
      const idColIdx = (data[0] || []).indexOf('id');
      const targetCol = idColIdx !== -1 ? idColIdx : 0;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][targetCol]) === targetId) {
          sheet.deleteRow(i + 1);
          deleteRowsByArticleId_(getExplanationsSheet_(), targetId);
          deleteRowsByArticleId_(getBookmarksSheet_(), targetId);
          return jsonResponse({ ok: true, id: targetId });
        }
      }
      return jsonResponse({ ok: false, error: '対象の記事が見つかりません' });
    }

    if (action === 'update_study_date') {
      const targetId = String(payload.id || '').trim();
      const studyDate = String(payload.studied_at || '').trim();
      if (!targetId || !studyDate) {
        return jsonResponse({ ok: false, error: 'id and studied_at are required' });
      }
      const data = sheet.getDataRange().getValues();
      const headers = data[0] || [];
      const idColIdx = headers.indexOf('id');
      const targetIdCol = idColIdx !== -1 ? idColIdx : 0;
      const studiedColIdx = headers.indexOf('studied_at');
      if (studiedColIdx === -1) {
        return jsonResponse({ ok: false, error: '記事シートの1行目に studied_at 列を追加してください' });
      }
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][targetIdCol]) === targetId) {
          sheet.getRange(i + 1, studiedColIdx + 1).setValue(studyDate);
          return jsonResponse({ ok: true, id: targetId, studied_at: studyDate });
        }
      }
      return jsonResponse({ ok: false, error: '対象の記事が見つかりません' });
    }

    // 新規記事登録
    let koText = String(payload.ko_text || '').trim();
    const koUrl = String(payload.ko_url || '').trim();
    let customTitle = String(payload.title || '').trim();
    let publishedAt = String(payload.published_at || '').trim();
    let fetchedFromUrl = false;

    // 同じURLが登録済みなら、その記事を開く
    if (koUrl && sheet.getLastRow() >= 2) {
      const data = sheet.getDataRange().getValues();
      const headers = data[0] || [];
      const idIdx = headers.indexOf('id');
      const urlIdx = headers.indexOf('ko_url');
      if (urlIdx !== -1) {
        for (let i = 1; i < data.length; i++) {
          if (String(data[i][urlIdx]).trim() === koUrl) {
            return jsonResponse({ ok: true, id: data[i][idIdx === -1 ? 0 : idIdx], duplicate: true });
          }
        }
      }
    }

    if (!koText) {
      if (!koUrl) return jsonResponse({ ok: false, error: 'ko_text or ko_url is required' });
      const fetched = fetchKidChosunArticleFromUrl_(koUrl);
      if (!fetched.ok || !fetched.text) {
        return jsonResponse({ ok: false, error: fetched.error || 'URLから本文を取得できませんでした' });
      }
      koText = fetched.text;
      if (!customTitle && fetched.title) customTitle = fetched.title;
      if (!publishedAt && fetched.publishedAt) publishedAt = fetched.publishedAt;
      fetchedFromUrl = true;
    }

    const koSentences = splitKoreanSentences_(koText);
    if (!koSentences.length) {
      return jsonResponse({ ok: false, error: '有効な韓国語の文が見つかりませんでした' });
    }

    const titleKo = customTitle || koSentences[0].slice(0, 80);
    const targetList = [titleKo, ...koSentences];
    const { translations, engine } = translateSentencesWithGemini_(targetList);
    const titleJa = translations[0] || '';
    const jaSentences = translations.slice(1);

    // 削除後も重ならないよう、既存IDの最大値+1を使う
    let maxId = 0;
    if (sheet.getLastRow() >= 2) {
      const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
      for (const row of ids) maxId = Math.max(maxId, Number(row[0]) || 0);
    }
    const id = maxId + 1;
    const status = 'translated_' + engine;

    // 列順: id, ko_url, title, status, ko_sentences, ja_sentences, created_at, note, title_ja, published_at, studied_at
    sheet.appendRow([
      id,
      koUrl,
      titleKo,
      status,
      koSentences.join('\n'),
      jaSentences.join('\n'),
      new Date().toISOString(),
      'engine: ' + engine,
      titleJa,
      publishedAt,
      ''
    ]);

    return jsonResponse({
      ok: true, id, status, engine,
      fetched_from_url: fetchedFromUrl,
      sentence_count: koSentences.length
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function fetchKidChosunArticleFromUrl_(rawUrl) {
  try {
    const parsedUrl = String(rawUrl || '').trim();
    const isKidChosun = /^https?:\/\/kid\.chosun\.com\//i.test(parsedUrl);
    const isChosunKid = /^https?:\/\/(www\.)?chosun\.com\/kid\//i.test(parsedUrl);
    if (!isKidChosun && !isChosunKid) {
      return { ok: false, error: '어린이조선일보（chosun.com/kid）の記事URLを入力してください' };
    }

    const res = UrlFetchApp.fetch(parsedUrl, {
      method: 'get',
      followRedirects: true,
      muteHttpExceptions: true,
      headers: {
        'User-Agent': 'Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/18.0 Mobile/15E148 Safari/604.1',
        'Accept-Language': 'ko-KR,ko;q=0.9'
      }
    });

    const code = res.getResponseCode();
    if (code < 200 || code >= 300) {
      return { ok: false, error: '記事の取得に失敗しました: HTTP ' + code };
    }
    const html = res.getContentText() || '';
    if (!html || html.length < 500) {
      return { ok: false, error: '記事ページのHTMLが空または短すぎます' };
    }
    // 旧 kid.chosun.com の記事URLは、現行サイトで見つからないページへ飛ぶことがある
    if (/원하시는 페이지를 찾을 수 없습니다|페이지를 찾을 수 없습니다/.test(html)) {
      return {
        ok: false,
        error: 'その記事ページが見つかりませんでした。古いURLの可能性があるので、어린이조선일보のトップから記事を開き直して、そのURLで登録してください'
      };
    }

    const jsonLd = extractJsonLdArticle_(html);
    const title = (jsonLd && jsonLd.title) || extractMetaOrTitle_(html);
    const publishedAt = (jsonLd && jsonLd.publishedAt) || extractPublishedDate_(html, parsedUrl);

    let text = jsonLd && jsonLd.text ? jsonLd.text : '';
    if (!text) text = extractParagraphText_(html);
    if (!text) {
      return { ok: false, error: '記事ページから本文を抽出できませんでした' };
    }
    return { ok: true, text, title, publishedAt };
  } catch (err) {
    return { ok: false, error: '記事取得エラー: ' + String(err) };
  }
}

// JSON-LD に articleBody があればそれを最優先する
function extractJsonLdArticle_(html) {
  const blocks = [...html.matchAll(/<script[^>]+type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi)];
  for (const block of blocks) {
    try {
      const data = JSON.parse(decodeHtmlEntities_(block[1].trim()));
      const candidates = [];
      const collect = (node) => {
        if (!node || typeof node !== 'object') return;
        if (Array.isArray(node)) { node.forEach(collect); return; }
        candidates.push(node);
        if (node['@graph']) collect(node['@graph']);
      };
      collect(data);
      for (const node of candidates) {
        const body = String(node.articleBody || '').trim();
        if (body.length >= 100) {
          return {
            text: body.replace(/\r\n/g, '\n'),
            title: String(node.headline || node.name || '').trim(),
            publishedAt: String(node.datePublished || '').slice(0, 10)
          };
        }
      }
    } catch (_) {
      // 次のブロックを試す
    }
  }
  return null;
}

// 本文の終わり（用語解説・学習問題・関連記事など）を示す見出し
function isBodyEndMarker_(text) {
  return /^-?\s*(지식이\s*팡팡|어휘력\s*쏙쏙|문해력\s*쑥쑥|관련\s*기사|최신\s*뉴스|많이\s*본\s*뉴스)/.test(text);
}

// 段落候補から本文だけを残す（写真説明・対象学年・関連記事などを除く）
function cleanParagraphs_(candidates) {
  const paragraphs = [];
  const seen = new Set();
  for (const raw of candidates) {
    const cleaned = String(raw || '')
      .replace(/@import[^;]+;/gi, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    if (!cleaned) continue;
    if (isBodyEndMarker_(cleaned)) break;
    if (cleaned.length < 20) continue;
    // ハングルを含まない段落（広告・案内など）は除く
    if (!/[가-힣]/.test(cleaned)) continue;
    if (/^(기자 강의 동영상|어린이조선일보 구독|Copyright)/.test(cleaned)) continue;
    if (/url\(|\.css\b|\{[^}]*:[^}]*\}/.test(cleaned)) continue;
    if (/^입력\s*\d{4}\./.test(cleaned)) continue;
    if (/^#/.test(cleaned)) continue;
    // 対象学年＋要約（リード）の行は本文と重なるので除く
    if (/^초등[\s·]*(저학년|고학년|중등)?[\s·]*이상/.test(cleaned)) continue;
    // 写真説明文（末尾が「. /出典」の形）は除く
    if (/\.\s*\/[^.]{1,40}$/.test(cleaned)) continue;
    if (!seen.has(cleaned)) {
      seen.add(cleaned);
      paragraphs.push(cleaned);
    }
  }
  // 親要素と子要素の両方を拾った場合、短い方（内包される方）を落とす
  return paragraphs.filter((para, i) =>
    !paragraphs.some((other, j) => j !== i && other.length > para.length && other.includes(para)));
}

// ページに埋め込まれたJSON（content_elements等）の "content" 文字列から本文を拾う
function extractEmbeddedJsonText_(html) {
  const candidates = [];
  for (const m of html.matchAll(/"content"\s*:\s*"((?:[^"\\]|\\.)*)"/g)) {
    let text = '';
    try {
      text = JSON.parse('"' + m[1] + '"');
    } catch (_) {
      continue;
    }
    text = decodeHtmlEntities_(String(text).replace(/<[^>]+>/g, ' ')).trim();
    if (text) candidates.push(text);
  }
  return cleanParagraphs_(candidates).join('\n\n').trim();
}

// <p> が使われていないページ向けに、ブロック要素の区切りでテキスト行を取り出す
function extractBlockText_(scope) {
  const text = decodeHtmlEntities_(
    scope
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/(p|div|li|h[1-6]|section|article|tr)>/gi, '\n')
      .replace(/<[^>]+>/g, ' ')
  );
  return cleanParagraphs_(text.split('\n')).join('\n\n').trim();
}

// 本文段落を取り出す。写真説明・関連記事などは除く。
function extractParagraphText_(html) {
  let scope = html
    .replace(/<script\b[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style\b[\s\S]*?<\/style>/gi, ' ')
    .replace(/<noscript\b[\s\S]*?<\/noscript>/gi, ' ')
    .replace(/<header\b[\s\S]*?<\/header>/gi, ' ')
    .replace(/<footer\b[\s\S]*?<\/footer>/gi, ' ')
    .replace(/<nav\b[\s\S]*?<\/nav>/gi, ' ')
    .replace(/<aside\b[\s\S]*?<\/aside>/gi, ' ')
    .replace(/<figure\b[\s\S]*?<\/figure>/gi, ' ')
    .replace(/<figcaption\b[\s\S]*?<\/figcaption>/gi, ' ');

  const articleMatch = scope.match(/<article\b[^>]*>([\s\S]*?)<\/article>/i);
  if (articleMatch) scope = articleMatch[1];

  const pCandidates = [];
  for (const m of scope.matchAll(/<p\b[^>]*>([\s\S]*?)<\/p>/gi)) {
    pCandidates.push(decodeHtmlEntities_(m[1].replace(/<[^>]+>/g, ' ')));
  }
  const pText = cleanParagraphs_(pCandidates).join('\n\n').trim();
  if (pText.length >= 100) return pText;

  // <p> で取れない場合は、埋め込みJSON→ブロックテキストの順に試す
  const jsonText = extractEmbeddedJsonText_(html);
  if (jsonText.length >= 100) return jsonText;

  const blockText = extractBlockText_(scope);
  if (blockText.length > pText.length) return blockText;
  return pText;
}

function extractMetaOrTitle_(html) {
  const ogMatch = html.match(/<meta[^>]+property=["']og:title["'][^>]+content=["']([^"']+)["']/i)
    || html.match(/<meta[^>]+content=["']([^"']+)["'][^>]+property=["']og:title["']/i);
  if (ogMatch && ogMatch[1]) {
    return decodeHtmlEntities_(ogMatch[1])
      .replace(/\s*[-|]\s*(어린이조선일보|조선일보).*$/i, '')
      .trim();
  }
  const titleMatch = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  if (titleMatch && titleMatch[1]) {
    return decodeHtmlEntities_(titleMatch[1].replace(/<[^>]+>/g, ''))
      .replace(/\s*[-|]\s*(어린이조선일보|조선일보).*$/i, '')
      .trim();
  }
  return '';
}

function extractPublishedDate_(html, url) {
  // 現行URLは /kid/<カテゴリ>/YYYY/MM/DD/<ID>/ の形で、これが最も確実
  const urlMatch = String(url || '').match(/\/(20\d{2})\/(\d{2})\/(\d{2})\//);
  if (urlMatch) return urlMatch[1] + '-' + urlMatch[2] + '-' + urlMatch[3];
  const metaMatch = html.match(/<meta[^>]+(?:name|property)=["']article:published_time["'][^>]+content=["']([^"']+)["']/i)
    || html.match(/<meta[^>]+content=["']([^"']+)["'][^>]+(?:name|property)=["']article:published_time["']/i);
  if (metaMatch && metaMatch[1]) return metaMatch[1].slice(0, 10);
  const timeMatch = html.match(/<time[^>]+datetime=["']([^"']+)["']/i);
  if (timeMatch && timeMatch[1]) return timeMatch[1].slice(0, 10);
  const inputMatch = html.match(/입력\s*(20\d{2})\.(\d{1,2})\.(\d{1,2})\./);
  if (inputMatch) {
    return inputMatch[1] + '-'
      + ('0' + inputMatch[2]).slice(-2) + '-'
      + ('0' + inputMatch[3]).slice(-2);
  }
  return '';
}

function decodeHtmlEntities_(str) {
  return String(str || '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;|&apos;/g, "'")
    .replace(/&nbsp;/g, ' ')
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n)))
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCharCode(parseInt(h, 16)));
}

function splitKoreanSentences_(rawText) {
  const cleaned = String(rawText)
    .replace(/\r\n/g, '\n')
    .replace(/[ \t]+/g, ' ')
    .trim();
  const paragraphs = cleaned.split(/\n+/).map(p => p.trim()).filter(Boolean);
  const results = [];

  for (const para of paragraphs) {
    // 日付・小数（2026.12.28 / 3.5）のピリオドで文を切らない
    const protectedText = para.replace(/(\d)\.(\d)/g, '$1__DOT__$2');
    const parts = protectedText
      .split(/(?<=[.!?…]["'”’」』]?)\s+/)
      .map(s => s.replace(/__DOT__/g, '.').trim())
      .filter(Boolean);
    results.push(...parts);
  }
  return results;
}

function callGemini_(prompt) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) return null;
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/'
    + GEMINI_MODEL + ':generateContent?key=' + encodeURIComponent(apiKey);
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: { responseMimeType: 'application/json' }
    })
  });
  return res;
}

function hangulRatio_(text) {
  const t = String(text || '');
  if (!t) return 0;
  return ((t.match(/[가-힣]/g) || []).length) / t.length;
}

// Geminiに1チャンク分の翻訳を頼む。失敗したらnull。
function translateChunkWithGemini_(chunk, isFirstChunk, attempt) {
  const prompt = attempt === 0
    ? [
        '次の韓国語の文を、1文ずつ自然な日本語に翻訳してください。',
        (isFirstChunk ? '・1番目は記事タイトル、2番目以降は本文の1文ずつです。' : '・記事本文の1文ずつです。'),
        '・人名・地名・組織名などの固有名詞は記事全体で表記を統一してください。',
        '・原文の〈 〉内は語の説明（漢字や言い換え）なので、和訳では括弧書きで短く残してください。',
        '・어린이조선일보（子ども向け新聞）の記事として読みやすい自然な日本語にしてください。',
        '・出力は翻訳結果だけを、入力と同じ順番・同じ要素数のJSON文字列配列で返してください。原文は含めないでください。',
        '入力（韓国語）:',
        JSON.stringify(chunk)
      ].join('\n')
    : [
        'You are a professional Korean-to-Japanese translator.',
        'Translate every Korean sentence in the input JSON array into natural Japanese.',
        'Every output string must be written in Japanese (kanji, hiragana, katakana). Do not copy the Korean original. Write Korean proper nouns in katakana.',
        'Return only a JSON array of strings, in the same order and with the same number of elements as the input.',
        'Input (Korean):',
        JSON.stringify(chunk)
      ].join('\n');

  const res = callGemini_(prompt);
  if (!res || res.getResponseCode() !== 200) {
    if (res) console.warn('Gemini HTTP error:', res.getResponseCode(), res.getContentText());
    return null;
  }
  try {
    const data = JSON.parse(res.getContentText());
    const rawText = data.candidates?.[0]?.content?.parts?.[0]?.text || '[]';
    const parsed = JSON.parse(rawText);
    if (Array.isArray(parsed) && parsed.length === chunk.length) {
      return parsed.map(t => String(t).trim());
    }
  } catch (e) {
    console.warn('Gemini JSON parse failed:', e);
  }
  return null;
}

function translateSentencesWithGemini_(sentences) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return {
      translations: sentences.map(s => LanguageApp.translate(s, 'ko', 'ja')),
      engine: 'google'
    };
  }

  // 長い記事でも要素数がずれないよう、40文ずつに分けて翻訳する
  const translations = [];
  let usedGemini = false;
  for (let start = 0; start < sentences.length; start += 40) {
    const chunk = sentences.slice(start, start + 40);
    let chunkTranslations = translateChunkWithGemini_(chunk, start === 0, 0);

    // 韓国語のまま返ってきたら、言い方を変えてもう一度AIに頼む（Google翻訳には落とさない）
    if (chunkTranslations && chunkTranslations.some(t => hangulRatio_(t) > 0.3)) {
      const retry = translateChunkWithGemini_(chunk, start === 0, 1);
      if (retry) chunkTranslations = retry;
    }
    // それでも韓国語が残る文だけ、1文ずつAIに頼み直す
    if (chunkTranslations) {
      chunkTranslations = chunkTranslations.map((t, i) => {
        if (hangulRatio_(t) <= 0.3) return t;
        const single = translateChunkWithGemini_([chunk[i]], false, 1);
        return single && hangulRatio_(single[0]) <= 0.3 ? single[0] : t;
      });
      usedGemini = true;
    }

    if (!chunkTranslations) {
      // AI自体が応答しない場合のみGoogle翻訳で代用する
      chunkTranslations = chunk.map(s => LanguageApp.translate(s, 'ko', 'ja'));
    }
    translations.push(...chunkTranslations);
  }
  return { translations, engine: usedGemini ? 'gemini' : 'google' };
}

function explainSentenceWithGemini_(sentence, contextJa) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return { vocab: [], grammar: ['APIキー未設定のため解説を生成できません。'] };
  }

  const prompt = [
    '以下の韓国語の文について、日本語話者の韓国語学習者（TOPIK 4級程度）向けに解説してください。',
    '学習者はTOPIK 3〜4級程度で、基本単語と基礎文法は分かります。知りたいのは、TOPIK 3〜4級以上の単語・表現と、見落としやすい文法・語尾のニュアンスです。5〜6級の難しいものだけでなく、3〜4級でも紛らわしいものや定着していない可能性があるものは含めてください。',
    '韓国語と日本語は語順がほぼ同じなので、文構造の分解は原則として不要です。',
    '',
    '条件:',
    '・語彙・表現（vocab）: TOPIK 3〜4級以上（5〜6級やニュース特有のものを含む）の単語・漢字語・慣用表現・コロケーション（語の組み合わせ）を中心に5〜9個ピックアップし、この文脈に合う意味を書くこと。動詞や形容詞は、単体ではなく「〜을/를 요구하다」「〜에 나서다」のように、文中で実際に使われている形で取り上げること。',
    '・語彙・表現: 次のものは取り上げないこと。カタカナで意味が明らかな外来語（에이전트、데이터、토큰など）、TOPIK 1〜2級の基本単語、数字・日付、読み方が明らかな固有名詞。難しい語が少ない文では、易しい語で数を埋めず、項目数を減らすこと。',
    '・語彙・表現: 漢字語には対応する漢字を添えること（例: 「갈등(葛藤): 葛藤、対立」）。日本語と意味や使い方がずれる場合は、そのずれを短く書くこと。',
    '・語彙・表現: 2語以上で1つの意味になる表現は、まず表現全体の意味を書くこと。難しい構成語がある場合だけ、その語単体の意味も括弧で添えること。',
    '・語尾・文法（grammar）: 文全体を走査し、TOPIK 3〜4級以上で学習者が見落としやすいものを2〜4項目取り上げること。3〜4級の語尾でも、ニュアンスや使い分けが紛らわしいものは含めること。連結語尾（-는데、-면서、-자마자、-을수록、-는 바람에、-기 위해など）、文末語尾のニュアンス（-답니다、-거든요、-대요、-ㄹ까요、-죠など）、引用・伝聞（-다고 하다、-는다고、-냐고など）、推量・意志（-(으)ㄹ 테니、-(으)ㄹ게요、-겠-など）、尊敬表現、受け身・使役（-아/어지다、-게 되다、-시키다など）、アスペクト（-고 있다、-아/어 있다、-아/어 버리다など）を優先すること。',
    '・語尾・文法: 各項目は「形: 意味とニュアンス」の形で、この文でどう使われているかを1〜2文で書くこと。似た表現との違いが大事な場合は短く触れること。',
    '・語尾・文法: 次のような基礎的なものは説明しないこと。基本助詞（은/는、이/가、을/를、에、에서、으로など）、単純な過去形、-지만、-고、-아/어서（単純な理由・順序）、-(으)면、-(으)려고、-아/어야 하다、-ㄹ 수 있다、-고 싶다など、TOPIK 2級程度までの文法。ただし意味の取り方に影響する場合は例外とする。',
    '・文構造の分解はしないこと。主語の省略や長い修飾で意味を取り違えそうな場合だけ、grammarの最後に1行で短く触れてよい。',
    '・全体を短くすること。vocabは各1行、grammarは各1〜2文まで。冗長な前置きや挨拶は不要。',
    '・語彙と文法で同じ内容を繰り返さないこと。',
    '・引用する韓国語の範囲は、元の文に実際に現れる語句と一致させること。存在しない語句を補って引用しないこと。',
    '・JSONのみを返す: {"vocab":["語句: 意味"],"grammar":["語尾・文法のポイント"]}',
    '韓国語の文: ' + sentence,
    contextJa ? '参考和訳: ' + contextJa : ''
  ].filter(Boolean).join('\n');

  let lastReason = '不明なエラー';
  for (let attempt = 1; attempt <= 2; attempt++) {
    const res = callGemini_(prompt);
    if (!res) break;
    const status = res.getResponseCode();
    const rawBody = res.getContentText() || '';
    if (status === 200) {
      try {
        const data = JSON.parse(rawBody);
        const candidate = data.candidates?.[0];
        const finishReason = candidate?.finishReason || '';
        const rawText = candidate?.content?.parts?.[0]?.text || '';
        if (!rawText) {
          lastReason = '空レスポンス' + (finishReason ? ' (' + finishReason + ')' : '');
        } else {
          const jsonMatch = rawText.match(/\{[\s\S]*\}/);
          const parsed = JSON.parse(jsonMatch ? jsonMatch[0] : rawText);
          return {
            vocab: Array.isArray(parsed.vocab) ? parsed.vocab.map(String) : [],
            grammar: Array.isArray(parsed.grammar)
              ? parsed.grammar.map(String)
              : (parsed.grammar ? [String(parsed.grammar)] : [])
          };
        }
      } catch (e) {
        lastReason = 'JSON解析失敗: ' + e.message;
        console.warn('Explain JSON parse failed:', e);
      }
    } else {
      lastReason = 'HTTP ' + status;
      console.warn('Explain HTTP error:', status, rawBody);
    }
    if (attempt < 2) Utilities.sleep(800 * attempt);
  }
  return { vocab: [], grammar: ['解説の取得に失敗しました。（' + lastReason + '）'] };
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
