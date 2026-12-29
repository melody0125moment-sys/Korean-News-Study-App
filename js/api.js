const GAS_URL_STORAGE_KEY = 'kid_chosun_gas_url_v1';

// GASのURLは公開リポジトリに書かず、この端末のブラウザにだけ保存する。
export function getGasUrl() {
  try {
    return String(localStorage.getItem(GAS_URL_STORAGE_KEY) || '').trim();
  } catch (_) {
    return '';
  }
}

export function setGasUrl(url) {
  try {
    const value = String(url || '').trim();
    if (value) localStorage.setItem(GAS_URL_STORAGE_KEY, value);
    else localStorage.removeItem(GAS_URL_STORAGE_KEY);
  } catch (_) {}
}

async function postGas(payload) {
  const gasUrl = getGasUrl();
  if (!gasUrl) throw new Error('GAS WebアプリURLが未設定です');
  const res = await fetch(gasUrl, {
    method: 'POST',
    // GAS WebアプリのCORS制限を避けるため text/plain でJSON文字列を送信
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(payload)
  });
  return res.json();
}

export async function fetchArticles() {
  const gasUrl = getGasUrl();
  const res = await fetch(`${gasUrl}${gasUrl.includes('?') ? '&' : '?'}action=list`);
  return res.json();
}

export function createArticle(payload) {
  return postGas({ action: 'create', ...payload });
}

export function explainSentence({ articleId, sentenceIndex, sentence, contextJa }) {
  return postGas({
    action: 'explain_sentence',
    article_id: articleId,
    sentence_index: sentenceIndex,
    sentence,
    context_ja: contextJa
  });
}

export function updateStudyDate(id, studiedAt) {
  return postGas({
    action: 'update_study_date',
    id,
    studied_at: studiedAt
  });
}

export function deleteArticle(id) {
  return postGas({
    action: 'delete',
    id
  });
}
