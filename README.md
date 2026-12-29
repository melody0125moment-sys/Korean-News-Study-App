# 어린이조선일보 Study App

BBC News Study App と同じ作りの、韓国語ニュース学習アプリ。
어린이조선일보（https://www.chosun.com/kid/ ）の記事URLを登録すると、
本文を1文ずつに分け、Gemini で日本語訳してスプレッドシートに保存する。
各文の日本語訳の開閉、ブックマーク、学習日の記録、カレンダー表示、
「解説を見る」（語彙・表現と語尾・文法を中心にシンプルに解説）ができる。

## 構成

- フロント: このリポジトリの `index.html` / `css/` / `js/`（GitHub Pages）
- バックエンド: `gas/code.gs` をスプレッドシートに紐付けた Apps Script としてデプロイ
- データ: Google スプレッドシート
  - `articles`（id, ko_url, title, status, ko_sentences, ja_sentences, created_at, note, title_ja, published_at, studied_at）
  - `explanations`（解説キャッシュ）
  - `bookmarks`（ブックマーク）

## セットアップ

1. スプレッドシートを開き、「拡張機能 > Apps Script」を開く
2. `gas/code.gs` の中身を全体に貼り付けて保存する
3. Apps Script の「プロジェクトの設定 > スクリプトプロパティ」に
   `GEMINI_API_KEY` を追加する（BBCアプリと同じキーでよい）
4. 「デプロイ > 新しいデプロイ > ウェブアプリ」で、
   実行ユーザーは自分、アクセスできるユーザーは全員にしてデプロイする
5. 発行されたウェブアプリURLを、アプリ画面の「手動入力」の中の
   「GAS WebアプリURL」欄に入れて保存する（端末ごとに初回のみ）

GASのURLは公開リポジトリには書かず、各端末のブラウザにだけ保存する。

## 解説の方針

韓国語と日本語は語順がほぼ同じなので、文構造の分解は原則しない。
学習者はTOPIK 3〜4級レベルのため、単語・表現はそれより上の
難しめのものを中心に取り上げ（漢字語には対応漢字を添える）、
語尾・連結語尾などの文法ポイントとあわせて短く解説する。AIはBBCアプリと同じ
Gemini（gemini-3.5-flash-lite）を使う。
