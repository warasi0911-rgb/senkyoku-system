# senkyoku-system 開発・改修ルール

## 1. 全体構成
- フロントエンド: Firebase Hosting (`https://senkyoku-system.web.app`, Project ID: `senkyoku-system`)
  - GitHub `main` ブランチへの Push で GitHub Actions (`.github/workflows/firebase-deploy.yml`) が自動デプロイ
- バックエンド / API: Google Apps Script（`gas/` 配下、`clasp` 同期）
- 正本DB・運営画面: Googleスプレッドシート 1ファイル（Firestoreは撤廃済みのため再導入しない）

## 2. スプレッドシート保護ルール（絶対厳守）
- `Settings` タブ（縦型 Key-Value）: `round_id` は **B2セル固定**（`Handoff` タブが `$B$2` 参照しているため行・列を絶対に動かさない）
- `Submissions` タブ（全35列・追記専用）:
  - **A〜AA列（1〜27列）**: システム追記領域
  - **AB〜AI列（28〜35列）**: 運営編集領域（投票希望数, 投票率, 次回持越[AD列], レビューメモ, 採否・配置[AF列], 確定区分, 確定費用, 楽譜係メモ）→ **コードからの上書き禁止**
- `Songs`（15列）: 既存曲は空欄のみ安全自動補完
- `History`（7列）: 演奏会Noは1以上の半角整数のみ直近N回（`exclude_recent_n`）判定対象
- `Program`（A〜O表示＋P・Q非表示補助列）: プルダウン選択＋自動集計シミュレーション用。複製（`Program_案B` 等）で複数案作成、`Program比較` タブで横並び比較＆☑️投票対象絞り込み、決定時のみメニュー確認付きで `Submissions` AF列へ反映。団員閲覧専用 `program.html`（`show_program_voting_link=TRUE` 時のみ公開）と、選曲委員専用 `committee.html?key=<committee_passcode>`（双方向編集・保存・衝突検知付き）に分離
- `Handoff`（11列）: FILTER数式を維持する
- 外部参照（`owned_sheet_url` / `members_sheet_url`）: `openById` ＋ `CacheService` 25,000文字分割キャッシュを維持する

## 3. 確定ビジネスロジック
- ジャンル（6種統一）:
  - 第1部系: `吹奏楽曲`, `オケ編曲`
  - 第2部系: `ポップス`, `映画・ミュージカル音楽`, `テレビ音楽`, `アニメ・ゲーム`
- 区分: `購入`, `レンタル`, `所蔵（既存）`, `個人所有`, `不明・要確認`（`所蔵（既存）`・`個人所有` は概算費用自動 `0`）
- 演奏時間: `hh:mm:ss` 自動整形（0秒はエラー）、表示形式 `[h]:mm:ss`、**GAS読取は `getDisplayValues()` 固定**
- 投稿者紐付け・排他制御: 名前（NFKC＋空白除去＋小文字、PIN不要）、`LockService` 排他制御、`clientRequestId` 二重送信防止、論理削除による取り下げ・出し直し（持越し曲は個人枠非消費）

## 4. 作業方針
- 変更前に対象ファイルと影響範囲を簡潔に説明すること
- スプレッドシートの列順序・既存キー名・APIレスポンス形式を勝手に変更しないこと
- `gas/` を編集したら `clasp push`、フロントエンドはローカル確認後に `git push` する前提で作業すること
- 仕様変更・機能追加・メニュー変更・シート構成変更を行った際は、以下の運用マニュアル（Google ドキュメント）と右サイドバーガイド（`gas/GuideSidebar.html`）も合わせて最新状態へ更新すること（未解決コメントがある場合は上書き前に確認すること）
  - 運用マニュアル Google ドキュメントID: `1I6TBcn84OOdKoFoVI4ynKzisO0bXzeXJOIE3Dn-kBOw`
  - URL: `https://docs.google.com/document/d/1I6TBcn84OOdKoFoVI4ynKzisO0bXzeXJOIE3Dn-kBOw/edit`
