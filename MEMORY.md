# MEMORY.md — AIメモ帳

> Claude が学んだことを蓄積するファイル。毎セッション更新する。

---

## アップデート確認記録

```
update_checker_last_run: 未実行
```

---

## プロジェクト固有の知識

### 顧客課題診断ダッシュボード（確定情報）

**xlsx 行番号マッピング（v4 確定）**
```
集客課題:             C11:C15（5項目）
転換課題:             C17:C21（5項目）
分析・戦略課題:       C23:C32（10項目 ← v4で拡張）
運用課題:             C34:C38（5項目）
ブランド・コンテンツ: C40:C44（5項目）
保有データ入力列:     D47:D51
```

**スクリプト構成**
- `create_dashboard.py` → `analysis_dashboard.xlsx` を生成
- `add_dashboard_sheet.py` → ダッシュボードシートを追加、`analysis_dashboard_with_dashboard.xlsx` を生成
- `recalc.py` → LibreOffice で数式再計算、`total_errors: 0` を確認してから完了とする

**HTMLアプリ**
- `顧客課題診断アプリ_v5.html` が最新
- `file://` で開く場合、外部APIは CORS でブロックされるため使用不可
- 提案書生成は `buildProposal()` 関数でローカル生成する方式に変更済み

---

## セッション記録

| 日時 | 成果 |
|---|---|
| 2026-04-04 | v4 xlsx 生成（数式エラー0件）、CLAUDE.md 整理、NEXT_TASKS.md 作成 |
| 2026-04-04 | 顧客課題診断アプリ v5.html 作成（提案書自動生成機能追加、CORS修正） |
| 2026-04-04 | .claude/ 設定ファイル群・スラッシュコマンド・必須ファイルを一括整備 |
| 2026-04-04 | xlsx v4 プログラム検証完了（構造・数式・入力シミュレーション全PASS） |
| 2026-04-04 | スラッシュコマンド全5本ドライラン完了・update-check 実URL取得確認 |

---

## 繰り返しミスのパターン（lessons.md より抜粋）

- `file://` から外部 API を fetch すると CORS エラーになる → ローカル生成方式に切り替える
- 行番号変更時は `create_dashboard.py` と `add_dashboard_sheet.py` を**必ずセットで**更新する
- 出力形式はユーザーに確認してから作る（JSX/HTML など）
