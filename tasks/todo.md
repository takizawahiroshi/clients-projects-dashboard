# tasks/todo.md — 実装チェックリスト

> タスク着手時に追記、完了時に `[x]` に変更する。

---

## 2026-04-04 Claude Code 設定ファイル整備

### ゴール
Claude Code で `/plan` `/review` 等のスラッシュコマンドが使えるようにする。

### タスク一覧
- [x] `.claude/settings.json` の作成
- [x] `.claude/rules/coding.md` の作成
- [x] `.claude/rules/review.md` の作成
- [x] `.claude/skills/update-check.md` の作成
- [x] `.claude/skills/plan.md` の作成
- [x] `.claude/skills/review.md` の作成
- [x] `.claude/skills/lesson.md` の作成
- [x] `.claude/skills/wrap-up.md` の作成
- [x] `MEMORY.md` の初期化
- [x] `tasks/todo.md` の初期化（本ファイル）
- [x] `tasks/lessons.md` の初期化

### 完了条件
- `.claude/` 配下に全ファイルが揃っている
- `MEMORY.md` に v4 の行番号マッピングが記録されている

---

## 残タスク（NEXT_TASKS.md 🟡中 より）

- [ ] `顧客課題診断ダッシュボード_v4.xlsx` を Excel 実機で開いて数式動作確認
- [ ] `pack.py` の動作確認（v4 向けに更新が必要か確認）
- [ ] `02_実行手順.md` を v4 の行番号・手順に合わせて更新
- [ ] `git-memento` の存在確認・初期化
