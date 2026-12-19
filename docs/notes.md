# 作業ノート

判断の経緯と作業ログ（日付つき）。方針・ルールは AGENTS.md。

## 2026-12-19 AGENTS.md等を追加

- Opuさんの方針（LTLの全リポジトリにそろえる、黙って足して報告）で、スキル ltl-repo-agent-setup のひな形を入れた。アプリの動きは変えていない。販売・更新は 2026-12-10 に終えているが、AIが誤って手を入れないための守りとして入れた。
- AGENTS.md・CLAUDE.md（`@AGENTS.md` と記録ルール）・.claude/settings.json（main への push・マージ・消すと戻せない git 操作を止める）を新設。
- scripts/check.sh: `python -m pytest -v -rs tests`。CI（ci.yml の test ジョブ）のテストの行を check.sh に置き換えた。pip-audit はそのまま。
- 部品は requirements.txt で `==` 固定（更新終了）。ハッシュ固定はしていない。
- 残り: build-msix.yml は exe と MSIX を Actions の成果物に残す（日数の指定がなく、既定の90日）。公開リポジトリなので、ログインした人なら誰でも落とせる。直すかは未定。
