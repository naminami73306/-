# 購入予定ライブラリ

日本語で読める本（邦訳書＋日本語原著）の定期選書と、その中から選んだ本の記録。

| 部品 | 場所 | 役割 |
|---|---|---|
| 選書スキル | `.claude/skills/japanese-book-recommendation/SKILL.md` | ライブラリを読み、5冊を検証して `books` に status=new で登録 |
| ライブラリアプリ | `library-app/index.html` → https://claude.ai/artifact/AyePc1dNkVMouGa8Remtrg | 新着から 購入予定／見送り を選び、購入済・読了まで記録 |
| 定期実行 | claude.ai の scheduled task（週1回） | スキルを呼び、選書結果をアプリのDBへ書き込む |

データはアプリ（Artifact）のDBにあり、このリポジトリには入っていない。スキーマは SKILL.md の「データモデル」を参照。

ループの構造：選書 → 人間が判断（購入予定・見送り理由） → 次回の選書が判断を読み込む。
見送り理由は次回の負のシグナルになるので、短くても書くと精度が上がる。
