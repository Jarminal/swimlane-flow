# swimlane-flow

**チャットで業務を話すと、あとから直せる PowerPoint の業務フロー図（スイムレーン図）になる** AI エージェント用のスキルです。

IT・業務コンサルティング会社の[株式会社Jarminal](https://www.jarminal.com/)が作り、公開しています。「担当が変わるとき、受け手はどう知るのか」「入口は1つだけか」といった、業務整理で抜けやすい点を AI が先に聞きます。

![チャットで質問に答えると業務フロー図ができ、PowerPoint で箱を動かすと矢印も付いてくる様子](docs/demo.gif)

*業務は架空です。やりとりは実際の応答を短くまとめ、待ち時間を省いています。*

記号や書き方の見本です。

![手本の図（架空の会社の「資料請求から提案まで」）](docs/example.png)

**[この図の PowerPoint をダウンロード](https://github.com/Jarminal/swimlane-flow/releases/latest/download/lead-to-proposal.pptx)** して、図形を動かしてみてください。矢印が付いてきます。

## すぐに使う

```bash
npx skills add Jarminal/swimlane-flow
```

入れたら、エージェントに「経費精算の業務フローをパワポで作って」と頼みます。[Agent Skills](https://agentskills.io/specification) の標準形式なので、Claude Code・Codex・Antigravity などで同じものを使えます。

## 特徴

- **編集できる pptx。** 枠は表、矢印は図形に結合したコネクタ、図形にはすべて名前が付いています。画像にはしないので、PowerPoint でそのまま直せます。
- **コンサルの業務整理で使う記法。**
  - 作業は3種類で描き分けます: 手作業・端末操作・自動処理
  - システムは3種類で描き分けます: DB・アプリ・ファイル保管
  - CRUD 付きのデータ線、システム連携、メール記号、帳票、判断、別ページへの結合子が使えます
  - 凡例は、使った記号だけを自動で描きます
- **ヒアリングから始める。** 利用者は質問に答えるだけで済みます。担当が変わる所ごとに「受け手はどう知るか」が抜けないよう、手順表の段階で確かめます。
- **自動の検査。** 文字のはみ出し、図形の重なり、線の突き抜け、流れの途切れ、判断のラベル抜け、記法の誤りなど、約30項目を検査します。
- **ヘッダ表は自由。** 会社や案件のフォーマットに合わせて、項目と行数を変えられます。

## 動作環境

| 使う場所 | 確認の状況 |
|---|---|
| Claude Code | 動作確認済み |
| Codex | 動作確認済み |
| Antigravity | 動作確認済み |

- Python 3.10 以上が必要です。`uv` があれば、依存する python-pptx と PyYAML は自動で入ります。`uv` がなければ `pip install python-pptx pyyaml` で入れてください。
- 生成した図を PNG にして確認するには、Windows と PowerPoint が必要です（`scripts/render.ps1`）。ほかの環境でも pptx の生成と自動の検査はできます。
- 中位以上のモデルを勧めます。作者の検証では、Claude Sonnet・GPT-6.1 Terra 以上なら実用になりました。小さいモデルは、合意した手順やページ割りを守れないことがあります。

## インストール

`npx skills add Jarminal/swimlane-flow` を実行し、使うツールを選びます（Node.js が必要です）。

手で入れるときは、このリポジトリを `swimlane-flow` という名前のまま、使うツールのスキル用フォルダに置きます。

| ツール | 自分の全プロジェクトで使う | 1つのプロジェクトだけで使う |
|---|---|---|
| Codex、Antigravity | `~/.agents/skills/swimlane-flow` | `.agents/skills/swimlane-flow` |
| Claude Code | `~/.claude/skills/swimlane-flow` | `.claude/skills/swimlane-flow` |

```bash
# Codex、Antigravity
git clone https://github.com/Jarminal/swimlane-flow ~/.agents/skills/swimlane-flow
# Claude Code
git clone https://github.com/Jarminal/swimlane-flow ~/.claude/skills/swimlane-flow
```

ほかの Agent Skills 対応ツールでは、そのツールのスキル用フォルダに置いてください。

## 使い方

エージェントに、次のように頼みます。

- 「経費精算の業務フロー（現状）をパワポで作って」
- 「この議事録から受注業務の To-Be フローをスイムレーンで描いて」
- 「この業務フロー図を見直して、直した版を作って」（既存の図の画像や pptx を渡す）

エージェントがヒアリングの質問を出します。番号で答えると、手順表で確認したあと、pptx と確認用の PNG ができます。

YAML を自分で書いて、コマンドだけで図にすることもできます（[uv](https://docs.astral.sh/uv/) が必要です）。

```bash
uvx --from git+https://github.com/Jarminal/swimlane-flow swimlane-flow 業務.yaml -o 業務.pptx
```

Windows と PowerPoint があれば、PNG に書き出せます。

```bash
powershell -ExecutionPolicy Bypass -File scripts/render.ps1 -Pptx 業務.pptx
```

YAML の書き方は [references/spec-format.md](references/spec-format.md) にあります。業務フローの書き方の原則は [references/flow-rules.md](references/flow-rules.md) にあります。

## 構成

```
SKILL.md                 エージェントが読む手順（ヒアリング → 手順表 → YAML → 生成・検査 → 渡す）
references/              YAML の書き方、業務フローの原則と記法
examples/                手本の YAML（架空の業務）
scripts/swimlane.py      YAML から pptx を生成し、検査する
scripts/render.ps1       PNG に書き出す（Windows + PowerPoint）
```

## 既知の制約

- 1ページの目安は、図形20個・レーン6本までです。超えるときは、フェーズの切れ目でページを分けます。
- 会社のテンプレートの流用（`--template`）は未検証です。

## 不具合の報告・ご相談

- 不具合や要望は [Issues](https://github.com/Jarminal/swimlane-flow/issues) へお寄せください。公開の場なので、実在の会社名や業務の内容は書かず、架空の例に置き換えてください。
- 業務整理やシステム導入のご相談は、[株式会社Jarminal のお問い合わせ](https://www.jarminal.com/#contact)で承ります。

## ライセンス

[MIT License](LICENSE)

生成時に使う python-pptx と PyYAML も MIT License です（同梱はしていません）。

---

## English summary

**swimlane-flow** is an Agent Skill by [Jarminal Co., Ltd.](https://www.jarminal.com/), an IT and business consulting firm in Japan. It turns a business process into an editable PowerPoint swimlane diagram (lanes for roles, columns for phases).

How it works:
1. The agent interviews the user in chat.
2. It confirms a step table with the user.
3. It writes a YAML spec.
4. It generates the `.pptx` with `scripts/swimlane.py`, which also checks layout and notation automatically.

Every shape is a native PowerPoint object (tables, glued connectors, named shapes), so the diagram stays editable. It follows the standard Agent Skills format and has been tested with Claude Code, Codex and Antigravity. The skill's instructions and messages are in Japanese. MIT License.
