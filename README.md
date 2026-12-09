# IPL標準フロー v1.2

事業部門（SBU）・研究開発部門の一人ひとりが、**自分で IPランドスケープ（IPL）を進められるようにする**ための手順書一式です。
STEP の名前と番号は、社内で共有するフロー図（2026-11-13 版：STEP0 お題設定 〜 STEP8 依頼者が意思決定）に合わせています。発明塾の手法（エッジ情報・ファーストユーザー・企画骨子・課題‐解決ロジックツリー・仮説を持ち込むヒアリングなど）は、各 STEP の中のやり方として使っています。

- 版：v1.2（2026-11-13）たたき台・社内レビュー前
- 体制の想定：2026年度は IPL担当が手順書を使って伴走し、2027年度からは手順書を読み込んだ AIエージェントとチャットしながら進める

## 利用者（事業・研究の担当者）が読むもの

| 順 | ファイル | 中身 |
| --- | --- | --- |
| 1 | [docs/00_はじめに.md](docs/00_はじめに.md) | このフローは誰のためか、なぜ自分でやるのか、誰に相談するか |
| 2 | [docs/01_全体像.md](docs/01_全体像.md) | STEP0〜8 の流れ、戻るタイミング、目的別に飛ばしてよい STEP |
| 2-2 | [docs/02_4つの基準.md](docs/02_4つの基準.md) | 売れる・勝てる・儲かる・できそうで、仮説から検証・判断までつなぐ。目的別（顧客・市場の探索、出願の戦略など）の読み替え |
| 3 | [docs/steps/](docs/steps/) | STEP ごとの手順書（今いる STEP だけ読めばよい） |
| 4 | [templates/](templates/) | 各 STEP で埋めるひな形 |

| STEP | 手順書 |
| --- | --- |
| 0 お題設定 | [STEP0_お題設定.md](docs/steps/STEP0_お題設定.md) |
| 1 顧客価値仮説（売れる） | [STEP1_顧客価値仮説.md](docs/steps/STEP1_顧客価値仮説.md) |
| 2 事業仮説（勝てる・儲かる） | [STEP2_事業仮説.md](docs/steps/STEP2_事業仮説.md) |
| 3 調査目的設定 | [STEP3_調査目的設定.md](docs/steps/STEP3_調査目的設定.md) |
| 4 調査設計 | [STEP4_調査設計.md](docs/steps/STEP4_調査設計.md) |
| 5 情報探索 | [STEP5_情報探索.md](docs/steps/STEP5_情報探索.md) |
| 6 構造化・分析 | [STEP6_構造化・分析.md](docs/steps/STEP6_構造化・分析.md) |
| 7 仮説検証・反証 | [STEP7_仮説検証・反証.md](docs/steps/STEP7_仮説検証・反証.md) |
| 8 依頼者が意思決定（振り返りを含む） | [STEP8_意思決定.md](docs/steps/STEP8_意思決定.md) |

## 標準化チーム・IPL担当が読むもの

| ファイル | 中身 |
| --- | --- |
| [docs/90_発明塾手法との対応.md](docs/90_発明塾手法との対応.md) | 発明塾の言葉・考え方と STEP の対応 |
| [docs/91_呼び方の決め方.md](docs/91_呼び方の決め方.md) | 2026-11-13 版フローの評価（残す点・補う点）と、STEP名を社内のフロー図に合わせる理由 |
| [docs/92_フロー検証の進め方.md](docs/92_フロー検証の進め方.md) | フローが正しいかを確かめる6つの検証と、v1.1 での実施結果 |
| [docs/93_体制・品質・蓄積の論点.md](docs/93_体制・品質・蓄積の論点.md) | 品質の保ち方、知見のため方、社内の他の取り組みとの連携の案 |
| [docs/95_AIの品質を保つ仕組み.md](docs/95_AIの品質を保つ仕組み.md) | AIの回答の品質を5つの層で保つ仕組み（テストセット、チェック役、月次の点検） |
| [docs/96_知見を回収して標準フローに戻す仕組み.md](docs/96_知見を回収して標準フローに戻す仕組み.md) | IPL担当の相談ログから標準フローを改訂する流れ |
| [docs/99_出典と改訂履歴.md](docs/99_出典と改訂履歴.md) | 出典へのアクセス経路、変更点、未確認事項 |
| [tools/check_flow.py](tools/check_flow.py) | 手順書の構造チェック（`python3 tools/check_flow.py`） |
| [sharing/](sharing/) | SharePoint 構成案、動画シリーズ構成案 |
| [copilot-studio/](copilot-studio/) | エージェントの指示文、ナレッジ設計、会話の入口、テスト質問 |

## 配布用ファイル（Office）

| ファイル | 用途 | 作り方 |
| --- | --- | --- |
| [deliverables/IPL標準フロー_説明資料_v1.2.pptx](deliverables/IPL標準フロー_説明資料_v1.2.pptx) | 説明会用のスライド（23枚、発表者メモ付き）。4枚目がフローチャートの正本 | tools/build/deck.js → tools/build/flow.py |
| [deliverables/IPL標準フロー_IPLメンバー向け紹介_v1.2.pptx](deliverables/IPL標準フロー_IPLメンバー向け紹介_v1.2.pptx) | IPLメンバーへの紹介資料（13枚）。考え方、IPL担当の役割、調査のルール、AIエージェント、お願いと予定 | tools/build/deck_ipl_members.js（pptxgenjs が必要） |
| [deliverables/IPL事例カード_テンプレート_v1.0.pptx](deliverables/IPL事例カード_テンプレート_v1.0.pptx) | IPL案件を1枚で振り返る事例カード（書き方とルール、空のカード、架空の記入例の3枚） | tools/build/deck_case_card.js（pptxgenjs が必要） |
| [deliverables/IPL標準フロー_手順書_公開版_v1.2.docx](deliverables/IPL標準フロー_手順書_公開版_v1.2.docx) | **公開用**の手順書（利用者向けだけ）。本文では参考資料の名前を出さず、根拠は巻末の「参考資料」にまとめる。目次・ページ番号つき | tools/build/build_public_manual.py |
| [deliverables/IPL標準フロー_手順書_v1.2.docx](deliverables/IPL標準フロー_手順書_v1.2.docx) | 文書として残す手順書（第1部 利用者向け、第2部 付録）。SharePoint・Copilot Studio のナレッジにも使える | tools/build/build_manual.py |
| [deliverables/IPL標準フロー_ワークシート集_v1.2.xlsx](deliverables/IPL標準フロー_ワークシート集_v1.2.xlsx) | 各STEPで記入するシート（22シート、選択リスト付き）。案件ごとにコピーして使う | tools/build/workbook.py |
| [deliverables/IPL標準フロー_ワークシート集_公開版_v1.2.xlsx](deliverables/IPL標準フロー_ワークシート集_公開版_v1.2.xlsx) | **公開用**のワークシート集（21シート）。標準化チーム用の「15_フロー検証チェックリスト」を外したもの | tools/build/workbook.py --public |
| [deliverables/IPL標準フロー_修正リスト.xlsx](deliverables/IPL標準フロー_修正リスト.xlsx) | 手順書などへの修正案を誰でも書き込める一覧（SharePoint に置いて共同編集）。判断結果と理由を残し、同じ議論のくり返しを防ぐ | tools/build/revision_list.py |
| [deliverables/IPL標準フロー_推進計画_2026年度.xlsx](deliverables/IPL標準フロー_推進計画_2026年度.xlsx) | 今年度末までの推進計画（週単位のガントチャート）、マイルストーンと進める条件、ヒアリング計画と質問、リスク | tools/build/plan.py |
| [deliverables/IPL標準フロー_IPL担当_相談ログ.xlsx](deliverables/IPL標準フロー_IPL担当_相談ログ.xlsx) | IPL担当が受けた相談の記録とSTEP別の自動集計（知見の回収用） | tools/build/consult_log.py |
| [deliverables/IPL標準フロー_フローチャート_v1.2.png](deliverables/IPL標準フロー_フローチャート_v1.2.png) | フローチャートの画像（Word・SharePointページ貼り付け用） | スライド4枚目を書き出し |

ツールの使い分け：説明と図は PowerPoint、読んで残す手順書は Word、記入して使うものは Excel。フローチャートは PowerPoint の図形とコネクタで描いてあり、進む線（実線）は箱に結び付いているので、箱を動かすと線が追従する。戻る線（点線）は自由線のため、箱を動かしたら手で直す。

Word の目次は、ファイルを開いたときに「フィールドを更新しますか」と聞かれたら「はい」を選ぶと表示される（または目次を右クリック →「フィールドの更新」）。

## 使う前の注意

1. 発明塾（TechnoProducer 株式会社）の資料には「無断引用・複製・編集・配布を禁じる」旨の表示があります。本手順書は考え方を自分の言葉で組み込んだもので、原資料の文章・図は転載していません。それでも、社内で広く共有する前と Copilot Studio のナレッジに入れる前に、利用条件を確認してください（docs/99 の U1）。
2. AI は社内のもの（Copilot、社内専用のAIツール）を使います。公開された特許リスト・公報は入れてかまいません。出願前の発明や社外秘の情報は、入力する前に社内規程で入力してよいか確認してください。
3. 本フローは個別製品の FTO（他社特許を侵害せずに実施できるかの判断）を代わりに行うものではありません。
