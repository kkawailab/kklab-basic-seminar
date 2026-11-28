#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1"]
# ///
"""オプトインとオプトアウトのワークシートと最終課題を、1つの原稿から3つの形式で書き出す。

  opt-in-out-worksheet.tex   LuaLaTeX の原稿（preamble.tex を読み込む。PDF は make で組む）
  opt-in-out-worksheet.md    Markdown 版（テキストエディタなどで記入する用）
  opt-in-out-worksheet.docx  Word 版（Word に直接入力する用）
  opt-in-out-worksheet-answers.{tex,md,docx}   模範解答・記入例版（教員用）。解答は ANSWERS と ESSAY

原稿はこのファイルの DOC（ブロックの並び）。内容を直すときは DOC だけを直して実行する。

  uv run build.py                 両方の版を3形式すべて
  uv run build.py tex md          指定した形式だけ
  uv run build.py answers         模範解答・記入例版だけ（記入用だけなら sheet）

文字列の中では **太字** と改行（\\n、表のセル内だけ）が使える。
表のセルを空文字列にすると記入欄になる。
"""
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
NAME = "opt-in-out-worksheet"
TITLE = "オプトインとオプトアウト　ワークシートと最終課題"
SUBTITLE = "実例で学ぶ　→　分析の型を身につける　→　自分の経験を分析する"
FOOTER = "オプトインとオプトアウト　ワークシートと最終課題"
AUTHOR = "河合 勝彦"
ANS = False          # True のあいだは模範解答・記入例版を書き出す（main が切り替える）
ANS_SUBTITLE = "教員用　模範解答・記入例"
ANS_MARK = "（模範解答・記入例）"
ANS_NOTE = ("色のついた文字が解答・記入例である。ワーク1とワーク2は答えが一つに決まる。"
            "ワーク4〜6と最終課題（下書きメモ、エッセイ）は一例であり、理由が通っていれば別の答えもありうる。"
            "エッセイの記入例は、架空の学生の経験として書いたものである。")


class Ans(str):
    """解答・記入例として入れた文字列（各形式で色や書体を変える）。"""


def out_name():
    return NAME + ("-answers" if ANS else "")

STEPS_Q = [
    ("1　構造", "設計者は誰か。本人が何もしないとどうなるか。オプトインとオプトアウトのどちらか"),
    ("2　動かない理由", "初期設定のままになる人は、なぜ動かないのか（手間、不注意、先延ばしなど）"),
    ("3　利害", "初期設定のままの人が多いと、誰が得をし、誰が損をするか。取りこぼしや不本意な参加は起きるか"),
    ("4　評価と改善", "三つの問い（①多くの利用者の利益に合っているか　②同じ手間で戻せるか　③気づけるか）に"
                      "○△×と根拠で答える。直すならどこか"),
]

# ------------------------------------------------------------
# 原稿
#   ("part", 色, ラベル, 題, 改ページ)   True=改ページ、"flow"=PDF では続けて組む（Word では改ページ）、False=続ける
#   ("h", ラベル, 題, 必要な高さmm)      ワークの見出し
#   ("p", 文) / ("instr", 文)            本文 / 指示文
#   ("note", 見出し, [項目] または 文)   色つきの囲み
#   ("case", 題, [(項目, 文)])           実例カード
#   ("table", {cols, head, rows, ht, labelcol, md})
#       cols: 数値=固定幅mm（左寄せ）、("c", mm)=固定幅で中央、"X" または ("X", 比)=残りを分ける
#       head: 見出し行（なければ None）、ht: 本文の行の高さmm、labelcol: 1列目を見出しセルにする
#       md: "table" にすると、記入欄があっても Markdown の表のままにする
#   ("box", 欄内の見出し, 高さmm) / ("twobox", 見出し1, 見出し2, 高さmm) / ("fill", 見出し)
#   ("checks", [項目]) / ("caution", 見出し, [項目])
# ------------------------------------------------------------
DOC = [
    ("note", "この教材のねらい", [
        "オプトインとオプトアウトを、「本人が何もしなかったときにどうなるか」で見分けられる",
        "初期設定のままになる理由を、手間、不注意、先延ばしなどの言葉で説明できる",
        "「誰の利益に合っているか」「同じ手間で戻せるか」「気づけるか」の三つの問いで、設計を評価できる",
        "自分の経験を分析し、利用者として、また設計者としての教訓を引き出せる",
    ]),
    ("instr", "第1部で実例を読み、第2部のワークシートで分析の型を練習し、第3部の最終課題（エッセイクイズ）で自分の経験を分析する。"
              "背景の理論と計算実験は、論文「オプトインとオプトアウト：初期設定が選択を変える仕組み」と、"
              "物語版の動画「チェックボックスのひみつ」で確かめられる（どちらもリポジトリ kklab-opt-in-out にある）。"),

    # ========================================================
    ("part", 1, "第1部", "実例で学ぶ", False),
    ("p", "**オプトイン**は「希望する人だけが参加する」方式で、初期状態は不参加である。"
          "**オプトアウト**は「希望しない人だけが離脱する」方式で、初期状態は参加である。"
          "どちらの方式でも、参加することも、しないことも選べる。"
          "違うのは、**本人が何もしなかったときにどうなるか**だけである。"),
    ("table", {
        "cols": [34, "X", "X"],
        "head": ["項目", "オプトイン", "オプトアウト"],
        "rows": [
            ["基本原則", "希望者だけ参加", "希望しない人だけ離脱"],
            ["初期状態", "不参加", "参加"],
            ["必要な意思表示", "参加する意思を示す", "拒否する意思を示す"],
            ["何もしない場合", "参加しない", "参加したまま"],
        ],
    }),
    ("p", "次の六つの実例は、どれも同じ構造を持っている。「オプトイン型なら」と「オプトアウト型なら」を見比べ、"
          "制度や画面を設計した側が、意思表示のない人をどちらに数えているかを確かめよう。"),
    ("case", "実例1　メールマガジンのチェックボックス", [
        ("場面", "会員登録の画面に「お得な情報をメールで受け取る」というチェックボックスがある。"),
        ("オプトイン型なら", "チェックは外れた状態で始まる。自分でチェックを入れた人にだけメールが届く。"),
        ("オプトアウト型なら", "チェックは入った状態で始まる。自分でチェックを外した人以外にメールが届く。"),
        ("解説", "二つの画面で選べる内容は同じで、違うのは初期状態だけである。"
                 "画面をよく見ずに登録ボタンを押した人は、前者では受信せず、後者では受信する。"
                 "日本の特定電子メール法は2008年の改正で、広告・宣伝メールを、原則としてあらかじめ同意した相手にだけ送れる"
                 "オプトイン方式に改めた。"),
    ]),
    ("case", "実例2　臓器提供の意思表示", [
        ("場面", "死後に臓器を提供するかどうかの意思を、国の制度としてどう扱うか。"),
        ("オプトイン型なら", "提供の意思を示した人が対象になる。日本の制度は、本人の意思表示を基本とするオプトイン型である。"),
        ("オプトアウト型なら", "拒否の意思を示した人以外が対象になる（推定同意）。"),
        ("解説", "欧州11か国の比較では、提供に同意しているとみなされる人の割合は、オプトイン方式の4か国で4.25〜27.5%、"
                 "オプトアウト方式の7か国で85.9〜99.98%だった。"
                 "ただし、実際の提供件数は医療体制や家族への意思確認にも左右され、差はこれほど大きくない。"
                 "「同意の登録率」と「最終的な成果」は分けて考える必要がある。"),
    ]),
    ("case", "実例3　企業年金の自動加入", [
        ("場面", "会社の年金制度（米国の401(k)）に、従業員が加入するかどうか。"),
        ("オプトイン型なら", "申し込んだ人だけが加入する（申込制）。"),
        ("オプトアウト型なら", "入社すると自動で加入する。脱退は自由にできる（自動加入）。"),
        ("解説", "ある大企業が申込制から自動加入に切り替えたところ、勤続3〜15か月の従業員の加入率は37%から86%に上がった。"
                 "自動加入で入った人の多くは、会社が初期設定として決めた拠出率と運用商品もそのまま使い続けた。"
                 "老後への備えは多くの人にとって得になるので、本人のためになる後押し（**ナッジ**）の代表例とされる。"),
    ]),
    ("case", "実例4　Cookieの同意画面", [
        ("場面", "Webサイトを開くと、閲覧履歴などの収集（Cookie）について同意を求める表示が出る。"),
        ("オプトイン型なら", "「同意する」を押した人についてだけ、収集が始まる。"),
        ("オプトアウト型なら", "拒否しないかぎり収集される。"),
        ("解説", "形の上ではオプトインでも、「すべて同意」のボタンだけを目立たせ、拒否を何画面も先に置けば、"
                 "拒否の手間が大きいオプトアウトと変わらなくなる。"
                 "EUの一般データ保護規則（GDPR）のもとでは、同意は本人の明確で積極的な行為で示す必要がある。"
                 "欧州司法裁判所は2019年、あらかじめチェックの入ったチェックボックスは有効な同意にあたらないと判断した。"),
    ]),
    ("case", "実例5　サブスクリプションの自動更新", [
        ("場面", "動画配信などの無料お試し期間が終わるとき、契約をどうするか。"),
        ("オプトイン型なら", "期間が終わるときに、続けたい人が更新を申し込む。"),
        ("オプトアウト型なら", "解約しないかぎり、自動で有料契約に移る（自動更新）。"),
        ("解説", "自動更新は、続けたい人にとっては便利である。"
                 "しかし「登録は1クリック、解約は電話だけ」のように出るときの手間だけを重くすると、続けるつもりのない人の契約まで残る。"
                 "利用者の利益に反する方向へ誘導する設計を**ダークパターン**、不必要な手間で望む行動を妨げる設計を**スラッジ**という。"
                 "日本では特定商取引法の改正（2022年6月施行）で、通信販売の最終確認画面に、分量、価格、契約期間、解約の条件などを"
                 "明示することが義務づけられた。"),
    ]),
    ("case", "実例6　AI学習へのデータ利用", [
        ("場面", "利用者が入力した文章や画像を、AIモデルの学習に使うかどうかの設定。"),
        ("オプトイン型なら", "許可した利用者のデータだけを使う。"),
        ("オプトアウト型なら", "利用者が設定で止めないかぎり使う。"),
        ("解説", "多くの利用者は設定画面を開かないので、初期値が事実上の利用範囲を決める。"
                 "設定の場所がわかりやすく示されているか、あとから同じ手間で変えられるかが、評価の分かれ目になる。"),
    ]),
    ("note", "実例から読み取れること", [
        "どちらの方式でも選択の自由は残っている。違うのは、意思表示のない人をどちらに数えるかである。",
        "初期設定のままになる人は多い。そのため、初期設定の向きが結果を大きく左右する（**デフォルト効果**）。",
        "同じ仕組みは、本人のためにも（実例3）、設計者のためだけにも（実例5）使える。参加率の高さそのものは、良い設計の証拠にならない。",
    ]),
    ("instr", "出典：実例2は Johnson & Goldstein (2003)、実例3は Madrian & Shea (2001)。書誌情報は論文の参考文献を参照。"
              "法制度の説明は概略であり、実務では最新の法令とガイドラインを確認すること。"),

    # ========================================================
    ("part", 2, "第2部", "ワークシート：分析の仕方を身につける", "flow"),
    ("p", "オプトインやオプトアウトの場面は、次の四つのステップで分析できる。第3部の最終課題でも、この型を使う。"),
    ("table", {
        "cols": [30, "X", ("X", 1.15)],
        "head": ["ステップ", "問い", "使う言葉"],
        "rows": [
            ["1　構造", "誰が設計したか。本人が何もしないとどうなるか", "初期設定（デフォルト）、オプトイン、オプトアウト"],
            ["2　動かない理由", "初期設定のままになる人は、なぜ動かないのか", "手間（取引費用）、不注意、先延ばし、現状維持バイアス"],
            ["3　利害", "初期設定のままの人が多いと、誰が得をし、誰が損をするか", "取りこぼし、不本意な参加"],
            ["4　評価と改善", "三つの問いに答える。直すならどこか", "ナッジ、ダークパターン、スラッジ、能動的選択"],
        ],
    }),
    ("table", {
        "cols": [34, "X"],
        "head": ["言葉", "意味"],
        "rows": [
            ["手間（取引費用）", "初期設定を変えるためにかかる手間や時間。フォームを探す、内容を読む、入力する、電話をかける、など"],
            ["不注意", "選べること自体に気づかない。表示が小さい、設定の場所が深い、など"],
            ["先延ばし", "「あとでやろう」と思ったまま手続きをしない。将来の便益より目の前の手間を重く感じる（現在バイアス）ために起きる"],
            ["現状維持バイアス", "今の状態を変えることを避ける傾向。初期設定を「設計者のおすすめ」と受け取ることもある"],
            ["取りこぼし", "参加したいのに、参加していない状態。オプトインで起きる"],
            ["不本意な参加", "参加したくないのに、参加している状態。オプトアウトで起きる"],
            ["能動的選択", "初期設定を置かず、全員にその場で選ばせる方式。人によって望みが大きく違うときや、選ぶ手間が小さいときに向く"],
            ["三つの問い", "①多くの利用者の利益に合っているか　②同じ手間で戻せるか（入るときと出るときの手間は同じか）"
                           "　③気づけるか（初期設定があることと、変える方法がはっきり示されているか）"],
        ],
    }),

    ("h", "ワーク1", "見分ける：オプトインか、オプトアウトか", 60),
    ("instr", "それぞれの場面で、本人が何もしなかったらどうなるかを書き、オプトインとオプトアウトのどちらかを判定しなさい。"),
    ("table", {
        "cols": [("c", 7), ("X", 1.5), "X", ("c", 24)],
        "head": ["", "場面", "何もしないとどうなるか", "方式\n（イン／アウト）"],
        "id": "w1",
        "ht": 10,
        "rows": [
            ["1", "アプリを入れた直後に通知の許可を求める画面が出る。「許可」を押すまで通知は来ない", "", ""],
            ["2", "SNSに登録すると、投稿の公開範囲が最初から「全体に公開」になっている", "", ""],
            ["3", "ネット通販の注文画面で、「メールマガジンを購読する」に最初からチェックが入っている", "", ""],
            ["4", "運転免許証の裏にある臓器提供の意思表示欄は、自分で記入しないかぎり意思表示にならない", "", ""],
            ["5", "無料お試しに登録すると、30日後に自動で月額プランに切り替わる", "", ""],
            ["6", "Webサイトの同意画面で「同意する」を押すまで、広告用のCookieは保存されない", "", ""],
            ["7", "入社すると、手続きをしなくても企業年金に加入している。申し出れば脱退できる", "", ""],
            ["8", "文章作成AIで、設定を変えないかぎり、入力した内容がモデルの改善に使われる", "", ""],
        ],
    }),

    ("h", "ワーク2", "数で確かめる：初期設定の効果は「動かない人」の数で決まる", 60),
    ("instr", "5人が、あるサービスのメール配信に参加するかどうかを決める。"
              "「動く」人は、初期設定が自分の望みと違えば、手続きをして変える。「動かない」人は、初期設定のままになる。"
              "それぞれの方式で、最終的に参加している人に○、参加していない人に×を書きなさい。"),
    ("table", {
        "cols": [("c", 16), 30, "X", ("c", 27), ("c", 27)],
        "head": ["人", "本当の望み", "動くか", "オプトインでは\n（○×）", "オプトアウトでは\n（○×）"],
        "id": "w2",
        "ht": 7.5,
        "md": "table",
        "rows": [
            ["Aさん", "参加したい", "動く", "", ""],
            ["Bさん", "参加したい", "動かない（手続きが面倒）", "", ""],
            ["Cさん", "参加したくない", "動かない（手続きが面倒）", "", ""],
            ["Dさん", "参加したくない", "動く", "", ""],
            ["Eさん", "参加したい", "動かない（選べることに気づかない）", "", ""],
        ],
    }),
    ("table", {
        "cols": ["X", "X", "X", "X"],
        "head": ["オプトインで参加している人数", "オプトアウトで参加している人数", "その差", "動かない人の数"],
        "id": "w2n",
        "ht": 8,
        "md": "table",
        "rows": [["", "", "", ""]],
    }),
    ("box", "参加人数の差と、動かない人の数を比べて気づくこと", 13),
    ("twobox", "取りこぼし（参加したいのに不参加）は、どの方式の、誰か", "不本意な参加（参加したくないのに参加）は、どの方式の、誰か", 13),

    ("h", "ワーク3", "例題：記入例を読んで、分析の型をつかむ", 100),
    ("instr", "四つのステップの問い（ワーク4の表の「問い」の列と同じ）に、順に答えた記入例である。"),
    ("note", "例題（架空の事例）　動画配信サービスの無料お試し",
     "ある動画配信サービスは、30日間の無料お試しを用意している。登録は、クレジットカードの情報を入力して1クリックで終わる。"
     "31日目に、自動で月額980円のプランに移る。更新の3日前にメールが届くが、件名は「おすすめ作品のお知らせ」で、"
     "更新日は本文の最後に小さく書いてある。解約はアプリからはできず、Webサイトの「アカウント」→「契約情報」→「プランの変更」と"
     "進んだ先にある。"),
    ("table", {
        "cols": [30, "X"],
        "head": ["ステップ", "記入例"],
        "rows": [
            [STEPS_Q[0][0],
             "設計者は事業者。何もしないと31日目から有料契約になる。有料契約について、初期状態が「参加」のオプトアウト方式である。"],
            [STEPS_Q[1][0],
             "手間：解約の入口が深く、アプリからはできない。不注意：更新日の知らせが目立たない。"
             "先延ばし：更新日は先のことなので、「あとで解約しよう」と思ったまま忘れる。"],
            [STEPS_Q[2][0],
             "続けたい人は、手続きなしで見続けられる。お試しだけのつもりだった人は、気づかないまま料金を払う（不本意な参加）。"
             "事業者は、契約者数と売上が増える。"],
            [STEPS_Q[3][0],
             "①△：お試しだけのつもりの人が多ければ、合っていない。②×：登録は1クリックだが、解約は何画面も先にある。"
             "③×：件名から更新日がわからない。判定：ダークパターンに近い。"
             "改善：件名に更新日と金額を書いた知らせを送る。アプリから、登録と同じ手数で解約できるようにする。"
             "期間が終わるときに、続けるかどうかを選ばせる（能動的選択）。"],
        ],
    }),

    ("h", "ワーク4", "練習：同じ型で、自分で分析する", 150),
    ("note", "練習（架空の事例）　大学の緊急連絡メール",
     "ある大学は、新入生の全員を、災害時の安否確認と休講連絡のメール配信に自動で登録している。"
     "入学時のガイダンスと登録完了のメールで、登録されていることと、配信を止める方法を知らせる。"
     "配信を止めたい人は、メールの末尾のリンクから1回の操作で停止でき、あとから再登録もできる。"),
    ("table", {
        "cols": [30, ("X", 0.8), ("X", 1.7)],
        "head": ["ステップ", "問い", "あなたの分析"],
        "id": "w4",
        "ht": 38,
        "rows": [[s, q, ""] for s, q in STEPS_Q],
    }),

    ("h", "ワーク5", "比べる：同じオプトアウトでも評価が分かれるのはなぜか", 100),
    ("instr", "ワーク3の例題（動画配信）とワーク4の練習（大学のメール）は、どちらもオプトアウト方式である。二つを比べなさい。"),
    ("twobox", "二つの設計に共通していること", "評価が分かれる理由（三つの問いのどれが、どう違うか）", 40),

    ("h", "ワーク6", "設計する：初期設定を決める立場に立つ", 60),
    ("instr", "あなたはサークルの新入生歓迎の担当者である。新入生について、次の二つの扱いを決める。"
              "それぞれ、オプトイン、オプトアウト、能動的選択（全員にその場で選んでもらう）のどれにするかを決め、理由を書きなさい。"),
    ("table", {
        "cols": [44, ("c", 30), "X"],
        "head": ["決めること", "方式", "そうする理由（誰の利益に合うか、望みは人によってどれくらい違うか）"],
        "id": "w6",
        "ht": 26,
        "rows": [
            ["サークルの連絡用グループ（SNSやメーリングリスト）への登録", "", ""],
            ["イベントで撮った写真を、サークルの公開SNSに載せること", "", ""],
        ],
    }),
    ("box", "あとで気が変わった人が、同じ手間で戻せて、そのことに気づけるようにする工夫", 28),

    # ========================================================
    ("part", 3, "第3部", "最終課題：エッセイクイズ", True),
    ("note", "課題",
     "あなた自身が経験したオプトインまたはオプトアウトの場面を一つ取り上げ、"
     "**①どのような場面だったかを説明し**、**②第2部の分析の型を使って分析し**、**③そこから得られる教訓をまとめなさい**。"),
    ("table", {
        "cols": [30, "X"],
        "head": None,
        "labelcol": True,
        "rows": [
            ["題材", "自分が実際に経験した場面を一つ。アプリやWebサービスの初期設定、契約と解約、メール配信、"
                     "学校・アルバイト先・サークルでの手続きなど。第1部の実例や第2部の例題と同じ種類の場面でもよいが、"
                     "自分の経験として具体的に書く"],
            ["字数の目安", "1,200〜1,600字（題名、参考にした資料、AIの利用の記録は字数に含めない）"],
            ["構成", "①経験の説明（全体の3割ほど）、②分析（5割ほど）、③教訓（2割ほど）の順に書く。内容を表す題名をつける"],
            ["書式・締切・提出先", "授業内の案内に従う"],
        ],
    }),

    ("h", "書くこと", "三つの部分に何を書くか", 50),
    ("table", {
        "cols": [30, "X"],
        "head": None,
        "labelcol": True,
        "rows": [
            ["①経験の説明", "いつ、どのサービスや制度で、何を選ぶ場面だったか。"
                            "初期設定はどちら向きで、何もしないとどうなる設計だったか。"
                            "自分は実際にどうしたか（そのままにした、変えた、あとで気づいた）。その結果どうなったか。"
                            "その場面を知らない人が読んでも、画面や手続きを思い浮かべられるように書く"],
            ["②分析", "オプトインとオプトアウトのどちらか。そう判定する根拠は何か。"
                      "自分が動いた（動かなかった）理由を、手間、不注意、先延ばしなどの言葉で説明する。"
                      "初期設定のままの人が多いと、誰が得をし、誰が損をするか。"
                      "三つの問いに根拠をつけて答え、ナッジとダークパターンのどちらに近いかを判断する。"
                      "反対の方式や能動的選択だったら、自分の行動と結果はどう変わったかを考える"],
            ["③教訓", "利用者として、これから初期設定とどう付き合うか。"
                      "設計者として、自分が初期設定を決める立場になったら何に気をつけるか。"
                      "教訓は②の分析から導く。分析と関係のない一般論にしない"],
        ],
    }),

    ("h", "評価", "評価で見ること", 50),
    ("table", {
        "cols": [30, "X"],
        "head": ["観点", "見ること"],
        "rows": [
            ["説明の具体性", "読み手がその場面を思い浮かべられるか。初期設定の向きと、何もしないとどうなるかが書かれているか"],
            ["分析の的確さ", "方式の判定が正しいか。用語を正しく使って、自分の行動の理由を説明しているか。三つの問いに根拠をつけて答えているか"],
            ["教訓の質", "分析から導かれているか。利用者と設計者の両方の視点があるか"],
            ["文章と作法", "構成が明快か。字数を守っているか。参考にした資料と、AIの利用を明記しているか"],
        ],
    }),
    ("caution", "書くときの注意", [
        "他人の氏名、自分のアカウント名や会員番号など、個人が特定される情報は書かない。サービスや制度の名前は書いてよい。",
        "事実（画面の表示、手続きの手順）と、自分の評価を分けて書く。特定の事業者を非難することが目的ではない。",
        "生成AIを使った場合は、使った場面と、出力をどう扱ったかを末尾に書く。経験と分析は自分のものを書く。",
    ]),

    ("h", "下書きメモ", "書きはじめる前に、材料をそろえる", 60),
    ("instr", "エッセイの本文ではなく、材料を整理するためのメモである。短い言葉でよい。"),
    ("table", {
        "cols": [50, "X"],
        "id": "memo",
        "head": None,
        "labelcol": True,
        "ht": 13,
        "rows": [
            ["取り上げる場面\n（いつ・どこで・何を選ぶ）", ""],
            ["初期設定の向きと、何もしないとどうなるか", ""],
            ["自分がしたことと、その結果", ""],
            ["オプトイン／オプトアウトの判定と根拠", ""],
            ["自分が動いた（動かなかった）理由", ""],
            ["誰が得をし、誰が損をするか", ""],
            ["三つの問い\n（①②③に○△×と根拠）", ""],
            ["反対の方式や能動的選択だったら", ""],
            ["教訓（利用者として）", ""],
            ["教訓（設計者として）", ""],
        ],
    }),

    ("h", "提出前に", "チェックリスト", 40),
    ("checks", [
        "自分が経験した場面を、一つに絞っている",
        "「何もしないとどうなるか」を書き、オプトインとオプトアウトのどちらかを判定している",
        "自分が動いた（動かなかった）理由を、用語を使って説明している",
        "三つの問いに、根拠をつけて答えている",
        "教訓を、利用者と設計者の両方の視点から書いている",
        "字数、題名、学籍番号、氏名を確認した",
        "参考にした資料と、AIを使った場合はその記録を書いた",
    ]),
    ("fill", "エッセイの題名"),
    ("instr", "本文は、Word 版と Markdown 版ではこの下に続けて書く。印刷した PDF 版を使う場合は、別の用紙に書く。"),
    ("essay",),
]

# ------------------------------------------------------------
# 模範解答・記入例（模範解答・記入例版だけに入る）
#   表は id ごとに、記入欄（空のセル）に入れる文字列を行ごとに並べる。
#   記入欄（box・twobox・fill）は、欄内の見出しをキーにする。
# ------------------------------------------------------------
ANSWERS = {
    "w1": [
        ["通知は届かない", "イン"],
        ["投稿が、誰にでも見える状態のままになる", "アウト"],
        ["メールマガジンが届くようになる", "アウト"],
        ["意思表示をしていない状態のままになる（提供の意思を示したことにならない）", "イン"],
        ["月額の料金が請求され、契約が続く", "アウト"],
        ["広告用のCookieは保存されない", "イン"],
        ["年金に加入したままになる", "アウト"],
        ["入力した内容が、モデルの改善に使われ続ける", "アウト"],
    ],
    "w2": [["○", "○"], ["×", "○"], ["×", "○"], ["×", "×"], ["×", "○"]],
    "w2n": [["1人（Aさん）", "4人（A・B・C・Eさん）", "3人", "3人（B・C・Eさん）"]],
    "参加人数の差と、動かない人の数を比べて気づくこと":
        "差の3人は、動かない3人（B・C・Eさん）とちょうど同じである。動く人（A・Dさん）は、どちらの方式でも自分の望みどおりになるので、"
        "差を生まない。初期設定の効果の大きさは、動かない人の数で決まる。",
    "取りこぼし（参加したいのに不参加）は、どの方式の、誰か":
        "オプトインの、BさんとEさん。参加したいのに、手続きが面倒（B）、または選べることに気づかない（E）ために、不参加のままになる。",
    "不本意な参加（参加したくないのに参加）は、どの方式の、誰か":
        "オプトアウトの、Cさん。参加したくないのに、手続きが面倒で、参加したままになる。",
    "w4": [
        ["設計者は大学。何もしないと、緊急連絡のメールを受け取り続ける。初期状態が「参加」のオプトアウト方式である。"],
        ["手間：停止はリンクから1回の操作ででき、小さい。不注意：ガイダンスと登録完了のメールで知らせているが、聞き逃す人や読まない人はいる。"
         "現状維持：大学が決めた設定なので、そのままでよいと受け取る人が多い。"
         "ただし、もともと受け取りたい人が多いので、動かない人の大半は、望みどおりの状態にある。"],
        ["学生は、手続きなしで災害時や休講の連絡を受け取れる。大学は、全員に連絡が届くので、安否を確認しやすい。"
         "損をするのは、受け取りたくないのに停止していない少数の人（不本意な参加）だが、メールが届くだけなので負担は小さい。"
         "オプトインにすると、登録し忘れた人に緊急時の連絡が届かない（取りこぼし）。こちらの損失のほうが大きい。"],
        ["①○：緊急連絡は、ほとんどの学生にとって必要である。②○：停止は1回の操作ででき、再登録もできる。"
         "③○：ガイダンスと登録完了のメールで、登録されていることと止め方を知らせている。判定：望ましいナッジである。"
         "改善：毎回のメールの末尾にも止め方を書く。緊急連絡以外（イベントの案内など）には使わず、使うなら別にオプトインで同意をとる。"],
    ],
    "二つの設計に共通していること":
        "どちらも初期状態が「参加」で、何もしない人は参加したままになる。設計者が初期設定の向きを決めている。"
        "多くの人は初期設定から動かないので、初期設定が結果を大きく左右する。",
    "評価が分かれる理由（三つの問いのどれが、どう違うか）":
        "①動画配信は、お試しだけのつもりの人には不利益で、得をするのは主に事業者である。大学のメールは、ほとんどの学生の利益に合う。"
        "②動画配信は解約の入口が深い。大学のメールは1回の操作で止められる。"
        "③動画配信は更新日の知らせが目立たない。大学のメールは、登録の事実と止め方を知らせている。"
        "同じオプトアウトでも、三つの問いの答えが逆なので、評価も逆になる。",
    "w6": [
        ["オプトアウト", "入会した人のほとんどは、活動の連絡を必要としている。全員を登録しておけば、登録し忘れて連絡が届かない取りこぼしを防げる。"
                         "登録することは入会のときに伝え、抜け方も知らせる。"],
        ["オプトイン\n（または能動的選択）", "顔の写った写真を公開されたくない人は少なくなく、望みは人によって大きく違う。"
                                               "いったん公開されると取り消しにくいので、不本意な掲載の損失が大きい。"
                                               "入会届に「載せてよい／載せないでほしい」の欄を設けて全員に選んでもらえば（能動的選択）、選ぶ手間も小さい。"],
    ],
    "あとで気が変わった人が、同じ手間で戻せて、そのことに気づけるようにする工夫":
        "連絡用グループは、いつでも自分で退会できることと、その方法を、登録したときの最初のメッセージで知らせる。"
        "写真は、掲載したあとでも担当者に伝えればすぐに削除すると決めておき、入会のときと撮影のたびに知らせる。"
        "意思を変えたいときの連絡先を、一つに決めておく。",
    "memo": [
        ["大学に入学した春。スマートフォンにメッセージアプリを登録し直したとき。連絡先を使った「友だちの自動追加」をどうするか"],
        ["最初からオン。何もしないと、電話帳の連絡先の相手と自動でつながり、相手にも自分が表示される"],
        ["読まずに「次へ」を押した。数日後、アルバイト先の店長に「友だちに表示された」と言われて気づいた。オフにしたのは、さらに1週間後"],
        ["オプトアウト。何もしないと、つながる状態（参加）になるから"],
        ["不注意（選ぶ場面だと思わなかった）。初期設定を「おすすめ」と受け取った。先延ばし（気づいたあとも1週間そのまま）"],
        ["得：友人とすぐつながれる多数の利用者、つながりが増える事業者。損：知らせたくない相手が電話帳にいる人（不本意な参加）"],
        ["①△ 便利な人は多いが、望みは人によって違う。②△ 設定は戻せるが、表示された事実は取り消せない。③× 誰に何が見えるかの説明がない"],
        ["オプトインなら店長には表示されなかったが、友人の追加が手間。説明つきで選ばせる能動的選択が、いちばん合う"],
        ["「最初からオン」はおすすめではなく、設計者の選択。登録の直後に、公開・共有・通知の設定を確かめる。取り消せないものを先に"],
        ["望みが分かれ、取り消しにくいことは、初期設定で決めない。何が起きるかを具体的に書いて、本人に選んでもらう"],
    ],
    "エッセイの題名": "「友だちの自動追加」はなぜオンのままだったのか：メッセージアプリの初期設定を分析する",
}

ESSAY = [
    "大学に入学した春、新しいスマートフォンに、あるメッセージアプリを登録し直した。"
    "登録の途中で、電話帳の連絡先を使って友だちを自動で追加する設定と、相手からの追加を許可する設定が表示された。"
    "どちらも最初からオンになっていた。私は早く使いはじめたかったので、内容を読まずに「次へ」を押した。"
    "数日後、アルバイト先の店長から「友だちに表示されたよ」と言われて、はじめてこの設定に気づいた。"
    "電話帳には、連絡用に登録した店長や、中学時代の知人の番号が入っていた。"
    "私のアカウントは、その全員に、プロフィール写真つきで表示されていたことになる。"
    "設定をオフにしたのは、それからさらに1週間ほどあとだった。",

    "この設定は、何もしなければ連絡先の相手とつながる状態になるので、オプトアウト方式である。"
    "私が動かなかった理由は三つある。第一は不注意である。設定は登録の流れの一画面として現れ、私はそれを選択の場面だと意識しなかった。"
    "第二は、初期設定を「おすすめ」と受け取ったことである。最初からオンなら、それが普通の使い方なのだろうと考えた。"
    "第三は先延ばしである。店長に言われて気づいたあとも、設定の場所を探すのが面倒で、「あとで直そう」と思ったまま1週間が過ぎた。",

    "初期設定のままの人が多いと、得をするのは、まず利用者の多数である。友人とすぐにつながれるからである。"
    "事業者も、利用者どうしのつながりが増えるほどサービスの価値が上がるので、得をする。"
    "損をするのは、電話帳に入ってはいるが、アカウントを知らせたくない相手がいる人である。これは不本意な参加にあたる。",

    "三つの問いで評価する。①多くの利用者の利益に合っているかは、△である。"
    "便利だと感じる人は多いが、望みは人によって大きく違い、望まない人の損失は小さくない。"
    "②同じ手間で戻せるかも、△である。設定そのものは数回の操作でオフにできるが、すでに相手に表示された事実は、あとから取り消せない。"
    "③気づけるかは、×である。誰に何が見えるようになるのかが、登録の画面では具体的に説明されていなかった。"
    "以上から、この設計は、悪意のあるダークパターンとまでは言えないが、良いナッジの条件も満たしていないと判断する。",

    "もしオプトイン方式だったら、私はオンにせず、店長に表示されることはなかった。その代わり、友人を一人ずつ追加する手間がかかった。"
    "もし「連絡先から友だちを自動で追加しますか」と説明つきで必ず選ばせる能動的選択だったら、選ぶ手間は1回のタップですむ。"
    "望みのばらつきが大きく、選ぶ手間が小さいこの場面には、能動的選択が最も合っていると考える。",

    "この経験から、二つの教訓を得た。利用者としては、「最初からオン」はおすすめではなく設計者の選択だと考え、"
    "登録した直後に、公開、共有、通知の設定を自分で確かめる。とくに、あとから取り消せないものを先に確かめる。"
    "設計者としては、望みが人によって分かれ、取り消しにくい事柄を、初期設定で決めてしまわない。"
    "サークルの名簿や写真の扱いを決めるときには、何が起きるのかを具体的に書いたうえで、本人に選んでもらうようにしたい。",
]
ESSAY_END = "参考にした資料：授業の配布資料（このワークシート）。生成AIの利用：なし。"


def essay_note():
    return "本文 %d字（題名と、末尾の記録を除く）" % sum(len(p) for p in ESSAY)


def ans(key):
    return Ans(ANSWERS[key]) if ANS else None


def rows_of(t):
    """表の行。模範解答・記入例版では、空のセルに解答を入れる。"""
    a = ANSWERS.get(t.get("id")) if ANS else None
    if not a:
        return t["rows"]
    out = []
    for r, ar in zip(t["rows"], a):
        it = iter(ar)
        out.append([Ans(next(it)) if c == "" else c for c in r])
    return out


def ht_of(t):
    """行の高さ。解答が入っている表は、書くための余白をとらない。"""
    return None if ANS and t.get("id") in ANSWERS else t.get("ht")


def is_input(c):
    return c == "" or isinstance(c, Ans)


# ------------------------------------------------------------
# 共通
# ------------------------------------------------------------
def col_widths(cols, total):
    fixed = sum(c if isinstance(c, (int, float)) else c[1] for c in cols if c != "X" and not (isinstance(c, tuple) and c[0] == "X"))
    weights = [1.0 if c == "X" else (c[1] if isinstance(c, tuple) and c[0] == "X" else None) for c in cols]
    wsum = sum(w for w in weights if w) or 1
    out = []
    for c, w in zip(cols, weights):
        if w:
            out.append((total - fixed) * w / wsum)
        else:
            out.append(float(c if isinstance(c, (int, float)) else c[1]))
    return out


def centered(c):
    return isinstance(c, tuple) and c[0] == "c"


def plain(s):
    return s.replace("**", "").replace("\n", "")


# ------------------------------------------------------------
# LaTeX
# ------------------------------------------------------------
def tx(s):
    for a, b in (("&", r"\&"), ("%", r"\%"), ("#", r"\#"), ("_", r"\_")):
        s = s.replace(a, b)
    s = re.sub(r"\*\*(.+?)\*\*", r"\\textbf{\1}", s)
    return s.replace("\n", r"\newline ")


def txa(s):
    return "{\\ansfont %s}" % tx(s) if isinstance(s, Ans) else tx(s)


def tex_items(items, env="noteitems"):
    return "\\begin{%s}\n%s\\end{%s}" % (env, "".join("  \\item %s\n" % tx(i) for i in items), env)


def tex_colspec(cols):
    out = []
    for c in cols:
        if c == "X":
            out.append("X[l,m]")
        elif isinstance(c, tuple) and c[0] == "X":
            out.append("X[%s,l,m]" % c[1])
        elif centered(c):
            out.append("Q[c,wd=%smm,m]" % c[1])
        else:
            out.append("Q[l,wd=%smm,m]" % c)
    return " ".join(out)


def tex_table(t):
    head, rows = t.get("head"), rows_of(t)
    spec = "colspec={%s}" % tex_colspec(t["cols"])
    if ht_of(t):
        spec += ",row{%s-Z}={ht=%smm}" % (2 if head else 1, ht_of(t))
    env = "wstabh" if head else "wstab"
    L = ["\\begin{%s}{%s}" % (env, spec)]
    if head:
        L.append("  " + " & ".join(tx(h) for h in head) + r" \\")
    for r in rows:
        cells = [txa(c) for c in r]
        if t.get("labelcol"):
            cells[0] = r"\hc{%s}" % cells[0]
        L.append("  " + " & ".join(cells) + r" \\")
    L.append("\\end{%s}\\par\\vspace{1.5mm}" % env)
    return "\n".join(L)


def to_tex():
    L = ["% このファイルは build.py が書き出す。直すときは build.py の DOC を直すこと。",
         "\\input{preamble}",
         "\\hypersetup{pdftitle={%s},pdfauthor={%s}}" % (plain(TITLE) + (ANS_MARK if ANS else ""), AUTHOR),
         "\\begin{document}"]
    if ANS:
        L.insert(2, "\\renewcommand\\wsfooter{%s%s}" % (tx(FOOTER), ANS_MARK))
        L += ["\\wstitle{%s}{%s}" % (ANS_SUBTITLE, tx(TITLE)),
              "\\begin{caution}{この版について}\n%s\n\\end{caution}" % tx(ANS_NOTE)]
    else:
        L.append("\\wstitle{%s}{%s}" % (tx(SUBTITLE), tx(TITLE)))
    for b in DOC:
        k = b[0]
        if k == "part":
            if b[4] is True:
                L.append("\\clearpage")
            L.append("\\wspart{%d}{%s}{%s}" % (b[1], tx(b[2]), tx(b[3])))
        elif k == "h":
            L.append("\\work[%smm]{%s}{%s}" % (b[3], tx(b[1]), tx(b[2])))
        elif k == "p":
            L.append("\\body{%s}" % tx(b[1]))
        elif k == "instr":
            L.append("\\instr{%s}" % tx(b[1]))
        elif k == "note":
            body = tex_items(b[2]) if isinstance(b[2], list) else tx(b[2])
            L.append("\\notebox{%s}{%s}" % (tx(b[1]), body))
        elif k == "case":
            L.append("\\par\\needspace{40mm}")
            L.append("\\begin{wstab}{colspec={Q[l,wd=30mm,m] X[l,m]}}")
            L.append("  \\SetCell[c=2]{bg=phasetint,font=\\sffamily\\small\\bfseries}%s & \\\\" % tx(b[1]))
            for lab, text in b[2]:
                L.append("  {\\sffamily\\footnotesize\\bfseries %s} & %s \\\\" % (tx(lab), tx(text)))
            L.append("\\end{wstab}\\par\\vspace{2mm}")
        elif k == "table":
            L.append(tex_table(b[1]))
        elif k == "box" and ANS:
            L.append("\\ansbox{%s}{%s}" % (tx(b[1]), tx(ans(b[1]))))
        elif k == "twobox" and ANS:
            L.append("\\twoansboxes{%s}{%s}{%s}{%s}" % (tx(b[1]), tx(ans(b[1])), tx(b[2]), tx(ans(b[2]))))
        elif k == "box":
            L.append("\\answerbox[%s]{%smm}" % (tx(b[1]), b[2]))
        elif k == "twobox":
            L.append("\\twoboxes{%s}{%s}{%smm}" % (tx(b[1]), tx(b[2]), b[3]))
        elif k == "fill":
            a = "\\quad " + txa(ans(b[1])) if ANS and b[1] in ANSWERS else ""
            L.append("\\fillin{%s%s}" % (tx(b[1]), a))
        elif k == "essay":
            if ANS:
                L.append("\\work[150mm]{記入例}{エッセイの本文}")
                L.append("\\begin{essaybox}\n%s\n\n{\\footnotesize %s\\par\\color{inktwo}%s}\n\\end{essaybox}"
                         % ("\n\n".join(tx(p) for p in ESSAY), tx(ESSAY_END), tx(essay_note())))
        elif k == "checks":
            L.append(tex_items(b[1], "checks"))
        elif k == "caution":
            L.append("\\begin{caution}{%s}\n%s\n\\end{caution}" % (tx(b[1]), tex_items(b[2], "itemize")))
        else:
            raise ValueError(k)
    L.append("\\end{document}")
    (HERE / (out_name() + ".tex")).write_text("\n".join(L) + "\n", encoding="utf-8")


# ------------------------------------------------------------
# Markdown
# ------------------------------------------------------------
def md_cell(s):
    """表のセルや箇条書きの見出しに入れる文字列（改行は詰め、縦棒は全角に）。"""
    return s.replace("\n", "").replace("|", "｜")


def md_table(t):
    head, rows, L = t.get("head"), rows_of(t), []
    has_blank = any(is_input(c) for r in rows for c in r)
    if head and (not has_blank or t.get("md") == "table"):
        L.append("| " + " | ".join(md_cell(h) or "　" for h in head) + " |")
        L.append("|" + "---|" * len(head))
        L += ["| " + " | ".join(md_cell(c) for c in r) + " |" for r in rows]
        return L
    for r in rows:
        labels = [md_cell(c) for c in r if not is_input(c)]
        inputs = [(md_cell(head[i]) if head else "", md_cell(c)) for i, c in enumerate(r) if is_input(c)]
        if not inputs:                       # 記入欄のない行：見出しと説明
            L.append("- **%s**：%s" % (labels[0], "　".join(labels[1:])))
        elif len(inputs) == 1 and len(labels) <= 1:
            L.append("- **%s**：%s" % (labels[0] if labels else inputs[0][0], inputs[0][1]))
        else:
            first = labels[0] + ". " if labels and labels[0].isdigit() else "- "
            rest = labels[1:] if first != "- " else labels
            L.append("%s**%s**" % (first, "　".join(rest)))
            L += ["%s- %s：%s" % (" " * len(first), i, v) for i, v in inputs]
    return L


def to_md():
    L = ["# " + TITLE, "", SUBTITLE, "", "- 学籍番号：", "- 氏名：", "",
         "> 記入のしかた：「：」の後ろに書く（長い答えは次の行から書いてよい）。チェック項目は `- [ ]` を `- [x]` にする。"
         "表は `|` と `|` の間に書く。内容は PDF 版（[%s.pdf](%s.pdf)）・Word 版（[%s.docx](%s.docx)）と同じ。" % ((NAME,) * 4), ""]
    if ANS:
        L = ["# %s%s" % (TITLE, ANS_MARK), "", ANS_SUBTITLE, "",
             "> **この版について**", "> " + ANS_NOTE.replace("色のついた文字が", "記入欄に入っている文字が"),
             "> 内容は PDF 版（[%s.pdf](%s.pdf)）・Word 版（[%s.docx](%s.docx)）と同じ。" % ((out_name(),) * 4), ""]

    def add(*lines):
        L.extend(lines)
        L.append("")

    for b in DOC:
        k = b[0]
        if k == "part":
            add("## %s　%s" % (b[2], b[3]))
        elif k == "h":
            add("### %s　%s" % (b[1], b[2]))
        elif k in ("p", "instr"):
            add(b[1])
        elif k == "note":
            if isinstance(b[2], list):
                add("**%s**" % b[1], "", *["- " + i for i in b[2]])
            else:
                add("> **%s**", "> " + b[2])
                L[-3] = "> **%s**" % b[1]
        elif k == "case":
            add("### " + b[1], "", *["- **%s**：%s" % (lab, text) for lab, text in b[2]])
        elif k == "table":
            add(*md_table(b[1]))
        elif k == "box" and ANS:
            add("**%s**：" % b[1], "", ans(b[1]))
        elif k == "twobox" and ANS:
            add("**%s**：" % b[1], "", ans(b[1]), "", "**%s**：" % b[2], "", ans(b[2]))
        elif k == "box":
            add("**%s**：" % b[1], "")
        elif k == "twobox":
            add("**%s**：" % b[1], "", "", "**%s**：" % b[2], "")
        elif k == "fill":
            add("**%s**：%s" % (b[1], ans(b[1]) if ANS and b[1] in ANSWERS else ""))
        elif k == "checks":
            add(*["- [ ] " + i for i in b[1]])
        elif k == "caution":
            add("> **注意：%s**" % b[1], *["> - " + i for i in b[2]])
    add("**本文**：", "")
    if ANS:
        for para in ESSAY:
            add(para)
        add(ESSAY_END, "", "（%s）" % essay_note())
    text = re.sub(r"\n{4,}", "\n\n\n", "\n".join(L)).rstrip() + "\n"
    (HERE / (out_name() + ".md")).write_text(text, encoding="utf-8")


# ------------------------------------------------------------
# Word（python-docx）
# ------------------------------------------------------------
MINCHO, GOTHIC = "游明朝", "游ゴシック"
INK, INK2, INK3, RULE = "1D2330", "4A5261", "757D8A", "B9BEB4"
BAD, BADTINT = "B3261E", "F9DEDA"
ANSC = "B3261E"      # 解答・記入例の文字色
COLORS = {1: ("2747C9", "DCE2F9"), 2: ("D68A17", "F6E4C3"), 3: ("1F7A6B", "D5ECE7")}
TW = 170.0  # 本文幅（mm）


def to_docx():
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as VA, WD_ROW_HEIGHT_RULE
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt, RGBColor

    ctx = {"phase": COLORS[1][0], "tint": COLORS[1][1]}
    AST = {"gothic": True, "size": 9, "color": ANSC}

    def font(r, st):
        name = GOTHIC if st.get("gothic") else MINCHO
        r.font.name = name
        rpr = r._element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.insert(0, rf)
        for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rf.set(qn(a), name)
        r.font.size = Pt(st.get("size", 10))
        r.font.bold = bool(st.get("bold"))
        r.font.color.rgb = RGBColor.from_string(st.get("color", INK))

    def runs(p, text, st):
        """**太字** と改行を解釈して p に足す。"""
        for k, seg in enumerate(re.split(r"\*\*", text)):
            for j, line in enumerate(seg.split("\n")):
                if j:
                    p.add_run().add_break(WD_BREAK.LINE)
                if line:
                    font(p.add_run(line), dict(st, bold=True, gothic=True) if k % 2 else st)

    def fmt(p, before=0, after=0, keep=False, align=None, indent=None):
        pf = p.paragraph_format
        pf.space_before, pf.space_after = Pt(before), Pt(after)
        pf.keep_with_next = keep
        if align:
            p.alignment = align
        if indent:
            pf.left_indent, pf.first_line_indent = Mm(indent), Mm(-indent)
        return p

    def para(c, text="", st=None, **kw):
        p = fmt(c.add_paragraph(), **kw)
        runs(p, text, st or {})
        return p

    def cpar(cell, text, st=None, **kw):
        """セルの段落。最初の空段落があればそれを使う。"""
        last = cell.paragraphs[-1]
        p = last if not last.runs else cell.add_paragraph()
        fmt(p, **kw)
        runs(p, text, st or {})
        return p

    def spacer(c, pt=3, keep=False):
        p = fmt(c.add_paragraph(), keep=keep)
        p.paragraph_format.line_spacing = Pt(pt)
        p.add_run("").font.size = Pt(1)

    def border(tag, spec):
        el = OxmlElement(tag)
        if spec is None:
            el.set(qn("w:val"), "nil")
        else:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), str(spec[1]))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), spec[0])
        return el

    def cell_borders(cell, spec, sides=("top", "left", "bottom", "right")):
        b = OxmlElement("w:tcBorders")
        for s in sides:
            b.append(border("w:" + s, spec))
        cell._tc.get_or_add_tcPr().append(b)

    def shade(cell, fill):
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill)
        cell._tc.get_or_add_tcPr().append(shd)

    def margins(cell, top=1.0, bottom=1.0, left=1.8, right=1.8):
        mar = OxmlElement("w:tcMar")
        for side, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
            e = OxmlElement("w:" + side)
            e.set(qn("w:w"), str(int(v * 56.7)))
            e.set(qn("w:type"), "dxa")
            mar.append(e)
        cell._tc.get_or_add_tcPr().append(mar)

    def height(row, v, exact=False):
        if v:
            row.height = Mm(v)
            row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY if exact else WD_ROW_HEIGHT_RULE.AT_LEAST
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))

    def new_table(widths, nrows=1, borders=(RULE, 4)):
        t = doc.add_table(rows=nrows, cols=len(widths))
        t.autofit = False
        pr = t._tbl.tblPr
        lay = OxmlElement("w:tblLayout")
        lay.set(qn("w:type"), "fixed")
        pr.append(lay)
        for old in pr.findall(qn("w:tblW")):
            pr.remove(old)
        tw = OxmlElement("w:tblW")
        tw.set(qn("w:w"), str(int(sum(widths) * 56.7)))
        tw.set(qn("w:type"), "dxa")
        pr.append(tw)
        tb = OxmlElement("w:tblBorders")
        for s in ("top", "left", "bottom", "right", "insideH", "insideV"):
            tb.append(border("w:" + s, borders))
        pr.append(tb)
        for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w * 56.7)))
        for row in t.rows:
            for cell, w in zip(row.cells, widths):
                cell.width = Mm(w)
                margins(cell)
                cell.vertical_alignment = VA.CENTER
        return t

    def keep_together(t):
        for row in t.rows[:-1]:
            for cell in row.cells:
                for p in cell.paragraphs:
                    p.paragraph_format.keep_with_next = True

    def box(fill=None, line=(RULE, 4), h=None, exact=False):
        t = new_table([TW], borders=line)
        cell = t.cell(0, 0)
        if fill:
            shade(cell, fill)
        cell.vertical_alignment = VA.TOP
        margins(cell, 1.5, 1.5, 3, 3)
        height(t.rows[0], h, exact)
        return cell

    def label_st():
        return {"gothic": True, "size": 7, "color": INK3}

    def footer(section, right):
        section.footer.is_linked_to_previous = False
        p = section.footer.paragraphs[0]
        p.style = None
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        p.paragraph_format.tab_stops.add_tab_stop(Mm(TW), WD_TAB_ALIGNMENT.RIGHT)
        st = {"gothic": True, "size": 7, "color": INK3}
        font(p.add_run(foot_left + "\t" + right + "　"), st)
        r = p.add_run()
        font(r, st)
        for tag, val in (("w:fldChar", "begin"), ("w:instrText", "PAGE"), ("w:fldChar", "end")):
            el = OxmlElement(tag)
            if tag == "w:fldChar":
                el.set(qn("w:fldCharType"), val)
            else:
                el.text = val
            r._r.append(el)

    def bullets(c, items, st, mark="・", cell=False):
        for it in items:
            (cpar if cell else para)(c, mark + it, st, indent=4, after=0 if cell else 2)

    def table(t):
        cols, head, rows = t["cols"], t.get("head"), rows_of(t)
        widths = col_widths(cols, TW)
        tb = new_table(widths, nrows=len(rows) + (1 if head else 0))
        hst = {"gothic": True, "bold": True, "size": 8}
        if head:
            for cell, h in zip(tb.rows[0].cells, head):
                shade(cell, ctx["tint"])
                cpar(cell, h, hst, align=WD_ALIGN_PARAGRAPH.CENTER)
            height(tb.rows[0], 0)
        for row, r in zip(tb.rows[1 if head else 0:], rows):
            for ci, (cell, text) in enumerate(zip(row.cells, r)):
                lab = t.get("labelcol") and ci == 0
                if lab:
                    shade(cell, ctx["tint"])
                cpar(cell, text, hst if lab else (AST if isinstance(text, Ans) else {"size": 9}),
                     align=WD_ALIGN_PARAGRAPH.CENTER if centered(cols[ci]) else None)
            height(row, ht_of(t))
        keep_together(tb)
        spacer(doc, 4)

    # --- 文書の準備 ---
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.left_margin = s.right_margin = Mm(20)
    s.top_margin = s.bottom_margin = Mm(16)
    s.footer_distance = Mm(8)
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = MINCHO, Pt(10)
    rpr = normal.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(a), MINCHO)
    lang = OxmlElement("w:lang")
    lang.set(qn("w:eastAsia"), "ja-JP")
    rpr.append(lang)
    normal.paragraph_format.space_before = normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.0
    for p in doc.element.body.findall(qn("w:p")):
        doc.element.body.remove(p)
    foot_left = FOOTER + (ANS_MARK if ANS else "")
    footer(s, "はじめに")

    # --- 表題と氏名欄 ---
    cell = box(fill=INK, line=(INK, 4))
    margins(cell, 2.5, 2.5, 4, 4)
    cpar(cell, ANS_SUBTITLE if ANS else SUBTITLE, {"gothic": True, "size": 9, "color": "FFFFFF"})
    cpar(cell, TITLE, {"gothic": True, "bold": True, "size": 18, "color": "FFFFFF"})
    p = para(doc, before=4, after=4)
    for i, (lab, right) in enumerate((("学籍番号", 55), ("氏名", 120))):
        p.paragraph_format.tab_stops.add_tab_stop(Mm(right), WD_TAB_ALIGNMENT.LEFT, WD_TAB_LEADER.LINES)
        font(p.add_run(("　" if i else "") + lab + "\t"), {"gothic": True, "size": 9, "color": INK2})

    if ANS:
        cell = box(fill=BADTINT, line=(BADTINT, 4))
        cpar(cell, "この版について", {"gothic": True, "bold": True, "size": 8, "color": BAD})
        cpar(cell, ANS_NOTE, {"size": 8})
        spacer(doc, 4)

    # --- 本文 ---
    for b in DOC:
        k = b[0]
        if k == "part":
            ctx["phase"], ctx["tint"] = COLORS[b[1]]
            if b[4]:
                footer(doc.add_section(WD_SECTION.NEW_PAGE), "%s　%s" % (b[2], b[3]))
            else:
                # 最初の部はページを変えないので、フッターは「はじめに」のままにせず部の名前にする
                footer(doc.sections[-1], "%s　%s" % (b[2], b[3]))
                spacer(doc, 6)
            cell = box(fill=ctx["phase"], line=(ctx["phase"], 4))
            margins(cell, 1.8, 1.8, 4, 4)
            p = cpar(cell, "", keep=True)
            font(p.add_run(b[2] + "　"), {"gothic": True, "size": 9, "color": "FFFFFF"})
            font(p.add_run(b[3]), {"gothic": True, "bold": True, "size": 14, "color": "FFFFFF"})
            spacer(doc, 4)
        elif k == "h":
            p = para(doc, before=8, after=3, keep=True)
            font(p.add_run("■ " + b[1] + "　"), {"gothic": True, "bold": True, "color": ctx["phase"]})
            font(p.add_run(b[2]), {"gothic": True, "bold": True})
        elif k == "p":
            para(doc, b[1], {"size": 9}, after=4)
        elif k == "instr":
            para(doc, b[1], {"size": 9, "color": INK2}, after=3, keep=True)
        elif k == "note":
            cell = box(fill=ctx["tint"], line=(ctx["tint"], 4))
            cpar(cell, b[1], {"gothic": True, "bold": True, "size": 9, "color": ctx["phase"]})
            if isinstance(b[2], list):
                bullets(cell, b[2], {"size": 9}, cell=True)
            else:
                cpar(cell, b[2], {"size": 9})
            spacer(doc, 4)
        elif k == "case":
            tb = new_table([30, TW - 30], nrows=len(b[2]) + 1)
            top = tb.rows[0].cells[0].merge(tb.rows[0].cells[1])
            shade(top, ctx["tint"])
            cpar(top, b[1], {"gothic": True, "bold": True, "size": 9})
            height(tb.rows[0], 0)
            for row, (lab, text) in zip(tb.rows[1:], b[2]):
                cpar(row.cells[0], lab, {"gothic": True, "bold": True, "size": 8})
                cpar(row.cells[1], text, {"size": 9})
                height(row, 0)
            keep_together(tb)
            spacer(doc, 5)
        elif k == "table":
            table(b[1])
        elif k == "box":
            cell = box(h=None if ANS else b[2])
            cpar(cell, b[1], label_st())
            if ANS:
                cpar(cell, ans(b[1]), AST)
            spacer(doc)
        elif k == "twobox":
            gap = 3.0
            w = (TW - gap) / 2
            tb = new_table([w, gap, w], borders=None)
            height(tb.rows[0], None if ANS else b[3])
            for ci, lab in ((0, b[1]), (2, b[2])):
                cell = tb.cell(0, ci)
                cell_borders(cell, (RULE, 4))
                cell.vertical_alignment = VA.TOP
                margins(cell, 1.5, 1.5, 3, 3)
                cpar(cell, lab, label_st())
                if ANS:
                    cpar(cell, ans(lab), AST)
            spacer(doc)
        elif k == "fill":
            p = para(doc, b[1], {"gothic": True, "size": 9}, before=2, after=6, keep=True)
            if ANS and b[1] in ANSWERS:
                font(p.add_run("　" + ANSWERS[b[1]]), AST)
            p.paragraph_format.tab_stops.add_tab_stop(Mm(TW - 0.5), WD_TAB_ALIGNMENT.LEFT, WD_TAB_LEADER.LINES)
            font(p.add_run("\t"), {"size": 9, "color": INK3})
        elif k == "checks":
            bullets(doc, b[1], {"size": 9}, mark="□ ")
        elif k == "caution":
            cell = box(fill=BADTINT, line=(BADTINT, 4))
            cpar(cell, b[1], {"gothic": True, "bold": True, "size": 8, "color": BAD})
            bullets(cell, b[2], {"size": 8}, cell=True)
            spacer(doc, 4)
    para(doc, "本文", {"gothic": True, "bold": True, "size": 9}, before=4, after=3)
    if ANS:
        for t in ESSAY:
            para(doc, "　" + t, {"size": 10, "color": ANSC}, after=3)
        para(doc, ESSAY_END, {"size": 8, "color": ANSC}, before=3)
        para(doc, essay_note(), {"size": 8, "color": INK2})
    else:
        para(doc, "", {"size": 10.5})

    # --- 後始末：子要素を OOXML のスキーマの順に並べる ---
    order = {
        "tcPr": "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark",
        "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc "
                 "tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook",
        "trPr": "cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden",
        "pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd "
               "tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi "
               "adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc "
               "textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
    }
    roots = [doc.element] + [sec.footer._element for sec in doc.sections]
    for root in roots:
        for tag, names in order.items():
            rank = {n: i for i, n in enumerate(names.split())}
            for el in root.iter(qn("w:" + tag)):
                kids = list(el)
                last = {kid.tag: kid for kid in kids}
                keep = sorted((x for x in kids if last[x.tag] is x),
                              key=lambda x: rank.get(x.tag.split("}")[1], len(rank)))
                for kid in kids:
                    el.remove(kid)
                for kid in keep:
                    el.append(kid)
    zoom = doc.settings.element.find(qn("w:zoom"))
    if zoom is not None:
        zoom.set(qn("w:percent"), "100")
    doc.core_properties.title = plain(TITLE) + (ANS_MARK if ANS else "")
    doc.core_properties.author = AUTHOR
    doc.save(HERE / (out_name() + ".docx"))


def main():
    """引数：形式（tex md docx）と版（sheet＝記入用、answers＝模範解答・記入例）。省略するとすべて。"""
    global ANS
    args = sys.argv[1:]
    kinds = [a for a in args if a in ("tex", "md", "docx")] or ["tex", "md", "docx"]
    editions = [a for a in args if a in ("sheet", "answers")] or ["sheet", "answers"]
    for e in editions:
        ANS = e == "answers"
        for w in kinds:
            {"tex": to_tex, "md": to_md, "docx": to_docx}[w]()
            print("%s.%s" % (out_name(), w))


if __name__ == "__main__":
    main()
