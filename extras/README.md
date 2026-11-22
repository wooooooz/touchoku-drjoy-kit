# 追加機能

この病院の運用に合わせて作った機能です。
ほかの病院では要らないことが多いので、既定では入れていません。
使いたいものだけ、各フォルダの README に書いた場所（ほとんどは `tools/`）へ写してください。
写さなければ、本体はその手順を黙って飛ばします（エラーにも警告にもなりません）。
外すときは、写したファイルを消せば元に戻ります。

| フォルダ | 中身 | 写す先 |
|---|---|---|
| [teams_links](teams_links/README.md) | 公開用 PDF の氏名に Teams のチャットへのリンクを付ける | `tools/` |
| [manager_roster](manager_roster/README.md) | 管理当直の名簿（別のアプリの名簿）から、管理当直の初期メンバーを作る | `tools/` |
| [naika_members](naika_members/README.md) | 内科（ファースト）の初期メンバーを「4科の専攻医＋名指しの医師」で作る | `tools/` と `data/` |
| [toban](toban/README.md) | 当番当直（日ごとに担当の科が決まる当直）の表を作る・取り出す・直す道具 | `tools/` |
| [strip_codes](strip_codes/README.md) | 全職員が読む月フォルダのファイルから、職員コードを毎日消す | `tools/` |
| [wp_publish](wp_publish/README.md) | 公開用 PDF を院内掲示板（WordPress）のページに毎日載せる | `tools/` |
| [day_off](day_off/README.md) | 当直の前後に外す日中勤務（明けの休み・遅出・早帰り）を計算し、Dr.JOY の勤務予定に反映する | `tools/` と `drjoy_import/tools/` |
| [shozoku_notice](shozoku_notice/README.md) | 所属の変更を事務へ知らせるメールと、Dr.JOY の週パターンの自動切り替え | `tools/` |
| [excel_speed](excel_speed/README.md) | 毎日の反映の前に Excel の速さを測り、遅ければ Windows の入力の部品を再起動する | `tools/` |
| [close_pdf_tab](close_pdf_tab/README.md) | 公開用 PDF を開いている PDF ビューアーのタブだけを閉じてから差し替える | `tools/` |

当番当直の表示（アプリの赤字「当番当直」、当直表の灰色の地）は本体にあります。
`data/toban.csv` が空なら何も出ません。
