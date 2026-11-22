# 追加機能: 開いている PDF のタブを閉じてから差し替える

公開用の PDF を誰かが PDF ビューアーで開いていると、毎日の反映が差し替えられません。
そのときに、そのファイルを開いているタブだけを閉じます（アプリごとは閉じません）。
Windows の Restart Manager でファイルを掴んでいるプロセスを調べ、UI Automation でタブの「タブを閉じる」を押します。

入っていないときは、差し替えられなかった PDF をとっておき、10分おきの回（`kotai_record.py --quick`）が閉じられたあとに置きます（本体の動き）。

## 入れ方

1. `close_pdf_tab.ps1` を `tools/` に写す。
2. PowerShell 7（`pwsh`）を入れておく。
3. 使っている PDF ビューアーで、タブが閉じられるかを `pwsh -NoProfile -File tools\close_pdf_tab.ps1 -Path "<PDF のパス>" -WhatIf` で確かめる。

## 外し方

`tools/close_pdf_tab.ps1` を消す。
