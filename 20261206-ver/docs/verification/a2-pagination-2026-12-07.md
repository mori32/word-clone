# A2基準文書の行末と改ページ 2026-12-07

同じ端末の Word 16.0.20625.20174 と Chrome 158.0.8127.108 で、基準文書 `baseline-1422.docx` を照合した。修正前のChromeは223ページ、8,414行だった。修正後はWordとChromeの両方が200ページ、7,467行で、全行の行末位置と全ページの開始位置が一致した。

ページの開始位置と行末位置は、段落記号を除いた本文先頭からのUTF-16コード単位で表す。表の値は抜粋で、自動テストではすべての位置を順番に比較する。

| ページ | Word・Chromeの開始位置 |
| --- | --- |
| 1 | 0 |
| 2 | 1,571 |
| 100 | 154,115 |
| 150 | 231,908 |
| 200 | 309,738 |

Chromeが11 ptのメイリオの全角字幅を約14.67 CSS pxから15 CSS pxへ丸めていたため、東アジア組版を指定した本文で全角字の送り幅を補正した。はみ出しを許可する段落では行末の句読点を同じ行に含める。隣り合う段落では前段落の後余白と次段落の前余白の大きい方を使う。孤立行防止は既定で有効とし、段落の無効指定を反映する。[句読点のはみ出し](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.overflowpunctuation?view=openxml-3.0.1)・[段落間の余白](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.spacingbetweenlines?view=openxml-3.0.1)・[孤立行防止](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.widowcontrol?view=openxml-3.0.1)

回帰テストは JavaScript 115件、Rust 19件、Python 8件が通過した。複合文書でのC7の再照合でも、表の全80行の開始ページがWordと一致した。

## 再現

基準文書の SHA-256 は `439fe508c1e573ae4462632be7a79fddc9e88e033386718a66063634ceb398f4`。`fixtures/compare-a2-word-layout.ps1 -Document <基準DOCX> -Report <新規JSON>` でWordの位置を取得する。`WORD_CLONE_A7_BASELINE` に基準DOCX、`WORD_CLONE_A2_WORD_LAYOUT` にJSONのパスを指定して `pnpm test:a2` を実行する。基準DOCXのSHA-256も照合する。WordのJSONを省略した場合は、同じ固定入力に対して保存済みの位置配列のハッシュを比較する。Chromeの位置配列は実行先の `a2-pagination-*` に記録される。
