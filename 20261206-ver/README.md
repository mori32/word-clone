# Word Editor Clone 20261206-ver

## A1 静的アプリの起動

Node.js 22 以降、pnpm、Rust、Google Chrome、wasm-bindgen CLI 0.2.106 を使う。
PowerShell で `20261206-ver` を開き、`WORD_CLONE_RUN_DIR` に今回の実行先の絶対パスを設定する。
wasm-bindgen CLI が PATH にない場合は `WORD_CLONE_WASM_BINDGEN` に実行ファイルの絶対パスを指定する。

```powershell
New-Item -ItemType Directory -Force $env:WORD_CLONE_RUN_DIR | Out-Null
rustup target add wasm32-unknown-unknown
pnpm install --frozen-lockfile --store-dir (Join-Path $env:WORD_CLONE_RUN_DIR 'pnpm-store')
$env:WORD_CLONE_SITE = node scripts/build.mjs
if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }
pnpm test:a1
```

A1のテストは、サブパスからの静的配信、Chrome での DOM と CSS、
Worker 内の Rust/Wasm の起動、コンソールと JavaScript 例外、再読み込み、Wasm の読み込み失敗を確認する。
起動画面のキャプチャを実行先に保存し、各テストの終了時に Chrome を閉じる。

手動で試す場合は `python -m http.server 8000 --bind 127.0.0.1 --directory $env:WORD_CLONE_SITE` を実行し、
Chrome で `http://127.0.0.1:8000/` を開く。

## A2 200ページの基準 DOCX

Python 3.11 以降と [fixtures/requirements.txt](fixtures/requirements.txt) の依存パッケージを使う。
既定の1,600段落はページ数を調整するための初期値。

```powershell
$env:WORD_CLONE_CANDIDATE = Join-Path $env:WORD_CLONE_RUN_DIR 'candidate.docx'
python -B fixtures/make_baseline.py $env:WORD_CLONE_CANDIDATE
python -B -m unittest discover -s tests -p test_a2_baseline.py -v
```

構造テストでは、本文と編集箇所、見出し、箇条書き、太字・斜体、Meiryo、A4縦の横書き、
明示改ページが入っていないことを確認する。

比較用 Windows 端末に Meiryo とデスクトップ版 Word がある状態で、以下を実行する。
Word が200ページと数えた文書を別名で保存し、開き直して再計測する。確認記録には Word のビルド、
フォント、SHA-256、IME で編集する箇所を残す。200ページでなければ、`--paragraphs` と候補の出力名を変えて調整する。

```powershell
$baseline = Join-Path $env:WORD_CLONE_RUN_DIR 'word-baseline.docx'
$report = Join-Path $env:WORD_CLONE_RUN_DIR 'word-baseline.json'
./fixtures/confirm-baseline.ps1 -Candidate $env:WORD_CLONE_CANDIDATE -Baseline $baseline -Report $report
```

確認できた基準 DOCX と記録を一緒に保管する。A7では冒頭の「試運転を終えた」の直前で
「本日の」を日本語 IME で入力し、候補を選んで確定する。

## A3 DOCX を開く

起動したアプリで「ファイルを開く」を押し、手元の DOCX を選ぶ。
本文の段落、文字、直接書式、スタイル参照をページ内の文書モデルに読み込む。
元の DOCX パッケージもメモリに保持し、編集対象外のパーツと参照を取り出せる。
読み込み時は圧縮ファイルを128 MiB、解析するXMLパーツを1件32 MiBまで受け付ける。ページ表示についてはA4を参照する。

```powershell
pnpm test:a3
```

A3のテストは、標準以外の位置にある本文パーツ、段落と文字の書式、元パーツ位置、
対象外の XML・画像・外部参照、読み込み失敗からの再試行、A2の長い候補の読み込みを Chrome で確認する。

## A4 DOCX をページ表示する

A2の長い候補を開くと、本文の行を Chrome で順に測定し、確定したページを先頭から表示する。
最初のセクションの用紙寸法と余白を使う。段落の基本書式、箇条書き、段落前と段落内の明示改ページを表示に反映する。
セクションごとの切り替えと詳細な段落設定は B5 で扱う。仮想スクロールについては B1 を参照する。

ビルドを更新し、A2の手順で `WORD_CLONE_CANDIDATE` を指定してから実行する。

```powershell
cargo test --locked --manifest-path layout/Cargo.toml --target-dir (Join-Path $env:WORD_CLONE_RUN_DIR 'cargo-target')
pnpm test:a4
```

Rust のテストは、測定値を分割して受け取った場合の境界、1回の処理上限、明示改ページ、空文書、不正な入力を確認する。
Chrome のテストは、本文幅による折り返し、書式と文字の保持、ページをまたぐ段落、段落の余白、
数ページ先までの途中表示、進行中の文書切り替えを確認する。

## A5 日本語 IME で本文を編集する

DOCX を開いてページ計算が終わったら、本文をクリックして日本語 IME で入力する。
変換候補を更新している間は未確定の文字をその場に表示する。確定すると文書モデルと編集履歴を1回更新する。
キャンセルすると元の本文と選択範囲に戻る。編集中に改ページの結果が届いた場合は、変換終了後に画面に反映する。

A5で編集できるのは表示行内の本文。段落の分割、ページをまたぐ選択、取り消し・やり直しの操作は B2 で、
DOCX への書き出しは A6 で扱う。

```powershell
pnpm test:a5
```

Chrome のテストは DevTools Protocol の IME 入力で、日本語の変換候補、確定、キャンセルをブラウザーに渡す。
変換の途中に実際の Worker の結果が届いた状態で、同じ DOM とフォーカスを維持し、続けて候補を更新できることを確認する。
Windows の IME の候補ウィンドウを使う手動確認は A7 で行う。文書モデルのテストでは、
確定時の履歴の記録、書式と元のパーツ位置の保持、空段落への挿入を確認する。

## A6 編集結果を DOCX として保存する

既存の DOCX を開いて本文を編集したら「保存」を押す。編集中の文書名で、ブラウザーのダウンロード設定に従って DOCX を出力する。
保存中は本文の編集と別ファイルへの切り替えを止める。変換中の IME 入力があれば破棄し、確定済みの本文を出力する。
失敗した場合は確定済みの編集を保持するので、そのまま編集を続けるか、もう一度「保存」を押せる。

変更した本文要素を元の XML に反映し、本文以外のパーツの内容はそのまま出力する。
変更がない文書は元のファイルと同じバイト列で出力する。変更のある文書は、ZIP 展開後の合計が 512 MiB までのファイルを保存できる。

```powershell
pnpm test:a6
```

テストでは、ダウンロードした DOCX を展開し、書式と編集箇所、編集していない XML、画像などのパーツを照合する。
Chrome で保存中の編集ロック、変換中の保存、生成やダウンロードの引き渡しに失敗した後の再試行も確認する。
A2の既定の長文候補を `WORD_CLONE_CANDIDATE` に指定すると、その文書の保存と再読み込みも検証する。
デスクトップ版 Word で開き直す確認は A7 で行う。

## A7 最初の往復を確認する

[基準文書と往復の検証記録](docs/verification/a2-a7-2026-12-06.md)

A2で確定した200ページの基準 DOCX を `WORD_CLONE_A7_BASELINE` に指定する。
基準文書が未確定の場合は `WORD_CLONE_CANDIDATE` を使って Chrome 側の流れを確認できる。

```powershell
pnpm test:a7
```

このテストは、初回計算中に3ページ目をスクロールして読み、冒頭の「試運転を終えた」の直前に
「本日の」を入力して確定する。DOCX をダウンロードし、Chrome で再度開いて編集箇所を確認する。
Chrome の DevTools Protocol の IME 入力を使い、初回表示中の観察と入力・出力の SHA-256 を `chrome.json` に記録する。

Windows の IME 候補ウィンドウを含めて確認する場合は、
`WORD_CLONE_A7_NATIVE_IME` を `1` に設定して同じコマンドを実行する。
テスト用 Chrome が本文の編集位置で待機するので、日本語 IME で「ほんじつの」と入力し、候補から「本日の」を確定する。
ダウンロードと Chrome での再読み込みはテストが続けて実行する。

テストが表示した記録のディレクトリを `$evidence` に指定して、独立した ZIP/XML の照合を行う。
想定した1か所以外に本文 XML の変更がないことと、他のパッケージ内のファイルが元と同じであることを確認する。

```powershell
$check = Get-Content -LiteralPath (Join-Path $evidence 'chrome.json') -Raw -Encoding utf8 | ConvertFrom-Json
python -X utf8 -B fixtures/verify_roundtrip.py $check.source $check.output --report (Join-Path $evidence 'package.json')
```

デスクトップ版 Word を使える Windows 端末では、A2の基準 DOCX と確認記録、A7のダウンロードをそろえて次を実行する。
Word が元文書を200ページと数えること、出力が開けること、編集位置の前後の文字と書式、段落と箇条書きのスタイルを照合する。
出力の自動改ページの差は初版の判定に使わない。

```powershell
./fixtures/confirm-word-roundtrip.ps1 -Baseline $check.source -BaselineReport $report -Download $check.output -Report (Join-Path $evidence 'word.json')
```

`$report` はA2の確認記録のパス。別の端末で実行する場合は、入力・出力それぞれの SHA-256 を
`chrome.json` の記録と照合し、その端末から参照できるパスを指定する。

## B1 差分改ページと仮想スクロール

初回は測定済みのページから表示する。編集後は、変更した段落の測定値を Worker に送り、
Rust/Wasm で影響を受けるページから計算し直す。未変更の境界に戻れた場合は、後続ページの境界を再利用する。
連続編集で古くなった計算は中断する。Worker と画面で基準版がずれた場合は全体を計算し直す。

画面には表示位置とその前後のページを組み立てる。離れたページへスクロールしても、入力中の行は保持する。
改ページ待ちに画面外へ出たページを開き直す場合も、確定済みの編集を表示する。

```powershell
cargo test --locked --manifest-path layout/Cargo.toml --target-dir (Join-Path $env:WORD_CLONE_RUN_DIR 'cargo-target')
pnpm test:b1
```

Rust のテストでは、先頭・中間・末尾の変更、複数箇所の変更、明示改ページ、空文書について全体計算と照合する。
Chrome のテストでは、変更の転送範囲、古い計算結果の無視、基準版の不一致からの復帰、
中間・末尾へのスクロール、描画範囲を出入りする間の編集と IME を確認する。

## B2 選択範囲・書式・取り消し

本文を選択し、ツールバーから太字、斜体、見出し1、箇条書き、文書内の段落スタイルを適用する。
画面外まで選択するには、始点を置いてからスクロールし、Shiftを押しながら終点をクリックする。
Ctrl+Shift+Home / End でも文書の先頭・末尾まで選択できる。Ctrl+C は選択範囲をプレーンテキストとしてコピーする。
上下キーは、隣の表示行で元の横位置に最も近い文字境界へ移動する。短い行や空行を挟んでも元の横位置を覚え、Shiftと組み合わせると選択範囲を伸縮できる。ページをまたぐ場合も同じ操作で移動できる。

Enterで段落を分け、段落先頭のBackspaceで前の段落と結合できる。
編集対象外の表やセクション境界などを消すことになる操作は受け付けない。
Ctrl+Z と Ctrl+Y、またはツールバーで直近100件を取り消し・やり直しできる。同じ文書を開いたままなら保存後も履歴を使える。
書式付きのコピー・貼り付けは B4 を参照する。

```powershell
pnpm test:b2
```

Chrome のテストは、画面外の本文を含むコピー・削除・書式変更、分割直後の日本語 IME、
上下キーでの横位置保持とページ間の選択、保存後の履歴、DOCX の再読み込みを確認する。文書モデルのテストは、逆方向の選択、書式と段落の分割、
書記素単位の移動、100件の履歴を確認する。

Word がある端末では、Chrome のテストが出力した `b2-word-evidence-*` の `formatted.docx` を使い、
テスト用の見出しと箇条書き、文字書式の適用範囲を Word でも照合できる。

```powershell
./fixtures/confirm-b2-word.ps1 -Document (Join-Path $evidence 'formatted.docx') -Report (Join-Path $evidence 'word.json')
```

[デスクトップ版Wordでの確認記録](docs/verification/b2-2026-12-07.md)

## B3 本文の検索・置換

Ctrl+F で本文検索を開く。入力すると最初の一致箇所まで移動し、現在の一致を強調する。「前へ」「次へ」または Shift+Enter / Enter で別の一致に移動できる。Esc で検索欄を閉じる。

Ctrl+H で置換を開く。「1件置換」は現在の一致を置換して次へ進む。「すべて置換」は本文全体の一致を1回の編集として置換する。置換後の文字列を空にすると一致した文字列を削除できる。一括置換はツールバーの「元に戻す」1回で戻せる。

大文字・小文字と全角・半角を区別する。検索と置換は直接編集できる本文の段落内を対象とし、折り返し行や文字書式をまたぐ一致も扱う。置換後の文字列全体に一致箇所の先頭文字の書式を引き継ぐ。表セルは C1、照合オプションとワイルドカードは C5 で扱う。

```powershell
pnpm test:b3
```

Chrome のテストでは、200ページの文書の150ページ目への移動、検索欄の日本語 IME、DOCX の再読み込み、一括置換の取り消しとやり直しを確認する。本文モデルのテストでは、UTF-16 オフセット、書式をまたぐ一致、連続した一致、空文字への置換を確認する。

## B4 Word とのコピー・貼り付け

Ctrl+C または Ctrl+X で、画面外を含む本文の選択範囲をプレーンテキストと書式付きHTMLの両方でコピーする。Word と Chrome の間で見出し、太字、斜体、箇条書きを往復できる。Ctrl+V で貼り付けた内容は DOCX に保存でき、1回で取り消せる。段落の途中に貼り付けると、前後の本文がある段落では貼り付け先の段落スタイルを使う。

```powershell
pnpm test:b4
```

Wordとの往復確認では、専用のPowerShellを `-STA` で起動し、`fixtures/confirm-b4-word.ps1 -CaptureTo` で取得したHTMLのパスを `WORD_CLONE_B4_WORD_HTML` に指定してテストを実行する。テストが出力した `chrome-clipboard.html` は、同じスクリプトの `-PasteFrom` で Word に貼り付けて照合する。

## B5 セクションと段落の組版

セクションごとの用紙寸法・余白で行とページの境界を計算する。「次の段落と分離しない」「段落を分割しない」「孤立行を防ぐ」の指定を自動改ページに反映し、段落内の明示改ページの前後は同じ段落として扱う。指定フォントが後から読み込まれた場合は本文を再測定する。

```powershell
pnpm test:b5
cargo test --locked --manifest-path layout/Cargo.toml --target-dir (Join-Path $env:WORD_CLONE_RUN_DIR 'cargo-target')
```

Word 16.0.20625.20174 で、B5のテストが保存した2セクションの DOCX を開き直した。第1セクションは縦向き・左余白54 pt、第2セクションは横向き・左余白75 ptで、編集した本文も保持された。

## B6 脚注・ヘッダー・フッター

本文の参照と脚注の先頭行を同じページに配置し、収まりきらない脚注の行は次のページに続く。セクションの設定に応じて先頭・偶数・既定のヘッダーとフッターを表示する。`PAGE` と `NUMPAGES` はエディター上のページ番号・総ページ数を表示し、総ページ数は計算中に「…」と表示する。DOCX には元のフィールドを保持する。

```powershell
pnpm test:b6
```

## B7 表と画像の表示

表の幅と行の高さをページ分割に使う。行内画像はパッケージから読み込み、指定の寸法で表示する。外部リンクの画像は「リンク画像」と記した枠を元の寸法で表示し、回り込みに必要な幅を取る。縦書きのセクションは位置を示し、保存時に元の内容と縦書き指定を保持する。

```powershell
pnpm test:b7
```

Word 16.0.20625.20174 で、本文を編集した DOCX から表と幅36 pt、高さ24 ptの行内画像を確認した。Chromeのテストでは、差し込みフィールドと埋め込みパーツが保存後も残ることを照合する。

## B8 既存のコメント・返信・変更履歴

段落を分割したりコメントの付いた文字を部分的に削除したりすると、残った文字に参照が追随する。参照範囲全体を削除した場合は、親コメントと返信も削除する。1回の取り消しで本文と参照が復元される。既存の変更履歴は DOCX に保持する。

```powershell
pnpm test:b8
```

## B9 新規作成と文書の切り替え

「新規文書」で文書名を指定し、空の文書を作成する。未保存の文書から新規作成や別ファイルに切り替えるときは、保存して開く、変更を破棄して開く、キャンセルの3択を表示する。未保存の変更がある間はタブを閉じる操作と再読み込みでChromeの確認が出る。

```powershell
pnpm test:b9
```

## C1 表の編集と改ページ

本文の挿入位置を指定し、「表を挿入」で行列数を選ぶ。セルを選ぶと、本文の編集、行列の追加・削除、見出し行の繰り返し、行分割の設定を操作できる。Ctrl+H は編集可能なセルも置換対象に含める。Wordでは分割禁止の行が1ページより高い場合にも複数ページに分かれることを確認し、Chromeでもセルの行境界で分割する。

```powershell
pnpm test:c1
```

## C2 画像を編集する

「画像を挿入」で端末の画像を行内に配置する。画像を選ぶと幅・高さと折り返し方式を変更でき、ドラッグで配置を調整できる。同じ画像を複数回挿入した場合は元の画像データを共有し、寸法・位置は配置ごとに保持する。

```powershell
pnpm test:c2
```

## C3 レビュー

「レビュー」で作成者名を指定し、選択した本文にコメントを付ける。返信はコメント一覧から追加する。「変更の記録」をオンにすると本文の挿入・削除を記録でき、一覧から承認・却下する。作成者名は同じChromeプロファイルで再利用する。記録済みの作成者は作成時の名前を保持する。

## C4 文書設定

「文書設定」で段落スタイルの文字サイズ、段落の改ページ条件、セクションの用紙寸法・余白を変更できる。既定のヘッダーとフッターを編集し、本文のカーソル位置に脚注を追加できる。ヘッダー・フッターの `{PAGE}` と `{NUMPAGES}` はページフィールドとして保存する。

## C5 検索条件とワイルドカード

検索オプションで大文字・小文字と全角・半角の区別を切り替えられる。ワイルドカードでは `?`、`*`、文字集合、回数指定、単語境界、グループを使える。置換文字列の `\1` などは一致したグループの文字と書式を引き継ぐ。

## C6 オフライン再起動

HTTPS またはローカルのHTTPサーバーから起動すると、Service Worker が静的配布物をキャッシュする。準備後は、同じChromeプロファイルからオフラインで起動し、端末のDOCXを編集・レビュー・保存できる。

```powershell
pnpm test:c3
pnpm test:c4
pnpm test:c5
pnpm test:c6
```

## C7 公開判定

[200ページの複合文書による検証記録](docs/verification/c7-2026-12-07.md)

## D リボンUI

ファイル、ホーム、挿入、レイアウト、参照設定、校閲などのタブから、用途別のコマンドを選ぶ。表や画像をクリックすると、その対象の専用タブが現れる。文書上部のクイック操作から保存と取り消し・やり直しができる。下線、図形、テーマ、ズームなどの未実装のコマンドは無効表示になる。コピー・切り取り・貼り付けはキーボードショートカットで使える。

左右の矢印キーでタブを移動し、EnterまたはSpaceで開く。右端のボタンでリボンを折りたためる。リボンのタブ移動、無効コマンド、文書の選択保持、保存と再読み込みは次で確認できる。

```powershell
pnpm test:d
```
