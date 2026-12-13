# Cat5Dev

[English](../../README.md) | 日本語 | [简体中文](../zh-CN/README.zh-CN.md)

Cat5Dev は、CATIA V5 の VBA マクロを VSCode で開発するための拡張機能です。
CATIA の VBA プロジェクトと VSCode の間でモジュールをやり取りし、VSCode 上で補完・Lint・整形を使って編集できます。

<img src="images/workflow.svg" alt="VSCode で編集し、Push で CATIA に送り、CATIA の VBA エディタで保存する" width="760">

---

## 主な機能

| 機能 | 概要 | 詳細 |
|------|------|------|
| **Pull / Push** | CATIA の VBA プロジェクトと `modules/` フォルダの間でモジュールを同期。変更のあったものだけを送り、削除の前には確認 | [同期](sync.md) |
| **モジュールツリー** | サイドパネルにモジュールを種類別に表示。名前変更・削除・パスのコピー | [同期](sync.md#モジュールツリー) |
| **IntelliSense** | CATIA API を含むコード補完、ホバー、定義へ移動、引数のヒント、存在しないメンバーの検出 | [IntelliSense](intellisense.md) |
| **シンボルナビゲーション** | アウトライン、パンくずリスト、`Ctrl+Shift+O` でプロシージャへ移動 | [IntelliSense](intellisense.md#シンボルナビゲーション) |
| **VBA Lint** | `Option Explicit` 漏れ、未使用変数、`End If` の書き忘れ、CATIA の VBA で表せない文字など 10 種類のルール（既定は無効） | [Lint とフォーマッタ](lint-format.md#vba-lint) |
| **VBA フォーマッタ** | キーワードの大文字化、インデント、空白・空行の整理（既定は無効） | [Lint とフォーマッタ](lint-format.md#vba-フォーマッタ) |
| **多言語表示** | 日本語・English・简体中文 | [設定](configuration.md#表示言語) |

<img src="images/screenshot-completion.png" alt="CATIA API の補完" width="560">

---

## 動作環境

- Windows（64 ビット）
- CATIA V5 が起動しており、同期したい VBA プロジェクトが開かれていること
- **Pull / Push の前に、CATIA の VBA エディタ（`Alt+F11`）を一度開いていること**（その後は閉じてもかまいません）
- VSCode 1.85 以降

CATIA とは、同梱のヘルパー `catia-run.exe` を通じて COM で通信します。このヘルパーは Windows 10/11 に標準搭載の .NET Framework 4.x で動作します。

プロジェクト選択や Pull / Push のときは、CATIA の中に仲介用の VBA プロジェクト `C5D_Bridge` を一時的に読み込み、終わると外します。処理中の短い間だけ VBA エディタに `C5D_Bridge` が表示されることがありますが、保存はされません。VBScript は使いません（[仕組み](sync.md#catia-とのやり取りの仕組み)）。
`C5D_Bridge` のファイルは `%LOCALAPPDATA%\Cat5Dev\bridge\` に置き、処理のたびにそこへリンク（ディスクはほとんど使いません）を作ります。リンクは CATIA の起動中は使用中のため残りますが、CATIA を終了した後の次の処理のときに自動で削除されます（[`bridge` フォルダのファイル](sync.md#bridge-フォルダのファイル)）。

---

## インストール

Cat5Dev は `.vsix` ファイルで配布しています。

1. **`.vsix` ファイルをダウンロード**\
   [リリースページ](https://github.com/kantoku-code/Cat5Dev/releases) から `cat5dev-x.x.x.vsix` を取得します。

2. **VSCode にインストール**\
   拡張機能ビュー（`Ctrl+Shift+X`）を開き、右上の `⋯` メニューから **VSIX からのインストール...** を選びます。

   ![インストール手順](images/installation.png)

3. **ファイルを選択**\
   ダウンロードした `.vsix` ファイルを選んでインストールします。

> [!WARNING]
> **初めて使う前に、CATIA V5 の設定フォルダをバックアップしてください。**\
> まれに CATIA の設定が壊れることがあります。バックアップがあれば元に戻せます。
>
> 1. `Win+R` を押して `%APPDATA%` と入力する
> 2. `Dassault Systemes\CATSettings` フォルダを開く
> 3. フォルダをコピーして、安全な場所（デスクトップ、OneDrive など）に貼り付ける
> 4. 名前を変えておく（例：`CATSettings_backup_2026-04-18`）

---

## はじめに

1. VSCode で作業用のフォルダを開きます。
2. コマンドパレット（`Ctrl+Shift+P`）から **`CATIA: Initialize Project (cat5dev.toml)`** を実行します。\
   設定ファイル `cat5dev.toml` と `.gitignore` が作成されます（実行しなくても、手順 5 でプロジェクトを選ぶと `cat5dev.toml` は作られます。`.gitignore` は作られません）。
3. CATIA V5 を起動し、同期したい VBA プロジェクトを開きます。\
   **VBA エディタ（`Alt+F11`）も一度開いてください。** VBA エディタを一度も開いていないと Pull / Push はできません（その後は閉じてもかまいません）。
4. アクティビティバーの **CATIA V5 VBA** アイコンを押してパネルを開きます。
5. ⚙️ ボタンを押し、対象の VBA プロジェクトを選びます。
6. ☁️↓ ボタン（Pull）を押すと、モジュールが `modules/` フォルダに取り込まれます。
7. VSCode でコードを編集します。
8. ☁️↑ ボタン（Push）を押すと、変更が CATIA に送られます。
9. **CATIA の VBA エディタでプロジェクトを保存します**（下記の注意を参照）。

<img src="images/screenshot-panel.png" alt="Cat5Dev パネル" width="560">

> [!TIP]
> Lint とフォーマッタは既定で無効です。使う場合は `cat5dev.toml` の `[lint]` と `[formatter]` で `enabled = true` にしてください（[Lint とフォーマッタ](lint-format.md)）。

---

## 重要：Push の後は CATIA の VBA エディタで保存してください

Push は CATIA のメモリ上の VBA プロジェクトに書き込むだけです。**保存しないまま CATIA を閉じると、Push した変更はすべて失われます。**\
VSCode から Push した後は、CATIA の VBA エディタで保存してください（`Ctrl+S`）。

また、Push では **VSCode 側に無いモジュールを CATIA から削除するかどうか** を確認されることがあります。内容をよく確認してから選んでください（[同期](sync.md#pushvscode--catia)）。

---

## CATIA の VBA で表せない文字（VBA010）

CATIA の VBA はコードを Windows の ANSI コードページで保持するため、そのコードページで表せない文字（絵文字など）は Push すると `?` などの別の文字に置き換わります。Lint ルール VBA010 `non_ansi_character` は、そのような文字を Push の前に警告します（Lint を有効にしている場合）。

- 判定に使うコードページは、`cat5dev.toml` の `[lint.rules]` の `ansi_code_page` です。Cat5Dev が作る `cat5dev.toml`（`CATIA: Initialize Project (cat5dev.toml)`、または ⚙️ でプロジェクトを選んだときに無ければ作成）には、表示言語に合わせた値（日本語 = 932 / 英語 = 1252（Windows-1252）/ 中国語 = 936）が書かれます。`0` にするとシステムの ANSI コードページを自動で検出します。
- 🌐 ボタン（`CATIA: Switch Language`）で表示言語を切り替えると、`language` と一緒に `ansi_code_page` も切り替えた言語の値に書き換わります（手で書いた値や `0` も上書きされます）。切り替えるとすぐに Lint し直して反映されます。
- 英語の 1252 は、英語版 CATIA の実機ではまだ確かめていません。
- `ansi_code_page` は Lint の判定だけに使う設定で、Push / Pull の動作には影響しません。0.7.0 で廃止された `[project]` の `encoding` とは別物です。

詳しくは [VBA010](lint-format.md#vba010-catia-の-vba-で表せない文字) と [表示言語](configuration.md#表示言語) を参照してください。

---

## ドキュメント

| ページ | 内容 |
|--------|------|
| [CATIA との同期](sync.md) | Pull / Push の動作と確認ダイアログ、モジュールツリー、仕組み（仲介プロジェクト C5D_Bridge と `bridge` フォルダ）、同期ロックと復旧、文字コード |
| [IntelliSense](intellisense.md) | 補完・ホバー・定義へ移動・引数のヒント、型ヒント `'@As`、CATIA API の型情報 |
| [Lint とフォーマッタ](lint-format.md) | Lint のルール一覧、フォーマッタの処理内容とオプション |
| [設定リファレンス](configuration.md) | `cat5dev.toml` の全項目、表示言語、VSCode の設定、作成されるファイル |
| [トラブルシューティング](troubleshooting.md) | よくある問題と対処、出力パネルの見方 |

---

## 制限事項

- VSCode 上でのデバッグ実行はできません。デバッグには CATIA の VBA エディタを使ってください。
- ユーザーフォームはコードだけを扱います。フォームのデザイン（コントロールの配置）は CATIA の VBA エディタで編集してください。
- 新しいユーザーフォームは Push で作成できません。CATIA 側で同じ名前の空のフォームを先に作ってください。

---

## なぜ VBA なのか

CATIA V5 のマクロ開発をいくつかの言語で試してきましたが、最終的に VBA に戻ってきた理由がいくつかあります：

- **ネイティブサポート** — VBA は CATIA V5 に直接組み込まれています
- **最良の開発環境** — VBE は今でも最も充実した安定した選択肢です
- **驚くほど速い** — 多くのケースで VBA が他の選択肢を上回りました
- **コンパクトな配布** — 外部ランタイムや依存関係が不要です

VBA という言語が好きかどうか？\
それはまた別の話です。

---

## ライセンス

MIT
