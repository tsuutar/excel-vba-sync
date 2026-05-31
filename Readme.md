# Excel VBA Sync Tool

Excel ブック内の VBA モジュールを、ローカルフォルダと同期するための Python ツールです。
VBA ソースをファイルとして取り出し、Git でバージョン管理できるようにします。

## 概要

本ツールでは、以下の操作を行えます。

- **pull**: Excel ブック内の VBA モジュールをフォルダへ出力
- **push**: フォルダ内の VBA ソースを Excel ブックへ反映
- **diag**: VBA プロジェクトへアクセス可能か診断

想定する運用は、Excel ブックからソースを取り出し、エディタで編集した後、差分を確認してブックへ反映する流れです。

## 前提条件

以下の環境が必要です。

- Windows
- Microsoft Excel
- Python 3.10 以降

### Python 依存ライブラリのインストール

```powershell
pip install pywin32
```

### Excel の設定

Excel のトラストセンターで、以下の設定を有効にしてください。

> VBA プロジェクト オブジェクト モデルへのアクセスを信頼する

この設定が無効の場合、VBA モジュールの読み書きや診断に失敗します。

## VBA ソースフォルダ構成

VBA ソースは、モジュール種別ごとに以下の構成で管理します。

```text
vba_src/
├─ Module/    # 標準モジュール（*.bas）
├─ Class/     # クラスモジュール（*.cls）
├─ Form/      # ユーザーフォーム（*.frm / *.frx）
└─ Document/  # ThisWorkbook / Sheet モジュール（*.cls）
```

## 推奨ワークフロー

### 1. Excel ブックから VBA ソースを出力する

初回は `pull` を実行し、Excel ブック内の VBA モジュールを `vba_src/` 配下へ出力します。

```powershell
python vba_sync.py pull .\Book1.xlsm .\vba_src --clean --log-file .\logs\vba_sync_pull.log
```

`--clean` を指定することで、出力先を整理した状態で同期できます。

### 2. ソースコードを編集する

出力された `vba_src/` 配下のファイルを、Visual Studio Code などのエディタで編集します。

```text
vba_src/
├─ Module/
├─ Class/
├─ Form/
└─ Document/
```

このフォルダを Git 管理対象とすることで、VBA ソースの変更履歴を追跡できます。

### 3. 反映前にドライランで確認する

編集内容を Excel ブックへ反映する前に、`--dry-run` を指定して実行内容を確認します。

```powershell
python vba_sync.py push .\Book1.xlsm .\vba_src --dry-run --log-file .\logs\vba_sync_push_dry.log
```

実際のブックを変更せずに、反映対象やログを確認できます。

### 4. 編集内容を Excel ブックへ反映する

確認後、`push` を実行して VBA ソースを Excel ブックへ反映します。

```powershell
python vba_sync.py push .\Book1.xlsm .\vba_src --log-file .\logs\vba_sync_push.log
```

## 診断

VBA プロジェクトへのアクセスに失敗する場合は、`diag` コマンドで診断できます。

```powershell
python vba_sync.py diag .\Book1.xlsm
```

診断に失敗する場合は、以下を確認してください。

- 対象の `.xlsm` ファイルがアクセス可能であること
- Excel のトラストセンター設定で、VBA プロジェクト オブジェクト モデルへのアクセスが許可されていること

## 利用時の注意事項

- `push` 実行前に、対象の Excel ブックをバックアップすることを推奨します。
- 編集対象の VBA ソースは、`push` 前に `--dry-run` で確認してください。
- ユーザーフォームを扱う場合は、`.frm` と `.frx` をセットで管理してください。

## 実行例

```powershell
# Excel ブックから VBA ソースを取得
python vba_sync.py pull .\Book1.xlsm .\vba_src --clean --log-file .\logs\vba_sync_pull.log

# VBA ソースを編集後、反映内容を確認
python vba_sync.py push .\Book1.xlsm .\vba_src --dry-run --log-file .\logs\vba_sync_push_dry.log

# Excel ブックへ反映
python vba_sync.py push .\Book1.xlsm .\vba_src --log-file .\logs\vba_sync_push.log

# VBA プロジェクトへのアクセス診断
python vba_sync.py diag .\Book1.xlsm
```
