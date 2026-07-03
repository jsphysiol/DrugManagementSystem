# DrugManagementSystem
A laboratory reagent management app using GAS (Google App Script)
GAS(Google App Script)を用いた研究室の試薬管理アプリ

## How to use
1. Create a new Google Spreadsheet and go to ‘Add-ons’ → ‘Apps Script’
2. Create ‘Code.gs’ and ‘Index.html’ from File, then enter the code
3. On line 11 of ‘Code.gs’: const SPREADSHEET_ID = ‘’, enter the string from
   https://docs.google.com/spreadsheets/d/この部分/edit
   ‘this part’ for the relevant spreadsheet, then save
4. Deploy
5. Open the URL to start using it.

## 使い方
1. Google SpreadSheetを新規作成し、「拡張機能」→「Apps Script」
2. ファイルから「Code.gs」、「Index.html」を作成し、コードを入力する
3. 「Code.gs」の11行目：const SPREADSHEET_ID = "" に当該スプレッドシートの、
   https://docs.google.com/spreadsheets/d/この部分/edit
   「この部分」の文字列を入れて保存
4. デプロイ
5．URLを開くと使えます。

## Disclaimer
This software is provided for research and educational purposes only.
It is supplied "as is", without warranty of any kind.
Users are responsible for verifying the accuracy of all data and ensuring that the software is suitable for their intended use.
The authors accept no liability for any loss or damage arising from the use of this software.
This software is intended as a laboratory inventory management aid and must not be considered the authoritative record of chemical inventories, regulatory compliance, or safety information. Users are responsible for verifying all inventory records and safety information.

## 免責事項
本ソフトウェアは研究・教育目的で提供するものです。動作やデータの正確性を保証するものではありません。本ソフトウェアの利用により生じた直接的または間接的な損害について、作成者は一切の責任を負いません。利用者自身の責任において内容を確認の上、ご利用ください。
（本ソフトウェアは研究室の在庫管理を支援するためのものです。薬品管理台帳、安全管理、法令対応の公式記録として利用するものではありません。最終的な確認は利用者が行ってください。）

