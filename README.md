# Description
A VBA tool that imports JSON data into a Japanese résumé template based on a sample from Japan’s Ministry of Health, Labour and Welfare.<br>
# 履歴書 JSON インポート

厚生労働省が公開した履歴書サンプルをベースに、履歴書の各項目を JSON ファイルで個別に定義し、Excel の履歴書テンプレートへ取り込む VBA マクロです。<br />
使っているサンプルファイル：<br>
https://jsite.mhlw.go.jp/saitama-roudoukyoku/content/contents/000900320.xls<br>
https://jsite.mhlw.go.jp/saitama-roudoukyoku/hourei_seido_tetsuzuki/shokugyou_taisaku/rirekisyo-yoshiki.html


## ファイル構成

| ファイル | 内容 |
| --- | --- |
| `R3_excel_rireisyo.xlsm` | VBA マクロを実行する Excel 履歴書テンプレート |
| `R3_excel_rireisyo.xls` | Excel 履歴書テンプレート（マクロ非対応形式） |
| `ImportRirekisho.bas` | JSON を読み込み、アクティブシートへ書き込む VBA モジュール |
| `profile.json` | 本人情報、連絡先、志望動機・自己 PR、本人希望欄 |
| `academic.json` | 学歴 |
| `jobs.json` | 職歴 |
| `qualification.json` | 免許・資格 |

JSON ファイルは UTF-8 で保存してください。サンプル JSON の内容は記入例です。実際に使用する前にご自身の情報へ置き換えてください。

## 使い方

1. Excel のデスクトップ版で `R3_excel_rireisyo.xlsm` を開きます。
2. 必要に応じてマクロを有効にします。別のブックで使う場合は、VBA エディター（`Alt` + `F11`）から `ImportRirekisho.bas` をインポートし、ブックを `.xlsm` 形式で保存します。
3. 4 つの JSON ファイル（`profile.json`、`academic.json`、`jobs.json`、`qualification.json`）を、マクロを実行する `.xlsm` ファイルと同じフォルダーに置きます。ファイル名は変更しないでください。
4. 履歴書テンプレートのシートをアクティブにして、`Alt` + `F8` を押します。
5. マクロ一覧から `ImportRirekishoJson` を選択して実行します。

マクロはアクティブシートにデータを書き込みます。テンプレート以外のシートを選んで実行しないでください。読み込みに失敗した場合はエラーメッセージが表示されます。

## JSON ファイルと Excel 項目の対応

### `profile.json` — 本人情報など

| JSON キー | Excel の項目 | セル |
| --- | --- | --- |
| `application_date` | 日付（現在） | `F3` |
| `name_kana` | ふりがな（氏名） | `D5` |
| `name` | 氏名 | `B7` |
| `birth_date_and_age` | 生年月日・年齢 | `B10` |
| `gender` | 性別 | `I10` |
| `address_kana` | ふりがな（現住所） | `D12` |
| `address_postal_and_street` | 現住所 | `D13` |
| `phone` | 電話（現住所） | `I13` |
| `contact_kana` | ふりがな（連絡先） | `D17` |
| `contact_phone` | 電話（連絡先） | `I19` |
| `contact_postal_and_street` | 連絡先住所 | `B20` |
| `motivation_and_strengths` | 志望の動機、特技、好きな学科、アピールポイントなど | `L33` |
| `preferences` | 本人希望記入欄 | `L46`～`L49`（1 行につき 1 セル、最大 4 行） |

### `academic.json` と `jobs.json` — 学歴・職歴

それぞれ、次の形式の JSON 配列です。配列内の各オブジェクトが履歴書の 1 行に対応します。

```json
[
  {
    "year": "2023",
    "month": "4",
    "content": "〇〇大学　入学"
  }
]
```

| JSON ファイル | Excel の項目 | 書き込み先 |
| --- | --- | --- |
| `academic.json` | 学歴 | 履歴書中央の学歴・職歴欄（年 `B` 列、月 `C` 列、内容 `D` 列） |
| `jobs.json` | 職歴 | 同じ欄の学歴の後（年 `B` 列、月 `C` 列、内容 `D` 列）。学歴と職歴の両方がある場合は間に「職歴」の見出しが入ります。 |

学歴・職歴欄で使用できる行は 10 行です。両方を入力する場合、「職歴」の見出し行も 1 行分として数えます。

### `qualification.json` — 免許・資格

`academic.json` と同様に、`year`、`month`、`content` を持つオブジェクトの配列です。配列の順番に、免許・資格欄へ記入されます。

| 配列の順番 | Excel の行 | 列 |
| --- | --- | --- |
| 1 | 4 | 年 `L`、月 `M`、内容 `N` |
| 2 | 6 | 年 `L`、月 `M`、内容 `N` |
| 3 | 8 | 年 `L`、月 `M`、内容 `N` |
| 4 | 9 | 年 `L`、月 `M`、内容 `N` |
| 5 | 10 | 年 `L`、月 `M`、内容 `N` |
| 6 | 12 | 年 `L`、月 `M`、内容 `N` |
| 7 | 14 | 年 `L`、月 `M`、内容 `N` |
| 8 | 16 | 年 `L`、月 `M`、内容 `N` |
| 9 | 18 | 年 `L`、月 `M`、内容 `N` |
| 10 | 21 | 年 `L`、月 `M`、内容 `N` |
| 11 | 22 | 年 `L`、月 `M`、内容 `N` |
| 12 | 25 | 年 `L`、月 `M`、内容 `N` |
| 13 | 27 | 年 `L`、月 `M`、内容 `N` |
| 14 | 29 | 年 `L`、月 `M`、内容 `N` |

## 入力時の注意

- マクロは 4 つの JSON ファイルをすべて読み込みます。使用しない項目がある場合も、ファイル自体は同じフォルダーに用意してください。
- JSON のキー名は変更しないでください。想定外のキーや、複数ファイル間で重複するキーがあるとインポートは中止されます。
- 学歴・職歴は見出し行を含めて合計 10 行以内にしてください。免許・資格は最大 14 件です。
- `preferences` は最大 4 行です。改行文字"\n"を使います。
- 年、月、内容などの値は文字列で指定してください。

