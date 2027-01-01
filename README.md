# SQLServer SampleScript

SQL Server のサンプルクエリ集です。著書「SQL Server Transact-SQLプログラミング 実践開発ガイド」のサンプルで、祝日の計算は著書の掲載から直してあります。

<p align="center">
<a href="docs/img/cover.png"><img src="docs/img/cover.png" alt="SQLServer SampleScript の表紙。祝日の実行結果の表" width="100%"></a>
</p>

## 実行例

<table>
<tr>
<td width="50%" valign="top">
<a href="docs/img/holidays.png"><img src="docs/img/holidays.png" alt="sp_holiday_setdata で作った2026年の祝日と休日の表" width="100%"></a><br>
<b>祝日と休日</b><br><code>sp_holiday_setdata</code> で、指定した年の休日を作ります。
</td>
<td width="50%" valign="top">
<a href="docs/img/business-days.png"><img src="docs/img/business-days.png" alt="fn最終営業日 で求めた2026年の月ごとの最終営業日" width="100%"></a><br>
<b>最終営業日</b><br><code>fn最終営業日</code> が、休日を除いた月の最後の日を返します。
</td>
</tr>
<tr>
<td width="50%" valign="top">
<a href="docs/img/tax.png"><img src="docs/img/tax.png" alt="消費税の3つの関数を、4つの日付で実行した結果の表" width="100%"></a><br>
<b>消費税</b><br>日付に合う税率で、消費税額・税込金額・税抜金額を返します。
</td>
<td width="50%" valign="top">
<a href="docs/img/categories.png"><img src="docs/img/categories.png" alt="サンプルの分類を並べた図" width="100%"></a><br>
<b>分類</b><br>フォルダごとに、下の一覧のサンプルがあります。
</td>
</tr>
</table>

## 消費税関連

1. `fn消費税.sql`…指定した日付の期間に該当する税抜金額から消費税額を返すストアドファンクションです。消費税率テーブルの構造と作成については、著書をお読みください。
1. `fn税抜.sql`…指定した日付の期間に該当する消費税率から税抜金額を返すストアドファンクションです。
1. `fn税込.sql`…指定した日付の期間に該当する消費税率から税込金額を返すストアドファンクションです。

## 日付操作

1. `fn_getdate_excepttime.sql`…引数に指定された日付型から時刻要素を取り除いて返すストアドファンクションです。
1. `fn_getdate_dayofweek.sql`…任意の年月の第ｎ回目の〇曜日の日付を求めるストアドファンクションです。
1. `fn_getdate_monthstart.sql`…月初を返すストアドファンクションです。
1. `fn_getdate_monthend.sql`…月末を返すストアドファンクションです。
1. `fn_getdate_syunbun.sql`…引数に指定された年の春分の日を返すストアドファンクションです。
1. `fn_getdate_syuubun.sql`…引数に指定された年の秋分の日を返すストアドファンクションです。

## 祝日を考慮した営業日と定休日の判定

1. `sp_holiday_insert.sql`…引数に指定された日付を休日テーブルに追加するストアドプロシージャです（日曜日なら翌日も追加します。1月3日は除きます）。休日テーブルの構造と作成については、著書をお読みください。
1. `sp_holiday_setdata.sql`…休日テーブルに指定した年の休日（土日、祝日、振替休日、年末年始）を追加するストアドプロシージャです。
1. `fn最終営業日.sql`…任意の年月の最終営業日を求めるストアドファンクションです。

## データが入力されていない日を取得

1. `fn_getdigits.sql`…数値の開始と終了を指定し、該当する範囲の数列の集合をテーブルとして返すストアドファンクションです。

## ストアドプロシージャ内での例外処理

1. `sp_returnerror.sql`…エラーの詳細を返すストアドプロシージャです。

## データベースオブジェクト操作

1. `sp_get_process.sql`…指定したホスト名が生成した SQL Server のプロセスを取得し、spid を返すストアドプロシージャです。
1. `sp_kill_process.sql`…指定した spid のプロセスを削除するストアドプロシージャです。

## 高度なテーブル構造変更

1. `copy_table_oldver.sql`…同一システムのデータベースにおいて、あるデータベースから別のデータベースへすべてのテーブルの内容をコピーします。

## パスワードをデータベースに保存

1. `fn_create_hash.sql`…引数に指定された文字列を暗号化して返すストアドファンクションです。

## 第三・第四水準漢字の扱い

1. `create_table.sql`…高水準テーブルを作成します。
1. `文字一覧.sql`…高水準テーブルにレコードを追加します。
1. `第3・4水準対応文字一覧.xlsm`…高水準テーブルにレコードを追加する INSERT コマンドを生成するエクセルマクロです。

## SQL Server のサービスが停止している場合の対処

1. `RewriteAuth_MSSQLService.vbs`…Windows OS の Power Users グループに SQL Server サービスの実行権限を付与する VBScript です。
1. `StartMSSQLService/basMain.bas`…SQL Server サービスが停止している場合、起動するためのエクセルマクロの標準モジュールです。

## データベース比較クエリ

1. `データベース比較クエリ.sql`…2つのデータベースに存在するすべてのテーブルを比較し、違いを表示します。

## ログインユーザー生成

1. `ログインユーザー生成.sql`…セキュリティのために、SQL Server に接続できるユーザーをデータベースごとに生成するときに使います。

## 注意

- `copy_table_oldver.sql` は、コピー元にあるテーブルについて、**コピー先の行をすべて消してから**入れ直します。実行の前にバックアップを取ってください。
- `fn_create_hash.sql` は MD5 を使っています。実際のパスワードの保存には使わないでください。
- `basMain.bas` が呼び出すフォーム `frmDialog` は、このリポジトリに入っていません。
- 休日テーブル・消費税率テーブルの定義は、著書に掲載しています。

<sub>実行例の画像は、SQL Server LocalDB で試験用のテーブルを作って実行した結果を表にしたものです。消費税率は試験用の値です。画像を押すと大きく見られます。</sub>
