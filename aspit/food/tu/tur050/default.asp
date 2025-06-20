<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.6.19 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「売掛元帳」・初期アクセスファイル(メーカー仕入先)
'*  備考        : 
'*  更新履歴    : Rev 16.8.31  新規作成 by 佐藤
'*              : Rev 16.12.7  店舗セレクト用絞込みボタンをなくすなどの改修対応 by 吉村
'*              : Rev 17.3.28  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 17.7.31  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) 請求書・売掛元帳の機能改修 by 力久
'*              : Rev 17.10.31 【保守対応】店舗小計表示選択時のみ部門小計表示選択可能に対応（help-1566） by 力久
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.10.8  取引していない企業を買掛締状況一覧から除外する対応(help-4424)  by 白水
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978) by 小川
'*              : Rev 20.2.12 No.86 「請求書」「買掛承認」の画面仕様変更の件（s-1044） by 田中(瑞)
'*              : Rev 20.2.28  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031）help-4424修正分を元に戻す by 川村
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'*              : Rev 24.6.13  V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 24.9.19 V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 白水
'*              : Rev 24.11.15 V2A9-1056 売掛照合と買掛照合のPHP化対応（s-1333） by 高柳
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'*              : Rev 25.6.19  V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303）-テストリリース後対応 by 山下
'************************************************************************
%>
<!--#INCLUDE FILE="../tur050/include_default.asp"-->
<%
SESSION("PROCID") = "tur050"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
End If


Call asInitialize_Default()


'ファイル説明（画面依存）
'　================================================================
'　|
'　|●kensaku_***.asp
'　|　検索画面の処理
'　|
'　|●kensakuLoad_meisai.asp
'　|　明細検索処理時のajax処理
'　|
'　|●kensakuAjax_create_output_data.asp
'　|　選択データ出力時のajax処理
'　|
'　|●kensakuAjax_historyLayer.asp
'　|　出力履歴レイヤのajax処理
'　|
'　|●kensakuAjax_KaikakejimeLayer.asp
'　|　買掛締状況一覧レイヤのajax処理
'　|
'　|●kensakuAjax_SetteiLayer.asp
'　|　金額計算設定内容レイヤのajax処理
'　|
'　|●kensakuAjax_preview.asp
'　|　帳票出力処理時のajax処理
'　|
'　|●pop_pdf.asp
'　|　PDF画面を表示
'　|
'　================================================================
'
'
'ファイル説明（画面非依存）
'　================================================================
'　|
'　|●default.asp
'　|　初期呼び出しファイル
'　|
'　|●default.css
'　|　プログラム固有CSSファイル
'　|
'　|●default.js
'　|　プログラム固有JSファイル
'　|
'　|●default_const.asp
'　|　定数定義ファイル
'　|
'　|●default_dim.asp
'　|　変数定義ファイル
'　|
'　|●default_dispatcher.asp
'　|　振り分け処理ASP
'　|
'　|●default_framework.asp
'　|　フレームワーク処理ASP。原則編集禁止
'　|
'　|●default_vbsfunction.asp
'　|　VBScript関数定義ファイル
'　|
'　|●include_ajax.asp
'　|　ajax呼び出し受付asp用の一括INCLUDEファイル
'　|
'　|●include_default.asp
'　|　default.aspのための一括INCLUDEファイル
'　|
'　================================================================
%>
