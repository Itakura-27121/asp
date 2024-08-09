<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 24.8.8 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「発注状況一覧」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.7.12  include修正 by yamamura
'*              : Rev 14.10.23 MonitorLog出力 by 森川
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 15.12.1  発注条件設定より遷移時リストデータ(店舗/部門/科目/発注分類)チェック追加 by tamura
'*              : Rev 16.2.12  No.15_081 レスポンス対応 by yamamura
'*              : Rev 16.3.31  IE10以降において、発注コメント改行使用時に文字化けが発生する不具合を修正 by 末永
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 以下の対応を実施 by 吉村
'*              :              →簡単ログオン対応、部門選択対応、レスポンス改善
'*              : Rev 16.11.9  画面遷移後の、件数・金額更新追加 by 吉村
'*              : Rev 16.11.25 通常発注方法の取得を修正 by 吉村
'*              : Rev 17.1.26  No.16_084 発注分類初期値の優先順位変更(s-580) by 藤本
'*              : Rev 17.2.8   配送部門の即受け分が表示されないバグ対応 by 高木
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 18.5.21 No.18_027 【ウオクニ】小分け可否設定、発注入力画面のPHP対応(s-845、s-857) by 鈴木
'*              : Rev 19.10.31 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 21.8.11  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No20 by 吉村
'*              : Rev 22.2.3   No.329 発注コメント入力の不具合改修 (s-1148) by tamura
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*  			: Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'*  			: Rev 24.8.8   V2A9-856 iOS17・Android13対応 by 高柳
'************************************************************************
%>
<!--#INCLUDE FILE="../thf100/include_default.asp"-->
<%
SESSION("PROCID") = "THF100"
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


'ファイル説明（画面依存）
'　================================================================
'　|
'　|●meisai_***.asp
'　|　明細検索、表示画面の処理
'　|
'　|●meisaiLoad_meisai.asp
'　|●meisaiLoad_meisai_html.asp
'　|　検索結果画面の処理
'　|
'　|●meisaiAjax_preUpdateGotoTHF020.asp
'　|　発注入力遷移前更新処理のajax処理
'　|
'　|●comment_***.asp
'　|　発注コメント入力画面の処理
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
'　|●program.css
'　|　プログラム固有CSSファイル
'　|
'　|●default_js.asp
'　|　プログラム固有JavaScript
'　|
'　|●default_vbs.asp
'　|●default_html.asp
'　|　画面処理と表示の制御、全画面共通の処理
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
