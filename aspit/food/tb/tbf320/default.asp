<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 16.4.5 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「違算人件費チェック/再計算」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'*              : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
%>
<!--#INCLUDE FILE="../tbf320/include_default.asp"-->
<%
'下の"tbf320"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tbf320"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
End If
aplngFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


'フォルダ説明
'　================================================================
'　|
'　|●images
'　|　このプログラムでのみ利用する画像ファイルを配置する。
'　|
'　================================================================
'
'
'ファイル説明（画面依存）
'　================================================================
'　|
'　|●kensaku_***.asp
'　|　検索画面の処理
'　|
'　|●kensakuLoad_meisai.asp
'　|　明細検索処理時のajax処理
'　|
'　|●kensakuLoad_kensaku.asp
'　|　企業セレクタ変更時のajax処理
'　|
'　|●kensakuAjax_IsanLayer.asp
'　|　違算詳細レイヤのajax処理
'　|
'　|●kensakuAjax_KintaiRirekiLayer.asp
'　|　勤怠変更履歴レイヤのajax処理
'　|
'　|●kensakuAjax_StaffRirekiLayer.asp
'　|　従業員変更履歴レイヤのajax処理
'　|
'　|●kensakuAjax_RirekiDetailLayer.asp
'　|　変更履歴詳細レイヤのajax処理
'　|
'　|●kensakuAjax_ReCalcRirekiLayer.asp
'　|　再計算履歴レイヤのajax処理
'　|
'　|●kensakuAjax_recalc.asp
'　|　再計算のajax処理
'　|
'　|●kensakuAjax_insert.asp
'　|　登録処理時のajax処理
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
