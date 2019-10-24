<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev YY.M.D default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf880/const.asp"-->
<!--#INCLUDE FILE="../tmf880/default_html.asp"-->
<!--#INCLUDE FILE="../tmf880/default_js.asp"-->
<!--#INCLUDE FILE="../tmf880/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf880/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf880/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf880/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tmf880/pattern_html.asp"-->
<!--#INCLUDE FILE="../tmf880/pattern_js.asp"-->
<!--#INCLUDE FILE="../tmf880/pattern_vbs.asp"-->

<!--#INCLUDE FILE="../tmf880/sample_html.asp"-->
<!--#INCLUDE FILE="../tmf880/sample_js.asp"-->
<!--#INCLUDE FILE="../tmf880/sample_vbs.asp"-->


<%
SESSION("PROCID") = "tmf880"		'値はTXX990のような形式のプログラムID
apstrLogName = SESSION("PROCID")
apintFcMode = G_CON_FC_MODE_NORMAL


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
'ファイル説明
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　|●meisai_***.asp
'　|　明細検索、表示画面の処理
'　|
'　|●pattern_***.asp
'　|　パターン設定画面の処理…ページ遷移の実装サンプル
'　|
'　|●sample_***.asp
'　|　共通部品使用サンプル画面の処理…セレクトボックス・検索レイヤの実装サンプル
'　|
'　|●const.asp
'　|　各種定数および、定数的に使用するモジュールグローバル変数を宣言
'　|
'　|●command.asp
'　|　画面コマンドボタン部のHTML
'　|
'　|●error.asp
'　|　エラー画面のHTML
'　|
'　|●program.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
