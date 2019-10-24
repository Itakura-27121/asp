<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 13.9.11 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'*  更新履歴    : Rev 14.7.14 不要include見直し by山村
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->

<!--#INCLUDE FILE="../tmf080/const.asp"-->
<!--#INCLUDE FILE="../tmf080/default_html.asp"-->
<!--#INCLUDE FILE="../tmf080/default_js.asp"-->
<!--#INCLUDE FILE="../tmf080/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf080/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf080/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf080/meisai_vbs.asp"-->


<%
SESSION("PROCID") = "tmf080"
apstrLogName = SESSION("PROCID")
apintFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


'ファイル説明
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　|●meisai_***.asp
'　|　明細検索、表示画面、登録・更新・削除の処理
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
