<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 13.7.8 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル
'*  備考        : 
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->

<!--#INCLUDE FILE="../tgp230/const.asp"-->
<!--#INCLUDE FILE="../tgp230/default_html.asp"-->
<!--#INCLUDE FILE="../tgp230/default_js.asp"-->
<!--#INCLUDE FILE="../tgp230/default_vbs.asp"-->

<!--#INCLUDE FILE="../tgp230/meisai_html.asp"-->
<!--#INCLUDE FILE="../tgp230/meisai_js.asp"-->
<!--#INCLUDE FILE="../tgp230/meisai_vbs.asp"-->

<%
SESSION("PROCID") = "TGP230"
apstrLogName		= SESSION("PROCID")


Call asInitialize_Default()



'ファイル説明
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　|●meisai_***.asp
'　|　明細検索、表示画面の処理
'　|
'　|●const.asp
'　|　各種定数を宣言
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
