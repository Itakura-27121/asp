<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.6.3 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 店舗マスタ登録申請一覧・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'*  更新履歴    : Rev 14.6.25  include絞込対応 by tamura
'*              : Rev 21.6.3  No.158 仕入先間発注の利用エリア拡大対応 by 倉元
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfh70/const.asp"-->
<!--#INCLUDE FILE="../tmfh70/default_html.asp"-->
<!--#INCLUDE FILE="../tmfh70/default_js.asp"-->
<!--#INCLUDE FILE="../tmfh70/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmfh70/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmfh70/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmfh70/meisai_vbs.asp"-->


<%
SESSION("PROCID") = "tmfh70"
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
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
