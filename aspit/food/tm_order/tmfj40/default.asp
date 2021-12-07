<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.6 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「配送パターンマスタ」初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'*              : Rev 21.12.6  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No36 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfj40/const.asp"-->
<!--#INCLUDE FILE="../tmfj40/default_html.asp"-->
<!--#INCLUDE FILE="../tmfj40/default_js.asp"-->
<!--#INCLUDE FILE="../tmfj40/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmfj40/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmfj40/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmfj40/meisai_vbs.asp"-->


<%
SESSION("PROCID") = "tmfj40"			'★★★0-1(1)
apstrLogName = SESSION("PROCID")		'★★★0-1(2)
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
