<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.16 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include.asp"-->
<!--#INCLUDE FILE="common_js.asp"-->
<!--#INCLUDE FILE="header.asp"-->
<!--#INCLUDE FILE="header_js.asp"-->
<!--#INCLUDE FILE="startCheck.asp"-->
<!--#INCLUDE FILE="startCheck_js.asp"-->
<!--#INCLUDE FILE="timeRecorder.asp"-->
<!--#INCLUDE FILE="timeRecorder_js.asp"-->
<!--#INCLUDE FILE="yoteiList.asp"-->
<!--#INCLUDE FILE="yoteiList_js.asp"-->
<!--#INCLUDE FILE="js_geolocation.asp"-->
<!--#INCLUDE FILE="../../../portal/login_deviceTypeSetter.asp"-->
<%
'************************************************************************
'*	ファイル名  : default.asp
'*  機能概要    : 初期画面表示
'*  備考        : MEMO：「Rev 17.11.27 No.17_034 PHPログオン対応」にて通常のプログラムは
'*              : Sessionへの値設定はログオン情報テーブルのセッション値を更新するように修正しているが、
'*              : このプログラムはログオンしないままセッションに値を入れているだけなので対応なし。
'*  更新履歴    : Rev 12.2.6 新規作成 by 神田
'*              : Rev 12.8.2 ボタン名称改善＆800×600サイズ対応 by 神田
'*              : Rev 12.11.21 iOS6,Android4対応 by 高木
'*              : Rev 13.8.19  検索エンジンにヒットしない様、meta タグ追加 by tamura
'*              : Rev 14.5.9 日付切替区分対応 by 樋野
'*              : Rev 14.11.17 HTTP500エラー対応(include見直し) by 江崎
'*              : Rev 15.6.22 デバイス判定対応 by 樋野
'*              : Rev 16.4.8  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 17.9.11 No.17_053 iPadタイムレコーダー利用時の揺れ防止(s-745) by 吉村み
'*              : Rev 18.2.11 No.17_053  -ボタン長押しによるスクロール対応 by 高木
'*              :             No.17_053  -画面固定が利かない不具合対応 by 高木
'*              : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*              : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'*              : Rev 21.12.16 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No1&21 by 吉村
'************************************************************************

	'DB接続するために必要
	SESSION("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	If CStr(SESSION("wk_ComType")) = "" Then
		SESSION("wk_ComType") = 4
	End If

	'メイン
	Call asMain


Sub asMain()

    'データ取得時アクセスログの出力
    Call csWriteAccessLog("タイムレコーダー")

	If CStr(Request("hidStartMode")) <> "" Then
	'↓メニューから起動時↓↓↓
		'セッションの値設定
		Call cfSessionSet
		'セッションチェック
		If Not cfSessionChk() Then Exit Sub
		'使用可能ユーザであるかどうかチェック
		Call csCheckUseFunction("TBF230")
	End If

	'エラーCD初期化
	aplngErrorCd = 0

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = P_CON_ERR_DB_ERROR
	Else
        If CStr(Request("hidStartMode")) = "" Then
            '↓直接起動時デバイス定数をセッションに設定
            Call afSetSessionDeviceType
        End If
		'データ取得
		Call asGetData_Main()

		'DB接続解除
		Call cfCloseDatabase

	End If

	'HTML作成
	Call asMakeHtml_Main()

    If aplngErrorCd = 0 Then
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("タイムレコーダー")
    End If

End Sub
%>

<%
Sub asGetData_Main()
'************************************************************************
'*  関数名　　: Sub asGetData_Main()
'*  機能概要　: データ取得メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************

	'サーバー日付を取得
	If Not csGetServerDate(apstrServerDate) Then
		aplngErrorCd = P_CON_ERR_DB_ERROR
		Exit Sub
	End If

	'起動チェック
	If Not afStartCheck() Then Exit Sub
	'ヘルプPDFを表示させるために必要
	SESSION("wk_ComCd") = aplngKigyoCd

	'ヘッダー情報取得
	If Not afGetData_Header() Then Exit Sub

	'ﾀｲﾑﾚｺｰﾀﾞｰ情報取得
	If Not afGetData_timeRecorder() Then Exit Sub

	'出勤予定者一覧情報取得
	If Not afGetData_yoteiList() Then Exit Sub

End Sub
%>

<%
Sub asMakeHtml_Main()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Main()
'*  機能概要　: メインHTML作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*            : Rev 13.8.19 robots meta タグ追加 by tamura
'*            : Rev 18.2.11 No.17_053  画面固定が利かない不具合対応 by 高木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="ROBOTS"   content="NOINDEX,NOFOLLOW" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no">
<%'* 共通部分のJavaScript / css *
Call csIncludeCommonCssHtmlHeader()
Call asIncludeCommonJavascriptHtmlHeader()%>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<script type="text/javascript" src="../tbf230/jQueryRotate[1].2.1.js"></script>
<script type="text/javascript" src="../tbf230/jquery.flickable-1.0b3.js"></script>
<%'* 個別処理のJavaScript *
If aplngErrorCd = 0 Then
	Call asJavaScript_Common()
	Call asJavaScript_StartCheck()
	Call asJavaScript_Header()
	Call asJavaScript_timeRecorder()
	Call asJavaScript_yoteiList()
	Call asJavaScript_Geolocation()
End If%>
<!-- 共通CSS -->
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS %>">
<!-- 個別CSS -->
<link rel="StyleSheet" type="text/css" href="../tbf230/tbf230.css">
<%
If CStr(apintDisplaySizeFlg) <> "1" Then
'★★ 通常画面サイズ ★★★★★★★★★★★%>
<link rel="StyleSheet" type="text/css" href="../tbf230/tbf230_default.css">
<%
Else
'★★ 800×600画面サイズ ★★★★★★★★★★★%>
<link rel="StyleSheet" type="text/css" href="../tbf230/tbf230_800_600.css">
<%
End If%>
<title><%= P_CON_TITLE %></title>
</head>

<body>

	<div class="divHeader">
		<%Call asMakeHtml_Header()%>
	</div>

<%
If aplngErrorCd <> 0 Then
	'ｴﾗｰ画面表示
	Call asMakeHtml_Error(aplngErrorCd)
Else%>

	<%'GPS設定画面%>
	<div id="divSetGPS" class="PopupWrapper"></div>

	<%'PassWord画面%>
	<div id="divPassWord" class="PopupWrapperSecond"></div>

	<%'ログオフ処理用画面%>
	<div id="divLogoff" class="nodisp"></div>

<%
'検索待機中画像
'Call csCommonAjaxWaitHtml()
'共通DIV
Call csCommonDivHtmlSecond()
%>
	<form name="frmMain" method="post" action="default.asp" onsubmit="return false;">
	<div class="divMain" style="padding:0px; padding-top:5px; padding-left:5px;">
<%	If CStr(apintDisplaySizeFlg) <> "1" Then
	'★★ 通常画面サイズ ★★★★★★★★★★★%>
		<table width="1125px">
		<tr>
			<td width="690px" align="left" valign="top">
				<%Call asMakeHtml_TimeRecorder()%>
			</td>
			<td valign="top" style="padding-right:10px;">
				<div id="divShukkinList" style="width:100%;"></div>
				<div id="divYoteiList" class="clearfix" style="width:100%;">
					<%Call asMakeHtml_yoteiList()%>
				</div>
			</td>
		</tr>
		</table>
<%	Else
	'★★ 800×600画面サイズ ★★★★★★★★★★★

		Call asMakeHtml_TimeRecorder_800_600()%>

<%	End If%>
	</div>
	</form>
<%
End If%>
</body>
</html>
<%
End Sub
%>