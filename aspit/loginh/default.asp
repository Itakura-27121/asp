<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 18.11.27 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : ログイン履歴検索
'*  備考        :
'*  更新履歴    : 2009/09/08 新規作成 by Seike
'*  更新履歴    : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*  更新履歴    : Rev 12.4.20 iOS5で表示されないバグを修正 by 田坂
'*              : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'*              : Rev 17.2.14 ユーザログオン時のエラー対応  by 力久
'*              : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*              : Rev 18.11.27 No.18_049 タイムアウト・内部エラー改善(s-894) by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ログオン履歴</title>
</head>

<script type="text/javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "Portal"
	'メイン
	Call asMain

	'データベース接続解除
	Call cfCloseDatabase


Sub asMain()
Dim xSql
Dim xCnt
Dim xData()
Dim xUserflg	'1:管理者,0:管理者以外
Dim xRow		'frameの高さ

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfPortalSessionChk() Then Exit Sub

	'ｾｯｼｮﾝの値設定
	Call cfSessionSet

	'使用ﾃﾞﾊﾞｲｽ判断 add Rev 11.1.26
	Call csSessionSetLogonDevice()

	'データベース接続
	If Not cfConnectDatabase Then 
		Call csOutputLogTxt(err.number, "asMain(default.asp):データベース接続エラー " &  err.Description, "Error","loginh")
		Call asErrorHTML()
		Exit Sub
	End If

	'権限チェック
	xSql = ""
	xSql = xSql & " SELECT ユーザID FROM M_ユーザ"
	xSql = xSql & " WHERE 企業CD = " & (Session("ComCD"))
	xSql = xSql & " AND   ユーザID = '" & Session("LogonID") & "'"
	xSql = xSql & " AND   利用者区分 = 1"
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		'☆エラー
		Case SQL_NG			
			Call csOutputLogTxt(Err.Number, "asMain(default.asp):" & Err.Description & "【SQL】" & xSql, "Error","loginh")
			Call asErrorHTML()
			Exit Sub

		'☆取得成功(管理者)
		Case SQL_SUCCESS
			xUserflg = 1
			xRow = "270"

		'☆取得データなし(ユーザ)
		Case SQL_DATA_NONE
			xUserflg = 0
			xRow = "180"
	End Select

%>
<body onload="frmKensaku.submit();">
<form name="frmKensaku" action="kensaku.asp" method="post" target="fraIchiran">
	<input type="hidden" name="hidUserflg" value="<%=xUserflg%>">
</form>
<script type="text/javascript">
    height_top = <%= xRow%>
    height_bottom = document.body.clientHeight - height_top - 30;
    document.write('<iframe src="null.asp" frameborder="0" scrolling="no" name="fraIchiran" width="100%" height="' + height_top + '"></iframe><br />');
    document.write('<iframe src="null.asp" frameborder="0" scrolling="no" name="fraMeisai" width="100%" height="' + height_bottom + '"></iframe><br />');
</script>
</body>
</html>
<%
End Sub

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 版数を001とする by Seike
'************************************************************************
%>
	<script type="text/javascript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp";
	}
	-->
	</script>
	<body OnLoad="GotoError();">
	</body>
<%
End Sub
%>