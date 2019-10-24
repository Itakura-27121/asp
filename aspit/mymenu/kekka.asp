<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kekka.asp
'*  機能概要　　　: 結果画面
'*  備考　　　　　:
'*  更新履歴　    : 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'*                : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'************************************************************************
%>
<%
	'■ 変数宣言
	Dim apstrMsg
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>マイメニュー設定</title>
</head>
<%
	'メイン処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　    : 2009/09/10 Ver 9.9.10 新規作成（ポータル再作成）by 大庭
'************************************************************************
	
	'表示メッセージの設定
	Select Case CInt(Request("resultCd"))
		Case 1
			apstrMsg = "マイメニュー設定が完了しました。"
		Case 2
			apstrMsg = "修正が完了しました。"
		Case 3
			apstrMsg = "削除が完了しました。"
		Case 98
			apstrMsg = "設定可能なユーザが存在しませんでした"
		Case 99
			apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください。"
	End Select
	
	'HTML作成
%>
<body style="margin:0px;">
<table cellspacing="0" cellpadding="0" border="0">
<%'******** ヘッダ画像 ********%>
<tr>
	<td>
		<img src="../Image/header/mymenu-t.gif" WIDTH="776" HEIGHT="55">
	</td>
</tr>
<tr>
	<td style="height:10px;"></td>
</tr>
<%'******** Topボタン ********%>
<tr>
	<td align="left">
		<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<td width="15%" align="center"> 
				<form action="../../<%= PORTAL_TOP_URL%>" method="post">
					<input type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
				</form>
			</td>
			<td width="85%">
			</td>
		</tr>
		</table>
	</td>
</tr>
<%'******** 表示メッセージ ********%>
<tr>
	<td align="center" height="150px" valign="bottom">
		<b><font color="red"><%= apstrMsg%></font></b>
	</td>
</tr>
<tr>
	<td style="height:10px;"></td>
</tr>
<%'******** 一覧へボタン ********%>
<tr>
	<td align="center">
		<form action="default.asp" method="post">
			<input type="image" src="../Image/button/back.gif" name="OK" border="0" WIDTH="85" HEIGHT="27">
		</form>
	</td>
</tr>
</table>
</body>
</html>

<%
End Sub
%>


