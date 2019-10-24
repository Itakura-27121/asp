<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*　ファイル名　　: hed.asp
'*　版数　　　　　: 004
'*　機能概要　　　: 初期画面を表示
'*　備考　　　　　:
'*　更新履歴　　　: 2011/02/04 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%Select Case Session("LogonDevice")%>
<%Case G_CON_IPAD, G_CON_IPHONE%>
<meta name="viewport" content="width=1010px">
<%End Select%>
</head>
<style type="text/css">
<!-- body {
	BACKGROUND-IMAGE: url("images/imgTopBack.gif");
	 background-repeat: no-repeat;
	 background-position-x: center 	
	} 
-->
</style>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
	Dim ComName		'ﾛｸﾞｲﾝﾕｰｻﾞ表示用
	Dim apstrComName	'ﾛｸﾞｲﾝﾕｰｻﾞ表示用
	Dim agShimeWindow
	Dim agShimeClose
	Dim xSql
	Dim xUserName

	
	xUserName = SESSION("UserName")
	
	Select Case Cstr(Session("WK_ComType"))
	Case CON_ASPIT
	'ASPIT
		apstrComName = "<font color=blue>" & Session("ComName") & "</font>"
		If xUserName="" Or isnull(xUserName) Then
			apstrComName = "<font color=blue>" & Session("ComName") & "</font>"
		Else
			apstrComName = "<font color=blue>" & xUserName & "</font>"
		End If
	Case else
	'仕入先・企業・メーカー
		apstrComName = "<font color='red'>" &  Session("WK_ComName") 
		'店舗・営業所選択判断
		If Cint(Session("WK_BrcCD"))<>0 Then
			apstrComName = apstrComName & "   " & Session("WK_BrcName")
		End If
		apstrComName = apstrComName & "</font>" 
		If Cstr(Session("ComType"))=CON_ASPIT Then
		'管理者でﾛｸﾞｲﾝ中
			apstrComName = "<font color=blue></font>&nbsp;" & apstrComName & "<font color=blue>&nbsp;でログオン中</font>"
		Else
		'ﾕｰｻﾞでﾛｸﾞｲﾝ中
			If xUserName="" Or isnull(xUserName) Then
				apstrComName = "<font color=blue>ようこそ</font>&nbsp;" & apstrComName & "<font color=blue>&nbsp;さん</font>"
			Else
				apstrComName = "<font color=blue>ようこそ</font><font color='red'>&nbsp;" & xUserName & "</font><font color=blue>&nbsp;さん</font>"
			End If
		End If
	End Select
%>

<body>
	<table width="1000px" height="100%" cellspacing="0" cellpadding="0" border="0" align="center">
	<tr height="100%">
		<td valign="middle" align="center">
			<b><%=apstrComName%></b>
		</td>
	</tr>
	</table>
	<div id="idLogo" align="left" style="position:absolute; width:100px; z-index:2; top:20px">
		<img src="images/imgAspitLogo.gif" WIDTH="120" HEIGHT="44">
	</div>
	<div id="idCatch" align="right" style="position:absolute; width:1000px; z-index:2; top:5px;">
		<img src="images/imgTopCatch.gif" WIDTH="182" HEIGHT="70">
	</div>
</body>
</html>