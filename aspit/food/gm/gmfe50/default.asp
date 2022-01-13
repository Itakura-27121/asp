<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.7 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2007/05/24 Ver 7.5.24 新規作成  by Iiduka
'*              : Rev 21.10.22 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*              : Rev 22.1.7 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%If Request("errFlg") = 1 Then%>
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<%End If%>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>摘要設定マスタ</title>
</head>

<%
	SESSION("PROCID") = "GMFE50"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<%If Request("errFlg") = 1 Then%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center>
		<font color="red"><strong>摘要管理マスタに必要なデータが存在しませんでした<br></strong></font>
		<p>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
		</form>
		</center>
		</td></tr></table>
		</body>
	<%Else%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="140px,*,110px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,490px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
	</frameset>
	
	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	<%End If%>
	</html>
	<%
end sub
%>
