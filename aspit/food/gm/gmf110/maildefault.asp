<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : maildefault.asp
'*  版数　　　　　: 12.10.1
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*                : 2012/10/11 Rev 12.10.1 掲示板ﾒｰﾙ送信対応 by 井上
'************************************************************************
%>
<html>
<!-- Revision 12.10.1 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>受注お知らせﾒｰﾙ送信設定</title>
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GMF110"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="55px,*,100px" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,100px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="mailtitle.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="mailcommand.asp?hidShiiresaki=<%=Request("hidShiiresaki")%>" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(右)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<frame name="fraUpdate" scrolling="no" src="mailupdate.asp?hidShiiresaki=<%=Request("hidShiiresaki")%>" marginheight="5px" marginwidth="5px">
	</frameset>

	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
	<%
end sub
%>

