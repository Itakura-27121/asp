<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/01 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2003/03/11 Rev 1.0.1 納品日のバグ修正(年が2000～2002固定になっている)  by 山村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
%>
<!-- Revision : 1.0.1 2003/03/11 -->
<%
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>ﾒﾆｭｰ別食材訂正入力</title>
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	-->
	</SCRIPT>
	</head>
	<frameset rows="105px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,300px,100px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title_s.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" 
			src="kensaku_s.asp?hidTenpoCd=<% = Request("hidTenpoCd") %>&hidHacchuDay=<% = Request("hidHacchuDay") %>&hidUriageDay=<% = Request("hidUriageDay") %>&hidWkTime=<%= Request("hidWkTime") %>&hidSeigyoDate=<%= Request("hidSeigyoDate") %>"
			 marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command_s.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" 
		src="meisai_s.asp?hidTenpoCd=<% = Request("hidTenpoCd") %>&hidHacchuDay=<% = Request("hidHacchuDay") %>&hidUriageDay=<% = Request("hidHacchuDay") %>&hidWkTime=<%= Request("hidWkTime") %>"
		 marginheight="5px" marginwidth="5px">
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
