<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/17 Ver 001 版数を001とする  by 大谷
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 1.0.1 2001/11/06 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>配送基本地区マスタ</title>
</head>

<%
	SESSION("PROCID") = "GMF380"	'Insert 2001/03/16(Fri) By Yamaguchi.

	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet


	'セッションチェック
	if not cfSessionChk then exit sub
	

	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="80px,55px,*,85px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,200px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp?hidKigyoCd=<%=Request("hidKigyoCd")%>" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="auto" src="" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--表示部分のファイル指定(上)-->
		<frame name="fraKensaku" scrolling="auto"
		 src="KigyoData.asp?hidKigyoCd=<%=Request("hidKigyoCd")%>&hidKigyoNm=<%=Request("hidKigyoNm")%>&hidNohinbi1=<%=Request("hidNohinbi1")%>&hidNohinbi2=<%=Request("hidNohinbi2")%>&hidNohinbi3=<%=Request("hidNohinbi3")%>&hidNohinbi4=<%=Request("hidNohinbi4")%>&hidNohinbi5=<%=Request("hidNohinbi5")%>&hidNohinbi6=<%=Request("hidNohinbi6")%>&hidNohinbi7=<%=Request("hidNohinbi7")%>" marginheight=5px marginwidth=5px>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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
