<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' Revision : 1.0.0 2001/07/12 by yamamura 
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: フレーム分割
'*  備考			:
'*  更新履歴		: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<%
	'メイン
	call Main
	
Sub Main()
Dim aplngMenuCd
Dim aplngGyotaiCd

	'セッションの値設定
	call cfSessionSet
	SESSION("PROCID") = "GMF570"	
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'引継ぎデータ
	aplngGyotaiCd = Request("hidGyotaiCd")	'業態ＣＤ
	aplngMenuCd = Request("hidMenuCd")		'メニューＣＤ
	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>店舗メニューマスタ</title>
</head>

	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="65px,105px,*,70px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,85px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="auto" src="list.asp?hidGyotaiCd=<%=aplngGyotaiCd%>&hidMenuCd=<%=aplngMenuCd%>" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--明細部分のファイル指定(上)-->
		<frame name="fraMeisai" scrolling="auto" src="meisai.asp?hidGyotaiCd=<%=aplngGyotaiCd%>&hidMenuCd=<%=aplngMenuCd%>" marginheight=5px marginwidth=5px>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraTable" scrolling="auto" src="table.asp?hidGyotaiCd=<%=aplngGyotaiCd%>&hidMenuCd=<%=aplngMenuCd%>&hidHyojiKensu=10"
		 marginheight=5px marginwidth=5px>
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="auto" src="update.asp?hidPhase=1&hidGyotaiCd=<%=aplngGyotaiCd%>&hidMenuCd=<%=aplngMenuCd%>" marginheight=5px marginwidth=5px>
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
