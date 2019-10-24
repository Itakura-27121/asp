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
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*  更新履歴　　　: 2005/10/24 Rev 5.10.24 改善要望対応  by toho大森
'************************************************************************
%>

<html>
<!--Reivision 5.10.24-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>請求個別情報マスタメンテ</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%

	SESSION("PROCID") = "GDF010"

	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="250px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<!--タイトル部分のファイル指定(左)-->
		<frameset Rows="*,50px" frameborder="YES" border="1" framespacing="1" >
			<frame name="fraPopList" scrolling="no" src="poplist.asp?hidKigyoCd=<%=request("hidCd")%>&hidPopPhase=<%=request("hidPopPhase")%>&hidrdoKbn=<%=request("hidrdoKbn")%>" marginheight="5px" marginwidth="5px">
			<frame name="fraPopComm" src="popcommand.asp?gmCphase=5" target="main" scrolling="no" marginheight="5" marginwidth="5px">
		</frameset>
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--明細部分のファイル指定(右)-->
			<frame name="fraPopMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		</frameset>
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
