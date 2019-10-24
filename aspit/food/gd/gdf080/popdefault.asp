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
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by katahira
'************************************************************************
%>

<html>
<!--Reivision 5.10.24-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>パートナー支払情報マスタ</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%

	SESSION("PROCID") = "GDF080"

	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frame name="fraPopMeisai" scrolling="no" src="popmeisai.asp?hidKigyoCd=<%=request("hidCd")%>&hidPopPhase=<%=request("hidPopPhase")%>&hidrdoKbn=<%=request("hidrdoKbn")%>&hidMainCd=<%=request("hidMainCd")%>&hidLineno=<%=request("hidLineno")%>&hidCreateDateTime=<%=request("hidCreateDateTime")%>" marginheight="5px" marginwidth="5px">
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
