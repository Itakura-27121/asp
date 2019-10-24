<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コピー初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/08/09 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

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

<title>オーダブックマスタ(複写登録)</title>
</head>

<%
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--検索部分のファイル指定(上)-->
		<frame name="fraCopyKensaku" scrolling="no" src="copy2.asp?hidphase=0&selKigyoList=<%=request("selKigyoList")%>" marginheight="5px" marginwidth="5px">
		<!--明細部分のファイル指定(下)-->
		<frame name="fraCopyMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
