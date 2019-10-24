<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/04/21 Rev 9.4.21 新規登録 by tamura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->
<html>
<!-- Revision 9.4.21 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>ITFコード選択</title>
</head>

<%
	SESSION("PROCID") = "FMF030"	
	
	Dim agstrTraderCd
	Dim agstrMakerCd
	Dim agstrMakerPrivateCd
	Dim agstrCommonItemCd
	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrTraderCd = Request("hidTraderCd")
	agstrMakerCd = Request("hidMakerCd")
	agstrMakerPrivateCd = Request("hidMakerPrivateCd")
	agstrCommonItemCd = Request("hidCommonItemCd")
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--明細部分のファイル指定(下)-->
			<frame name="fraMeisai" scrolling="auto" 
			src="meisai.asp?hidTraderCd=<%=agstrTraderCd%>&hidMakerCd=<%=agstrMakerCd%>&hidMakerPrivateCd=<%=agstrMakerPrivateCd%>&hidCommonItemCd=<%=agstrCommonItemCd%>" 
			marginheight=5px marginwidth=5px>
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
