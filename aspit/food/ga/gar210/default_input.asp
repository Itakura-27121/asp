<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾌﾚｰﾑ分割
'*  備考　　　　　: 予算実績表(店舗別)からﾘﾝｸされた時用
'*  更新履歴　　　: 2001/10/19 Ver 001 版数を001とする  by にしむら
'*	更新履歴    	: 2010/03/12 Rev 10.3.12 SVF化対応、SVR機能追加 by 宮本
'************************************************************************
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
<title>予算実績表(月別)</title>
</head>

<%
	SESSION("PROCID") = "GAR210"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="182px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,420px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<% '---ins-sta Rev 1.2.0 by にしむら title_input.asp→title.asp %>
			<frame name="fraTitle" scrolling="no"
			 src="title.asp?" marginheight=5px marginwidth=5px>
			<% '---ins-end Rev 1.2.0 by にしむら %>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no"
			 src="kensaku.asp?hidTenpoCd=<% = Request("hidTenpoCd") %>
								&hidTenpoNm=<% = Request("hidTenpoNm") %>
								&hidNendo=<% = request("hidNendo") %>
								&hidUriage=<%=request("hidUriage") %>
								&hidDay=<% = request("hidDay") %>
								&rdoSort=1&hidEditFlg=1"
								marginheight=5px marginwidth=5px>
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(下)-->
			<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
