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
'*  ﾌｧｲﾙ名		    : default.asp
'*  版数			: 001
'*  機能概要		: フレーム
'*  備考			:
'*  更新履歴　　	: 2004/12/06 Ver 001 版数を001とする  by 元野
'*  　　　　　　	: 2005/02/15 Ver 002 全面改訂         by 元野
'*  　　　　　　	: 2005/02/23 Ver 003 割引明細追加     by 元野
'*  　　　　　	: 2005/02/24 Ver 004 ｼﾝｴｰﾌｰﾂﾞ対応     by 元野
'*  　　　　　	: 2005/02/25 Ver 005 NaN対応          by 元野
'*  　　　　　	: 2005/04/19 Ver 005 端数値引対応   by 山村
'************************************************************************
%>

<html>
<!--Revision 5.4.19 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>支払･値引内訳入力</title>
</head>

<%
	SESSION("PROCID") = "GAF550"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="100px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,370px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<%if Request("hidstart")=0 then%>
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidstr=1&amp;hidstart=0&amp;hidTenpocd=0&amp;hidDate=0" marginheight="5px" marginwidth="5px">
			<%else%>
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidstr=<%=request("hidstr")%>&amp;hidTenpocd=<%=request("hidTenpocd")%>&amp;hidstart=1&amp;hidDate=<%=request("hiddate")%>&amp;nextjyoken=<%=request("nextjyoken")%>" marginheight="5px" marginwidth="5px">
			<%end if%>
			<!--コマンド部分のファイル指定(上右)-->
			<%if Request("hidstart")=0 then%>
			<frame name="fraCommand" scrolling="no" src="command.asp?hidstart=0&amp;hidCommandPhase=0" marginheight="5px" marginwidth="5px">
			<%else%>
			<frame name="fraCommand" scrolling="no" src="command.asp?hidstart=1&amp;hidCommandPhase=0&amp;nextjyoken=<%=request("nextjyoken")%>" marginheight="5px" marginwidth="5px">
			<%end if%>
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
