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
'*  版数　　　　　: 002
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<html>
<!-- Revision 4.3.30 2004/03/30 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_STYLESHEET %>">
<title>支払伝票</title>

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<script language="javascript">
<!--
-->
</script>

</head>

<%
	dim xSQL
	SESSION("PROCID") = "GKF190"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	%>
	<frameset rows="170px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,380px,110px&quot;" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上右)-->
			<frame name="fraKensaku" scrolling="no" 
			 src="kensaku.asp?hidShiharaibi=<%=Request("hidShiharaibi")%>&amp;hidShiharaiCd=<%=request("hidShiharaiCd")%>&amp;hidShiharaiNm=<%=Request("hidShiharaiNm")%>&amp;hidDenpyouNo=<%=Request("hidDenpyouNo")%>&amp;hidPhase=<%=request("hidPhase")%>&amp;selKigyo=<%=request("selKigyo")%>" marginheight="13px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" 
			 src="command.asp?hidShiharaibi=<%=Request("hidShiharaibi")%>&amp;hidShiharaiCd=<%=request("hidShiharaiCd")%>&amp;hidShiharaiNm=<%=Request("hidShiharaiNm")%>&amp;hidDenpyouNo=<%=Request("hidDenpyouNo")%>&amp;hidPhase=<%=request("hidPhase")%>" marginheight="5px" marginwidth="0px">
		</frameset>
		<!--明細部分のファイル指定(上右)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="15px" marginwidth="5px">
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

