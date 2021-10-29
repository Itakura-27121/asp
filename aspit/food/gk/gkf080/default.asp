<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.10.29 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/21 Ver 001 版数を001とする  by山本
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : 2003/11/19 手形の満了日の年が固定であったのを修正　by 山村
'*              : 2004/06/02 支払金額の桁を8桁⇒9桁に変更　by 山村
'*              : 2008/03/19 支払日・支払先名のﾃﾞﾌｫﾙﾄ値を設定・自社仕入先CDでのソート機能追加 by 大庭
'*              : 2012/01/16 支払伝票自動起票機能追加 by 酒匂
'*              : 2019/04/08 No.18_015 軽減税率対応(s-57) by 川浪
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_STYLESHEET %>">
<title>支払伝票</title>

<script language="javascript">
<!--
	history.forward(); 
//-->
</script>



</head>

<%

	SESSION("PROCID") = "GKF080"
	
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	%>
	<frameset rows="160px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,380px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上右)-->
			<frame name="fraKensaku" scrolling="no"
			 src="kensaku.asp?hidShiharaibi=<%=Request("hidShiharaibi")%>&hidShiharaiCd=<%=request("hidShiharaiCd")%>
							&hidShiharaiNm=<%=Request("hidShiharaiNm")%>
							&hidDenpyouNo=<%=Request("hidDenpyouNo")%>
							&hidPhase=<%=request("hidPhase")%>
							&hidSort=<%=request("hidSort")%>
							&hidNextFlg=<%=request("hidNextFlg")%>
							&hidLastShiharaiCd=<%=request("hidLastShiharaiCd")%>"
							marginheight="13px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no"
			 src="command.asp?hidShiharaibi=<%=Request("hidShiharaibi")%>&hidShiharaiCd=<%=request("hidShiharaiCd")%>
							&hidShiharaiNm=<%=Request("hidShiharaiNm")%>
							&hidDenpyouNo=<%=Request("hidDenpyouNo")%>
							&hidPhase=<%=request("hidPhase")%>" marginheight=5px marginwidth=0px>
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

