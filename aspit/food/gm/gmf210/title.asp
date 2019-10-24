<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/16 Ver 001 版数を001とする  by 白石
'*                : 2005/07/25 Rev5.7.25 配送パターン追加対応 by 安倍
'*				  : 2010/08/05 Rev10.8.5 default_input遷移時の対応　by 神田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
	Dim asGyusya	'業者名	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=15;
		}
		
	frmList.selHyoujiKensuList.value=apintKensu;
// upd-sta 2005/07/25 by H.Abe Rev5.7.25
	frmList.selKigyouMeisyoList.value="0";
	frmList.selHaiso_L.value="-1"
//	frmList.selKigyouMeisyoList.value="noSelect";
// upd-end 2005/07/25 by H.Abe Rev5.7.25
	frmCommand.selHyoujiKensuList.value=apintKensu;
	
	frmList.submit();
	frmCommand.submit();

}
-->
</script>

<%
	call csGetCookie
	asGyusya = Session("wk_ComName")
%>
<!--Rev10.8.5 start-->
<%'default_inputからの遷移時は読み飛ばす%>
<%If Request("hidInputFlg") <> "1" Then%>
<body onload="asSetKensu();">
<%End If%>
<!--Rev10.8.5 end-->
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
	<tr>
		<td NOWRAP width="175px" valign="top">
			<!--タイトル画像-->
			<img SRC="images/gyosyakigyosyokuzaim_title.gif"  HEIGHT="40"></td>
	</tr>
	</table>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
			<% = Session("LogonID") %></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=60px height=12px nowrap>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height=12px nowrap>
			<% = asGyusya %></td>
	</tr>
<!--Rev10.8.5 start-->
	<%'default_inputからの遷移時は読み飛ばす%>
	<%If Request("hidInputFlg") <> "1" Then%>
		<form name="frmList" target="fraList" action="list.asp" method="post">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="selHyoujiKensuList">
			<input type="hidden" name="selKigyouMeisyoList">
<!-- add-sta 2005/07/25 by H.Abe Rev5.7.25 -->
			<input type="hidden" name="selHaiso_L">
<!-- add-end 2005/07/25 by H.Abe Rev5.7.25 -->
			</form>		
		<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
			<input type="hidden" name="selHyoujiKensuList"></form>
	<%End If%>
<!--Rev10.8.5 end-->
	</table>

</body>
</html>
