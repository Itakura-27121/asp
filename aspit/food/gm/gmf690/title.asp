<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/02/08 Ver 001 ?A???d001?A??E?e  by ????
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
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
	frmCommand.selHyoujiKensuList.value=apintKensu;
	
	//<form name="frmList" target="fraList" action="list.asp" method="post">へ
	frmList.submit();
	//<form name="frmCommand" target="fraCommand" action="command.asp" method="post">へ
	frmCommand.submit();		

}
-->
</script>

<%
	call csGetCookie	'クッキーを取得
%>
<body onload="asSetKensu();">

	<!--  部屋マスタのイメージファイル   -->
	<!--cellpadding="0"(枠線とｾﾙ内容の感覚) align="left"(ﾃｷｽﾄの回りこみ)-->
	<table border="0" cellspacing="0" cellpadding="0" align="left">
	<!-- <tr> (ﾃｰﾌﾞﾙ行１行生成)-->
	<tr>
		<!-- <td> (ﾃﾞｰﾀｾﾙ指定) nowrap(改行禁止) valign(垂直方向位置) align(水平方向位置)-->
		<td nowrap width="175px" valign="top">
		<!--タイトル画像-->
		<img SRC="images/gmf690.gif" WIDTH="170" HEIGHT="40">
		</td>
	</tr>
	</table>

	<!--  USERS/企業名/店舗名 選択情報   -->
	<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<!--  USERS 選択情報   -->
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<!--   <td colspan="3">(複数列にわたるｾﾙ)　 -->
		<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
			<% = Session("LogonID")%>
		</td>
	</tr>


	<tr>
		<!--  企業名 選択情報   -->
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("wk_ComName") %>
		</td>

		<!--  店舗名 選択情報   -->
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="45px" height="12px" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("wk_BrcName") %>
		</td>
	</tr>
	
	
		<form name="frmList" target="fraList" action="list.asp" method="post">
		<%
		'* 4=店舗,3=本部
			if cint(Session("WK_ComType"))=4 then
		%>
					<input type="hidden" name="hidTenpoCd" value="<%=Session("wk_BrcCD")%>">
		<%
			else
		%>		
					<input type="hidden" name="hidTenpoCd" value="NOSELECT">
		<%
			end if
		%>
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="selHyoujiKensuList">
		</form>		
		<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
			<input type="hidden" name="selHyoujiKensuList">
		</form>		
	</table>

</body>
</html>

