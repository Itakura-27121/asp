<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2002/06/04 Rev1.0.0  ?A???d001?A?・?e  by ???{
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=10;
		}
		
	frmList.selKensu.value=apintKensu;
	frmList.submit();

}

	var SubWin
	//ウインドウを開く・データセット
	function asOpenWin()
	{
		SubWin = window.open("../gmf880/default.asp" +
				 "?hidProcID='gmf870'"   
				 ,"SubWin2"
				 ,"toolbar=no,menubar=no,'width=800px','height=600px',scrollbar=no,status=no,location=no,resizable=yes");
	}
	
	//ウインドウを閉じる
	function asWindowChk()
	{
		if (SubWin==null){
			return true;
		}
		if (SubWin.closed){
			return true;
		}else{
			SubWin.close();
		}
	}	

-->

</script>

</head>
<%
	call csGetCookie

%>
<body onload="asSetKensu();">
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP width="175px" valign="top">
	<!--タイトル画像-->
	<img SRC="images/gmf870.gif" WIDTH="200" HEIGHT="40">
	</td>
</tr>
</table>
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" width="160px" height="12px">
		<% = Session("LogonID") %>
	</td></tr>
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="160px" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>
		<form name="frmList" target="fraList" action="list.asp" method="post">
			<input type="hidden" name="selKensu">
		</form>		

</tr></td></tr></table>

</table>

</body>
</html>