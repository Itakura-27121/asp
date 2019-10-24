<%@ Language=VBScript %>
<% Option Explicit %>

<!--#INCLUDE FILE="../../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

<%
	call csFuncChkSyokuzaiCd
%>

function afNyuryokuCHK()
{

	//入力テキストFROM
/*	if (csFuncChkSyokuzaiCd(parent.fraHed.document.frmSearch.txtFrom,'コード',true)==false){
		return false;
	}	
	//入力テキストTO
	if (csFuncChkSyokuzaiCd(parent.fraHed.document.frmSearch.txtTo,'コード',true)==false){
		return false;
	}	*/


	return true;
}

-->
</script>

<%
	call asMain

	Sub asMain()
 
	 	call asEditHTML()
	
	end sub

	Sub asEditHTML
%>


<body>
<form name="fraClear" action="body.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&cgbolNew=<%=Request.QueryString("cgbolNew")%>&cgstrProc=<%=Request.QueryString("cgstrProc")%>&txtFrom=<%=Request.QueryString("txtFrom")%>" target="fraBody">
</form>
<form name="frmBottom">
<table width="100%">
<tr>
	<td align="left">
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
		onclick="if (afNyuryokuCHK()){
						parent.fraHed.document.frmSearch.submit();
				}" id="button1" name="btnSerch">
	<input type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" onclick="document.fraClear.submit();parent.fraHed.document.frmSearch.reset();" id="button1" name="btnReset">
	</td>
	<td align="right">
	<input type="button" value="閉じる" name="btnClose" style="HEIGHT: 25px; WIDTH: 70px" onclick="parent.close()">
	</td>
</tr>
</table>
</form>
</body>
</html>

<%
	end sub
%>