<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</head>

<body>
<form name="fraClear" action="body.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>" target="fraBody">
</form>
<form name="frmBottom">
<table width="100%">
<tr>
	<td align="left">
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="if(ChkSearch()){parent.fraHed.document.frmSearch.submit();}" id="button1" name="btnSerch">
	<input type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" onclick="document.fraClear.submit();parent.fraHed.document.frmSearch.reset();parent.fraHed.afGetCookie();" id="button1" name="btnReset">
	</td>
	<td align="right">
	<input type="button" value="閉じる" name="btnClose" style="HEIGHT: 25px; WIDTH: 70px" onclick="parent.close()">
	</td>
</tr>
</table>
</form>
</body>
</html>

<script language="JavaScript">
<%
	call csFuncChkSyokuzaiCd
%>
//検索内容のチェック
function ChkSearch()
{
var jYear  = parent.fraHed.document.frmSearch.Taisyo_Year.value;
var jMonth = parent.fraHed.document.frmSearch.Taisyo_Month.value;
var jDay   = parent.fraHed.document.frmSearch.Taisyo_Day.value;
var jTaishoubi = jYear + '/' + jMonth + '/' + jDay
	
	if (csFuncChkSyokuzaiCd(parent.fraHed.document.frmSearch.txtFrom,'食材コード',true)==false){return false};
	if (csFuncChkSyokuzaiCd(parent.fraHed.document.frmSearch.txtTo,'食材コード',true)==false){return false};
	//名称検索SQLチェック
	<% csChkSQL "parent.fraHed.document.frmSearch.txtKana" %>
	
	/* 日付妥当性ﾁｪｯｸ */
	if (jYear == '0' && jMonth == '0' && jDay == '0'){
		//ﾁｪｯｸ無し
	}else{
		//日付妥当性ﾁｪｯｸ
		<% csChkDate "parent.fraHed.document.frmSearch.Taisyo_Year", _
					 "parent.fraHed.document.frmSearch.Taisyo_Month", _
					 "parent.fraHed.document.frmSearch.Taisyo_Day" %>
		//年が0のときはｴﾗｰ
		if (jYear == '0'){
			alert('日付の設定が誤っています');
			parent.fraHed.document.frmSearch.Taisyo_Year.focus();
			return false;
		}
	}	
	
	parent.fraHed.afSetCookie();
	
	return true;
}

-->
</script>