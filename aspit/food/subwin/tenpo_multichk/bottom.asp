<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="sqlcommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
<script language="JavaScript">
function fncCreateHidden(apintKensu,intKeta)
{

	var intSelCnt
	var intHidCnt
	var intIdx			//繰り返し処理用添え字
	var intIdx2
	var strTenpoCd
	var strTenpoCd2
	var xCnt
	
	if (apintKensu ==1){
		intSelCnt = parent.opener.document.<%= Request.QueryString("selTenpo") %>.length;
		for (intIdx2=0; intIdx2<intSelCnt ;intIdx2++){
			strTenpoCd = frmClear.hidTenpoCd.value + ' ';
			if (intKeta == 12){
				strTenpoCd = strTenpoCd.substring(0,12);
				if (strTenpoCd.substring(0,8) == <%=Request.QueryString("apstrKigyo")%>){
					strTenpoCd2 = '00000000' + strTenpoCd.substring(8,12);
				}else{
					strTenpoCd2 = strTenpoCd.substring(0,12);
				}
			}else{
				strTenpoCd = strTenpoCd.substring(0,strTenpoCd.length -1);
				strTenpoCd2 = strTenpoCd.substring(0,strTenpoCd.length -1);
			}

			if ((strTenpoCd==parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx2].value) || (strTenpoCd2==parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx2].value)) {
				if (parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx2].selected == true) {
					frmClear.hidChkFlg.value=1;
				}
				else{
					frmClear.hidChkFlg.value=0;
				}
				break
			}
		}
	}else if (apintKensu != 0){
		intSelCnt=parent.opener.document.<%= Request.QueryString("selTenpo") %>.length;
		intHidCnt=frmClear.hidTenpoCd.length;
		xCnt=0;
		for (intIdx=0; intIdx<intHidCnt ;intIdx++){		
			strTenpoCd = frmClear.hidTenpoCd[intIdx].value + ' ';
			if (intKeta == 12){
				strTenpoCd = strTenpoCd.substring(0,12);
				if (strTenpoCd.substring(0,8) == <%=Request.QueryString("apstrKigyo")%>){
					strTenpoCd2 = '00000000' + strTenpoCd.substring(8,12);
				}else{
					strTenpoCd2 = strTenpoCd.substring(0,12);
				}
			}else{
				strTenpoCd = strTenpoCd.substring(0,strTenpoCd.length -1);
				strTenpoCd2 = strTenpoCd.substring(0,strTenpoCd.length -1);
			}

			for (intIdx2=xCnt; intIdx2<intSelCnt ;intIdx2++){
				if ((strTenpoCd==parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx2].value) || (strTenpoCd2==parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx2].value)){
					if (parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx2].selected == true) {
						frmClear.hidChkFlg[intIdx].value=1;
					}
					else{
						frmClear.hidChkFlg[intIdx].value=0;
					}
					xCnt=intIdx2+1
				}else{
					if (Number(strTenpoCd)<Number(parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx2].value)){
						break;
						
					}
				}
			}
		}
	}

}

//検索内容のチェック
function ChkSearch()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "parent.fraHed.document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsNumeric "parent.fraHed.document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "parent.fraHed.document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsNumeric "parent.fraHed.document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "parent.fraHed.document.frmSearch.txtFrom","parent.fraHed.document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "parent.fraHed.document.frmSearch.txtKana" %>
	return true;
}
//-->
</script>
</head>
<%
dim xIdx
dim xKensu
dim agintResultFlg
dim agvalTblData()
%>
<%
agintResultFlg = cfMkArraySearchData(afBuildSQL(Request.QueryString("txtFrom"), Request.QueryString("txtTo"), Request.QueryString("txtKana"), Request.QueryString("apstrKigyo"), Request.QueryString("apstrDataFmt"), Request.QueryString("apstrFcKbn"), Request.QueryString("apstrFcKigyo"), Request.QueryString("apstrTenpoFlg"), Request.QueryString("apstrBaseDate")), xKensu, agvalTblData, True)
%>
<BODY onload="if(<%=agintResultFlg%>==<%=SQL_SUCCESS%>){fncCreateHidden(<%=xKensu%>,<%=Request.QueryString("apstrDataFmt")%>);}parent.fraHed.document.frmSearch.submit();">
<form name="frmClear" action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>&apstrFcKbn=<%=Request.QueryString("apstrFcKbn")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrDataFmt=<%=Request.QueryString("apstrDataFmt")%>&hidKensakuHoukou=0" method="post" target="fraBody">
<%
if agintResultFlg = SQL_SUCCESS then
	for xIdx = 0 to cint(xKensu)-1
%>
<input type="hidden" name="hidTenpoCd" value="<%=agvalTblData(0,xIdx)%>">
<input type="hidden" name="hidChkFlg">
<%
	next
%>
<input type="hidden" name="hidKensu" value="<%=xKensu%>">
<%	
end if
%>

	<table width="100%">
	<tr>
		<td align="left">
			<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" id="button1" name="btnSerch"
			 onclick="if(ChkSearch()){parent.fraHed.document.frmSearch.submit();}">
			<input type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="button1" name="btnReset"
			 onclick="parent.fraHed.document.frmSearch.reset();document.frmClear2.submit();"></td>
		<td align="right">
			<input type="button" value="閉じる" name="btnClose" style="HEIGHT: 25px; WIDTH: 70px" onclick="parent.close()"></td></tr>
	</table>
	</form>
<form name="frmClear2" 
action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>&apstrFcKbn=<%=Request.QueryString("apstrFcKbn")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrDataFmt=<%=Request.QueryString("apstrDataFmt")%>&selHyoujiKensuList="""
method="post" target="fraBody">

</form>
	
</body>
</html>