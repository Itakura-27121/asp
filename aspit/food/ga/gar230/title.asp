<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@	: title.asp
'*  ?A???@?@?@?@	: 001
'*  ?@?\?T?v?@?@	: A2AU???\?|
'*  ?o?l?@?@?@?@	:
'*  ?X?V???d?@?@	: 2001/10/22 Ver 001 ?A???d001?A?・?e  by ?{?e
'*  更新履歴　		: 2010/03/03 Rev 10.3.3 SVF化対応 by 宮本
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
var Win;
//予算実績表(日別)へのｳｲﾝﾄﾞｳの制御 & 項目の送信
function asOpenWin(xVal1,xVal2,xVal3,xJyouken,xZennen,xUriage)
{
    var ProcID
    var url

    //プログラムID取得
    ProcID =  parent.fraKensaku.document.frmKensaku.hidPROCID.value

	if (xJyouken==1){
	    //月別へ
		if (ProcID == "0"){
			url = "gar210"
		}else if (ProcID == "1"){
			url = "gar211"
		}else{
			url = "gar213"
		}

		Win = window.open("../" + url + "/default_input.asp?hidTenpoCd=" + xVal1 + "&hidTenpoNm=" + xVal2 + "&hidNendo=" + xVal3 + "&hidPhase=1" + "&hidUriage=" + xUriage, 
			"SecondWin", 
			"toolbar=no,width=775,height=480,location=no,directories=no,status=no,menubar=no,scrollbars=no,resizable=yes");
		Win.moveTo(0,0);
	}else{   
	    //日別へ
		if (ProcID == "0"){
			url = "gar180"
		}else if (ProcID == "1"){
			url = "gar181"
		}else{
			url = "gar183"
		}
		
		Win = window.open("../" + url + "/default_input.asp?hidTenpoCd=" + xVal1 + "&hidTenpoNm=" + xVal2 + "&hidNendo=" + xVal3 + "&hidPhase=1" + "&hidUriage=" + xUriage + "&hidDay=" + xZennen, 
			"SecondWin", 
			"toolbar=no,width=775,height=480,location=no,directories=no,status=no,menubar=no,scrollbars=no,resizable=yes");
		Win.moveTo(0,0);
	}
}
-->
	
</script>
</head>
<body>
 
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP valign="top">
	<!--タイトル画像-->
	<img SRC="images/gar230.gif" WIDTH="200" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = SELL_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td></tr>
<tr>

	<td bgcolor="<% = SELL_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
		<font color="white">店舗名</font></td>
	<td bgcolor="<% = SELL_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %></td></tr>
</table>

</body>
</html>