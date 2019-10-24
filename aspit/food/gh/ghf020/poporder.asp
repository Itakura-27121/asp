<%@ Language=VBScript %>
<% Option Explicit %>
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
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<title>項目表示順設定</title>
</head>
<script Language="JavaScript">
<%=Request("hidMenuHyoji")%>
//表示件数セット
function asSetDispOrder()
{
	var jsetNo;
	jsetNo="";
	for (jIdx=0; jIdx<24; jIdx++){
	
		if (frmOrder.txtOrder[jIdx].value.length!=0){
			if (csFuncIsNumeric(frmOrder.txtOrder[jIdx])==false){
				return false;}
			if (frmOrder.txtOrder[jIdx].value>23 || frmOrder.txtOrder[jIdx].value<0){
				alert("０～２３の正しい数値を入れてください");
				frmOrder.txtOrder[jIdx].focus();
				return false;
			}
			for (jIdx2=jIdx; jIdx2<24; jIdx2++){
				if (frmOrder.txtOrder[jIdx].value==frmOrder.txtOrder[jIdx2].value && jIdx2!=jIdx){
					alert("重複した数値は入力できません");
					frmOrder.txtOrder[jIdx2].focus();
					return false;
				}
			}
		}else{
			if (frmOrder.txtOrder[jIdx].type!="hidden"){
				if (frmOrder.hidCheck[jIdx].value==1){
					alert("省略不可です");
					frmOrder.txtOrder[jIdx].focus();
					return false;
				}
			}
		}
		switch (frmOrder.txtOrder[jIdx].value.length){
		case 0:
			jsetNo=jsetNo+"25";
			break;
		case 1:
			jsetNo=jsetNo+"0"+frmOrder.txtOrder[jIdx].value;
			break;
		default :
			jsetNo=jsetNo+frmOrder.txtOrder[jIdx].value;
			break;
		}
	}	
	csSetCookie("DispOrder",jsetNo);
	parent.opener.asSetKensu();
	return true;
}
//デフォルト表示順設定
function asSetOrder()
{
	var jchkNo;
	jchkNo = csGetCookie("DispOrder");
	if (jchkNo!=""){
		for (jIdx=0; jIdx<24; jIdx++){
			if (Number(jchkNo.substr(jIdx*2,2))<24 && frmOrder.txtOrder[jIdx].type!="hidden"){
				frmOrder.txtOrder[jIdx].value=Number(jchkNo.substr(jIdx*2,2));}
		}
	}
}
function asDefSet()
{
	var jNo;
	jNo=0;
	for (jIdx=0; jIdx<24; jIdx++){
		if (frmOrder.txtOrder[jIdx].type!="hidden"){
			frmOrder.txtOrder[jIdx].value=jNo;
			jNo++;
		}
	}

}
<%	call csFuncIsNumeric	%>
//-->
</script>
<%
	call csGetCookie
	call csSetCookie
	
Dim apintAutoKbn
Dim xTemp
Dim xTmpAry()

	'自動発注区分の取得
	xStr = "SELECT 自動発注区分 FROM M_店舗 WHERE 企業CD = " & Session("Wk_ComCd") 
	xStr = xStr & "AND 店舗CD = " & Request("hidTenpoCd") 
	select case cfMkArraySearchData(xStr,xTemp,xTmpAry,true)		
	case SQL_SUCCESS
		apintAutoKbn=xTmpAry(0,0)
	case else
		apintAutoKbn=0
	end select

%>
<body onload="asSetOrder();">

	<center>
	<form action="poporder.asp" method="POST" name="frmOrder" target="_self">
	<table width="100%" height="100%">
	<tr height="23px"><td>
	<div id="Layer_Top" style="position:absolute; width:100%; height:23px; z-index:2;top: 5px;">
	<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
		 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td width="100px" nowrap align="center">
			<font color="white">項目</font></td> 
		<td width="50px" nowrap align="center">
			<font color="white">表示順</font></td>
		<td width="40px" nowrap align="center">
			<font color="white">省略</font></td></tr></table>
	</div></td></tr>
		<tr height="403px"><td>

	<div id="Layer_Bottom" style="position:absolute; width:100%; height:403px; overflow: auto;z-index:1; top: 30px;">
	<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
		 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
    <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td width="100px" nowrap align="left">食材名称【規格】</td> 
 		<td width="50px" nowrap align="center">
 			<input type="hidden" name="hidCheck" value="1">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td width="40px" nowrap align="center">×</td></tr>
<%	if Request("hidMenuHyoji")="0" then	%>
	<input type="hidden" name="txtOrder" value="">
	<input type="hidden" name="hidCheck" value="0">
<%	else%> 
    <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td nowrap align="left">ﾒﾆｭｰ分</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="1">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">×</td></tr>
<%	end if	%>
<%	if cint(apintAutokbn) = 0 then	%>
	<input type="hidden" name="txtOrder" value="">
	<input type="hidden" name="hidCheck" value="0">
<%	else%> 
    <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td nowrap align="left">自動計算分</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="1">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">×</td></tr>
<%	end if	%>
<%	if Request("hidMenuHyoji")="0" and cint(apintAutokbn) = 0 then	%>
	<input type="hidden" name="txtOrder" value="">
	<input type="hidden" name="hidCheck" value="0">
<%	else%> 
    <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td nowrap align="left">単位</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="1">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">×</td></tr>
<%	end if	%>
    <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td nowrap align="left">発注量</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="1">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">×</td></tr>
    <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td nowrap align="left">発注済量</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="1">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">×</td></tr>
    <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td nowrap align="left">発注単位</td> 
 		<td nowrap align="center">
  			<input type="hidden" name="hidCheck" value="1">
			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">×</td></tr>
    <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td nowrap align="left">入数</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="1">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">×</td></tr>
    <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td nowrap align="left">納品日</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="1">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">×</td></tr>
<%	if cint(apintAutokbn) <> 0 then	%>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">発注方法</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">在庫数</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">発注点</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">定量数</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">適正在庫</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">安全在庫</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">反映期限</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
<%	else %>
	<input type="hidden" name="txtOrder" value="">
	<input type="hidden" name="hidCheck" value="0">
	<input type="hidden" name="txtOrder" value="">
	<input type="hidden" name="hidCheck" value="0">
	<input type="hidden" name="txtOrder" value="">
	<input type="hidden" name="hidCheck" value="0">
	<input type="hidden" name="txtOrder" value="">
	<input type="hidden" name="hidCheck" value="0">
	<input type="hidden" name="txtOrder" value="">
	<input type="hidden" name="hidCheck" value="0">
	<input type="hidden" name="txtOrder" value="">
	<input type="hidden" name="hidCheck" value="0">
	<input type="hidden" name="txtOrder" value="">
	<input type="hidden" name="hidCheck" value="0">
<%	end if %>
   <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td nowrap align="left">単価</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="1">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">×</td></tr>
    <tr height="22px" bgcolor=<% = PURCHASE_TABLE_SYUKKA %>>
		<td nowrap align="left">金額</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="1">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">×</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">前週実績</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">前回発注日</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">前回実績</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">仕入先名</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">大分類名</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">食材ｺｰﾄﾞ</td> 
 		<td nowrap align="center">
 			<input type="hidden" name="hidCheck" value="0">
 			<input type="text" value="" style="width:40px;text-align:right" maxlength="2" name="txtOrder" onfocus="this.select();"></td>
		<td nowrap align="center">○</td></tr>
	</table>
	</div>
	</td></tr>
		<tr><td>
 		<input type="button" name="btnClose" onclick="parent.close();" value="閉じる">
 		<input type="button" name="btnClear" onclick="reset();" value="クリア">
 		<input type="button" name="btnDef" onclick="asDefSet();" value="初期値">
 		<input type="button" name="btnSave" onclick="if (asSetDispOrder()){parent.close();}" value="保存">
 		</td></tr>
</table>
 	</form>
	</center>
</BODY>
</HTML>
