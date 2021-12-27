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
'*  ファイル名  : title.asp
'*  機能概要    : タイトル画面を表示
'*  備考        :
'*  更新履歴    : 2007/10/01 Ver 7.10.01 新規作成  by Iiduka
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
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
	frmCommand.selHyoujiKensuList.value=apintKensu;
	
	frmList.submit();
	frmCommand.submit();

}
var subWin;
//ウインドウを開く・データセット(店舗設定)
function asOpenWinTenpo(xGyotaiCd,xMenuCd)
{
	var apstrUrl;
	 
	apstrUrl="../gmfe80/poptenpo.asp";
 
    subWin = window.open(apstrUrl + "?intGyotaiCd=" + xGyotaiCd + "&intMenuCd=" + xMenuCd
    ,"subWin"
    ,"toolbar=no,width=500,height=400,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
}

//ウインドウを開く・データセット(ｻﾌﾞﾒﾆｭｰ)
function asOpenWinSub(xGyotaiCd,xMenuCd,xNumber,xCd1,xCd2,xData,xDataCnt,xFlg)
{
	var apstrUrl;
	var apstrData;
	 
	apstrUrl="../gmfe80/popsubmenu.asp";
	apstrData="?intGyotaiCd=" + xGyotaiCd + "&intMenuCd=" + xMenuCd+ "&intNumber=" + xNumber
    apstrData=apstrData + "&intSettei1=" + xCd1 + "&intSettei2=" + xCd2
    apstrData=apstrData + "&strData=" + xData + "&intDataCnt=" + xDataCnt + "&intFlg=" + xFlg
    
    subWin = window.open(apstrUrl + apstrData
    ,"subWin"
    ,"toolbar=no,width=500,height=400,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
}

function asCloseSubwin()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//-->
</script>

<% 
	call csGetCookie

%>
<body onload="asSetKensu();" onunload="asCloseSubwin();">
    <div style="min-width: 325px;">
    	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="left">
    	<tr>
    		<td NOWRAP width="175px" valign="top">
    		<!--タイトル画像-->
    			<img SRC="images/gmfe80.gif" WIDTH="170" HEIGHT="40">
    		</td>
    	</tr>
    	</table>

    	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
    	<tr>
    		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
    			<font color="white">USER</font>
    		</td>
    		<td colspan="3" bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
    			<% = Session("LogonID") %>
    		</td>
    	</tr>
    	<tr>
    		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
    			<font color="white">企業名</font>
    		</td>
    		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
    			<% = Session("wk_ComName") %>
    		</td>
    	</tr>
    	<tr>
    		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
    			<font color="white">店舗名</font>
    		</td>
    		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
    			<% = Session("wk_BrcName") %>
    		</td>
    	</tr>
    	</table>
    </div>
	<form name="frmList" target="fraList" action="list.asp" method="post">
		<input type="hidden" name="hidKensakuHoukou" value="">
		<input type="hidden" name="selHyoujiKensuList">
	</form>
	<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
		<input type="hidden" name="selHyoujiKensuList">
	</form>
</body>
</html>
