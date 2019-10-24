<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトルを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*                * 2005/10/11 Rev 5.10.14 客注対応 by 安倍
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
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

	var SubWin
    //振替入力へのｳｲﾝﾄﾞｳの制御 & 項目の送信
    function asOpenWin(xFuriYMD,xShimeFlg,xMotoTenpoCd,xMotoTenpoNm,xMotoBumonCd,xMotoBumonNm
                      ,xSakiTenpoCd,xSakiTenpoNm,xSakiBumonCd,xSakiBumonNm,xFuriKbn,xKamokuCd,xKamokuNm,xKanriNum)
    {
    	var apProcID;
		if(xFuriYMD == ''){
			apProcID = "GGF020_SHINKI";
			xFuriYMD = parent.fraList.document.frmSearch.selYearFrom.value + "/" + parent.fraList.frmSearch.selMonthFrom.value + "/" + parent.fraList.document.frmSearch.selDayFrom.value;
			xMotoTenpoCd = parent.fraList.document.frmSearch.selMotoTenpo.value;
			xMotoBumonCd = parent.fraList.document.frmSearch.selMotoBumon.value;
			xSakiTenpoCd = parent.fraList.document.frmSearch.selSakiTenpo.value;
			xSakiBumonCd = parent.fraList.document.frmSearch.selSakiBumon.value;
			xKamokuCd = parent.fraList.document.frmSearch.selKamoku.value;
			xKanriNum = parent.fraList.document.frmSearch.txtKanriNumber.value;
		}else{
			apProcID = "GGF020";
		}    
    
    	url = '../ggf030/default.asp?hidProcID=' + apProcID + 
    		  '&hidFuriYMD=' + xFuriYMD + 
    		  '&hidShimeFlg=' + xShimeFlg + 
    		  '&hidMotoTenpoCd=' + xMotoTenpoCd + 
    		  '&hidMotoTenpoNm=' + xMotoTenpoNm + 
    		  '&hidMotoBumonCd=' + xMotoBumonCd + 
    		  '&hidMotoBumonNm=' + xMotoBumonNm + 
    		  '&hidSakiTenpoCd=' + xSakiTenpoCd + 
    		  '&hidSakiTenpoNm=' + xSakiTenpoNm + 
    		  '&hidSakiBumonCd=' + xSakiBumonCd + 
    		  '&hidSakiBumonNm=' + xSakiBumonNm + 
    		  '&hidFuriKbn=' + xFuriKbn + 
			  '&hidKamokuCd=' + xKamokuCd + 
			  '&hidKamokuNm=' + xKamokuNm +
			  '&hidKanriNumber=' + xKanriNum;
        SubWin = window.open(url, 
    		"SubWin2", 
    		"toolbar=no,width=800,height=600,location=no,directories=no,status=yes,menubar=no,scrollbars=no,resizable=yes");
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

//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=15;
	}

	parent.fraList.frmSearch.selHyojiKensuList.value = apintKensu
	parent.fraList.frmSearch.submit();
}
-->
</script>
</head>

<%
Call csGetCookie
%>
<body onUnload="asWindowChk();">
<table border="0" cellspacing="0" cellpadding="0" height="45px">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img src="images/ggf020.gif" WIDTH="170" HEIGHT="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<td colspan="3" bgcolor="<% = GG_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("wk_ComName") %>
		</td>
	</tr>
	<tr>

		<td bgcolor="<% = GG_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_BrcName") %></td>
	</tr>
</table>
</body>
</html>
