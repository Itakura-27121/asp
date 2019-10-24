<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトルを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/15 Ver 001 版数を001とする  by 田代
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
	//ウインドウを開く・データセット
	function asOpenWin(apstrSyukkobi,apintTenpoCd,apintTenpoNm,apintBumonCd,apintBumonNm)
	{
		var apProcID;
		if(apstrSyukkobi == ''){
			apProcID = "GGF090_SHINKI";
			apstrSyukkobi = parent.fraList.document.frmSearch.selYearFrom.value + "/" + parent.fraList.frmSearch.selMonthFrom.value + "/" + parent.fraList.document.frmSearch.selDayFrom.value;
			apintTenpoCd = parent.fraList.document.frmSearch.selTenpo.value;
			apintBumonCd = parent.fraList.document.frmSearch.selBumon.value;
		}else{
			apProcID = "GGF090"
		}
	
		SubWin = window.open("../ggf100/default.asp" +
				 "?hidProcID=" + apProcID + 
				 "&hidSyukkobi=" + apstrSyukkobi +
				 "&hidTenpoCd=" + apintTenpoCd + 
				 "&hidTenpoNm=" + apintTenpoNm + 
				 "&hidBumonCd=" + apintBumonCd +
				 "&hidBumonNm=" + apintBumonNm
				 ,"SubWin2"
				 ,"toolbar=no,width=800,height=600,location=no,directories=no,status=yes,menubar=no,scrollbars=no,resizable=yes");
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

<body>
<table border="0" cellspacing="0" cellpadding="0" height="45px">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img src="images/ggf090.gif" WIDTH="170" HEIGHT="40">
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