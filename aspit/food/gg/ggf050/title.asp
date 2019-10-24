<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2002/02/01 Ver 001 ?A???d001?A?・?e  by ???{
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
</head>

<script Language="JavaScript">
	<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
		
	var SubWin
	//ウインドウを開く・データセット
	function asOpenWin(xVal1,xVal2,xVal3,xVal4,xVal5)
	{
		var apProcID;
		if(xVal1 == ''){
			apProcID = "GGF050_SHINKI";
			xVal1 = parent.fraSearch.document.frmSearch.TaisyoYear_F.value + "/" + parent.fraSearch.frmSearch.TaisyoMonth_F.value + "/" + parent.fraSearch.document.frmSearch.TaisyoDay_F.value;
			xVal2 = parent.fraSearch.document.frmSearch.selTenpo.value;
			xVal4 = parent.fraSearch.document.frmSearch.selBumon.value;
		}else{
			apProcID = "GGF050"
		}
		
		SubWin = window.open("../ggf060/default.asp" +
				 "?hidProcID=" + apProcID + 
				 "&hidHaikibi=" + xVal1 +
				 "&hidTenpoCd=" + xVal2 + 
				 "&hidTenpoNm=" + xVal3 +  
				 "&hidBumonCd=" + xVal4 + 
				 "&hidBumonNm=" + xVal5  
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

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
		<tr>
			<td NOWRAP width="175px" valign="top">
			<!--タイトル画像-->
			<img SRC="images/ggf050.gif" WIDTH="180" HEIGHT="40">
			</td>
		</tr>
	</table>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
				<font color="white">USER</font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" NOWRAP>
				<% = Session("LogonID") %></td>
		</tr>
		<tr>
			<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
				<font color="white">企業名</font></td>
			<td colspan="3" NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" height="12px">
				<% = Session("wk_ComName") %></td>
		</tr>
		<tr>

			<td bgcolor="<% = GG_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
				<font color="white">店舗名</font></td>
			<td NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" height="12px">
				<% = Session("wk_BrcName") %></td>
		</tr>
	</table>
</body>
</html>

