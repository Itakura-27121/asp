<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : list.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ???|?a?c???A?i?I???o?a?E?d?i?￢
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/03/02 Ver 001 ?A???d001?A?・?e  by ?c??
'*				 : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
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
<link rel="StyleSheet" type="text/css" href="<% = GC_StyleSheet %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.Taisyo_Year", _
					"document.frmSearch.Taisyo_Month", _
					"document.frmSearch.Taisyo_Day","Youbi" %>
	return true;
}
-->
</script>
</head>

<%

	Dim aglngKigyoCd			'引継企業コード
	
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	
%>
	
	<center>
	<body onload="document.frmSearch.Taisyo_Year.focus();afGetYoubi();">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<table align=center height="100%" width="100%">
		<tr>
		<td align="center">
			<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
			<table width="340px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = GC_TABLE_BORDERCOLOR %>" bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
				<%
					call asSet_Taisyo
				%>
			</table>
		</td></tr></table>
	</form>
    </body>
    </center>
    </html>

	<%
end sub
%>

<%
Sub asSet_Taisyo()
'************************************************************************
'*  関数名　　    : Sub asSet_Taisyo() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の対象日データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付
'*  更新履歴　    : 2001/03/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))	'システム年 - 2年
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))		'システム年 + 2年
%>	
	<tr>
	   <td nowrap width="80px" height="20px" bgcolor="<% = GC_TABLE_TITLE %>">
			<font color="white">対象日</font>
	   </td>
	   <td nowrap width="260px" HEIGHT="20px" bgcolor="<% = GC_TABLE_FIELD %>">
	   <%'年セット%>
			<select size="1" id="Taisyo_Year" name="Taisyo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then		'システム年%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	   <%'月セット%>
			<select size="1" id="Taisyo_Month" name="Taisyo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then	'システム月%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	   <%'日セット%>
			<select size="1" id="Taisyo_Day" name="Taisyo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",now) then	'システム日%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="Youbi"></font>
		</td>
	</tr>
	
	<%
end sub
%>