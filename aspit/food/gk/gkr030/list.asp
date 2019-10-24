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
'*  ?t?@?C?????@  : list.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ???|?a?c???A?i?I???o?a?E?d?i?￢
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/03/02 Ver 001 ?A???d001?A?・?e  by ?c??
'*				 : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*				 : 2006/06/29 rev 6.6.29 自社仕入先CD出力対応　by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">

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
function asSetRadio()
{
	var jSelIdx = csGetCookie("DefaultRadio");
	if (jSelIdx==""){
		jSelIdx=0;
		}
		
	frmSearch.radYusenCd[jSelIdx].checked=true;
}
function asSetCookie()
{
	var jSelIdx;
	
	if (frmSearch.radYusenCd[0].checked==true){
		jSelIdx=0;}
	else{
		jSelIdx=1;}
	csSetCookie("DefaultRadio",jSelIdx);
}

//-->
</script>
</head>

<%

	Dim aglngKigyoCd			'引継企業コード
	
	
	'メイン
	call asMain
	call csSetCookie
	call csGetCookie

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	
%>
	
<body onload="document.frmSearch.Taisyo_Year.focus();asSetRadio();afGetYoubi();">
	<table height="100%">
	<tr valign="center"><td align="center">
		<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<table width="400px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
		<tr height="25px">
			<td nowrap width="20%" bgcolor="<% = BUYING_TABLE_TITLE %>">
			<font color="white">対象日</font></td>
			<td  bgcolor="<% = BUYING_TABLE_FIELD %>">
<%		call asSet_Taisyo	%>
			</td>
			<td nowrap width="20%" bgcolor="<% = BUYING_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="HEIGHT: 23px; WIDTH: 80px" id="reset1" onclick="reset();asSetRadio();afGetYoubi();" name="btnReset">
			</td></tr>
		<tr height="25px">
			<td nowrap bgcolor="<% = BUYING_TABLE_TITLE %>">
				<font color="white">優先出力ｺｰﾄﾞ</font></td>
			<td colspan="2" bgcolor="<% = BUYING_TABLE_FIELD %>">
				<input type="radio" name="radYusenCd" value="0">仕入先コード
				<input type="radio" name="radYusenCd" value="1">自社仕入先コード
			</td></tr>
		</table>
		</form>
	</td></tr></table>
</body>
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
	
	<%
end sub
%>