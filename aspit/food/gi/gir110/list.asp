<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2002/02/14 Ver 001 版数を001とする  by にしむら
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
<link rel="StyleSheet" type="text/css" href="<% =  GI_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//検索
function afSearch()
{
var xDate
	frmSearch.action="keisai.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
}
//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.Taisho_Year","document.frmSearch.Taisho_Month","document.frmSearch.Taisho_Day","Youbi" %>
	return true;
}
//-->
</script>

</head>

<%
	Dim aglngKigyoCd	'企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agintTenpoCnt   '店舗数
	Dim agstrTenpoInf()	'店舗M
	dim agintKbn		'店舗区分
	dim agstrSysDate    'システム日付
	dim apintYear		'システム年
	dim apintMonth		'システム月
	dim apintDay		'システム日
	
	call Main()
	

sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	
	call asEdithtml()
	
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/29 Ver 001 版数を001とする  by にしむら
'************************************************************************
	dim aplngIdx
	
	'(システム年・月)
	apintYear  = DatePart("yyyy",agstrSysDate)	
	apintMonth = DatePart("m",agstrSysDate)			
	apintDay = DatePart("d",agstrSysDate)			
	
%>
<body onload="afGetYoubi();">
    <form name="frmSearch" method="post" action="keisai.asp" target="main">
	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>
		
	<table align="center" width="400px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = GI_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = GI_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GI_TABLE_BORDERCOLORLIGHT %>>
    <tr height="24"> 
		<td nowrap bgcolor=<% = GI_TABLE_TITLE %>><font color=white>年月日</font></td>
		<td nowrap HEIGHT="20px" bgcolor=<% = GI_TABLE_FIELD %> >
			<!--年-->
			<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();">
			<%
			for aplngIdx = apintYear - 2 to  apintYear + 2
				if aplngIdx = apintYear then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			<!--月-->
			<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  12
		
				if aplngIdx = apintMonth then	'システム月か？%>
					<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			<!--日-->
			<select size="1" name="Taisho_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  31
		
				if aplngIdx = apintDay then		'システム日か？%>
					<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			日
			<!--曜日-->
			<FONT id="Youbi"></FONT></td></tr>
	</tr>
	</table>
	</td></tr></table>
	</form>

</body>
<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/29 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗マスタが登録されていません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
	
end sub
%>

