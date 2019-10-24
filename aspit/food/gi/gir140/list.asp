<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2002/02/07 Ver 001 版数を001とする  by にしむら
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
function afGetYoubi_Fr()
{
	<% csGetDayname "document.frmSearch.Taisho_Year_Fr","document.frmSearch.Taisho_Month_Fr","document.frmSearch.Taisho_Day_Fr","Youbi_Fr" %>
	return true;
}
function afGetYoubi_To()
{
	<% csGetDayname "document.frmSearch.Taisho_Year_To","document.frmSearch.Taisho_Month_To","document.frmSearch.Taisho_Day_To","Youbi_To" %>
	return true;
}
//年月チェック(プレビューボタン押下時)
function afNengetuChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;

		//対象年月日(From,To)妥当チェック
		<% csChkDate "document.frmSearch.Taisho_Year_Fr", "document.frmSearch.Taisho_Month_Fr", "document.frmSearch.Taisho_Day_Fr" %>
		<% csChkDate "document.frmSearch.Taisho_Year_To", "document.frmSearch.Taisho_Month_To", "document.frmSearch.Taisho_Day_To" %>
		//一ヶ月以内を指定
		if (afSysDateCompare()==false){return;}
	return true;
}
//システム日付大小比較・範囲チェック
function afSysDateCompare()
{
	var xDateFr;
	var xDateTo;
	var xDateHani;
	
	xDateFr = document.frmSearch.Taisho_Year_Fr.value + document.frmSearch.Taisho_Month_Fr.value + document.frmSearch.Taisho_Day_Fr.value;
	xDateTo = document.frmSearch.Taisho_Year_To.value + document.frmSearch.Taisho_Month_To.value + document.frmSearch.Taisho_Day_To.value;
	//大小比較
	if (eval(xDateFr) > eval(xDateTo)){
		alert("日付の範囲指定が誤っています");
		document.frmSearch.Taisho_Year_Fr.focus();
		return false;
	}
//	//範囲チェック
//	//１日～末日
//	if (document.frmSearch.Taisho_Day_Fr.value == "01"){
//		if (document.frmSearch.Taisho_Year_Fr.value + document.frmSearch.Taisho_Month_Fr.value !== document.frmSearch.Taisho_Year_To.value  + document.frmSearch.Taisho_Month_To.value){
//			alert("一ヶ月以内を指定できます");
//			document.frmSearch.Taisho_Year_Fr.focus();
//			return false;
//		}
//	}
//	//１日以外はselDayFromの翌月の前日迄
//	else
//	{
//		//12月
//		if (document.frmSearch.Taisho_Month_Fr.value == "12"){
//			xDateHani = eval(eval(xDateFr) + 10000 - 1100 - 1);
//		}
//		else{
//			xDateHani = eval(eval(xDateFr) + 100 - 1);
//		}
//		if (eval(xDateTo) > eval(xDateHani)){
//			alert("一ヶ月以内を指定できます");
//			document.frmSearch.Taisho_Year_To.focus();
//			return false;
//		}
//	}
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
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	
	if not(asGetData()) then exit sub		'店舗ﾃﾞｰﾀ取得
	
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
'*  更新履歴　: 2002/02/05 Ver 001 版数を001とする  by にしむら
'************************************************************************
	dim aplngIdx
	
	'(システム年・月)
	apintYear  = DatePart("yyyy",agstrSysDate)	
	apintMonth = DatePart("m",agstrSysDate)			
	apintDay = DatePart("d",agstrSysDate)			
	
%>
<body onload="afGetYoubi_Fr();afGetYoubi_To();">
    <form name="frmSearch" method="post" action="keisai.asp" target="main">
	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>
		
	<table align="center" width="400px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = GI_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = GI_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GI_TABLE_BORDERCOLORLIGHT %>>
    <tr height="24"> 
		<td nowrap rowspan="2" bgcolor=<% = GI_TABLE_TITLE %>><font color=white>年月日</font></td>
		<td nowrap HEIGHT="20px" bgcolor=<% = GI_TABLE_FIELD %> >
			<!--年From-->
			<select size="1" name="Taisho_Year_Fr" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi_Fr();">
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
			<!--月From-->
			<select size="1" name="Taisho_Month_Fr" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_Fr();">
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
			<!--日From-->
			<select size="1" name="Taisho_Day_Fr" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_Fr();">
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
			<!--曜日From-->
			<FONT id="Youbi_Fr"></FONT>～</td>
	</tr>
	<tr>
		<td nowrap HEIGHT="20px" bgcolor=<% = GI_TABLE_FIELD %> >
			<!--年To-->
			<select size="1" name="Taisho_Year_To" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi_To();">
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
			<!--月To-->
			<select size="1" name="Taisho_Month_To" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_To();">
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
			<!--日To-->
			<select size="1" name="Taisho_Day_To" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_To();">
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
			<!--曜日To-->
			<FONT id="Youbi_To"></FONT></td>
	</tr>	
	
<%	if cint(agintKbn)=1 then %>  
	<tr>
		<td width="80px" nowrap bgcolor=<% = GI_TABLE_TITLE %>><font color=white>店舗名称</font></td> 
		<td nowrap bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
			<select name="selTenpo" size="3">
				<option selected value="0">選択無し</option>
			<%
				for aplngIdx = 0 to agintTenpoCnt - 1
			%>
					<option value="<% = right("0000" & agstrTenpoInf(0,aplngIdx),4)%>"><% = agstrTenpoInf(1,aplngIdx) %></option>
			<%
				next
			%>
			</select>
		</td>
<%	else %>			
	<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	end if %>	
	</tr>
	</table>
	</td></tr></table>
	</form>

</body>
<%
end sub
%>

<%
function asGetData() 
'************************************************************************
'*  関数名　　: Sub asGetData() as Boolean
'*  版数　　　: 001
'*  機能概要　: 店舗マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/01/29 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrSQL 
	
	asGetData = false	'初期化

	apstrSQL = "SELECT 店舗区分 "
	apstrSQL = apstrSQL & "FROM M_店舗 "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCD  
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngTenpoCd
	call cfGetSearchData(apstrSQL,agintKbn,true)
	
	'店舗M検索
	apstrSQL = "SELECT 店舗CD,店舗名称"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCD
	apstrSQL = apstrSQL & " AND 店舗区分 = 0"
	apstrSQL = apstrSQL & " ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(apstrSQL,agintTenpoCnt,agstrTenpoInf,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select

	asGetData = true	'戻値ｾｯﾄ
				
end function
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
'*  更新履歴　: 2002/02/05 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗マスタが登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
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

