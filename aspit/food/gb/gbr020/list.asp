<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 年度リストを表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/08/20 Ver 001 版数を001とする  by 宮城
'*  　　　　	 : 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% =  WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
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

</head>

<%

	Dim aglngKigyoCd	'企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agintTenpoCnt   '店舗数
	Dim agstrTenpoInf()	'店舗M
	Dim agintKbn        '店舗区分
	Dim agstrToday		'本日度
	Dim	agstrMonth		'今月度
	
	Dim apstrBaseDate   '閉店基準日
	
	Dim agintKintaiSyusei
	
	call Main()
	

sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	
	if not(asGetData()) then exit sub
	call asMakeMonth
	if cint(agintKbn)=1 then
		'call csOpenTenpoSubWin()
		call csOpenTenpoSubWin_select()
	end if
	call csOpenSyainSubWin()
	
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
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'*  　　　　  : 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
Dim apintIdx
%>
<body onload="afInnerHTML(0);" onunload="asWindowChk();" >
    <form name="frmSearch" method="post" action="keisai.asp" target="main" onsubmit="return false">
	<table width="450px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
    <tr height="22"> 
		<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>検索条件</font></td> 
		<td colspan=2 nowrap bgcolor=<% = WORK_TABLE_FIELD %>>
			<input type="radio" value="0" name="rdoSearch" checked onclick="afInnerHTML(0);selSearch.value=this.value;">日別    
			<input type="radio" value="1" name="rdoSearch" onclick="afInnerHTML(1);selSearch.value=this.value;">従業員別&nbsp;
			<input type="hidden" name="selSearch" value="0"></td></tr> 
    <tr height="24"> 
		<td nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>年月日</font>
			<input type="hidden" name="hidDate1" value="<%=agstrToday%>">
			<input type="hidden" name="hidMonth" value="<%=agstrMonth%>"></td> 
		<td colspan=2 nowrap bgcolor=<% = WORK_TABLE_FIELD %> id="idDate"></td></tr>
	<table width="450px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
<%	if cint(agintKbn)=1 then
%>  <tr height="22"> 
		<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>店舗</font></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %>>
			<select name="selTenpo" style="WIDTH:100%" size="1">
<%		call csMakeList(agstrTenpoInf,0,1,null,true,agintTenpoCnt)
%>			</select></td>
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> width="80px">
			<input type="button" name="btnTenpo" onclick="csOpenTenpoSubWin_select('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=apstrBaseDate%>',9,0,'',undefined,4)" style="WIDTH:100%" value="店舗検索"></td></tr>
<%	end if	
%>  
	<tr height="22px">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan=2>
		
<%
if cint(agintKintaiSyusei) = 1 and cint(agintKbn) = 0 then%>
			<input type="radio" name="rdoJugyoin" value="0" disabled>社員
			<input type="radio" name="rdoJugyoin" value="1" disabled checked>ＰＡ
			<input type="radio" name="rdoJugyoin" value="2" disabled>全員
			<input type="hidden" name="cbxJugyoin" value="1">

<%else%>
			<input type="radio" name="cbxJugyoin" value="0" >社員
			<input type="radio" name="cbxJugyoin" value="1" >ＰＡ
			<input type="radio" name="cbxJugyoin" value="2" checked>全員
<%end if%>
	
	<input type="hidden" name="hidKintaiKbn" value="<%=agintKintaiSyusei%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=agintKbn%>">
	</td></tr>
	<tr height="22"> 
		<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>従業員</font></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %>>
<%	if cint(agintKbn)<>1 then
%>			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	end if	
%>			<input type=text name="txtSyainCd" style="width:80px;height:20px" maxlength=8 onblur="asToHankaku();" onfocus="this.focus();"><font id="idSyainNm"></font></td>
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> width="80px">
			<input type="button" name="btnTenpo" onclick="csOpenSyainSubWin('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selTenpo.value,frmSearch.hidDate1.value,<%=agintKbn%>)" style="WIDTH:100%" value="従業員検索"></td></tr></form>
	</table></form>

</body>
<%
end sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
var apstrHTML;
var apOnclick;
	if (apFlg==0) {
		apOnclick="onclick='afGetYoubi()'";}
	if (apFlg==9) {
		apstrHTML = "&nbsp;";
		idDate.innerHTML=apstrHTML;
		return;} 
	apstrHTML = "<select name='selYear' size='1' " + apOnclick + ">";
<%	for apintIdx = cint(Datepart("yyyy",agstrToday)) - 2 to cint(Datepart("yyyy",agstrToday)) + 1
%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%	next
%>	apstrHTML = apstrHTML + "</select>年";
	apstrHTML = apstrHTML + "<select name='selMonth' size='1' " + apOnclick + ">";
<%	for apintIdx = 1 to 12
%>	apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	next

%>	if (apFlg==0) {
	apstrHTML = apstrHTML + "</select>月";
	apstrHTML = apstrHTML + "<select name='selDay' size='1' onchange='afGetYoubi();'>";
<%	for apintIdx = 1 to 31
%>	apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	next
%>	apstrHTML = apstrHTML + "</select>日&nbsp;<font id='idYoubi'></font>";}
	else{
	apstrHTML = apstrHTML + "</select>月度";
	}
	idDate.innerHTML=apstrHTML;
	if (apFlg==0) {
		frmSearch.selYear.value=<% = Datepart("yyyy",agstrToday)%>;
		frmSearch.selMonth.selectedIndex=<% = Datepart("m",agstrToday)%>-1;
		frmSearch.selDay.selectedIndex=<% = Datepart("d",agstrToday)%>-1;
		afGetYoubi();}
	else{
//		frmSearch.selYear.value=<% = Datepart("yyyy",agstrMonth)%>;
//		frmSearch.selMonth.selectedIndex=<% = Datepart("m",agstrMonth)%>-1;
		frmSearch.selYear.value=<% = Datepart("yyyy",agstrToday)%>;
		frmSearch.selMonth.selectedIndex=<% = Datepart("m",agstrToday)%>-1;
	}	
}
//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selYear", _
					"document.frmSearch.selMonth", _
					"document.frmSearch.selDay","idYoubi" %>
	return true;
}

//社員番号　全角⇒半角
function asToHankaku()
{	
	<% csToHankaku "frmSearch.txtSyainCd" %>
	<% csIsNumeric2 "frmSearch.txtSyainCd","12","0" %>
}

//検索
function afSearch()
{
var xDate
	
	switch (Number(frmSearch.selSearch.value)){
	case 1:
		/*if (frmSearch.txtSyainCd.value==""){
			alert("従業員コードを入力してください");
			frmSearch.txtSyainCd.focus();
			return;}*/
		xDate = frmSearch.selYear.value + '/' + frmSearch.selMonth.value;
		if (frmSearch.hidMonth.value<xDate){
			alert("未来データの入力できません");
			return;}
		/*if (frmSearch.selTenpo.selectedIndex == "0"){
			alert("店舗コードを入力してください");
			frmSearch.selTenpo.focus();
			return;}*/
		break;
	case 0:
		if (asChkDate()==false){
			return;}
		xDate = frmSearch.selYear.value + '/' + frmSearch.selMonth.value + '/' + frmSearch.selDay.value;
		if (frmSearch.hidDate1.value<xDate){
			alert("未来データの入力できません");
			return;}
		break;
	default:
	}
	
	if (frmSearch.txtSyainCd.value == ""){
		idSyainNm.innerText=""
		}
	
	frmSearch.action="keisai.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
	
	return true;
}

//日付妥当性チェック
function asChkDate()
{
	//日付チェック
	<% csChkDate "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDay" %>
	return true;
}
//-->
</script>
<%
end sub
%>

<%
function asGetData() 
'************************************************************************
'*  関数名　　: Sub asGetData() as Boolean
'*  版数　　　: 001
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'*  　　　　  : 2010/03/01 Rev 10.3.1 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
Dim apstrMonth

	asGetData = false	'初期化

	apstrSQL = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCD  & " AND 店舗CD = " & aglngTenpoCd
	call cfGetSearchData(apstrSQL,agintKbn,true)
	
	apstrSQL = "SELECT 勤怠修正区分 FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCD
	call cfGetSearchData(apstrSQL,agintKintaiSyusei,true)
	if agintKintaiSyusei = "" then agintKintaiSyusei = 0
	
	'店舗M検索
'	apstrSQL = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCD
'	select case cfMkArraySearchData(apstrSQL,agintTenpoCnt,agstrTenpoInf,true)
	
	'閉店の基点日取得
	select case cfGetKijunbi(aglngKigyoCD, apstrBaseDate, true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",SESSION("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select	
	
	'店舗データ取得
	select case cfGetTenpo(aglngKigyoCd, apstrBaseDate, 9, agintTenpoCnt, agstrTenpoInf, true)	
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select


	apstrSQL = "SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select

	apstrTempDay=cfSetDatetime
	
	call csGetTodayDate(apstrTempDay,apstrTemp(1,0),agstrToday)	'当日度取得
	call csGetGetudo(apstrTempDay,apstrTemp(0,0),apstrTemp(2,0),agstrMonth)	'月度取得
	
	call csGetGetudo(apstrTempDay,apstrTemp(3,0),apstrTemp(4,0),apstrMonth)	'PA月度取得
	
	if agstrMonth < apstrMonth then
		agstrMonth = apstrMonth
	end if
	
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
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗マスタが登録されていません"
	case 2
		apstrMsg = "勤怠基本マスタが登録されていません"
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

