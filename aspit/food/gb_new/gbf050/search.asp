<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : search.asp
'*  機能概要    : 検索条件を表示
'*  備考        :
'*  更新履歴    : 2001/08/07 Ver 001 版数を001とする  by 山村
'*              : 2010/11/22 Ver 002 閉店店舗対応  by 土井
'*              : Rev 21.12.14 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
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

	Dim aglngKigyoCd		'企業CD
	Dim aglngTenpoCd		'店舗CD
	Dim	agintKbn			'店舗区分
	Dim agintTenpoCnt		'店舗数
	Dim agstrTenpoInf()		'店舗M
	Dim agstrToday			'本日度
	Dim	agstrMonth			'今月度
	Dim agstrShimeM			'締年月度
	Dim agstrGetudoSDay		'月度開始日
	Dim agstrGetudoEDay		'月度最終日
	Dim agstrShimeMPA		'締年月度PA
	Dim agstrGetudoSDayPA	'月度開始日PA
	Dim agstrGetudoEDayPA	'月度最終日PA
	
	Dim agintKintaiSyusei   '勤怠修正区分
	
	Dim agstrBaseDate		'基準日

	call Main()
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD

	'データベース接続
	if not(cfConnectDatabase) then
		'エラーログ
		call csOutputLogTxt(err.number, "cfConnectDatabase(search.asp):DB接続失敗" , "Error", "gbf050")
		call asDisplayMsg(99)	
		exit sub
	end if
	
	if not(asGetData()) then exit sub
	call asMakeMonth
	if cint(agintKbn)=1 then
		'Rev 10.11.22 閉店店舗対応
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
'*  更新履歴　: 2008/05/19 Rev 8.5.19 subwinの選択が反映されないﾊﾞｸﾞ対応 by 大庭
'************************************************************************ 
Dim apintIdx
%>
<body onload="afInnerHTML(0);" onunload="asWindowChk();">
    <form name="frmSearch" method="post" action="javascript:void(0);" target="fraList">
	<table width="450px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
    <tr height="22"> 
		<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>検索条件</font></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %>>
			<input type="radio" value="0" name="rdoSearch" checked onclick="afInnerHTML(0);selSearch.value=this.value;selKintai.value=0;">年月日    
			<input type="radio" value="1" name="rdoSearch" onclick="afInnerHTML(1);selSearch.value=this.value;">従業員
			<input type="radio" value="8" name="rdoSearch" onclick="afInnerHTML(9);selSearch.value=this.value;">日付跨ぎ
			<input type="radio" value="9" name="rdoSearch" onclick="afInnerHTML(9);selSearch.value=this.value;">エラー修正
			<input type="hidden" name="selSearch" value="0"></td>
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> width="80px" rowspan=3>
			<input type="button" name="resBtn"style="WIDTH:100%" value="入力リセット" onclick="afReset();"></td></tr>
    <tr height="24">
		<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>勤怠データ</font></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %>>
			<input type="radio" value="0" name="rdoKintai" checked onclick="selKintai.value=this.value;">有
 			<input type="radio" value="1" name="rdoKintai" onclick="selKintai.value=this.value;">無
			<input type="radio" value="9" name="rdoKintai" onclick="selKintai.value=this.value;">全て
			<input type="hidden" name="selKintai" value="0"></td></tr>
   <tr height="24">
		<td nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>年月日</font>
			
			<% 'ins-sta Rev 5.3.9 by nishimura %>
			<input type="hidden" name="hidDate" value="<%=agstrToday%>">
			<!--
			<input type="hidden" name="hidMonth" value="<%=agstrMonth%>">
			<input type="hidden" name="hidShimeDayPA" value="<%=agstrGetudoEDayPA%>">
			<input type="hidden" name="hidShimeMonth" value="<%=agstrShimeM%>">
			<input type="hidden" name="hidShimeDay" value="<%=agstrGetudoEDay%>">
			-->
			<% 'ins-end Rev 5.3.9 %>
			
			<input type="hidden" name="hidTenpoKbn" value="<%=agintKbn%>">
			<input type="hidden" name="hidKintaiKbn" value="<%=agintKintaiSyusei%>"></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> id="idDate"></td></tr>
<%	if cint(agintKbn)=1 then
%>  <tr height="22"> 
		<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>店舗</font></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %>>

<% 'ins-sta Rev 5.3.25 by nishimura FC対応 %>
			<select name="selTenpo" style="WIDTH:100%" size="1" onblur="asSetTempcd();">
		<!--
			<select name="selTenpo" style="WIDTH:100%" size="1">
		-->
<% 'ins-end Rev 5.3.25 %>

<%		call csMakeList(agstrTenpoInf,0,1,null,true,agintTenpoCnt)
%>			</select></td>
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> width="80px">
<% 'Rev 10.11.22 閉店店舗対応	%>	
<!--			<input type="button" name="btnTenpo" onclick="csOpenTenpoSubWin('frmSearch.selTenpo',<%=aglngKigyoCd%>)" style="WIDTH:100%" value="店舗検索"></td></tr>-->
			<input type="button" name="btnTenpo" onclick="csOpenTenpoSubWin_select('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=agstrBaseDate%>',9,0,'',undefined,4)" style="WIDTH:100%" value="店舗検索"></td></tr>	
<%	end if %>    
	
<% 'ins-sta Rev 5.3.25 by nishimura FC対応 %>
	<input type = "hidden" name = "selKigyoList" value = "<%=aglngKigyoCd%>">
	<% if agintKbn = "1" then %>
		<input type="hidden" name = "hidTenpo" value = "NOSELECT">
	<% else %>
		<input type="hidden" name = "hidTenpo" value = "<%=aglngTenpoCd%>">
	<% end if %>
<% 'ins-end Rev 5.3.25 %>
	
	<tr height="22"> 
		<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>従業員</font></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %>>
<%	if cint(agintKbn)<>1 then
%>			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	end if	
%>			<input type=text name="txtSyainCd" style="width:80px;height:20px" maxlength=8 onblur="asToHankaku();" onfocus="this.focus();"><font id="idSyainNm"></font></td>
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> width="80px">
			<input type="button" name="btnSyain"  style="WIDTH:100%" value="従業員検索"
			onclick="afSearchSyain();"></td></tr></form>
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
		frmSearch.txtSyainCd.value=""
		idSyainNm.innerText=""
		frmSearch.txtSyainCd.disabled=true;
		frmSearch.btnSyain.disabled=true;
		idDate.innerHTML=apstrHTML;
		frmSearch.rdoKintai[2].checked=true;
		frmSearch.rdoKintai[0].disabled=true;
		frmSearch.rdoKintai[1].disabled=true;
		frmSearch.rdoKintai[2].disabled=true;
		return;} 
	frmSearch.txtSyainCd.disabled=false;
	frmSearch.btnSyain.disabled=false;
	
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
		frmSearch.rdoKintai[0].checked=true;
		frmSearch.rdoKintai[0].disabled=false;
		frmSearch.rdoKintai[1].disabled=false;
		frmSearch.rdoKintai[2].disabled=false;
		afGetYoubi();}
	else{
//		frmSearch.selYear.value=<% = Datepart("yyyy",agstrMonth)%>;
//		frmSearch.selMonth.selectedIndex=<% = Datepart("m",agstrMonth)%>-1;
		frmSearch.selYear.value=<% = Datepart("yyyy",agstrToday)%>;
		frmSearch.selMonth.selectedIndex=<% = Datepart("m",agstrToday)%>-1;
		frmSearch.rdoKintai[2].checked=true;
		frmSearch.rdoKintai[0].disabled=true;
		frmSearch.rdoKintai[1].disabled=true;
		frmSearch.rdoKintai[2].disabled=true;}
}

//社員検索
function afSearchSyain()
{
var xDate;
	if (Number(frmSearch.selSearch.value)==0){
		xDate = frmSearch.selYear.value + '/' + frmSearch.selMonth.value + '/' + frmSearch.selDay.value;
		csOpenSyainSubWinS('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selTenpo.value,xDate,<%=agintKbn%>,'<%=agstrBaseDate%>')}
	else{
		xDate = frmSearch.selYear.value + '/' + frmSearch.selMonth.value;
		csOpenSyainSubWinS('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selTenpo.value,xDate,<%=agintKbn%>,'<%=agstrBaseDate%>')}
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
}

//検索
function afSearch()
{
var xDate
	switch (Number(frmSearch.selSearch.value)){
	case 1:
		if (frmSearch.txtSyainCd.value==""){
			alert("従業員コードを入力してください");
			frmSearch.txtSyainCd.focus();
			return;}
		xDate = frmSearch.selYear.value + '/' + frmSearch.selMonth.value;
		/*if (frmSearch.hidMonth.value<xDate){
			alert("未来データの入力できません");
			return;}*/
		break;
	case 0:
		if (asChkDate()==false){
			return;}
		xDate = frmSearch.selYear.value + '/' + frmSearch.selMonth.value + '/' + frmSearch.selDay.value;
		if (frmSearch.hidDate.value<xDate){
			alert("未来データの入力できません");
			return;}
		break;
	default:
	}
	if (frmSearch.txtSyainCd.value!=""){	
		if (csFuncIsNumeric(frmSearch.txtSyainCd)==false){
			frmSearch.txtSyainCd.focus();
			return;}}				

	//ins-sta Ver 5.3.9 by nishimura 従業員選択以外の時、店舗未選択時に警告を出す
	if (Number(frmSearch.selSearch.value) != 1 && frmSearch.selTenpo.value=="NOSELECT"){
		if (confirm("店舗が選択されていません。宜しいでしょうか？")==false){
			frmSearch.selTenpo.focus();
			return false;
		}
	}
	//ins-end Ver 5.3.9
	
	parent.fraCommand.imgUpdateimg.setAttribute("disabled", true);
	parent.fraCommand.imgUpdateimg.src="../images/koushin_disable.gif";
	parent.fraCommand.imgSearchimg.setAttribute("disabled", true);
	parent.fraCommand.imgSearchimg.src="../images/kensakukaishi_disable.gif";
	parent.fraCommand.imgAllUpdate.setAttribute("disabled", true);
	parent.fraCommand.imgAllUpdate.src="images/kyousei_disable.gif";
	parent.fraCommand.ShowWaitWindow(2);
	frmSearch.action="../gbf050/list_search.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
	
}

//日付妥当性チェック
function asChkDate()
{
	//日付チェック
	<% csChkDate "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDay" %>
	return true;
}

//入力リセット
function afReset()
{
	afInnerHTML(0);
	frmSearch.rdoSearch[0].checked=true;
<%  if cint(agintKbn)=1 then %>
	frmSearch.selTenpo.selectedIndex=0;
<%  end if	%>
	frmSearch.rdoSearch.selectedIndex=0;
	frmSearch.txtSyainCd.value="";
	idSyainNm.innerText="";
	frmSearch.selSearch.value=0;
	frmSearch.selKintai.value=0;
}
<% call csFuncIsNumeric %>

//ins-sta Rev 5.3.25 by nishimura FC対応
//店舗ｺｰﾄﾞｾｯﾄ
function asSetTempcd()
{
	frmSearch.hidTenpo.value = frmSearch.selTenpo.value;
}
//ins-end Rev 5.3.25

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
'*          　: 2010/11/22 Ver 002 閉店店舗対応  by 土井
'************************************************************************
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
Dim apstrShime
Dim apstrGetudoFlg
Dim apstrShimePA
Dim apstrGetudoFlgPA
	
	asGetData = false	'初期化

	apstrSQL = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCD  & " AND 店舗CD = " & aglngTenpoCd
	if cfGetSearchData(apstrSQL,agintKbn,false)=SQL_NG then
		call csOutputLogTxt(err.number, "asGetData(search.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	end if
		
	apstrSQL = "SELECT 勤怠修正区分 FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCD
	if cfGetSearchData(apstrSQL,agintKintaiSyusei,false)=SQL_NG then
		call csOutputLogTxt(err.number, "asGetData(search.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	end if
	
	apstrSQL = "SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(search.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select
	apstrGetudoFlg=apstrTemp(2,0)
	apstrShime=apstrTemp(0,0)
	apstrGetudoFlgPA=apstrTemp(4,0)
	apstrShimePA=apstrTemp(3,0)
	apstrTempDay=cfSetDatetime
	
	call csGetTodayDate(apstrTempDay,apstrTemp(1,0),agstrToday)	'当日度取得
	call csGetGetudo(apstrTempDay,apstrShime,apstrGetudoFlg,agstrMonth)	'月度取得

	apstrSQL = "SELECT 締年月度,締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(search.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
		agstrShimeM = apstrTemp(0,0)		
		agstrShimeMPA = apstrTemp(1,0)		
	end select

	'ins-sta Rev 5.3.9 by nishimura
	if agstrShimeM = "" or IsNull(agstrShimeM) = true then
	'if agstrShimeM="" then
	'ins-end Rev 5.3.9
		agstrShimeM = "1900/01"	
	end if
	'ins-sta Rev 5.3.9 by nishimura
	if agstrShimeMPA = "" or IsNull(agstrShimeMPA) = true then
	'if agstrShimeMPA="" then
	'ins-end Rev 5.3.9
		agstrShimeMPA = "1900/01"	
	end if
	
	call csGetGetudoDate(agstrShimeM,apstrShime,apstrGetudoFlg,agstrGetudoSDay,agstrGetudoEDay)
	call csGetGetudoDate(agstrShimeMPA,apstrShimePA,apstrGetudoFlgPA,agstrGetudoSDayPA,agstrGetudoEDayPA)
	
	'店舗M検索
  'Rev 10.11.22 閉店店舗対応 -- Sta
	'apstrSQL = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCD
	'select case cfMkArraySearchData(apstrSQL,agintTenpoCnt,agstrTenpoInf,false)

	'基準日取得
	if cfGetKijunbi(aglngKigyoCd,agstrBaseDate,false)=SQL_NG then
	'エラー
		call csOutputLogTxt(err.number, "asGetData(search.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gbf050")
		call asDisplayMsg(99)
		exit function	
	end if
	select case cfGetTenpo(aglngKigyoCD, agstrBaseDate, 9, agintTenpoCnt, agstrTenpoInf, false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(search.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "gbf050")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select
  'Rev 10.11.22 閉店店舗対応 -- End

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

