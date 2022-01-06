<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴        : 2001/08/20 Ver 001 ?A???d001?A?・?e  by ?{?e
'*                  : 2006/05/29 Ver 6.6.5 検索条件追加 by T.Yoshimura
'*					: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'*                  : 2008/06/17 Rev 8.6.17 日付範囲指定時の範囲判定不具合を修正 by 安倍
'*                  : 2010/03/01 Rev 10.3.1 帳票SVF化、SVR対応、閉店対応 by大庭
'*                  : 2010/11/24 Rev 10.11.24 修正データ表示対応、勤務区分追加対応 by M.Iiduka
'*                  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->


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

//クッキー取得、ラジオボタンセット、innerHTMLセット
function asjGetCookie()
{
	var xrdoSearch = csGetCookie("rdoSearch");		
	if (xrdoSearch==""){xrdoSearch=0}
	frmSearch.rdoSearch[xrdoSearch].checked = true
	frmSearch.selSearch.value = xrdoSearch
	
	afInnerHTML(xrdoSearch);
}
//クッキー保存
function asjSetCookie()
{
	csSetCookie("xrdoSearch",frmSearch.selSearch.value);
}


//-->
</script>

</head>

<%
call csGetCookie
call csSetCookie
	

	Dim aglngKigyoCd	'企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agintTenpoCnt   '店舗数
	Dim agstrTenpoInf()	'店舗M
	Dim agintKbn        '店舗区分
	Dim agstrToday		'本日度
	Dim	agstrMonth		'今月度
	
	Dim agintKintaiSyusei
	Dim agstrBusyoNm	'部署名称
	Dim agstrKanriKbnNm	'管理区分名称
	
	Dim apstrStartDay	'月度開始日
	Dim apstrEndDay		'月度終了日
	
	Dim agstrBaseDate
	
	call Main()
	
    'データベース接続解除
	call cfCloseDatabase

sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	
	if not(asGetData()) then exit sub
	call asMakeMonth
	if cint(agintKbn)=1 then
		call csOpenTenpoSubWin_select()
	end if
	call csOpenSyainSubWin()
	
	call asEditHtml()
	
end sub
%>

<%
Sub asEditHtml()
'************************************************************************
'*  関数名      : Sub asEditHtml() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/08/07 Ver 001 版数を001とする  by 山村
'*              : 2006/05/29 Ver 6.6.5 検索条件追加 by T.Yoshimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'*              : 2010/11/24 Rev 10.11.24 修正データ表示対応 by M.Iiduka
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim apintIdx
%>
<body onload="asjGetCookie();" onunload="asWindowChk();">
    <form name="frmSearch" method="post" action="keisai.asp" target="main" onsubmit="return false;">
	<table width="530px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>"
		bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
    <tr height="22"> 
		<td width="80px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">検索条件</font></td> 
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="0" name="rdoSearch" checked onclick="afInnerHTML(0);selSearch.value=this.value;">日別&nbsp;
			<input type="radio" value="1" name="rdoSearch" onclick="afInnerHTML(1);selSearch.value=this.value;">従業員別(月度)&nbsp;
			<input type="radio" value="2" name="rdoSearch" onclick="afInnerHTML(2);selSearch.value=this.value;">従業員別(範囲指定)&nbsp;
			<input type="hidden" name="selSearch" value="0"></td>
	</tr> 
    <tr height="24"> 
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">年月日</font>
			<input type="hidden" name="hidDate1" value="<% =agstrToday %>">
			<input type="hidden" name="hidMonth" value="<% =agstrMonth %>"></td> 
		<td colspan="2" nowrap bgcolor="<% = WORK_TABLE_FIELD %>" id="idDate"></td></tr>
	<table width="530px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>"
		bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
	<input type="hidden" name="selKigyoList" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidToday" value="<%=agstrToday%>">
<%
	if cint(agintKbn)=1 then
%>
	<tr height="22px">
		<td width="80px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">店舗</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
			<select name="selTenpo" style="WIDTH:100%" size="1" onchange="asSetTempcd();">			
<%		call csMakeList(agstrTenpoInf,0,1,null,true,agintTenpoCnt) %>
			</select>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="80px" align="right">
			<input type="button" name="btnTenpo" 
			onclick="csOpenTenpoSubWin_select('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=agstrBaseDate%>',9,0,'',undefined,4)" style="WIDTH:100%" value="店舗検索"></td>	
	</tr>
<%	end if	%>
	<input type="hidden" name="hidTenpo" 
	<% if cint(agintKbn) = 1 then %> 
		value = "NOSELECT">
	<% else %>
		value = "<%=aglngTenpoCd%>">
	<% end if %>

	<tr>
		<td width="80px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">部署名</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="140px">
			<select name="selBusyoList" style="WIDTH:200px" multiple size="3">
<%
	Dim agintBusyoCnt
	agintBusyoCnt = UBound(agstrBusyoNm, 2) - LBound(agstrBusyoNm, 2) + 1
	call csMakeList(agstrBusyoNm,1,2,"NOSELECT",true,agintBusyoCnt)
%>
			</select>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>" width="60px">
		<font color="white">管理区分</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<select name="selKanriKbnList" style="WIDTH: 100%" multiple size="3">
<%
	if IsArray(agstrKanriKbnNm) then
		Dim agintKanriKbnCnt
		agintKanriKbnCnt = UBound(agstrKanriKbnNm, 2) - LBound(agstrKanriKbnNm, 2) + 1
		call csMakeList(agstrKanriKbnNm,1,2,"NOSELECT",true,agintKanriKbnCnt)
	else
%>				<OPTION VALUE=NOSELECT selected>選択なし</OPTION>
<%
	end if
%>			</select>
		</td>
	</tr>
	<tr height="22px">
		<td bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td bgcolor="<% = WORK_TABLE_FIELD %>">
		
<%
if cint(agintKintaiSyusei) = 1 and cint(agintKbn) = 0 then%>
			<input type="radio" name="rdoJugyoin" value="0" disabled>社員
			<input type="radio" name="rdoJugyoin" value="1" disabled checked>ＰＡ
			<input type="radio" name="rdoJugyoin" value="2" disabled>全員
			<input type="hidden" name="cbxJugyoin" value="1">

<%else%>
			<input type="radio" name="cbxJugyoin" value="0">社員
			<input type="radio" name="cbxJugyoin" value="1">ＰＡ
			<input type="radio" name="cbxJugyoin" value="2" checked>全員
<%end if%>
	
		</td>
		<td bgcolor="<% = WORK_TABLE_TITLE %>" id="idHyojiCtlTitle"></td>
		<td bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2" id="idHyojiCtlField"></td>
	</tr>
	<input type="hidden" name="hidKintaiKbn" value="<%=agintKintaiSyusei%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=agintKbn%>">
    <tr height="22"> 
		<td width="80px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">打刻差異表示</font></td> 
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="4">
			<input type="radio" value="0" name="rdoDakokuSaiDisp" checked onclick="selDakokuSaiDisp.value=this.value;chkDakokuNashiDisp.setAttribute("disabled", true);">しない&nbsp;
			<input type="radio" value="1" name="rdoDakokuSaiDisp" onclick="selDakokuSaiDisp.value=this.value;chkDakokuNashiDisp.removeAttribute("disabled");">する&nbsp;(
			<input type='checkbox' name='chkDakokuNashiDisp' value='1' checked disabled>自動生成データ／打刻なしデータ含む&nbsp;)
			<input type="hidden" name="selDakokuSaiDisp" value="0"></td>
	</tr> 
	<tr height="22px">
		<td width="80px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">従業員</font></td> 
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2" style="border-right-style:none">
<%	if cint(agintKbn)<>1 then
%>			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	end if	
%>			<input type="text" name="txtSyainCd" style="width:80px;height:20px" maxlength="8" onblur="asToHankaku();" onfocus="this.focus();"><font id="idSyainNm"></font></td>
		<td bgcolor="<% = WORK_TABLE_FIELD %>" width="100px" style="border-left-style:none">　</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="80px" align="right">
			<input type="button" name="btnTenpo" onclick="csOpenSyainSubWinS('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selTenpo.value,frmSearch.hidDate1.value,<%=agintKbn%>,'<%=agstrBaseDate%>')" style="WIDTH:100%" value="従業員検索"></td></tr></form>
	</table></form>

</body>
<%
end sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名    : Sub asMakeMonth() 
'*  版数      : 001
'*  機能概要  : 日付HTML作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2001/08/07 Ver 001 版数を001とする  by 山村
'*			  : 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
var apstrHTML;
var apstrHTML_S;
var apOnclick;
	if (apFlg==0) {
		apOnclick="onclick='afGetYoubi()'";
	}
	if (apFlg==2) {
		apOnclick="onclick='afGetYoubi();afGetYoubi_Start();'";
	}
	if (apFlg==9) {
		apstrHTML = "&nbsp;";
		idDate.innerHTML=apstrHTML;
		return;
	} 
	//システム日付((日別・範囲指定終了日))
	apstrHTML = "<select name='selYear' size='1' " + apOnclick + ">";
<%	for apintIdx = cint(Datepart("yyyy",agstrToday)) - 2 to cint(Datepart("yyyy",agstrToday)) + 1
%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%	next
%>	apstrHTML = apstrHTML + "</select>年";
	apstrHTML = apstrHTML + "<select name='selMonth' size='1' " + apOnclick + ">";
<%	for apintIdx = 1 to 12
%>	apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	next
%>	if (apFlg==0 || apFlg==2) {
	apstrHTML = apstrHTML + "</select>月";
	apstrHTML = apstrHTML + "<select name='selDay' size='1' onchange='afGetYoubi();'>";
<%	for apintIdx = 1 to 31
%>	apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	next
%>	apstrHTML = apstrHTML + "</select>日&nbsp;<font id='idYoubi'></font>";}
	else{
	apstrHTML = apstrHTML + "</select>月度";
	}
	//月度開始日(範囲指定開始日)
	apstrHTML_S = "<select name='selYear_S' size='1' " + apOnclick + ">";
<%	for apintIdx = cint(Datepart("yyyy",agstrToday)) - 2 to cint(Datepart("yyyy",agstrToday)) + 1
%>	apstrHTML_S = apstrHTML_S + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%	next
%>	apstrHTML_S = apstrHTML_S + "</select>年";
	apstrHTML_S = apstrHTML_S + "<select name='selMonth_S' size='1' " + apOnclick + ">";
<%	for apintIdx = 1 to 12
%>	apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	next
%>	apstrHTML_S = apstrHTML_S + "</select>月";
	apstrHTML_S = apstrHTML_S + "<select name='selDay_S' size='1' onchange='afGetYoubi_Start();'>";
<%	for apintIdx = 1 to 31
%>	apstrHTML_S = apstrHTML_S + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	next
%>	apstrHTML_S = apstrHTML_S + "</select>日&nbsp;<font id='idYoubi_S'></font>";	
	
	if (apFlg==2){
		idDate.innerHTML=apstrHTML_S + " ～ " + apstrHTML
	}else{
		idDate.innerHTML=apstrHTML;
	}
	//システム日付(日別・範囲指定終了日)
	if (apFlg==0 || apFlg==2) {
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
	//月度開始日(範囲指定開始日)
	if (apFlg==2){
		frmSearch.selYear_S.value=<% = Datepart("yyyy",apstrStartDay)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",apstrStartDay)%>-1;
		frmSearch.selDay_S.selectedIndex=<% = Datepart("d",apstrStartDay)%>-1;
	afGetYoubi_Start();}
		
<% '2006/06/14 Ver 6.6.5 by T.Yoshimura----BEGIN %>
	if (apFlg==1 || apFlg==2) {
		idHyojiCtlTitle.innerHTML="<font color='white'>表示所属</font>";
		apstrHTML = "<input type='radio' name='rdoHyojiShozoku' value='0'>現所属 ";
		apstrHTML = apstrHTML + "<input type='radio' name='rdoHyojiShozoku' value='1' checked>入力実績";
		idHyojiCtlField.innerHTML=apstrHTML;
	} else {
		idHyojiCtlTitle.innerHTML="<font color='white'>出力単位</font>";
		apstrHTML = "<input type='checkbox' name='chkEnableBusho' value='1'>部署 ";
		apstrHTML = apstrHTML + "<input type='checkbox' name='chkEnableKanrikbn' value='1'>管理区分";
		idHyojiCtlField.innerHTML=apstrHTML;
	}
<% '2006/06/14 Ver 6.6.5 by T.Yoshimura----END %>
}
//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selYear", _
					"document.frmSearch.selMonth", _
					"document.frmSearch.selDay","idYoubi" %>
	return true;
}
function afGetYoubi_Start()
{
	<% csGetDayname "document.frmSearch.selYear_S", _
					"document.frmSearch.selMonth_S", _
					"document.frmSearch.selDay_S","idYoubi_S" %>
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
	case 2:
		//日付妥当性ﾁｪｯｸ
		if (asChkDate()==false){
			return;}
		xDate = frmSearch.selYear.value + '/' + frmSearch.selMonth.value + '/' + frmSearch.selDay.value;
		//未来日付ﾁｪｯｸ
		if (frmSearch.hidDate1.value<xDate){
			alert("未来データの入力できません");
			return;}
		//開始日<=終了日ﾁｪｯｸ
		<% csDatecompare "frmSearch.selYear_S","frmSearch.selMonth_S","frmSearch.selDay_S","frmSearch.selYear","frmSearch.selMonth","frmSearch.selDay" %>
		//開始日～終了日 1ヶ月ﾁｪｯｸ
	var xStartDate = new Date(frmSearch.selYear_S.value + '/' + frmSearch.selMonth_S.value + '/' + frmSearch.selDay_S.value);
	var xEndDate = new Date(frmSearch.selYear.value + '/' + frmSearch.selMonth.value + '/' + frmSearch.selDay.value);
		xStartDate.setMonth(xStartDate.getMonth()+1);
		xStartDate.setDate(xStartDate.getDate()-1);
		if ((xStartDate<xEndDate)==true){
			alert("設定可能な日付の範囲を超えています。");
			return false;
		}		
		break;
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
	
	//ins-sta Rev 5.3.25 by nishimura
	/*
	frmSearch.action="keisai.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
	*/
	return true;
	//ins-end Rev 5.3.25 by nishimura
}

//日付妥当性チェック
function asChkDate()
{
	//日付チェック
	<% csChkDate "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDay" %>
	if (frmSearch.selSearch.value==2){
		<% csChkDate "frmSearch.selYear_S","frmSearch.selMonth_S","frmSearch.selDay_S" %>
	}
	return true;
}

//ins-sta Rev 5.3.25 by nishimura FC対応
//店舗ｺｰﾄﾞｾｯﾄ
function asSetTempcd()
{
	if (frmSearch.selTenpo.selectedIndex==0){
		frmSearch.hidTenpo.value = 'NOSELECT';
	}
	else {
		frmSearch.hidTenpo.value = frmSearch.selTenpo.value;
	}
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
'*  関数名      : Sub asGetData() as Boolean
'*  版数        : 001
'*  機能概要    : マスタデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2001/08/07 Ver 001 版数を001とする  by 山村
'*              : 2006/05/29 Ver 6.6.5 検索条件追加 by T.Yoshimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'*              : 2010/03/01 Rev 10.3.1 帳票SVF化、SVR対応、閉店対応 by大庭
'************************************************************************
Dim xStr
Dim xTemp
Dim xTempData()
Dim apstrTempDay
Dim apstrMonth

	asGetData = false	'初期化

	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
	call cfGetSearchData(xStr,agintKbn,false)
	
	xStr = "SELECT 勤怠修正区分 FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCd
	call cfGetSearchData(xStr,agintKintaiSyusei,false)
	if agintKintaiSyusei = "" then agintKintaiSyusei = 0
	
	'基準日取得
	if cfGetKijunbi(aglngKigyoCd,agstrBaseDate,false)=SQL_NG then
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr020")
		call asDisplayMsg(99)
		exit function	
	end if
	
	
'	'店舗M検索
'	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd	
'	select case cfMkArraySearchData(xStr,agintTenpoCnt,agstrTenpoInf,false)
	Select Case cfGetTenpo(aglngKigyoCd, agstrBaseDate, 9, agintTenpoCnt, agstrTenpoInf, false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select


	xStr = "SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select

	apstrTempDay=cfSetDatetime
	
	call csGetTodayDate(apstrTempDay,xTempData(1,0),agstrToday)	'当日度取得
	call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(2,0),agstrMonth)	'月度取得
	call csGetGetudoDate(agstrMonth,xTempData(0,0),xTempData(2,0),apstrStartDay,apstrEndDay) '月度開始日取得
	
	call csGetGetudo(apstrTempDay,xTempData(3,0),xTempData(4,0),apstrMonth)	'PA月度取得
	
	if agstrMonth < apstrMonth then
		agstrMonth = apstrMonth
	end if
	
'2006/05/29 Ver 6.6.5 by T.Yoshimura----BEGIN
	'部署リスト
	xStr = "SELECT 企業CD, 部署CD, 部署名称 FROM M_部署 WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " ORDER BY 企業CD, 部署CD"
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(3)
		exit function
	end select
	agstrBusyoNm = xTempData
	
	'管理区分リスト
	xStr = "SELECT 企業CD, 管理区分CD, 管理区分名称 FROM M_管理区分 WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " ORDER BY 企業CD, 管理区分CD"
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_SUCCESS
		agstrKanriKbnNm = xTempData
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr020")
		call asDisplayMsg(99)
		exit function
	end select
	
'2006/05/29 Ver 6.6.5 by T.Yoshimura----END
	asGetData = true	'戻値ｾｯﾄ
				
end function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg 
'*  版数        : 001
'*  機能概要    : ﾒｯｾｰｼﾞ文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/08/07 Ver 001 版数を001とする  by 山村
'*              : 2006/05/29 Ver 6.6.5 検索条件追加 by T.Yoshimura
'************************************************************************
Dim xMsg

	select case apintMsgCd
	case 1
		xMsg = "店舗マスタが登録されていません"
	case 2
		xMsg = "勤怠基本マスタが登録されていません"
'2006/05/29 Ver 6.6.5 by T.Yoshimura----BEGIN
	case 3
		xMsg = "部署マスタが登録されていません"
'2006/05/29 Ver 6.6.5 by T.Yoshimura----END
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorMsg=<% = xMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
	
end sub
%>

