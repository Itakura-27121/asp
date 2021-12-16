<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : search.asp
'*  機能概要    : 検索条件を表示
'*  備考        :
'*  更新履歴    : 2001/08/07 Ver 001 版数を001とする  by 山村
'*              : 2005/03/29 Rev 5.3.29 FC対応 by nishimura
'*              : 2010/11/22 Rev 10.11.22 勤怠修正データ保持対応(従業員検索追加) by 土井
'*              : 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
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
	'FC対応-sta →→→→→→→→→→→→→→→→→→→
	'◆ 変数宣言 ◆
	Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
	Dim apstrSysDate			'システム日付
	Dim apstrDefYear			'システム日付-xTemp日(年)
	Dim apstrDefMonth			'システム日付-xTemp日(月)
	Dim apstrDefDay				'システム日付-xTemp日(日)

	Dim apstrKigyoData()		'企業検索結果データ
	Dim aglngKigyoCnt			'企業検索データ総数
	Dim apstrKigyoResult		'検索結果フラグ
	Dim apstrTenpoData()		'店舗検索結果データ
	Dim aglngTenpoCnt			'店舗検索データ総数
	Dim apstrTenpoResult		'検索結果フラグ
	Dim apstrKessanM			'決算月
	Dim apstrKessanD			'決算日
	Dim agintNendoFlg			'年度ﾌﾗｸﾞ
	Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
	'←←←←←←←←←←←←←←←←←←← FC対応-end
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
	
	call Main()
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'FC対応-sta →→→→→→→→→→→→→→→→→→→
	
	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'←←←←←←←←←←←←←←←←←←← FC対応-end
	
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	
	if not(asGetData()) then exit sub
	call asMakeMonth

	'FC対応-sta →→→→→→→→→→→→→→→→→→→	
	'if cint(agintKbn)=1 then
	'	call csOpenTenpoSubWin()
	'end if
	'←←←←←←←←←←←←←←←←←←← FC対応-end

	'Rev 10.11.22 add
	call csOpenSyainSubWinFCg()
	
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
'************************************************************************
Dim apintIdx

	'FC対応-sta →→→→→→→→→→→→→→→→→→→
	cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue
	'←←←←←←←←←←←←←←←←←←← FC対応-end

%>
<% 'FC対応-sta →→→→→→→→→→→→→→→→→→→ %>
<body onload="afInnerHTML(0);
      csChgSecondListValue(frmSearch.selTenpo,0,null,false,false,valTenpo,txtTenpo,cntTenpo);asSetTempcd();"
       onunload="asWindowChk();">
<!--
<body onload="afInnerHTML(0);" onunload="asWindowChk();">
-->
<% '←←←←←←←←←←←←←←←←←←← FC対応-end %>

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
 
 <% 'FC対応-sta → %>
		<td nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>年月日</font>
			<input type="hidden" name="hidDate" value="<%=apstrDefDay%>">
			<!--
			<input type="hidden" name="hidMonth" value="<%=apstrDefMonth%>">
			<input type="hidden" name="hidShimeDayPA" value="<%=apstrDefDay%>">
			<input type="hidden" name="hidShimeMonth" value="<%=apstrDefMonth%>">
			<input type="hidden" name="hidShimeDay" value="<%=apstrDefDay%>">
			-->
			<input type="hidden" name="hidTenpoKbn" value="1">
			<input type="hidden" name="hidKintaiKbn" value="<%=agintKintaiSyusei%>"></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> id="idDate"></td></tr>

		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">企業名(R)</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
			 onchange="csChgSecondListValue(frmSearch.selTenpo,this.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);asSetTempcd();asWindowChk();">
<%
		call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
%>	
				</select></td></tr>
<%	'if cint(agintKbn)=1 then %>
<% ' ← FC対応-end %>

	<tr height="22"> 
		<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>店舗</font></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> colspan = "2">
			<select name="selTenpo" style="WIDTH:100%" size="1" onchange = "asSetTempcd();">
<%		call csMakeList(agstrTenpoInf,0,1,null,true,agintTenpoCnt)
%>			</select></td>

<% 'FC対応-sta → %>
		<input type="hidden" name = "hidTenpo" value = "NOSELECT">
<!--		
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> width="80px">
			<input type="button" name="btnTenpo" onclick="csOpenTenpoSubWin('frmSearch.selTenpo',<%=aglngKigyoCd%>)" style="WIDTH:100%" value="店舗検索"></td></tr>
-->
<%	'end if %>  
<% ' ← FC対応-end %>
  

<% 'Rev 10.11.22 FCｼﾞｰ従業員検索追加 sta %>
	<tr height="22"> 
		<td width="100px" nowrap bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>従業員</font></td> 
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> >
<%	if cint(agintKbn)<>1 then
%>			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	end if	
%>			<input type=text name="txtSyainCd" style="width:80px;height:20px" maxlength=8 onblur="asToHankaku();" onfocus="this.focus();"><font id="idSyainNm"></font></td>
		<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> width="80px">
			<input type="button" name="btnSyain"  style="WIDTH:100%" value="従業員検索"
			onclick="afSearchSyain();">
			</td>
<% 'Rev 10.11.22 end %>
			
		</tr></form>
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
'*　　　　　  : 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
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
		
		<% 'ins-sta by nishimura FC対応 %>
		//frmSearch.btnSyain.disabled=true;
		<% 'ins-end %>
		
		idDate.innerHTML=apstrHTML;
		frmSearch.rdoKintai[2].checked=true;
		frmSearch.rdoKintai[0].disabled=true;
		frmSearch.rdoKintai[1].disabled=true;
		frmSearch.rdoKintai[2].disabled=true;
		return;} 
	frmSearch.txtSyainCd.disabled=false;
	
	<% 'ins-sta by nishimura FC対応 %>
	//frmSearch.btnSyain.disabled=false;
	<% 'ins-end %>
	
	apstrHTML = "<select name='selYear' size='1' " + apOnclick + ">";
<%	for apintIdx = cint(Datepart("yyyy",apstrDefDay)) - 2 to cint(Datepart("yyyy",apstrDefDay)) + 1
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
		frmSearch.selYear.value=<% = Datepart("yyyy",apstrDefDay)%>;
		frmSearch.selMonth.selectedIndex=<% = Datepart("m",apstrDefDay)%>-1;
		frmSearch.selDay.selectedIndex=<% = Datepart("d",apstrDefDay)%>-1;
		frmSearch.rdoKintai[0].checked=true;
		frmSearch.rdoKintai[0].disabled=false;
		frmSearch.rdoKintai[1].disabled=false;
		frmSearch.rdoKintai[2].disabled=false;
		afGetYoubi();}
	else{
//		frmSearch.selYear.value=<% = Datepart("yyyy",agstrMonth)%>;
//		frmSearch.selMonth.selectedIndex=<% = Datepart("m",agstrMonth)%>-1;
		frmSearch.selYear.value=<% = cint(left(apstrDefMonth,4)) %>;
		frmSearch.selMonth.selectedIndex=<% = cint(right(apstrDefMonth,2)) %>-1;
		frmSearch.rdoKintai[2].checked=true;
		frmSearch.rdoKintai[0].disabled=true;
		frmSearch.rdoKintai[1].disabled=true;
		frmSearch.rdoKintai[2].disabled=true;}
}

//Rev 10.11.12 社員検索
function afSearchSyain()
{
var xDate;
	if (Number(frmSearch.selSearch.value)==0){
		xDate = frmSearch.selYear.value + '/' + frmSearch.selMonth.value + '/' + frmSearch.selDay.value;
		csOpenSyainSubWinFCg('idSyainNm','frmSearch.txtSyainCd',frmSearch.selKigyoList.value,frmSearch.selTenpo.value.substr(9,4),xDate,<%=agintKbn%>)}
	else{
		xDate = frmSearch.selYear.value + '/' + frmSearch.selMonth.value;
		csOpenSyainSubWinFCg('idSyainNm','frmSearch.txtSyainCd',frmSearch.selKigyoList.value,frmSearch.selTenpo.value.substr(9,4),xDate,<%=agintKbn%>)}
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

	//ins-sta Ver 5.3.9 by nishimura 店舗未選択時に警告を出す
	if (frmSearch.selTenpo.value=="NOSELECT"){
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
	parent.fraCommand.imgAllUpdate.src="../gbf050/images/kyousei_disable.gif";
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

//FC対応-sta →→→→→→→→→→→→→→→→→→→
//店舗ｺｰﾄﾞｾｯﾄ
function asSetTempcd()
{
	frmSearch.hidTenpo.value = frmSearch.selTenpo.value.substr(8,4);
}
//←←←←←←←←←←←←←←←←←←←FC対応-end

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
	call cfGetSearchData(apstrSQL,agintKbn,true)
	
	apstrSQL = "SELECT 勤怠修正区分 FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCD
	call cfGetSearchData(apstrSQL,agintKintaiSyusei,true)
	
'FC対応-sta →→→→→→→→→→→→→→→→→→→
'    '店舗M検索
'    apstrSQL = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd
'    Select Case cfMkArraySearchData(apstrSQL, agintTenpoCnt, agstrTenpoInf, True)
'    Case SQL_NG
'    'エラー
'        Call asDisplayMsg(99)
'        Exit Function
'    Case SQL_DATA_NONE
'    '検索データ無し
'        Call asDisplayMsg(1)
'        Exit Function
'    End Select
'
'
'    apstrSQL = "SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
'    Select Case cfMkArraySearchData(apstrSQL, apintTemp, apstrTemp, True)
'    Case SQL_NG
'    'エラー
'        Call asDisplayMsg(99)
'        Exit Function
'    Case SQL_DATA_NONE
'    '検索データ無し
'        Call asDisplayMsg(2)
'        Exit Function
'    End Select
'    apstrGetudoFlg = apstrTemp(2, 0)
'    apstrShime = apstrTemp(0, 0)
'    apstrGetudoFlgPA = apstrTemp(4, 0)
'    apstrShimePA = apstrTemp(3, 0)
'    apstrTempDay = cfSetDatetime
'
'    Call csGetTodayDate(apstrTempDay, apstrTemp(1, 0), agstrToday) '当日度取得
'    Call csGetGetudo(apstrTempDay, apstrShime, apstrGetudoFlg, agstrMonth) '月度取得
'
'    apstrSQL = "SELECT 締年月度,締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd
'    Select Case cfMkArraySearchData(apstrSQL, apintTemp, apstrTemp, True)
'    Case SQL_NG
'    'エラー
'        Call asDisplayMsg(99)
'        Exit Function
'    Case SQL_SUCCESS
'        agstrShimeM = apstrTemp(0, 0)
'        agstrShimeMPA = apstrTemp(1, 0)
'    End Select
'
'    'ins-sta Rev 5.3.9 by nishimura
'    If agstrShimeM = "" Or IsNull(agstrShimeM) = True Then
'    'if agstrShimeM="" then
'    'ins-end Rev 5.3.9
'        agstrShimeM = "1900/01"
'    End If
'    'ins-sta Rev 5.3.9 by nishimura
'    If agstrShimeMPA = "" Or IsNull(agstrShimeMPA) = True Then
'    'if agstrShimeMPA="" then
'    'ins-end Rev 5.3.9
'        agstrShimeMPA = "1900/01"
'    End If
'
'    Call csGetGetudoDate(agstrShimeM, apstrShime, apstrGetudoFlg, agstrGetudoSDay, agstrGetudoEDay)
'    Call csGetGetudoDate(agstrShimeMPA, apstrShimePA, apstrGetudoFlgPA, agstrGetudoSDayPA, agstrGetudoEDayPA)
'←←←←←←←←←←←←←←←←←←← FC対応-end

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

<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2005/03/29 Ver 001 版数を001とする by nishimura
'*        　	: 2010/11/22 Ver 002 版数を002とする(月度開始日取得追加) by 土井
'************************************************************************
Dim xSql 
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT M_企業.企業CD AS 企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正" 
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " GROUP BY "
	xSql = xSql & " M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
	xSql = xSql & " ORDER BY 企業CD" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)		
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
		'if aglngKigyoCnt<2 then
		'	call asDisplayMsg(10)
		'	exit function
		'end if	
	end select

	'決算日を求める
	apstrKessanM = cfZeroFmt(apstrKigyoData(2,0),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrKigyoData(3,0),2)	'決算日
	agintNendoFlg = cint(apstrKigyoData(4,0))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrKigyoData(5,0))		'月度ﾌﾗｸﾞ

	'if apstrKigyoData(6,1)="" or isNull(apstrKigyoData(6,1)) then
	'	apstrKigyoData(6,1) = 0
	'end if
	'apstrDefDay = Format(DateAdd("d",-1*cint(apstrKigyoData(6,1)),apstrSysDate),"yyyy/mm/dd")
	
	apstrDefDay = Format(apstrSysDate,"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)
	'Rev 10.11.22 add
	'月度開始日取得
	call csGetGetudoDate(apstrDefMonth,apstrKigyoData(3,0),apstrKigyoData(4,0),agstrGetudoSDay,agstrGetudoEDay) 
	
	afGetKigyoM = true	'戻値セット
	
end function
%>

<%
function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴	: 2004/05/18 Ver 001 版数を001とする  by 山村
'*              : 2010/11/22 Rev 10.11.22 閉店対応 by 土井
'************************************************************************
Dim xSql	
	
	afGetTenpoM = false		'戻り値初期化
	
	'SQL文作成
'	xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " ORDER BY 1,2"
	
	xSql = "SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),M_店舗.店舗名称 FROM M_店舗"
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & agstrGetudoSDay & "'"
	xSql = xSql & " ORDER BY 1,2"	

	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetTenpoM = true		'戻り値セット
	
end function
%>

