<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  機能概要        : 検索画面を表示
'*  備考            : GBR020をコピー(FCザー対応)
'*  更新履歴        : 2006/06/02 Ver 6.6.5 版数を001とする by T.Yoshimura
'*					: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'*                  : 2010/03/01 Rev 10.3.1 閉店対応 by大庭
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
	
	Dim apstrSysDate			'システム日付
	Dim apstrDefYear			'システム日付-xTemp日(年)
	Dim apstrDefMonth			'システム日付-xTemp日(月)
	Dim apstrDefDay				'システム日付-xTemp日(日)
	
	Dim apstrDefMonthMax		'システム日付月度（最大）
	
	Dim apstrFcZeeKigyoData		'FCジー企業検索結果データ
	Dim apstrFcZeeKigyoCnt   	'FCジー企業検索データ総数
	Dim apstrTenpoData()		'店舗検索結果データ
	Dim aglngTenpoCnt			'店舗検索データ総数
	Dim apstrTenpoResult		'検索結果フラグ
	Dim agstrBusyoData()		'部署検索結果データ
	Dim aglngBusyoCnt			'部署検索データ総数
	Dim apstrBusyoResult		'検索結果フラグ
	Dim agstrKanriKbnData()		'管理区分検索結果データ
	Dim aglngKanriKbnCnt		'管理区分検索データ総数
	Dim apstrKanriKbnResult		'検索結果フラグ
	Dim agstrSimebi()			'締日検索結果データ
	Dim agintSimebiCnt			'締日検索データ総数
	Dim agstrSimebiResult		'検索結果フラグ
	
	Dim aglngKigyoCd	'企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agintTenpoCnt   '店舗数
	Dim agstrTenpoInf()	'店舗M
	Dim agintKbn        '店舗区分
	Dim agstrToday		'本日度
	Dim apstrStartDay	'月度開始日
	Dim apstrEndDay		'月度終了日
	Dim agstrAllKigyoCd				'全抽出企業データ
	Dim agstrAllKigyoTenpoCd        '全抽出店舗データ

	Dim agstrMasterResult	'検索結果フラグ
	Dim agintKintaiSyusei
	
	call Main()
	
    'データベース接続解除
	call cfCloseDatabase
	
sub Main()

	Dim xIdx 
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	
	if Not(asGetData()) then
		exit sub
	end if
	
	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		exit sub
	end if
	
'	'M_店舗を検索し、データを配列に格納
'	if Not(afGetTenpoM) then
'		call cfCloseDatabase
'		exit sub
'	end if

	'----------------------------------------------------------------
	'閉店店舗基準日取得
	select case cfGetKijunbi(aglngKigyoCd,apstrStartDay,false)
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
	
	'FC企業ﾏｽﾀの取得
	select case cfGetKigyoE(aglngKigyoCd,apstrStartDay,"",apstrFcZeeKigyoCnt,apstrFcZeeKigyoData,false)
	case SQL_SUCCESS
		'全抽出企業CD格納
		agstrAllKigyoCd = ""
		For xIdx = 0 To apstrFcZeeKigyoCnt-1
			If CStr(apstrFcZeeKigyoData(0,xIdx)) <> "0" Then
				If agstrAllKigyoCd <> "" Then
					agstrAllKigyoCd = agstrAllKigyoCd & ","
				End If
				agstrAllKigyoCd = agstrAllKigyoCd & CStr(apstrFcZeeKigyoData(0,xIdx))
			End If
		Next
	case SQL_DATA_NONE
		call asDisplayMsg(20)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select

	'店舗マスタの情報取得
	select case cfGetTenpoE(aglngKigyoCd,apstrStartDay,"",aglngTenpoCnt,apstrTenpoData,false)
	case SQL_SUCCESS
		'全抽出企業CD+店舗CD格納
		agstrAllKigyoTenpoCd = ""
		For xIdx = 0 To aglngTenpoCnt-1
			If CStr(apstrTenpoData(0,xIdx)) <> "0" Then
				If agstrAllKigyoTenpoCd <> "" Then
					agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & ","
				End If
				agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & Right("0000000" & CStr(apstrTenpoData(0,xIdx)),8) & Right("000" & CStr(apstrTenpoData(1,xIdx)),4)
			End If
		Next
		'親子ドロップダウンリスト用配列作成
		cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"								'店舗リストカウント JAVA格納配列名
		call csMoveArray(apstrFcZeeKigyoData,cgintFirst)				'配列セット(企業)
		call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
		call csMakeSecondArray(0,apstrFcZeeKigyoCnt,2,3,1,2)	        'Java配列セット
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
	'----------------------------------------------------------------
		
	'M_部署を検索し、データを配列に格納
	if Not(afGetBusyoM) then
		exit sub
	end if
	
	'M_管理区分を検索し、データを配列に格納
	if Not(afGetKanriKbnM) then
		exit sub
	end if
	
	'M_勤怠基本を検索し、データがあれば情報上書き
	if Not(afGetSimebi) then
		exit sub
	end if
	
	call asMakeMonth
	call csOpenSyainSubWinFC()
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
'*  更新履歴    : 2006/06/02 Ver 6.6.5 版数を001とする by T.Yoshimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'*              : 2010/11/24 Rev 10.11.24 修正データ表示対応 by M.Iiduka
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim apintIdx
Dim agintFcZeeKigyoCnt
	agintFcZeeKigyoCnt = UBound(apstrFcZeeKigyoData, 2) - LBound(apstrFcZeeKigyoData, 2) + 1
	cgstrSecondValueNm	= "valTenpo"						'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"							'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"						'企業毎店舗リストカウント JAVA格納配列名
	call csMoveArray(apstrFcZeeKigyoData,cgintFirst)		'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)			'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,agintFcZeeKigyoCnt,2,3,1,2)	'Java配列セット
	
	cgstrSecondValueNm	= "valBusyo"						'部署リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBusyo"							'部署リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBusyo"						'企業毎部署リストカウント JAVA格納配列名
	call csMoveArray(agstrBusyoData,cgintSecond)			'配列セット(部署)
	call csMakeSecondArray(apstrBusyoResult,agintFcZeeKigyoCnt,2,0,1,2)		'Java配列セット
	
	cgstrSecondValueNm	= "valKanriKbn"						'管理区分リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtKanriKbn"						'管理区分リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntKanriKbn"						'企業毎管理区分リストカウント JAVA格納配列名
	call csMoveArray(agstrKanriKbnData,cgintSecond)			'配列セット(管理区分)
	call csMakeSecondArray(apstrKanriKbnResult,agintFcZeeKigyoCnt,2,0,1,2)	'Java配列セット
	
	call csChgSecondListValue
	
	call csOpenTenpoSubWin_select
%>
<body onload="asjGetCookie()
    ;csChgSecondListValue(frmSearch.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo)
    ;csChgSecondListValue(frmSearch.selBusyoList,0,'NOSELECT',false,true,valBusyo,txtBusyo,cntBusyo)
    ;frmSearch.selBusyoList.selectedIndex=0
    ;csChgSecondListValue(frmSearch.selKanriKbnList,0,'NOSELECT',false,true,valKanriKbn,txtKanriKbn,cntKanriKbn)
    ;frmSearch.selKanriKbnList.selectedIndex=0"
        onunload="asWindowChk();">
    <form name="frmSearch" method="post" action="../gbr020/keisai.asp" target="main" onsubmit="return false;">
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
			<input type="hidden" name="hidDate1" value="<% =apstrDefDay %>">
			<input type="hidden" name="hidMonth" value="<% =apstrDefMonthMax %>"></td> 
		<td colspan="2" nowrap bgcolor="<% = WORK_TABLE_FIELD %>" id="idDate"></td></tr>
	<table width="530px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>"
		bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
	<input type="hidden" name="selKigyoList" value="0">
	<tr height="22">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>" width="80px">
		<font color="white">企業名(E)</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="4">
			<select size="1" id="FcZeeKigyoCdList" name="selFcZeeKigyoList" style="WIDTH:100%" align="left"
             onchange="csChgSecondListValue(frmSearch.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo)
    ;asSetTempcd()
    ;csChgSecondListValue(frmSearch.selBusyoList,this.selectedIndex,null,false,true,valBusyo,txtBusyo,cntBusyo)
    ;frmSearch.selBusyoList.selectedIndex=0
    ;csChgSecondListValue(frmSearch.selKanriKbnList,this.selectedIndex,null,false,true,valKanriKbn,txtKanriKbn,cntKanriKbn)
    ;frmSearch.selKanriKbnList.selectedIndex=0">
<%
		apstrFcZeeKigyoData(0,0) = 0
		apstrFcZeeKigyoData(0,1) = CLng(aglngKigyoCd)
	call csMakeList(apstrFcZeeKigyoData,0,1,NULL,false,agintFcZeeKigyoCnt)
%>
			</select>
		</td></tr>
<%
	Dim xIdx
	Dim agstrKigyoAll
	For xIdx = 1 to UBound(apstrFcZeeKigyoData, 2)
		if xIdx = 1 then
			agstrKigyoAll = apstrFcZeeKigyoData(0,1)
		else
			agstrKigyoAll = agstrKigyoAll & "," & apstrFcZeeKigyoData(0,xIdx)
		end if
	Next
%>
	<input type="hidden" name="selKigyoAll" value="<%=agstrKigyoAll%>">
	<input type="hidden" name="hidToday" value="<%=agstrToday%>">
<%
	if cint(agintKbn)=1 then
%>
	<tr height="22px">
		<td width="80px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">店舗</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
			<select name="selTenpo" style="WIDTH:100%" size="1" onchange="asSetTempcd();">
			</select>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="HEIGHT:20x; WIDTH:80px" 
			 onclick="if(frmSearch.selFcZeeKigyoList.value=='0'){frmSearch.selKigyoList.value='';}else{frmSearch.selKigyoList.value=frmSearch.selFcZeeKigyoList.value;};csOpenTenpoSubWin_select('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=apstrStartDay%>','',2,frmSearch.selKigyoList.value,'',12);" 
			 id=button1 name=button1>
		</td>
	</tr>
<%	else	%>
	<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	end if	%>
	<input type="hidden" name="hidTenpo" 
	<% if cint(agintKbn) = 1 then %> 
		value = "NOSELECT">
	<% else %>
		value = "<%=aglngTenpoCd%>">
	<% end if %>
	
	<tr>
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>" width="80px">
		<font color="white">部署名</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="140px">
			<select name="selBusyoList" style="WIDTH:200px" multiple size="3">
			</select>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>" width="60px">
		<font color="white">管理区分</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<select name="selKanriKbnList" style="WIDTH: 100%" multiple size="3">
			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>">
		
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
		<td bgcolor="<% = WORK_TABLE_FIELD %>" id="idHyojiCtlField" colspan="2"></td>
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
		<input type="text" name="txtSyainCd" style="width:80px;height:20px" maxlength="8" onblur="asToHankaku();" onfocus="this.focus();"><font id="idSyainNm"></font></td>
		<td bgcolor="<% = WORK_TABLE_FIELD %>" width="100px" style="border-left-style:none;border-right-style:none">　</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="80px" align="right">
			<input type="button" name="btnTenpo" align="center"
			onclick="csOpenSyainSubWinFC('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selFcZeeKigyoList.value,2,frmSearch.selTenpo.value,'','<%=left(cfSetDatetime,10)%>','<%=apstrStartDay%>','')" 
			style="WIDTH:100%" value="従業員検索"></td>
	</tr>
	</table></form>

</body>
<%
end sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名      : Sub asMakeMonth() 
'*  版数        : 001
'*  機能概要    : 日付HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/06/02 Ver 6.6.5 版数を001とする by T.Yoshimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
var apstrHTML;
var spstrHTML_S;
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
	//システム日付(日別・範囲指定終了日)
	apstrHTML = "<select name='selYear' size='1' " + apOnclick + ">";
<%	for apintIdx = cint(apstrDefYear) - URIAGE_YEARRANGE to cint(apstrDefYear) + 1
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
<%	for apintIdx = cint(apstrDefYear) - URIAGE_YEARRANGE to cint(apstrDefYear) + 1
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
		frmSearch.selYear.value=<% =left(apstrDefDay,4) %>;
		frmSearch.selMonth.selectedIndex=<% =mid(apstrDefDay,6,2) %>-1;
		frmSearch.selDay.selectedIndex=<% =right(apstrDefDay,2) %>-1;
		afGetYoubi();
	}else{
		frmSearch.selYear.value=<% =left(apstrDefMonth,4) %>;
		frmSearch.selMonth.selectedIndex=<% =right(apstrDefMonth,2) %>-1;
	}
	//月度開始日(範囲指定開始日)
	if (apFlg==2){
		frmSearch.selYear_S.value=<% = Datepart("yyyy",apstrStartDay)%>;
		frmSearch.selMonth_S.selectedIndex=<% = Datepart("m",apstrStartDay)%>-1;
		frmSearch.selDay_S.selectedIndex=<% = Datepart("d",apstrStartDay)%>-1;
		afGetYoubi_Start();
	}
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
		//if (frmSearch.hidMonth.value<xDate){
		//	alert("未来データの入力できません");
		//	return;}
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
	
	return true;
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

//-->
</script>
<%
end sub


function asGetData()
'************************************************************************
'*  関数名      : Sub asGetData() as Boolean
'*  版数        : 001
'*  機能概要    : マスタデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : 2006/06/02 Ver 6.6.5 版数を001とする by T.Yoshimura
'************************************************************************
Dim xStr
Dim xTemp
Dim xTempData()
Dim apstrTempDay
Dim apstrMonth

	asGetData = false	'初期化

	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
	agstrMasterResult = cfGetSearchData(xStr,agintKbn,false)
	select case agstrMasterResult
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr022")
		call asDisplayMsg(99)
		exit function
	end select	
	
	xStr = "SELECT 勤怠修正区分 FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCd
	agstrMasterResult = cfGetSearchData(xStr,agintKintaiSyusei,false)
	select case agstrMasterResult
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr022")
		call asDisplayMsg(99)
		exit function
	end select	
	
	if agintKintaiSyusei = "" then agintKintaiSyusei = 0
	
	asGetData = true	'戻値ｾｯﾄ
	
end function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg 
'*  版数        : 001
'*  機能概要    : ﾒｯｾｰｼﾞ文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/06/02 Ver 6.6.5 版数を001とする by T.Yoshimura
'************************************************************************
Dim xMsg

	select case apintMsgCd
	case 1
		xMsg = "店舗マスタが登録されていません"
	case 2
		xMsg = "勤怠基本マスタが登録されていません"
	case 3
		xMsg = "部署マスタが登録されていません"
	case 10
		xMsg = "店舗マスタに必要なデータが存在しませんでした"
	case 20
		xMsg = "企業マスタに必要なデータが存在しませんでした"
	case 30
		xMsg = "部署マスタに必要なデータが存在しませんでした"
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gbr020/error.asp?errorMsg=<% = xMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
	
end sub


function afGetKigyoM()
'************************************************************************
'*  関数名      : afGetKigyoM() 
'*  版数        : 001
'*  機能概要    : FCジー企業の企業データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2006/06/02 Ver 6.6.5 版数を001とする by T.Yoshimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'************************************************************************
Dim xStr
Dim xTemp
Dim xTempData()
Dim xTempData2()
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xStr = "SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
	xStr = xStr & " LEFT JOIN M_企業修正"
	xStr = xStr & " ON M_企業.企業CD=M_企業修正.企業CD"
	xStr = xStr & " WHERE M_企業.企業CD=" & aglngKigyoCd
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT M_企業.企業CD AS 企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD"
	xStr = xStr & " LEFT JOIN M_企業修正"
	xStr = xStr & " ON M_企業.企業CD=M_企業修正.企業CD"
	xStr = xStr & " ORDER BY 1"
	'検索データの取得
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_SUCCESS
		call asSortByValueHairetu(xTempData,xTempData2,CLng(aglngKigyoCd),0,0)
		Dim insertHairetu(1)
		insertHairetu(0) = -1
		insertHairetu(1) = "選択なし"
		call asInsertHairetu(xTempData2,apstrFcZeeKigyoData,insertHairetu)
		apstrFcZeeKigyoData(0,1) = 0
		apstrFcZeeKigyoData(1,1) = "（自社）"
	case SQL_DATA_NONE
		'データ無し処理
		call asDisplayMsg(10)
		exit function
	case SQL_NG
		'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr022")
		call asDisplayMsg(99)
		exit function
	end select
	
	'決算日を求める
	Dim apstrKessanM	'決算月
	Dim apstrKessanD	'決算日
	Dim agintNendoFlg	'年度ﾌﾗｸﾞ
	Dim agintGetudoFlg	'月度ﾌﾗｸﾞ
	apstrKessanM = cfZeroFmt(apstrFcZeeKigyoData(2,1),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrFcZeeKigyoData(3,1),2)	'決算日
	agintNendoFlg = cint(apstrFcZeeKigyoData(4,1))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrFcZeeKigyoData(5,1))		'月度ﾌﾗｸﾞ
	apstrDefDay = Format(apstrSysDate,"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)
	'月度開始日取得
	call csGetGetudoDate(apstrDefMonth,apstrKessanD,agintGetudoFlg,apstrStartDay,apstrEndDay) '月度開始日取得
	
	
	afGetKigyoM = true	'戻値セット
	
end function


function afGetTenpoM()
'************************************************************************
'*  関数名      : afGetTenpoM() 
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2006/06/02 Ver 6.6.5 版数を001とする by T.Yoshimura
'*              : 2010/03/01 Rev 10.3.1 閉店対応 by大庭
'************************************************************************
Dim xStr
Dim xTempData()
	
	afGetTenpoM = false		'戻り値初期化
	
	'SQL文作成
'	xStr = "SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗"
'	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
'	xStr = xStr & " OR FCｻﾞｰ企業CD=" & aglngKigyoCd
'	xStr = xStr & " ORDER BY 企業CD,店舗CD"
	
	xStr = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE (M_店舗.企業CD = " & aglngKigyoCd & " OR FCｻﾞｰ企業CD=" & aglngKigyoCd & ")"
	xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & apstrStartDay & "'"
	xStr = xStr & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"	
	
	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xStr,aglngTenpoCnt,xTempData,false)
	select case apstrTenpoResult
	case SQL_SUCCESS
		call asSortByValueHairetu(xTempData,apstrTenpoData,CLng(aglngKigyoCd),0,0)
		Dim apintIdx2
		For apintIdx2 = 0 to UBound(apstrTenpoData,2)
			if CStr(apstrTenpoData(0,apintIdx2)) = CStr(aglngKigyoCd) then
				apstrTenpoData(0,apintIdx2) = 0
			end if
		Next
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(10)
		exit function
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr022")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetTenpoM = true		'戻り値セット
	
end function


function afGetBusyoM()
'************************************************************************
'*  関数名      : afGetBusyoM() 
'*  版数        : 001
'*  機能概要    : 検索条件の部署データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2006/06/02 Ver 6.6.5 版数を001とする by T.Yoshimura
'************************************************************************
Dim xStr
Dim xTempData()
	
	afGetBusyoM = false		'戻り値初期化
	
	'SQL文作成
	xStr = ""
	xStr = xStr & " SELECT 0, 部署CD, 部署名称 FROM M_部署 WHERE 企業CD =" & aglngKigyoCd
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT M_部署.企業CD, 部署CD, 部署名称 FROM M_部署"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_部署.企業CD=FC_店舗.企業CD"
	xStr = xStr & " ORDER BY 1,2"
	'検索データの取得
	apstrBusyoResult = cfMkArraySearchData(xStr,aglngBusyoCnt,xTempData,false)
	select case apstrBusyoResult
	case SQL_SUCCESS
		call asSortByValueHairetu(xTempData,agstrBusyoData,CLng(aglngKigyoCd),0,0)
		Dim apintIdx2
		For apintIdx2 = 0 to UBound(agstrBusyoData,2)
			if CStr(agstrBusyoData(0,apintIdx2)) = CStr(aglngKigyoCd) then
				agstrBusyoData(0,apintIdx2) = 0
			end if
		Next
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(30)
		exit function
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetBusyoM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr022")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetBusyoM = true		'戻り値セット
	
end function


function afGetKanriKbnM()
'************************************************************************
'*  関数名      : afGetKanriKbnM() 
'*  版数        : 001
'*  機能概要    : 検索条件の管理区分データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2006/06/02 Ver 6.6.5 版数を001とする by T.Yoshimura
'************************************************************************
Dim xStr
Dim xTempData()
	
	afGetKanriKbnM = false		'戻り値初期化
	
	'SQL文作成
	xStr = "SELECT 0 , 管理区分CD, 管理区分名称 FROM M_管理区分 WHERE 企業CD =" & aglngKigyoCd
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT M_管理区分.企業CD, 管理区分CD, 管理区分名称 FROM M_管理区分"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_管理区分.企業CD=FC_店舗.企業CD"
	xStr = xStr & " ORDER BY 1,2"
	'検索データの取得
	apstrKanriKbnResult = cfMkArraySearchData(xStr,aglngKanriKbnCnt,xTempData,false)
	select case apstrKanriKbnResult
	case SQL_SUCCESS
		call asSortByValueHairetu(xTempData,agstrKanriKbnData,CLng(aglngKigyoCd),0,0)
		Dim apintIdx2
		For apintIdx2 = 0 to UBound(agstrKanriKbnData,2)
			if CStr(agstrKanriKbnData(0,apintIdx2)) = CStr(aglngKigyoCd) then
				agstrKanriKbnData(0,apintIdx2) = 0
			end if
		Next
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetKanriKbnM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr022")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetKanriKbnM = true		'戻り値セット
	
end function

function afGetSimebi()
'************************************************************************
'*  関数名      : afGetSimebi()
'*  版数        : 001
'*  機能概要    : 検索条件の締日取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2007/08/21 Rev 7.8.21 版数を001とする by 田村
'************************************************************************
Dim xStr
Dim apstrTempDay

	afGetSimebi = false
	'SQL文作成
	xStr = "SELECT 締日,月度ﾌﾗｸﾞ,日付切替時刻 FROM ("
	xStr = xStr & " SELECT 締日,月度ﾌﾗｸﾞ,日付切替時刻 FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " UNION SELECT 締日PA,月度ﾌﾗｸﾞPA,日付切替時刻 FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & ") 勤怠基本 ORDER BY 月度ﾌﾗｸﾞ DESC , CASE WHEN 月度ﾌﾗｸﾞ=0 THEN 締日 ELSE CASE WHEN 締日=99 THEN 0 ELSE 締日 END END DESC"
	'検索データの取得
	agstrSimebiResult = cfMkArraySearchData(xStr,agintSimebiCnt,agstrSimebi,false)
	select case agstrSimebiResult
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetSimebi(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr021")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		afGetSimebi = true
		exit function
	end select
	
	'初期表示月度を上書き
	call csGetGetudo(apstrDefDay,agstrSimebi(0,0),agstrSimebi(1,0),apstrDefMonth)
	'月度開始日を上書き
	call csGetGetudoDate(apstrDefMonth,agstrSimebi(0,0),agstrSimebi(1,0),apstrStartDay,apstrEndDay) 
	'当日度取得
	apstrTempDay=cfSetDatetime
	call csGetTodayDate(apstrTempDay,agstrSimebi(2,0),agstrToday)	
	
	'月度未来チェック用、最大月度
	xStr = "SELECT 締日,月度ﾌﾗｸﾞ FROM ("
	xStr = xStr & " SELECT 締日,月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD "
	xStr = xStr & " IN (SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " UNION SELECT M_企業.企業CD FROM M_企業"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD"
	xStr = xStr & " GROUP BY M_企業.企業CD)"
	xStr = xStr & " UNION SELECT 締日PA AS 締日,月度ﾌﾗｸﾞPA AS 月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD "
	xStr = xStr & " IN (SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " UNION SELECT M_企業.企業CD FROM M_企業"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD"
	xStr = xStr & " GROUP BY M_企業.企業CD)"
	xStr = xStr & ") 勤怠基本 ORDER BY 月度ﾌﾗｸﾞ DESC , CASE WHEN 月度ﾌﾗｸﾞ=0 THEN 締日 ELSE CASE WHEN 締日=99 THEN 0 ELSE 締日 END END DESC"

	agstrSimebiResult = cfMkArraySearchData(xStr,agintSimebiCnt,agstrSimebi,false)
	select case agstrSimebiResult
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetSimebi(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr021")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		afGetSimebi = true
		exit function
	end select
	'システム日付月度（最大）
	call csGetGetudo(apstrDefDay,agstrSimebi(0,0),agstrSimebi(1,0),apstrDefMonthMax)	

	afGetSimebi = true
	
end function

Sub asInsertHairetu(inHairetu(),ByRef outHairetu(),insertHairetu())
'************************************************************************
'*  関数名      : Sub asInsertHairetu() 
'*  版数        : 001
'*  機能概要    : 先頭に指定配列を挿入する
'*  引数        : inHairetu : 挿入前配列
'*              : outHairetu: 挿入後配列(OUT)
'*              : insertHairetu: 先頭に挿入する配列の値
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/06/08 Ver 6.6.5 版数を001とする by T.Yoshimura
'************************************************************************
Dim	apintIdx1		'繰返し処理用添え字
Dim	apintIdx2		'繰返し処理用添え字
Dim	apintFirst		'1次元繰返し処理用添え字
Dim	apintSecond		'2次元繰返し処理用添え字
Dim apintIdxChk

on error resume next

	apintFirst = UBound(inHairetu,1)
	apintSecond = UBound(inHairetu,2)
	if isNull(insertHairetu) then
		Redim outHairetu(apintFirst,apintSecond)
		apintIdxChk = 0
		' コピーのみで返却
		For apintIdx2 = 0 to apintSecond
			For apintIdx1 = 0 to apintFirst
				outHairetu(apintIdx1,apintIdx2) = inHairetu(apintIdx1,apintIdx2)
			Next
		Next
	else
		' 挿入列を先頭に
		Redim outHairetu(apintFirst,apintSecond + 1)
		For apintIdx1 = 0 to apintFirst
			if apintIdx1 <= UBound(insertHairetu) then
				outHairetu(apintIdx1,0) = insertHairetu(apintIdx1)
			end if
		Next
		apintIdxChk = 1
		' 残りをコピー
		For apintIdx2 = 0 to apintSecond
			For apintIdx1 = 0 to apintFirst
				outHairetu(apintIdx1,apintIdx2 + 1) = inHairetu(apintIdx1,apintIdx2)
			Next
		Next
	end if
end Sub

Sub asSortByValueHairetu(inHairetu(),ByRef outHairetu(),xSelectVal,xSelectIdx1,xSortIdx2)
'************************************************************************
'*  関数名      : Sub asSortByValueHairetu() 
'*  版数        : 001
'*  機能概要    : 指定した値を持つ列を、指定した位置にソートする
'*  引数        : inHairetu : ソート前配列
'*              : outHairetu: ソート後配列(OUT)
'*              : xSelectVal: 指定値
'*              : xSelectIdx1: 指定値の１次Index位置
'*              : xSortIdx2: 指定値の列の移動先２次Index位置
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/06/02 Ver 6.6.5 版数を001とする by T.Yoshimura
'************************************************************************
Dim	apintIdx1		'繰返し処理用添え字
Dim	apintIdx2		'繰返し処理用添え字
Dim	apintFirst		'1次元繰返し処理用添え字
Dim	apintSecond		'2次元繰返し処理用添え字
Dim apintIdxChk1
Dim apintIdxChk2

on error resume next

	apintFirst = UBound(inHairetu,1)
	apintSecond = UBound(inHairetu,2)
	Redim outHairetu(apintFirst,apintSecond)
	apintIdxChk1 = 0
	apintIdxChk2 = 0
	' 指定値の列をコピー
	For apintIdx2 = 0 to apintSecond
		if CStr(inHairetu(xSelectIdx1,apintIdx2)) = CStr(xSelectVal) then
			' 一致
			For apintIdx1 = 0 to apintFirst
				outHairetu(apintIdx1,xSortIdx2 + apintIdxChk1) = inHairetu(apintIdx1,apintIdx2)
			Next
			apintIdxChk1 = apintIdxChk1 + 1
		end if
	Next
	' 残りをコピーする
	For apintIdx2 = 0 to apintSecond
		if CStr(inHairetu(xSelectIdx1,apintIdx2)) = CStr(xSelectVal) then
			apintIdxChk1 = apintIdxChk1 - 1
			apintIdxChk2 = apintIdxChk2 - 1
		else
			For apintIdx1 = 0 to apintFirst
				if apintIdx2 < xSortIdx2 then
					outHairetu(apintIdx1,apintIdx2 + apintIdxChk2) = inHairetu(apintIdx1,apintIdx2)
				elseif apintIdx2 = xSortIdx2 then
					outHairetu(apintIdx1,apintIdx2 + apintIdxChk1 + apintIdxChk2) = inHairetu(apintIdx1,apintIdx2)
				else
					outHairetu(apintIdx1,apintIdx2 + apintIdxChk1) = inHairetu(apintIdx1,apintIdx2)
				end if
			Next
		end if
	Next
end Sub
%>
