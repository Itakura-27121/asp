<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴        : 2005/03/25 Ver 1.0.0 by nishimura
'*                  : 2006/06/02 Ver 6.6.5 検索条件追加 by T.Yoshimura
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
	
	'FC対応-sta →→→→→→→→→→→→→→→→→→→
	'◆ 変数宣言 ◆
	Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
	Dim apstrSysDate			'システム日付
	Dim apstrDefYear			'システム日付-xTemp日(年)
	Dim apstrDefMonth			'システム日付-xTemp日(月)
	Dim apstrDefDay				'システム日付-xTemp日(日)
	
	Dim apstrDefMonthMax		'システム日付月度（最大）
	
	Dim apstrKigyoData()		'企業検索結果データ
	Dim aglngKigyoCnt			'企業検索データ総数
	Dim apstrKigyoResult		'検索結果フラグ
	Dim apstrTenpoData()		'店舗検索結果データ
	Dim aglngTenpoCnt			'店舗検索データ総数
	Dim apstrTenpoResult		'検索結果フラグ
'2006/05/29 Ver 6.6.5 by T.Yoshimura----BEGIN
	Dim agstrBusyoData()		'部署検索結果データ
	Dim aglngBusyoCnt			'部署検索データ総数
	Dim apstrBusyoResult		'検索結果フラグ
	Dim agstrKanriKbnData()		'管理区分検索結果データ
	Dim aglngKanriKbnCnt		'管理区分検索データ総数
	Dim apstrKanriKbnResult		'検索結果フラグ
'2006/05/29 Ver 6.6.5 by T.Yoshimura----END
	Dim apstrKessanM			'決算月
	Dim apstrKessanD			'決算日
	Dim agintNendoFlg			'年度ﾌﾗｸﾞ
	Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
	
	Dim agstrSimebi()			'締日検索結果データ
	Dim agintSimebiCnt			'締日検索データ総数
	Dim agstrSimebiResult		'検索結果フラグ
	'←←←←←←←←←←←←←←←←←←← FC対応-end

	Dim aglngKigyoCd	'企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agintTenpoCnt   '店舗数
	Dim agstrTenpoInf()	'店舗M
	Dim agintKbn        '店舗区分
	Dim agstrToday		'本日度
	Dim	agstrMonth		'今月度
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

	'FC対応-sta →→→→→→→→→→→→→→→→→→→
	
	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'DB接続
	if Not(cfConnectDatabase) then
'2006/06/01 Ver 6.6.5 by T.Yoshimura----BEGIN
'		call asErrorHTML(99)
		call asDisplayMsg(99)
'2006/06/01 Ver 6.6.5 by T.Yoshimura----END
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
	select case cfGetKijunbi(apFcOwnerKigyoCd,apstrStartDay,false)
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
	
	'FC企業ﾏｽﾀの取得
	select case cfGetKigyoR(apFcOwnerKigyoCd,apstrStartDay,"",aglngKigyoCnt,apstrKigyoData,false)
	case SQL_SUCCESS
		'全抽出企業CD格納
		agstrAllKigyoCd = ""
		For xIdx = 0 To aglngKigyoCnt-1
			If CStr(apstrKigyoData(0,xIdx)) <> "0" Then
				If agstrAllKigyoCd <> "" Then
					agstrAllKigyoCd = agstrAllKigyoCd & ","
				End If
				agstrAllKigyoCd = agstrAllKigyoCd & CStr(apstrKigyoData(0,xIdx))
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
	select case cfGetTenpoR(apFcOwnerKigyoCd,apstrStartDay,"",aglngTenpoCnt,apstrTenpoData,false)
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
		call csMoveArray(apstrKigyoData,cgintFirst)					    '配列セット(企業)
		call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
		call csMakeSecondArray(0,aglngKigyoCnt,0,0,1,2)	                'Java配列セット
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
		call asDisplayMsg(99)
		exit sub
	end select
	'----------------------------------------------------------------
	
'2006/05/29 Ver 6.6.5 by T.Yoshimura----BEGIN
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
	
'2006/05/29 Ver 6.6.5 by T.Yoshimura----END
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
'*  更新履歴    : 2001/08/07 Ver 001 版数を001とする  by 山村
'*              : 2006/05/29 Ver 6.6.5 検索条件追加 by T.Yoshimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'*              : 2010/11/24 Rev 10.11.24 修正データ表示対応 by M.Iiduka
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim apintIdx
	
	cgstrSecondValueNm	= "valTenpo"						'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"							'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"						'企業毎店舗リストカウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)				'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)			'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット
	
	cgstrSecondValueNm	= "valBusyo"						'部署リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBusyo"							'部署リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBusyo"						'企業毎部署リストカウント JAVA格納配列名
	call csMoveArray(agstrBusyoData,cgintSecond)			'配列セット(部署)
	call csMakeSecondArray(apstrBusyoResult,aglngKigyoCnt,0,0,1,2)		'Java配列セット
	
	cgstrSecondValueNm	= "valKanriKbn"						'管理区分リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtKanriKbn"						'管理区分リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntKanriKbn"						'企業毎管理区分リストカウント JAVA格納配列名
	call csMoveArray(agstrKanriKbnData,cgintSecond)			'配列セット(管理区分)
	call csMakeSecondArray(apstrKanriKbnResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット
	
	call csChgSecondListValue
	
	call csOpenTenpoSubWin_select

	'HTML文作成	
	
%>
<body onload="asjGetCookie()
    ;csChgSecondListValue(frmSearch.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo)
    ;csChgSecondListValue(frmSearch.selBusyoList,0,'NOSELECT',false,true,valBusyo,txtBusyo,cntBusyo)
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
	<tr height="22">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>" width="80px">
			<font color="white">企業名(R)</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="4">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
             onchange="csChgSecondListValue(frmSearch.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo)
    ;asSetTempcd()
    ;csChgSecondListValue(frmSearch.selBusyoList,this.selectedIndex,null,false,true,valBusyo,txtBusyo,cntBusyo)
    ;frmSearch.selBusyoList.selectedIndex=0
    ;csChgSecondListValue(frmSearch.selKanriKbnList,this.selectedIndex,null,false,true,valKanriKbn,txtKanriKbn,cntKanriKbn)
    ;frmSearch.selKanriKbnList.selectedIndex=0">
<%
		call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
%>
			</select>
		</td></tr>
	<input type="hidden" name="selFcZeeKigyoList" value="0">
	<input type="hidden" name="hidToday" value="<%=agstrToday%>">
	<tr height="22px">
		<td width="80px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">店舗</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
			<select name="selTenpo" style="WIDTH:100%" size="1" onchange="asSetTempcd();">
			</select>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="HEIGHT:20x; WIDTH:80px" 
			 onclick="if(frmSearch.selKigyoList.value=='0'){frmSearch.selFcZeeKigyoList.value='';}else{frmSearch.selFcZeeKigyoList.value=frmSearch.selKigyoList.value;};csOpenTenpoSubWin_select('frmSearch.selTenpo',<%=apFcOwnerKigyoCd%>,'<%=apstrStartDay%>','',1,frmSearch.selFcZeeKigyoList.value,'',12);" 
			 id=button1 name=button1>
		</td>
	</tr>
	<input type="hidden" name = "hidTenpo" value = "NOSELECT">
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
			<input type="radio" name="cbxJugyoin" value="0" >社員
			<input type="radio" name="cbxJugyoin" value="1" >ＰＡ
			<input type="radio" name="cbxJugyoin" value="2" checked>全員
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
			onclick="csOpenSyainSubWinFC('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selKigyoList.value,1,frmSearch.selTenpo.value,'','<%=left(cfSetDatetime,10)%>','<%=apstrStartDay%>','')" 
			style="WIDTH:100%" value="従業員検索"></td>
	</tr>
	</table>
<%
	Dim xIdx
	Dim agstrKigyoAll
	For xIdx = 1 to UBound(apstrKigyoData, 2)
		if xIdx = 1 then
			agstrKigyoAll = apstrKigyoData(0,1)
		else
			agstrKigyoAll = agstrKigyoAll & "," & apstrKigyoData(0,xIdx)
		end if
	Next
%>
	<input type="hidden" name="selKigyoAll" value="<%=agstrKigyoAll%>">	
	<input type="hidden" name="selKigyoCnt" value="<%=aglngKigyoCnt%>">	
	
	</form>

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
'*  更新履歴    : 2001/08/07 Ver 001 版数を001とする  by 山村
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


		afGetYoubi();}
	else{
		frmSearch.selYear.value=<% =left(apstrDefMonth,4) %>;
		frmSearch.selMonth.selectedIndex=<% =right(apstrDefMonth,2) %>-1;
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
	
	//ins-sta by nishimura
	/*
	frmSearch.action="../gbr020/keisai.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
	*/
	return true;
	//ins-end by nishimura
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
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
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
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr021")
		call asDisplayMsg(99)
		exit function
	end select
	
	
	xStr = "SELECT 勤怠修正区分 FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCd
	agstrMasterResult = cfGetSearchData(xStr,agintKintaiSyusei,false)
	select case agstrMasterResult
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr021")
		call asDisplayMsg(99)
		exit function
	end select
	
	if agintKintaiSyusei = "" then agintKintaiSyusei = 0
	
	

'FC対応-sta →→→→→→→→→→→→→→→→→→→
'    '店舗M検索
'    xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd
'    Select Case cfMkArraySearchData(xStr, agintTenpoCnt, agstrTenpoInf, True)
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
'    xStr = "SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
'    Select Case cfMkArraySearchData(xStr, xTemp, xTempData, True)
'    Case SQL_NG
'    'エラー
'        Call asDisplayMsg(99)
'        Exit Function
'    Case SQL_DATA_NONE
'    '検索データ無し
'        Call asDisplayMsg(2)
'        Exit Function
'    End Select
'
'    apstrTempDay = cfSetDatetime
'
'    Call csGetTodayDate(apstrTempDay, xTempData(1, 0), agstrToday) '当日度取得
'    Call csGetGetudo(apstrTempDay, xTempData(0, 0), xTempData(2, 0), agstrMonth) '月度取得
'
'    Call csGetGetudo(apstrTempDay, xTempData(3, 0), xTempData(4, 0), apstrMonth) 'PA月度取得
'
'    If agstrMonth < apstrMonth Then
'        agstrMonth = apstrMonth
'    End If
'←←←←←←←←←←←←←←←←←←← FC対応-end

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
	case 10
		xMsg = "店舗マスタに必要なデータが存在しませんでした"
	case 20
		xMsg = "企業マスタに必要なデータが存在しませんでした"
'2006/05/29 Ver 6.6.5 by T.Yoshimura----BEGIN
	case 30
		xMsg = "部署マスタに必要なデータが存在しませんでした"
'2006/05/29 Ver 6.6.5 by T.Yoshimura----END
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
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名      : afGetKigyoM()
'*  版数        : 001
'*  機能概要    : 検索条件の企業データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2005/03/25 Ver 001 版数を001とする by nishimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'************************************************************************
Dim xStr
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xStr = "SELECT 0 AS 企業CD,'選択なし' as 企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
	xStr = xStr & " LEFT JOIN M_企業修正"
	xStr = xStr & " ON M_企業.企業CD=M_企業修正.企業CD"
	xStr = xStr & " WHERE M_企業.企業CD=" & apFcOwnerKigyoCd
	xStr = xStr & " GROUP BY "
	xStr = xStr & " M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"

	xStr = xStr & " UNION SELECT M_企業.企業CD AS 企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD"
	xStr = xStr & " LEFT JOIN M_企業修正"
	xStr = xStr & " ON M_企業.企業CD=M_企業修正.企業CD"
	xStr = xStr & " GROUP BY "
	xStr = xStr & " M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
	xStr = xStr & " ORDER BY 企業CD"

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xStr,aglngKigyoCnt,apstrKigyoData,false)
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		call asDisplayMsg(10)
		exit function
	case SQL_NG
		'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr021")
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
	'月度開始日取得
	call csGetGetudoDate(apstrDefMonth,apstrKigyoData(3,0),apstrKigyoData(4,0),apstrStartDay,apstrEndDay) 

	afGetKigyoM = true	'戻値セット
		
end function
%>

<%
function afGetTenpoM()
'************************************************************************
'*  関数名      : afGetTenpoM()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2004/05/18 Ver 001 版数を001とする  by 山村
'*              : 2010/03/01 Rev 10.3.1 閉店対応 by大庭
'************************************************************************
Dim xStr	
	
	afGetTenpoM = false		'戻り値初期化
	
	'SQL文作成
'	xStr = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	xStr = xStr & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xStr = xStr & " UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	xStr = xStr & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xStr = xStr & " ORDER BY 1,2"

	xStr = "SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),M_店舗.店舗名称 FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & apstrStartDay & "'"
	xStr = xStr & " ORDER BY 1,2"	

	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xStr,aglngTenpoCnt,apstrTenpoData,false)
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(10)
		exit function
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr021")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetTenpoM = true		'戻り値セット
	
end function
%>
<%
'2006/05/29 Ver 6.6.5 by T.Yoshimura----BEGIN
function afGetBusyoM()
'************************************************************************
'*  関数名      : afGetBusyoM() 
'*  版数        : 001
'*  機能概要    : 検索条件の部署データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2006/05/29 Ver 6.6.5 版数を001とする by T.Yoshimura
'************************************************************************
Dim xStr
	
	afGetBusyoM = false		'戻り値初期化
	
	'SQL文作成
	xStr = "SELECT M_部署.企業CD, 部署CD, 部署名称 FROM M_部署"
	xStr = xStr & " LEFT JOIN (SELECT 企業CD, FCｵｰﾅｰ企業CD FROM M_店舗 GROUP BY 企業CD, FCｵｰﾅｰ企業CD) FC_企業"
	xStr = xStr & " ON M_部署.企業CD=FC_企業.企業CD WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
	xStr = xStr & " ORDER BY M_部署.企業CD, 部署CD"
	'検索データの取得
	apstrBusyoResult = cfMkArraySearchData(xStr,aglngBusyoCnt,agstrBusyoData,false)
	select case apstrBusyoResult
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(30)
		exit function
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetBusyoM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr021")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetBusyoM = true		'戻り値セット
	
end function
%>

<%
function afGetKanriKbnM()
'************************************************************************
'*  関数名      : afGetKanriKbnM()
'*  版数        : 001
'*  機能概要    : 検索条件の管理区分データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴    : 2006/05/29 Ver 6.6.5 版数を001とする by T.Yoshimura
'************************************************************************
Dim xStr
	
	afGetKanriKbnM = false		'戻り値初期化
	
	'SQL文作成
	xStr = "SELECT M_管理区分.企業CD, 管理区分CD, 管理区分名称 FROM M_管理区分"
	xStr = xStr & " LEFT JOIN (SELECT 企業CD, FCｵｰﾅｰ企業CD FROM M_店舗 GROUP BY 企業CD, FCｵｰﾅｰ企業CD) FC_企業"
	xStr = xStr & " ON M_管理区分.企業CD=FC_企業.企業CD WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
	xStr = xStr & " ORDER BY M_管理区分.企業CD, 管理区分CD"
	'検索データの取得
	apstrKanriKbnResult = cfMkArraySearchData(xStr,aglngKanriKbnCnt,agstrKanriKbnData,false)
	select case apstrKanriKbnResult
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetKanriKbnM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr021")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetKanriKbnM = true		'戻り値セット
	
end function
'2006/05/29 Ver 6.6.5 by T.Yoshimura----END
%>
<%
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
	xStr = xStr & " SELECT 締日,月度ﾌﾗｸﾞ,日付切替時刻 FROM M_勤怠基本 WHERE 企業CD = " & apFcOwnerKigyoCd 
	xStr = xStr & " UNION SELECT 締日PA,月度ﾌﾗｸﾞPA,日付切替時刻 FROM M_勤怠基本 WHERE 企業CD = " & apFcOwnerKigyoCd 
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
	xStr = xStr & " IN (SELECT 企業CD FROM M_企業 WHERE 企業CD = " & apFcOwnerKigyoCd 
	xStr = xStr & " UNION SELECT M_企業.企業CD FROM M_企業"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD"
	xStr = xStr & " GROUP BY M_企業.企業CD)"
	xStr = xStr & " UNION SELECT 締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD "
	xStr = xStr & " IN (SELECT 企業CD FROM M_企業 WHERE 企業CD = " & apFcOwnerKigyoCd 
	xStr = xStr & " UNION SELECT M_企業.企業CD FROM M_企業"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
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
%>
