<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2007/12/05 Rev7.12.10 新規作成 by 安倍 
'*              : 2010/04/05 Rev 10.4.5 FCｼﾞｰ/ｻﾞｰ/SVR機能対応、閉店店舗対応、SVF対応	by yumiyama
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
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
<link rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk() {
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
//曜日名表示(開始日)
function afGetYoubiFrom() {
	<% csGetDayname "document.frmSearch.selYearFrom", _
					"document.frmSearch.selMonthFrom", _
					"document.frmSearch.selDayFrom","idYoubiFrom" %>
	return true;
}
//社員番号　全角⇒半角
function asToHankaku() {
	<% csToHankaku "frmSearch.txtSyainCd" %>
	<% csIsNumeric2 "frmSearch.txtSyainCd","12","0" %>
}
//検索
function afSearch() {
	var xDate
	if (asChkDateFrom()==false){return;}

	if (frmSearch.txtSyainCd.value == ""){
		idSyainNm.innerText=""
	}

	// 検索条件をCookieに保存(検索条件,従業員区分) 
	csSetCookie("DefaultJugyoinKubun", document.frmSearch.rdoJugyoin.value);

	//プレビューボタンdisabled
	parent.fraCommand.asDisablePreviewButton();
	
	frmSearch.action="crw.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
}
//日付妥当性チェック
function asChkDateFrom() {
	//日付チェック
	<% csChkDate "frmSearch.selYearFrom","frmSearch.selMonthFrom","frmSearch.selDayFrom" %>
	return true;
}
function asChkDateTo() {
	//日付チェック
	<% csChkDate "frmSearch.selYearTo","frmSearch.selMonthTo","frmSearch.selDayTo" %>
	return true;
}
function asSetDate() {
	//従業員検索用（日付ﾌｫｰﾏｯﾄ）
	var xDate;
	
	xDate = frmSearch.selYearFrom.value + "/" + frmSearch.selMonthFrom.value + "/" + frmSearch.selDayFrom.value;
	if (asChkDateFrom() == true){
		frmSearch.hidDate1.value = xDate;
	}
}
//システム日付大小比較・範囲チェック
function afSysDateCompare() {
	var xDateFr;
	var xDateTo;
	var xDateHani;
	
	xDateFr = frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value + frmSearch.selDayFrom.value;
	xDateTo = frmSearch.selYearTo.value  + frmSearch.selMonthTo.value +  frmSearch.selDayTo.value;
	//大小比較
	if (eval(xDateFr) > eval(xDateTo)){
		alert("日付の範囲指定が誤っています");
		frmSearch.selYearFrom.focus();
		return false;
	}
	//範囲チェック
	//１日～末日
	if (frmSearch.selDayFrom.value == "01"){
		if (frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value !== frmSearch.selYearTo.value  + frmSearch.selMonthTo.value){
			alert("一ヶ月以内を指定できます");
			frmSearch.selYearTo.focus();
			return false;
		}
	}
	//１日以外はselDayFromの翌月の前日迄
	else
	{
		//12月
		if (frmSearch.selMonthFrom.value == "12"){
			xDateHani = eval(eval(xDateFr) + 10000 - 1100 - 1);
		}
		else{
			xDateHani = eval(eval(xDateFr) + 100 - 1);
		}
		if (eval(xDateTo) > eval(xDateHani)){
			alert("一ヶ月以内を指定できます");
			frmSearch.selYearTo.focus();
			return false;
		}
	}
	return true;
}
//
function afGetCookie() {
	var xIdx;
	// 従業員区分
	var apintJugyoinKubun = csGetCookie("DefaultJugyoinKubun");

	// 従業員区分
	if(apintJugyoinKubun == ""){apintJugyoinKubun = 0;}
	for(xIdx = 0; xIdx < document.frmSearch.cbxJugyoin.length; xIdx++) {
		if(document.frmSearch.cbxJugyoin[xIdx].value == apintJugyoinKubun) {
			document.frmSearch.cbxJugyoin[xIdx].checked = true;
			document.frmSearch.rdoJugyoin.value = apintJugyoinKubun;
		}
	}
}
//店舗検索
function asOnClickSearchTenpo(vKigyoCd, vKitenbi)
{
	asWindowChk();
	<% if Session("PROCID") = "GER161" or Session("PROCID") = "GER162" then %>
	var jKigyouCd = frmSearch.selKigyo.options[frmSearch.selKigyo.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	<% else	%>
		jKigyouCd = ''
	<% end if	%>
	csOpenTenpoOnlySubWinS('frmSearch.selTenpo',vKigyoCd,vKigyoCd,'undefined', '')
}
//-->
</script>
</head>

<%
	Dim aglngKigyoCd	'企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agstrSvrUserId	'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
	Dim agstrKigyoData()'企業検索結果データ
	Dim aglngKigyoCnt	'企業検索データ総数
	Dim agstrKigyoResult'検索結果フラグ
	Dim agintTenpoCnt   '店舗数
	'Dim agstrTenpoInf()	'店舗M
	Dim apstrTenpoData()'店舗M
	Dim apstrTenpoResult'店舗検索結果
	Dim aglngBusyoCnt	' 部署数
	Dim agstrBusyoTbl()	' 部署配列
	Dim agintKbn        '店舗区分
	dim agstrSysDate    'システム日付
	Dim agstrKitenbi	'基点日
	
	Dim apblnFlgReload		'再読込みフラグ
	
	Call csGetCookie()
	Call csSetCookie()
	Call csOpenTenpoSubWin_select

	Call Main()

Sub Main()
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	agstrSvrUserId = Session("LogonId")		'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)

	'If Not(afGetData()) Then Exit Sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'店舗区分を取得
	if Session("PROCID") = "GER160" then		
		If (afGetTenpoKbn = False) Then
			call cfCloseDatabase
			Exit Sub
		End If
	else
		agintKbn =1
	end if
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call cfCloseDatabase
		exit sub
	end if
	
	'FC企業ﾏｽﾀの取得
	if Session("PROCID") <> "GER160" then			
		if Not(afGetKigyoM) then
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'M_部署を取得
	if Not(afGetBusyoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	' 基点日部分のHTMLを作成
	Call asMakeMonth

	If CInt(agintKbn)=1 Then
		' 本部起動時は店舗検索ボタン有り
		Call csOpenTenpoSubWin()
	End If

	Call csOpenSyainSubWin()

	Call asEdithtml()
End Sub
%>
<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/05 Ver 001 新規作成 by yumiyama
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	xSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(xSql,agintKbn,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			call asDisplayMsg(99)
			exit function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			call asDisplayMsg(2)
			exit function
		Case SQL_SUCCESS
	End Select

	afGetTenpoKbn = True

End Function
%>
<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 基点日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/05 Ver 001 新規作成 by yumiyama
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xTo
	Dim agstrKessanD			'決算日
	Dim apintNendoFlg			'年度ﾌﾗｸﾞ
	Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
	Dim agstrGetudo
	
	Select Case cfGetKijunbi(aglngKigyoCd,agstrKitenbi,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(list.asp):" & err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select

	afGetHiduke = true

End function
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
'*  更新履歴　: 2010/04/05 Ver 001 新規作成 by yumiyama
'************************************************************************
	Dim xSql 
	Dim aplngIndex
			
	afGetKigyoM = false	'戻値初期化
	
	'企業配列取得
	select case Session("PROCID")
		case "GER161"
			agstrKigyoResult = cfGetKigyoR(aglngKigyoCd, agstrKitenbi, 0, aglngKigyoCnt, agstrKigyoData, false)
		case "GER162"
			agstrKigyoResult = cfGetKigyoE(aglngKigyoCd, agstrKitenbi, 0, aglngKigyoCnt, agstrKigyoData, false)
			
	end select

	select case agstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
	end select
		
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
'*  更新履歴　: 2010/04/05 Ver 001 新規作成 by yumiyama
'************************************************************************
	Dim xSql	
	Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	
	afGetTenpoM = false		'戻り値初期化
	
	'検索データの取得
	select case Session("PROCID")
		case "GER160"
			apstrTenpoResult = cfGetTenpo(aglngKigyoCd, agstrKitenbi, "", agintTenpoCnt, apstrTenpoData, True)
		case "GER161"
			 apstrTenpoResult = cfGetTenpoR(aglngKigyoCd, agstrKitenbi, 1, agintTenpoCnt, apstrTenpoData, True)
		case "GER162"
			apstrTenpoResult = cfGetTenpoE(aglngKigyoCd, agstrKitenbi, 1, agintTenpoCnt, apstrTenpoData, True)
		case "GER163"
			apstrTenpoResult = cfGetTenpoSVR(aglngKigyoCd, agstrSvrUserId, agstrKitenbi, 1, agintTenpoCnt, apstrTenpoData, True)
	end select
	
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	end select

	
	afGetTenpoM = true		'戻り値セット
	
end function
%>
<%
Function afGetBusyoM()
'************************************************************************
'*  関数名　　: Function afGetBusyoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部署データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/05 Ver 001 新規作成 by yumiyama
'************************************************************************
	Dim xSql		'SQL文

	afGetBusyoM = False

	' 部署検索
	xSql = "select 部署CD, 部署名称 "
	xSql = xSql & " from M_部署 "
	xSql = xSql & " where 企業CD = " & aglngKigyoCD
	xSql = xSql & " order by 部署CD "

	Select Case cfMkArraySearchData(xSql, aglngBusyoCnt, agstrBusyoTbl, true)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			call asDisplayMsg(99)
			exit function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			call asDisplayMsg(2)
			exit function
		Case SQL_SUCCESS
	End Select

	afGetBusyoM = True

End Function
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
'*  更新履歴　: 2007/12/05 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim apintIdx		'ﾙｰﾌﾟｶｳﾝﾀ

	Dim xNowYear		'初期値 - 年
	Dim xNowMonth		'初期値 - 月
	Dim xNowDay			'初期値 - 日
	Dim xintKbn			'初期値 - 従業員区分

	'企業 - 店舗セレクトボックスの関連を作成
	if Session("PROCID") = "GER161" or Session("PROCID") = "GER162" then
		cgstrSecondValueNm	= "valTenpo"								'リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"									'リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"								'リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)						'配列セット(企業)
		call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
		'配列セット
		if Session("PROCID") = "GER161" then
			call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	
		else
			call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,2,3,1,2)
		end if
		call csChgSecondListValue
	end if


%>
<%	if Session("PROCID") = "GER160" or Session("PROCID") = "GER163" then	%>
	<body onload="afInnerHTML(9);afGetCookie();"onunload="asWindowChk();">
<%	end if	%>
<%	if Session("PROCID") = "GER161" or Session("PROCID") = "GER162" then	%>
	<body onload="afInnerHTML(9);afGetCookie();csChgSecondListValue(frmSearch.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);"
		  onunload="asWindowChk();">
<%	end if	%>

	<table width="80%" height="100%" align="center" valign="center"><tr><td>
	<form name="frmSearch" method="post" action="javascript:void(0);" target="main">
	<table width="420px" BORDER="1" CELLSPACING="1" CELLPADDING="1" align="center" valign="center"
		bordercolor=<%=GE_TABLE_BORDERCOLOR %> bordercolordark=<%=GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<%=GE_TABLE_BORDERCOLORLIGHT %>>
	<tr height="22px"> 
		<td nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>年月日</font>
			<input type="hidden" name="hidDate1" value="<%=agstrSysDate%>">
		</td>
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> id="idDate"></td>
		<td nowrap width="80px" bgcolor="<% = GE_TABLE_FIELD %>">
			<input type="button" name="resBtn"style="WIDTH:100%" value="入力リセット" onclick="reset();afInnerHTML(9);afGetCookie();">
		</td>
	</tr>

<!--企業名-->
<%	if Session("PROCID") = "GER160" then %>
	<input type="hidden" name="selKigyo" value="<%=aglngKigyoCd%>">
<% end if	%>
<%	if Session("PROCID") = "GER161" then	%>
	<tr height="21px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyo" style="WIDTH:100%" align="left" onchange="frmSearch.action='list.asp';frmSearch.target='list';frmSearch.submit();hidKigyoCd.value=selKigyo.value">
			<%
			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
			%>	
			</select>
		</td>
	</tr>
<% end if	%>
<%	if Session("PROCID") = "GER162" then	%>
		<tr>
			<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">企業名(E)</font>
			</td>
			<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="3">
				<select size="1" id="KigyoCdList" name="selKigyo" style="width:100%" align="left"
					    onchange="csChgSecondListValue(frmSearch.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);">
					<%Call csMakeList(agstrKigyoData,0,1,Null,False,aglngKigyoCnt)%>
				</select>
			</td>
		</tr>
<% end if	%>
<%	if Session("PROCID") = "GER163" then	%>
	<input type="hidden" name="selKigyo" value="0">
<% end if	%>
<!--店舗名-->	
<%	If CInt(agintKbn)=1 Then %>
	<tr height="22px">
		<td width="80px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>店舗</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
			<select name="selTenpo" style="WIDTH:100%" size="1">
<%	if Session("PROCID") = "GER160" then
		call csMakeList(apstrTenpoData,0,1,null,true,agintTenpoCnt)
	end if
	if Session("PROCID") = "GER161" then
%>				<option selected value="NOSELECT">選択なし</option>
<%	end if
	if Session("PROCID") = "GER162" then
%>				<option selected value="NOSELECT">選択なし</option>
<%	end if
	if Session("PROCID") = "GER163" then
		call csMakeList(apstrTenpoData,0,1,null,true,agintTenpoCnt)
	end if	%>
			</select></td>
<!--店舗検索ボタン-->	
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
<%	if Session("PROCID") = "GER160" then	%>
			<input type="button" name="btnTenpo" onclick="csOpenTenpoOnlySubWinS('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>',undefined, '')" style="WIDTH:100%" value="店舗検索">
<%	else	%>
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
				   onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=agstrKitenbi%>')">
<%	end if	%>

		</td>
	</tr>
<%	End If	%>
	<tr height="22px">
		<td width="80px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>部署</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
			<select name="selBusyo" style="width:100%" size="1">
<%			Call csMakeList(agstrBusyoTbl, 0, 1, null, true, aglngBusyoCnt) %>
			</select>
		</td>
		<td bgcolor=<%=GE_TABLE_FIELD%>>&nbsp;</td>
	</tr>
	<tr height="22px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan=2>
			<input type="radio" name="cbxJugyoin" value="0" onclick="rdoJugyoin.value=this.value">社員
			<input type="radio" name="cbxJugyoin" value="1" onclick="rdoJugyoin.value=this.value">ＰＡ
			<input type="radio" name="cbxJugyoin" value="2" checked onclick="rdoJugyoin.value=this.value">全員
			<input type="hidden" name="rdoJugyoin" value="2"></td>
	</tr>
	<tr height="22px">
		<td width="80px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>従業員</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
<%	If CInt(agintKbn) <> 1 Then %>
			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	End If %>
		<input type=text name="txtSyainCd" style="width:80px;height:20px" maxlength=8 onblur="asToHankaku();" onfocus="this.focus();">
			<font id="idSyainNm"></font>
		</td>
		<%	if Session("PROCID") = "GER160" then	%>
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
			<input type="button" name="btnTenpo" style="WIDTH:100%" value="従業員検索"
				onclick="asSetDate();csOpenSyainSubWin('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selTenpo.value,frmSearch.hidDate1.value,<%=agintKbn%>);">
		</td>
		<%	end if	%>
	</tr>
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	</table>
	</form>
	</td></tr></table>
</body>
<%
End Sub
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
'*  更新履歴　: 2007/12/05 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg) {
	var apstrHTML;
	var apOnclickFrom;
	var apOnclickTo;
	var apintKensakuJoken = csGetCookie("DefaultKensakuJoken");

	if (apFlg==9){
		apFlg = apintKensakuJoken;
	}

	apOnclickFrom="onclick='afGetYoubiFrom()'";

	apstrHTML = "<select name='selYearFrom' size='1' " + apOnclickFrom + ">";
<%	For apintIdx = CInt(Datepart("yyyy",agstrSysDate)) - 2 to CInt(Datepart("yyyy",agstrSysDate)) + 2	%>
		apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%	Next	%>
	apstrHTML = apstrHTML + "</select>年";
	apstrHTML = apstrHTML + "<select name='selMonthFrom' size='1' " + apOnclickFrom + ">";
<%	For apintIdx = 1 to 12  %>
		apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	Next	%>
	apstrHTML = apstrHTML + "</select>月";
	apstrHTML = apstrHTML + "<select name='selDayFrom' size='1' " + apOnclickFrom + "onchange='afGetYoubiFrom();'>";
<%	For apintIdx = 1 to 31  %>
		apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	Next	%>
	apstrHTML = apstrHTML + "</select>日&nbsp;<font id='idYoubiFrom'></font>";

	idDate.innerHTML=apstrHTML;
	frmSearch.selYearFrom.value=<% = Datepart("yyyy",agstrSysDate)%>;
	frmSearch.selMonthFrom.selectedIndex=<% = Datepart("m",agstrSysDate)%>-1;
	frmSearch.selDayFrom.selectedIndex=<% = Datepart("d",agstrSysDate)%>-1;

	idSyainNm.innerText="";
	afGetYoubiFrom();
}
//-->
</script>
<%
End Sub
%>

<%
Function afGetData() 
'************************************************************************
'*  関数名　　: Function afGetData() as Boolean
'*  版数　　　: 001
'*  機能概要　: 店舗マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/12/05 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim apstrSQL 

	afGetData = false	'初期化

	apstrSQL = "SELECT 店舗区分 "
	apstrSQL = apstrSQL & "FROM M_店舗 "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCD  
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngTenpoCd

	Select Case cfGetSearchData(apstrSQL,agintKbn,true)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ger160")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			'検索データ無し
			Call asDisplayMsg(1)
			Exit Function
	End Select

	'店舗M検索
	apstrSQL = "SELECT 店舗CD,店舗名称 "
	apstrSQL = apstrSQL & "FROM M_店舗 "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCD
	apstrSQL = apstrSQL & " ORDER BY 店舗CD" 

	Select Case cfMkArraySearchData(apstrSQL,agintTenpoCnt,agstrTenpoInf,true)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ger160")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asDisplayMsg(1)
			Exit Function
	End Select

	' 部署検索
	apstrSQL = "select 部署CD, 部署名称 "
	apstrSQL = apstrSQL & " from M_部署 "
	apstrSQL = apstrSQL & " where 企業CD = " & aglngKigyoCD
	apstrSQL = apstrSQL & " order by 部署CD "

	Select Case cfMkArraySearchData(apstrSQL, aglngBusyoCnt, agstrBusyoTbl, true)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Call asDisplayMsg(2)
			Exit Function
		Case Else
			Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ger160")
			Call asDisplayMsg(99)
			Exit Function
	End Select

	afGetData = true	'戻値ｾｯﾄ
End Function
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: Sub asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: apintMsgCd:メッセージ番号
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/05 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim apstrMsg

	Select Case apintMsgCd
		Case 1
			apstrMsg = "店舗マスタが登録されていません"
		Case 2
			apstrMsg = "部署マスタが登録されていません"
		Case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
%>
	<script Language="JavaScript">
	<!--
	function GotoError() {
		top.location.href = "error.asp?errorMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

