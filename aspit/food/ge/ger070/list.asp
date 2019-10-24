<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2001/12/03 Ver 001 版数を001とする  by にしむら
'*                : 2007/02/09 Ver 7.2.15 ボタンdisabled制御追加  by 飯塚
'*                : 2010/03/23 Rev 10.3.23 FCｼﾞｰ/ｻﾞｰ/SVR機能対応、閉店店舗対応、SVF対応	by tamura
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

//曜日名表示
function afGetYoubiFrom()
{	

	<% csGetDayname "document.frmSearch.selYearFrom", _
					"document.frmSearch.selMonthFrom", _
					"document.frmSearch.selDayFrom","idYoubiFrom" %>
	
	return true;
}

function afGetYoubiTo()
{	

	<% csGetDayname "document.frmSearch.selYearTo", _
					"document.frmSearch.selMonthTo", _
					"document.frmSearch.selDayTo","idYoubiTo" %>
	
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

	if (asChkDateFrom()==false){return;}

	if (frmSearch.selSearch.value==1){
		if (asChkDateTo()==false){return;}
		//一ヶ月以内を指定
		if (afSysDateCompare()==false){return;}
	}
		
	if (frmSearch.txtSyainCd.value == ""){
		idSyainNm.innerText=""
		}

	// 検索条件をCookieに保存(検索条件,従業員区分) 
	csSetCookie("DefaultKensakuJoken", document.frmSearch.selSearch.value);
	csSetCookie("DefaultJugyoinKubun", document.frmSearch.rdoJugyoin.value);

	//プレビューボタンdisabled
	parent.fraCommand.asDisablePreviewButton();
	
	frmSearch.action="keisai.asp";
	frmSearch.submit();
	frmSearch.action="javascript:void(0);";
}

//日付妥当性チェック
function asChkDateFrom()
{
	//日付チェック
	<% csChkDate "frmSearch.selYearFrom","frmSearch.selMonthFrom","frmSearch.selDayFrom" %>
	return true;
}

function asChkDateTo()
{
	//日付チェック
	<% csChkDate "frmSearch.selYearTo","frmSearch.selMonthTo","frmSearch.selDayTo" %>
	return true;
}

function asSetDate()
{
	//従業員検索用（日付ﾌｫｰﾏｯﾄ）
	var xDate;
	
	xDate = frmSearch.selYearFrom.value + "/" + frmSearch.selMonthFrom.value + "/" + frmSearch.selDayFrom.value;
	if (asChkDateFrom() == true){
		frmSearch.hidDate1.value = xDate;
	}
}

//システム日付大小比較・範囲チェック
function afSysDateCompare()
{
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

function afGetCookie() {
	var xIdx;
	// 検索条件
	var apintKensakuJoken = csGetCookie("DefaultKensakuJoken");
	// 従業員区分
	var apintJugyoinKubun = csGetCookie("DefaultJugyoinKubun");

	// 本部ログイン時
	// 検索条件
	if(apintKensakuJoken == ""){apintKensakuJoken = 0;}
	for(xIdx = 0; xIdx < document.frmSearch.rdoSearch.length; xIdx++) {
		if(document.frmSearch.rdoSearch(xIdx).value == apintKensakuJoken) {
			document.frmSearch.rdoSearch(xIdx).checked = true;
			document.frmSearch.selSearch.value = apintKensakuJoken;
		}
	}
	// 従業員区分
	if(apintJugyoinKubun == ""){apintJugyoinKubun = 0;}
	for(xIdx = 0; xIdx < document.frmSearch.cbxJugyoin.length; xIdx++) {
		if(document.frmSearch.cbxJugyoin(xIdx).value == apintJugyoinKubun) {
			document.frmSearch.cbxJugyoin(xIdx).checked = true;
			document.frmSearch.rdoJugyoin.value = apintJugyoinKubun;
		}
	}
}
//店舗検索
function asOnClickSearchTenpo(vKigyoCd, vKitenbi)
{
	asWindowChk();
	<% if Session("PROCID") = "GER071" or Session("PROCID") = "GER072" then %>
	var jKigyouCd = frmSearch.selKigyo.options[frmSearch.selKigyo.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	<% else	%>
		jKigyouCd = ''
	<% end if	%>
	csOpenTenpoSubWin_select('frmSearch.selTenpo', vKigyoCd, vKitenbi, '', <%=Right(Session("PROCID"),1)%>,jKigyouCd,undefined,12)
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
	Dim apstrTenpoData()'店舗M
	Dim apstrTenpoResult'店舗検索結果
	Dim agintKbn        '店舗区分
	dim agstrSysDate    'システム日付
	Dim agstrKitenbi	'基点日
	
	call csGetCookie()
	call csSetCookie()
	Call csOpenTenpoSubWin_select
	
	call Main()
	

sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	agstrSvrUserId = Session("LogonId")		'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)

	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'店舗区分を取得
	if Session("PROCID") = "GER070" then		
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
	if Session("PROCID") <> "GER070" then			
		if Not(afGetKigyoM) then
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		exit sub
	end if

	'年月日innerHTML作成
	call asMakeMonth
	if cint(agintKbn)=1 then
		call csOpenTenpoSubWin()
	end if
	call csOpenSyainSubWin()
	
	call asEdithtml()
	
end sub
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
'*  更新履歴　: 2010/03/23 Ver 001 新規作成 by tamura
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
'*  更新履歴　: 2010/03/23 Ver 001 版数を001とする by tamura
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
'*  更新履歴　  : 2010/03/23 Ver 001 版数を001とする by tamura
'************************************************************************
	Dim xSql 
	Dim aplngIndex
			
	afGetKigyoM = false	'戻値初期化
	
	'企業配列取得
	select case Session("PROCID")
		case "GER071"
			agstrKigyoResult = cfGetKigyoR(aglngKigyoCd, agstrKitenbi, 0, aglngKigyoCnt, agstrKigyoData, false)
		case "GER072"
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
'*  更新履歴　  : 2010/03/23 Ver 001 版数を001とする by tamura
'************************************************************************
	Dim xSql	
	Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	
	afGetTenpoM = false		'戻り値初期化
	
	'検索データの取得
	select case Session("PROCID")
		case "GER070"
			apstrTenpoResult = cfGetTenpo(aglngKigyoCd, agstrKitenbi, "", agintTenpoCnt, apstrTenpoData, True)
		case "GER071"
			 apstrTenpoResult = cfGetTenpoR(aglngKigyoCd, agstrKitenbi, "", agintTenpoCnt, apstrTenpoData, True)
		case "GER072"
			apstrTenpoResult = cfGetTenpoE(aglngKigyoCd, agstrKitenbi, "", agintTenpoCnt, apstrTenpoData, True)
		case "GER073"
			apstrTenpoResult = cfGetTenpoSVR(aglngKigyoCd, agstrSvrUserId, agstrKitenbi, "", agintTenpoCnt, apstrTenpoData, True)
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
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/03 Ver 001 版数を001とする  by にしむら
'*            : 2007/04/11 Ver 7.4.11 予定時間：表示/非表示の切替追加 by 飯塚
'*            : 2010/03/23 Rev 10.3.23 FCｼﾞｰ/ｻﾞｰ/SVR機能対応、閉店店舗対応、SVF対応	by tamura
'************************************************************************
	Dim apintIdx		'ﾙｰﾌﾟｶｳﾝﾀ

	'企業 - 店舗セレクトボックスの関連を作成
	if Session("PROCID") = "GER071" or Session("PROCID") = "GER072" then
		cgstrSecondValueNm	= "valTenpo"								'リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"									'リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"								'リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)						'配列セット(企業)
		call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
		'配列セット
		if Session("PROCID") = "GER071" then
			call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	
		else
			call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,2,3,1,2)
		end if
		call csChgSecondListValue
	end if

%>
<%	if Session("PROCID") = "GER070" or Session("PROCID") = "GER073" then	%>
	<body onload="afInnerHTML(9);afGetCookie();"
		  onunload="asWindowChk();">
<%	end if	%>
<%	if Session("PROCID") = "GER071" or Session("PROCID") = "GER072" then	%>
	<body onload="afInnerHTML(9);afGetCookie();csChgSecondListValue(frmSearch.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);"
		  onunload="asWindowChk();">
<%	end if	%>
    <form name="frmSearch" method="post" action="javascript:void(0);" target="main">
	<table width="400px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
    <tr height="22"> 
		<td width="80px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>検索条件</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
			<input type="radio" value="0" name="rdoSearch" checked onclick="afInnerHTML(0);selSearch.value=this.value;">日別    
			<input type="radio" value="1" name="rdoSearch" onclick="afInnerHTML(1);selSearch.value=this.value;">従業員別&nbsp;
			<input type="hidden" name="selSearch" value="0"></td>
		<td nowrap width="80px" bgcolor="<% = GE_TABLE_FIELD %>">
			<input type="button" name="resBtn"style="WIDTH:100%" value="入力リセット" onclick="reset();afInnerHTML(9);afGetCookie();"></td></tr>
    <tr height="45"> 
		<td nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>年月日</font>
			<input type="hidden" name="hidDate1" value="<%=agstrSysDate%>"></td>
		<td colspan=2 nowrap bgcolor=<% = GE_TABLE_FIELD %> id="idDate" valign="top"></td></tr>
	<table width="400px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>

<!--企業名-->
<%	if Session("PROCID") = "GER070" then %>
	<input type="hidden" name="selKigyo" value="<%=aglngKigyoCd%>">
<% end if	%>
<%	if Session("PROCID") = "GER071" then	%>
	<tr height="21px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyo" style="WIDTH:100%" align="left" onchange="csChgSecondListValue(frmSearch.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);hidKigyoCd.value=selKigyo.value">
			<%
			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
			%>	
			</select>
		</td>
	</tr>
<% end if	%>
<%	if Session("PROCID") = "GER072" then	%>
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
<%	if Session("PROCID") = "GER073" then	%>
	<input type="hidden" name="selKigyo" value="0">
<% end if	%>
<!--店舗名-->
<%	if cint(agintKbn)=1 then	%>
  <tr height="22">
		<td width="80px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>店舗</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="220px">
			<select name="selTenpo" style="WIDTH:100%" size="1">

<%	if Session("PROCID") = "GER070" then
		call csMakeList(apstrTenpoData,0,1,null,true,agintTenpoCnt)
	end if
	if Session("PROCID") = "GER071" then
%>				<option selected value="NOSELECT">選択なし</option>
<%	end if
	if Session("PROCID") = "GER072" then
%>				<option selected value="NOSELECT">選択なし</option>
<%	end if
	if Session("PROCID") = "GER073" then
		call csMakeList(apstrTenpoData,0,1,null,true,agintTenpoCnt)
	end if	%>
			</select>
		</td>
<!--店舗検索ボタン-->	
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
<%	if Session("PROCID") = "GER070" then	%>
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo"
				   onclick="csOpenTenpoOnlySubWinS('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>',undefined, '')">
<%	else	%>
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
				   onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=agstrKitenbi%>')">
<%	end if	%>
		</td>
	</tr>
<%	end if	%>
	<tr height="22px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan=2>
			<input type="radio" name="cbxJugyoin" value="0" onclick="rdoJugyoin.value=this.value">社員
			<input type="radio" name="cbxJugyoin" value="1" onclick="rdoJugyoin.value=this.value">ＰＡ
			<input type="radio" name="cbxJugyoin" value="2" checked onclick="rdoJugyoin.value=this.value">全員
			<input type="hidden" name="rdoJugyoin" value="2"></td></tr>
    <tr height="22"> 
		<td width="80px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>従業員</font></td>
		<%	if Session("PROCID") = "GER070" then	%>
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %>>
		<%	else	%>
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> colspan="2">
		<%	end if	%>
<%	if cint(agintKbn)<>1 then	%>
			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	end if	%>
			<input type=text name="txtSyainCd" style="width:80px;height:20px" maxlength=8 onblur="asToHankaku();" onfocus="this.focus();"><font id="idSyainNm"></font></td>
		<%	if Session("PROCID") = "GER070" then	%>
			<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
			<input type="button" name="btnTenpo" onclick="asSetDate();csOpenSyainSubWin('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selTenpo.value,frmSearch.hidDate1.value,<%=agintKbn%>)" style="WIDTH:100%" value="従業員検索">
		</td>
		<%	end if	%>
	</tr>
	<tr height="22px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
		<font color="white">予定時間</font></td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan=2>
			<input type="radio" name="cbxYoteiJikan" value="1" checked onclick="rdoYoteiJikan.value=this.value">表示
			<input type="radio" name="cbxYoteiJikan" value="0" onclick="rdoYoteiJikan.value=this.value">非表示
			<input type="hidden" name="rdoYoteiJikan" value="1"></td></tr>
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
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
'*  更新履歴　: 2001/12/03 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
var apstrHTML;
var apOnclickFrom;
var apOnclickTo;
var apintKensakuJoken = csGetCookie("DefaultKensakuJoken");

if (apFlg==9){
	apFlg = apintKensakuJoken;
}

	apOnclickFrom="onclick='afGetYoubiFrom()'";
	apOnclickTo="onclick='afGetYoubiTo()'";

	apstrHTML = "<select name='selYearFrom' size='1' " + apOnclickFrom + ">";
<%  for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 2 to cint(Datepart("yyyy",agstrSysDate)) + 2 	%>	
		apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%	next  %>	
	apstrHTML = apstrHTML + "</select>年";
	apstrHTML = apstrHTML + "<select name='selMonthFrom' size='1' " + apOnclickFrom + ">";
<%	for apintIdx = 1 to 12  %>		
		apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	next  %>	
	apstrHTML = apstrHTML + "</select>月";
	apstrHTML = apstrHTML + "<select name='selDayFrom' size='1' " + apOnclickFrom + "onchange='afGetYoubiFrom();'>";
<%	for apintIdx = 1 to 31  %>		
		apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%	next  %>	apstrHTML = apstrHTML + "</select>日&nbsp;<font id='idYoubiFrom'></font>";

	if (apFlg==1){
		apstrHTML = apstrHTML + " ～" + "<BR>"
		apstrHTML = apstrHTML + "<select name='selYearTo' size='1' " + apOnclickTo + ">";
<%		for apintIdx = cint(Datepart("yyyy",agstrSysDate)) - 2 to cint(Datepart("yyyy",agstrSysDate)) + 2  %>			
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
<%		next  %>		
		apstrHTML = apstrHTML + "</select>年";
		apstrHTML = apstrHTML + "<select name='selMonthTo' size='1' " + apOnclickTo + ">";
<%		for apintIdx = 1 to 12  %>			
			apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next  %>		
		apstrHTML = apstrHTML + "</select>月";
		apstrHTML = apstrHTML + "<select name='selDayTo' size='1' onchange='afGetYoubiTo();'>";
<%		for apintIdx = 1 to 31  %>			
			apstrHTML = apstrHTML + "<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>";
<%		next  %>		
		apstrHTML = apstrHTML + "</select>日&nbsp;<font id='idYoubiTo'></font>";
	}
	
	idDate.innerHTML=apstrHTML;
	frmSearch.selYearFrom.value=<% = Datepart("yyyy",agstrSysDate)%>;
	frmSearch.selMonthFrom.selectedIndex=<% = Datepart("m",agstrSysDate)%>-1;
	frmSearch.selDayFrom.selectedIndex=<% = Datepart("d",agstrSysDate)%>-1;

	idSyainNm.innerText="";

	afGetYoubiFrom();
	
	if (apFlg==1){
		frmSearch.selYearTo.value=<% = Datepart("yyyy",agstrSysDate)%>;
		frmSearch.selDayTo.selectedIndex=<% = Datepart("d",agstrSysDate)%>-1;
		frmSearch.selMonthTo.selectedIndex=<% = Datepart("m",agstrSysDate)%>-1;
		afGetYoubiTo();
	}
	
}
//-->
</script>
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
'*  更新履歴　: 2001/12/03 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "企業マスタに必要なデータが存在しませんでした"
	case 2
		apstrMsg = "店舗マスタが登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../ger070/error.asp?errorMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
	
end sub
%>

