<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 検索条件を表示
'*  備考            :
'*  更新履歴        : 2010/03/24 Ver 001 新規作成  by 樋野
'*					: 2012/12/20 Rev 12.12.20 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
	'グローバル変数定義
	Dim apintErrCd				'ｴﾗｰ処理ｺｰﾄﾞ
	Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
	Dim apstrKitenbi			'基点日
	Dim apstrGetsudoLastDate	'月度最終日
	Dim apblnFlgBumonExsist		'部門存在フラグ
	Dim apblnFlgDispKinKbn		'金額表示区分フラグ
	'店舗選択用データ
	Dim aparrTenpoDataTbl()
	Dim apintTenpoDataCnt
	'企業選択用データ
	Dim aparrKigyoDataTbl()
	Dim apintKigyoDataCnt
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>仕入先別順位表</title>
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示(仕入日From)
function afGetYoubiFrom()
{
	<% csGetDayname "frmSearch.ShiireFrom_Year", "frmSearch.ShiireFrom_Month", "frmSearch.ShiireFrom_Day", "YoubiFrom" %>
	return true;
}

//曜日名表示(仕入日To)
function afGetYoubiTo()
{
	<% csGetDayname "frmSearch.ShiireTo_Year", "frmSearch.ShiireTo_Month", "frmSearch.ShiireTo_Day","YoubiTo" %>
	return true;
}

// デフォルト値の設定
function asGetDefaultValue()
{
	var xIdx;
	
	// Cookieより値の取得
	var xintTani       = csGetCookie("DefaultTani");
	var xintChikukei   = csGetCookie("DefaultChikukei");
	var xintSougokei   = csGetCookie("DefaultSougokei");
	var xintMeisai     = csGetCookie("DefaultMeisai");
	var xintHyoujiCd   = csGetCookie("DefaultHyoujiCd");
	var xintKingakuKbn = csGetCookie("DefaultKingakuKbn");
	var xstrChikulbl   = new Array('地区計','業態計');
	var xintPop        = csGetCookie("DefaultPop");
	
	// 規定値
	if (xintTani       == "") {xintTani = 0};
	if (xintChikukei   == "") {xintChikukei = 0};
 	if (xintSougokei   == "") {xintSougokei = 0};
 	if (xintMeisai     == "") {xintMeisai = 0};
	if (xintKingakuKbn == "") {xintKingakuKbn = 0};
	if (xintHyoujiCd   == "") {xintHyoujiCd = 0};
	if (xintPop        == "") {xintPop = 0};
	
	// 取得値の設定(コントロールが存在しない場合は実行しない)
	// 出力単位
	if (frmSearch.radTani != undefined) {
		frmSearch.radTani[parseInt(xintTani)].checked = true;
		frmSearch.hidTani.value = xintTani;
		if (xintTani == 1) {idChikukei.innerText = '業態計';}
	}
	// 明細
	if (frmSearch.rdoMeisai != undefined) {
		for (xIdx = 0; xIdx < frmSearch.rdoMeisai.length; xIdx++) {
			if (frmSearch.rdoMeisai[xIdx].value == xintMeisai) {
				frmSearch.rdoMeisai[xIdx].checked = true;
			}
		}
		frmSearch.hidMeisai.value = xintMeisai;
	}
	// 地区計
	if (frmSearch.rdoChiku != undefined) {
		frmSearch.rdoChiku[parseInt(xintChikukei)].checked = true;
		frmSearch.hidChiku.value = xintChikukei;
	} else {
		frmSearch.hidChiku.value = 1;
	}
	// 総合計
	if (frmSearch.rdoGokei != undefined) {
		for (xIdx = 0; xIdx < frmSearch.rdoGokei.length; xIdx++) {
			if (frmSearch.rdoGokei[xIdx].value == xintSougokei) {
				frmSearch.rdoGokei[xIdx].checked = true;
				frmSearch.hidGokei.value = xintSougokei;
			}
		}
	}
	//優先出力コード
	if (frmSearch.rdoHyoujiCd != undefined) {
		frmSearch.rdoHyoujiCd[parseInt(xintHyoujiCd)].checked = true;
		frmSearch.hidHyoujiCd.value = xintHyoujiCd;
	}
	//金額表示区分
	if (frmSearch.rdoKingakuKbn != undefined) {
		frmSearch.rdoKingakuKbn[parseInt(xintKingakuKbn)].checked = true;
		frmSearch.hidKingakuKbn.value = xintKingakuKbn;
	}
	// ポップアップ確認
	if (frmSearch.chkPop != undefined) {
		if (xintPop == 0) {	
			frmSearch.chkPop.checked = false;
			frmSearch.chkPop.value = xintPop;
			frmSearch.hidPop.value=0;
		} else {
			frmSearch.chkPop.checked = true;
			frmSearch.chkPop.value = xintPop;
			frmSearch.hidPop.value=1;
		} 
	}
}

//プレビューボタン押下時チェック処理
function afPreview_Chk()
{
	//仕入日(From,To)妥当チェック
	<% csChkDate "frmSearch.ShiireFrom_Year", "frmSearch.ShiireFrom_Month", "frmSearch.ShiireFrom_Day" %>
	<% csChkDate "frmSearch.ShiireTo_Year"  , "frmSearch.ShiireTo_Month"  , "frmSearch.ShiireTo_Day" %>
	
	//仕入日(From,To)大小比較チェック
	<% csDatecompare "frmSearch.ShiireFrom_Year", "frmSearch.ShiireFrom_Month", "frmSearch.ShiireFrom_Day", _
					 "frmSearch.ShiireTo_Year"  , "frmSearch.ShiireTo_Month"  , "frmSearch.ShiireTo_Day" %>
	
	//店舗指定チェック
	if (frmSearch.selTenpoList != undefined) {
		var xintCnt;
		xintCnt = 0;
		if (frmSearch.selTenpoList.value=='NOSELECT'){
			xintCnt = frmSearch.selTenpoList.length;
		} else {
			for(var i=1;i<=frmSearch.selTenpoList.length-1;i++){
				if (frmSearch.selTenpoList[i].selected){
					xintCnt = xintCnt + 1;
				}
			}
		}
		if (xintCnt==0){
			alert("店舗名を選択してください");
			return false;
		}
	}
	
	// 設定値の取得
	var xintTani       = frmSearch.hidTani.value;
	var xintChikukei   = frmSearch.hidChiku.value;
	var xintSougokei   = frmSearch.hidGokei.value;
	var xintMeisai     = frmSearch.hidMeisai.value;
	var xintKingakuKbn = frmSearch.hidKingakuKbn.value;
	var xintHyoujiCd   = frmSearch.hidHyoujiCd.value;
	var xintPop       = frmSearch.hidPop.value;
	if ((xintSougokei == 3) && (xintChikukei == 1) && (xintMeisai == 3))
	{
		alert("表示単位は全て無は選択できません");
		return false;
	}
	
	// Cookieに値の設定
	csSetCookie("DefaultTani"      , xintTani);
	csSetCookie("DefaultChikukei"  , xintChikukei);
	csSetCookie("DefaultSougokei"  , xintSougokei);
	csSetCookie("DefaultMeisai"    , xintMeisai);
	csSetCookie("DefaultHyoujiCd"  , xintHyoujiCd);
	csSetCookie("DefaultKingakuKbn", xintKingakuKbn);
	csSetCookie("DefaultPop"       , xintPop);
	
	return true;
}

// 入力リセットボタン押下処理
function afReset()
{
	frmSearch.reset();
	afGetYoubiFrom();
	afGetYoubiTo();
	asGetDefaultValue();
	asChgRdoGokei(0);
	afjWinClose();
}

//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vOwnerKigyoCd, vKitenbi)
{
	afjWinClose();
	var jKigyouCd = frmSearch.selKigyo.options[frmSearch.selKigyo.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = '';
	}
	csOpenTenpoSubWinS_multiChk('frmSearch.selTenpoList', vOwnerKigyoCd, vKitenbi, 9, 2, jKigyouCd, undefined, 12)
}


//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

// 店舗セレクトボックスを『選択なし』のみ選択状態にする
function asTenpoListNoSelect()
{
	var i
	for (i = 0; i < frmSearch.selTenpoList.length - 1; i++) {
		if (frmSearch.selTenpoList.options[i].value == "NOSELECT") {
			frmSearch.selTenpoList.options[i].selected = true;
		} else {
			frmSearch.selTenpoList.options[i].selected = false;
		}
	}
}

// 合計ラジオボタンの使用可不可を制御する
function asChgRdoGokei(vSelKigyoCd)
{
	if (vSelKigyoCd == 0) {
		frmSearch.rdoGokei[1].disabled = false;
		frmSearch.rdoGokei[2].disabled = false;
	} else {
		if ((frmSearch.rdoGokei[1].checked == true) || (frmSearch.rdoGokei[2].checked == true)) {
			frmSearch.rdoGokei[0].checked = true;
			frmSearch.hidGokei.value = 0;
		}
		frmSearch.rdoGokei[1].disabled = true;
		frmSearch.rdoGokei[2].disabled = true;
	}
}

// ポップアップ確認処理
function afPopChk()
{	
	// ポップアップ確認
	if (frmSearch.hidPop.value==1){
		return false;
	}
	return true;
}

-->
</script>
</head>

<%
	'店舗検索ウィンドウ関数の呼出
	Call csOpenTenpoSubWinS_multiChk
	
	'親子セレクトボックス関数の呼出
	Call csChgSecondListValue
	
	'クッキー操作関数の呼出
	Call csGetCookie
	Call csSetCookie
	
	'主処理
	Call asMain()
%>

<%	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2010/03/24 Ver 001 版数を001とする  by 樋野
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'Session変数取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintErrCd = 99
		Call asErrorHTML()
		Exit Sub
	End If

	'月度初日、月度最終日取得
	If Not afGet_Kessan() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If

	'金額表示区分取得
	If Not afGetKinKbn() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'企業情報取得	
	If Not afGetKigyoM() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'M_店舗を検索し、データを配列に格納
	If Not afGet_TenpoM() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'部門存在チェック
	If Not afGet_BumonM() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'画面出力
	Call asMakeHTML

	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>


<%
Function afGet_Kessan()
'************************************************************************
'*  関数名      : Function afGet_Kessan()
'*  版数        : 002
'*  機能概要    : 月度初日、月度最終日取得
'*  引数        : 無し
'*  戻り値      : True:成功  False:失敗
'*  備考        : 
'*  更新履歴    : 2010/03/24 Ver 001 版数を001とする  by 樋野
'************************************************************************
	Dim xSql
	Dim xstrTemp()
	Dim xintTemp
	Dim xstrMonth
	Dim xstrSysDate
	
	afGet_Kessan = False
	
	xstrSysDate = Left(cfSetDatetime(), 10)
	
	'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aplngLogonKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xintTemp,xstrTemp,false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGet_Kessan(list.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr082")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			exit Function
	End Select
	
	Call csGetGetudo(xstrSysDate, xstrTemp(0,0), xstrTemp(1,0), xstrMonth)
	Call csGetGetudoDate(xstrMonth, xstrTemp(0,0), xstrTemp(1,0), apstrKitenbi, apstrGetsudoLastDate)
	
	'正常終了
	afGet_Kessan = True
	
End Function
%>


<%
Function afGetKinKbn()
'************************************************************************
'*  関数名　　: Function afGetKinKbn() 
'*  版数　　　: 001
'*  機能概要　: 金額表示区分を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/24 Ver 001 版数を001とする by 樋野
'************************************************************************
	Dim xSql
	Dim xstrTemp

	afGetKinKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断
	xSql = ""
	xSql = xSql & "SELECT FC区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "   AND FC区分 =  '1'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xstrTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKinKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr082")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apblnFlgDispKinKbn = False
		Case SQL_SUCCESS
			apblnFlgDispKinKbn = True
	End Select
	
	'正常終了
	afGetKinKbn = True
	
End Function
%>


<%
Function afGetKigyoM()
'************************************************************************
'*  関数名　　	: Function afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True:成功  False:失敗
'*  備考　　　	: FCｼﾞｰ企業を検索
'*  更新履歴　  : 2010/03/24 Rev 10.3.24 新規作成  by 樋野
'************************************************************************
	
	afGetKigyoM = False
	
	'企業配列取得
	Select Case cfGetKigyoE(aplngLogonKigyoCd, apstrKitenbi, 0, apintKigyoDataCnt, aparrKigyoDataTbl, false)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr082")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 1
			Exit Function
	End Select
	
	'正常終了
	afGetKigyoM = true

End Function
%>

<%
Function afGet_TenpoM()
'************************************************************************
'*  関数名      : Function afGet_TenpoM()
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True:成功  False:失敗
'*  備考        : 
'*  更新履歴    : 2010/03/24 Ver 001 版数を001とする  by 樋野
'************************************************************************
	Dim xIdx
	
	afGet_TenpoM = False
	
	'店舗配列取得
	Select Case cfGetTenpoE(aplngLogonKigyoCd, apstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number,"afGet_TenpoM(list.asp):店舗配列取得エラー" & err.Description & ")", "Error", "gsr082")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 3
			Exit Function
	End Select
	
	'企業 - 店舗セレクトボックスの関連を作成	
	cgstrSecondValueNm	= "valTenpo"								'リストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm   = "txtTenpo"								'リストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'リストカウント JavaScript格納配列名
	Call csMoveArray(aparrKigyoDataTbl,cgintFirst)					'配列セット(第１コンボボックス用：企業)
	Call csMoveArray(aparrTenpoDataTbl,cgintSecond)					'配列セット(第２コンボボックス用：店舗)
	Call csMakeSecondArray(SQL_SUCCESS,apintKigyoDataCnt,2,3,1,2)	'JavaScript配列セット
	
	'正常終了
	afGet_TenpoM = True
		
End Function
%>

<%
Function afGet_BumonM()
'************************************************************************
'*  関数名      : Function afGet_BumonM()
'*  版数        : 001
'*  機能概要    : 部門マスタ存在チェック
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : 2003/10/02 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGet_BumonM = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 部門CD"
	xSql = xSql & "  FROM M_部門 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_部門.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND M_部門.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " WHERE (   M_店舗.企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "        OR FCｻﾞｰ企業CD   = " & aplngLogonKigyoCd
	xSql = xSql & "       )"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGet_BumonM(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr081")
			Exit Function
		Case SQL_DATA_NONE
			apblnFlgBumonExsist = False
		Case SQL_SUCCESS
			apblnFlgBumonExsist = True
	End Select
	
	'正常終了
	afGet_BumonM = True
	
End Function
%>

<%
Sub asMakeHTML
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2010/03/24 Ver 001 版数を001とする  by 樋野
'*				: 2012/12/20 Rev 12.12.20 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
	Dim xIdx
	Dim xChgSelTenpo
	Dim xWidth1
	Dim xWidth2
	Dim xWidth3
	Dim xWidth4
	Dim xWidth5
	Dim xintY_Start	'選択可能年(開始)
	Dim xintY_End	'選択可能年(終了)
	Dim xintY_From	'仕入年From
	Dim xintM_From	'仕入月From
	Dim xintD_From	'仕入日From
	Dim xintY_To	'仕入年To
	Dim xintM_To	'仕入月To
	Dim xintD_To	'仕入日To
	
	'年算出
	xintY_Start = DatePart("yyyy", DateAdd("yyyy", -2, Now))
	xintY_End   = DatePart("yyyy", DateAdd("yyyy", 2, Now))
	xintY_From  = CInt(Left(apstrKitenbi, 4))
	xintM_From  = CInt(Mid(apstrKitenbi, 6, 2))
	xintD_From  = CInt(Right(apstrKitenbi, 2))
	xintY_To    = CInt(Left(apstrGetsudoLastDate, 4))
	xintM_To    = CInt(Mid(apstrGetsudoLastDate, 6, 2))
	xintD_To    = CInt(Right(apstrGetsudoLastDate, 2))
	
	'セレクトボックス自動生成処理を設定
	xChgSelTenpo = "csChgSecondListValue(frmSearch.selTenpoList, frmSearch.selKigyo.selectedIndex, null, false, true, valTenpo, txtTenpo, cntTenpo);"
	
	'表の横幅を設定
	xWidth1 = 90
	xWidth2 = 100
	xWidth3 = 60
	xWidth4 = 160
	xWidth5 = 90
	
%>	
<body onload="afGetYoubiFrom();afGetYoubiTo();asGetDefaultValue();frmSearch.ShiireFrom_Year.focus();asChgRdoGokei(0);<%= xChgSelTenpo%>" onunload="afjWinClose();">
<center>
<form action="../gsr080/meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table width="<%= xWidth1+xWidth2+xWidth3+xWidth4+xWidth5%>px" border="1" CELLSPACING="1" CELLPADDING="0"  BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<%'----- 仕入日 -----%>
	<tr height="40px">
		<td nowrap width="<%= xWidth1%>px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">仕入日</font>
		</td>
		<td nowrap width="<%= xWidth2+xWidth3+xWidth4+xWidth5%>px" colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>">
			<select size="1" name="ShiireFrom_Year" style="height:20px; width:55px" onChange="afGetYoubiFrom()">
				<%For xIdx = xintY_Start To xintY_End%>
				<option value="<%= xIdx%>" <%If xIdx = xintY_From Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>年
			<select size="1" name="ShiireFrom_Month" style="height:20px; width:40px" onChange="afGetYoubiFrom()">
				<%For xIdx = 1 To 12%>
				<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintM_From Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>月
			<select size="1" name="ShiireFrom_Day" style="height:20px; width:40px" onChange="afGetYoubiFrom()">
				<%For xIdx = 1 To 31%>
				<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintD_From Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>日
			<font id="YoubiFrom"></font>&nbsp;～
			<br>
			<select size="1" name="ShiireTo_Year" style="height:20px; width:55px" onChange="afGetYoubiTo()">
				<%For xIdx = xintY_Start To xintY_End%>
				<option value="<%= xIdx%>" <%If xIdx = xintY_To Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>年
			<select size="1" name="ShiireTo_Month" style="height:20px; width:40px" onChange="afGetYoubiTo()">
				<%For xIdx = 1 To 12%>
				<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintM_To Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>月
			<select size="1" name="ShiireTo_Day" style="height:20px; width:40px" onChange="afGetYoubiTo()">
				<%For xIdx = 1 To 31%>
				<option value="<%= Right("0" & xIdx, 2)%>" <%If xIdx = xintD_To Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>日
			<font id="YoubiTo"></font>
		</td>
	</tr>
	<%'----- 出力単位(hidTani = 0:地区計 1:業態計) -----%>
	<input type="hidden" name="hidTani" value="0">
	<tr>
		<td nowrap width="<%= xWidth1%>px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">出力単位</font>
		</td>
		<td nowrap width="<%= xWidth2+xWidth3%>px" colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" style="border-right:none">
			<input type="radio" name="radTani" value="0" onclick="frmSearch.hidTani.value='0';idChikukei.innerText='地区計'" checked>地区別
			<input type="radio" name="radTani" value="1" onclick="frmSearch.hidTani.value='1';idChikukei.innerText='業態計'">業態別
		</td>
		<td nowrap width="<%= xWidth4%>px" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" style="border-left:none">&nbsp;</td>
		<td nowrap width="<%= xWidth5%>px" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="width:100%" name="btnReset" onclick="afReset();<%= xChgSelTenpo%>frmSearch.ShiireFrom_Year.focus();">
		</td>
	</tr>
	<%'----- 明細(hidMeisai = 0:店舗 1:部門 2:店舗/部門 3:無) -----%>
	<input type="hidden" name="hidMeisai" value="0">
	<tr>
		<td nowrap width="<%= xWidth1%>px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">明細<%If apblnFlgBumonExsist Then Response.Write("単位") End If%></font>
		</td>
		<td nowrap width="<%= xWidth2+xWidth3+xWidth4+xWidth5%>px" colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>">
			<input type="radio" name="rdoMeisai" onclick="frmSearch.hidMeisai.value='0';" value="0" checked>店舗
			<%If apblnFlgBumonExsist Then%>
			<input type="radio" name="rdoMeisai" onclick="frmSearch.hidMeisai.value='1';" value="1">部門
			<input type="radio" name="rdoMeisai" onclick="frmSearch.hidMeisai.value='2';" value="2">店舗/部門
			<%End If%>
			<input type="radio" name="rdoMeisai" onclick="frmSearch.hidMeisai.value='3';" value="3">無
		</td>
	</tr>
	<%'----- 地区(業態)計/総合計(hidChiku = 0:有 1:無, hidGokei = 0:企業 2:企業/総合計 1:総合計 3:無) -----%>
	<input type="hidden" name="hidChiku" value="0">
	<input type="hidden" name="hidGokei" value="0">
	<tr>
		<td nowrap width="<%= xWidth1%>px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white" id="idChikukei">地区計</font>
		</td>
		<td nowrap width="<%= xWidth2%>px" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>">
			<input type="radio" name="rdoChiku" onclick="frmSearch.hidChiku.value='0';" value="0" checked>有
			<input type="radio" name="rdoChiku" onclick="frmSearch.hidChiku.value='1';" value="1">無
		</td>
		<td nowrap width="<%= xWidth3%>px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">合計</font>
		</td>
		<td nowrap width="<%= xWidth4+xWidth5%>px" colspan="2" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>">
			<input type="radio" name="rdoGokei" onclick="frmSearch.hidGokei.value='0';" value="0" checked>企業
			<input type="radio" name="rdoGokei" onclick="frmSearch.hidGokei.value='2';" value="2">企業/総合計
			<input type="radio" name="rdoGokei" onclick="frmSearch.hidGokei.value='1';" value="1">総合計
			<input type="radio" name="rdoGokei" onclick="frmSearch.hidGokei.value='3';" value="3">無
		</td>
	</tr>
	<%'----- 優先出力コード(hidHyoujiCd = 0:仕入先コード 1:自社仕入先コード) -----%>
	<input type="hidden" name="hidHyoujiCd" value="1">
	<tr>
		<td nowrap width="<%= xWidth1%>px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">優先出力コード</font>
		</td>
		<td nowrap width="<%= xWidth2+xWidth3+xWidth4+xWidth5%>px" colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoHyoujiCd" onclick="frmSearch.hidHyoujiCd.value='0';" checked>仕入先コード
			<input type="radio" value="1" name="rdoHyoujiCd" onclick="frmSearch.hidHyoujiCd.value='1';">自社仕入先コード
		</td>
	</tr>
	<%'----- 金額表示区分(hidKingakuKbn = 0:本部仕入金額 1:店舗仕入金額) -----%>
	<input type="hidden" name="hidKingakuKbn" value="0">
	<%If apblnFlgDispKinKbn Then%>
	<tr>
		<td nowrap width="<%= xWidth1%>px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">金額表示区分</font>
		</td>
		<td nowrap width="<%= xWidth2+xWidth3+xWidth4+xWidth5%>px" colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoKingakuKbn" onclick="frmSearch.hidKingakuKbn.value='0';" checked>本部仕入金額
			<input type="radio" value="1" name="rdoKingakuKbn" onclick="frmSearch.hidKingakuKbn.value='1';">店舗仕入金額
		</td>
	</tr>
	<%End If%>
	<%'----- 企業選択(selKigyo = 0:選択なし それ以外:選択企業CD) -----%>	
	<tr height="25px">
		<td nowrap width="<%= xWidth1%>px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">企業名(E)</font>
		</td>
		<td nowrap width="<%= xWidth2+xWidth3+xWidth4+xWidth5%>px" colspan="4" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>">
		<select size="1" name="selKigyo" style="width:100%" align="left" onchange="<%= xChgSelTenpo%>afjWinClose();asTenpoListNoSelect();asChgRdoGokei(this.value);">
			<%Call csMakeList(aparrKigyoDataTbl, 0, 1, Null, False, apintKigyoDataCnt)%>
		</select>
		</td>
	</tr>
	<%'----- 店舗選択(selTenpoList = NOSELECT:選択なし それ以外:選択店舗CD) -----%>	
	<tr>
		<td nowrap width="<%= xWidth1%>px" BGCOLOR="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">店舗名</font>
		</td>
		<td nowrap width="<%= xWidth2+xWidth3+xWidth4%>px" colspan="3" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>">
			<select size="3" name="selTenpoList" style="width:100%" align="left" multiple>
				<option selected value="NOSELECT">選択無し</option>
			</select>
		</td>
		<td nowrap width="<%= xWidth5%>px" BGCOLOR="<% = PURCHASE_TABLE_FIELD %>">
			<input type="button" style="width:100%" name="btnTenpo" value="店舗検索" onclick="asOnClickSearchTenpo(<%= aplngLogonKigyoCd%>,'<%=apstrKitenbi%>');">
		</td>
	</tr>
	<%'----- 出力方法(hidPop = 0:通常 1:ポップアップ) -----%>	
	<input type="hidden" name="hidPop" value="0">
	<tr>
		<td nowrap WIDTH="90px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
			<font color="white">出力方法</font>
		</td>
		<td nowrap WIDTH="250px" colspan="4" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<label for="chkPop_0">
				<input type="checkbox" name="chkPop" id="chkPop_0" onclick="if(chkPop.checked==true){frmSearch.hidPop.value=1}else{frmSearch.hidPop.value=0};">ポップアップ
			</label>
		</td>
	</tr>
	</table>
</form>
</center>
</body>
</html>
<%
End Sub
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : asErrorHTML()
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pErr:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 田中
'************************************************************************

%>
<script language="JavaScript">
<!--
function afDATA_NONE_HTML()
{
	top.location.href = "../gsr080/error.asp?errorCd=<% = apintErrCd%>";
}
-->
</script>
<body onload="afDATA_NONE_HTML();">
</body>
</html>
<%
End Sub
%>
