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
'*  ファイル名	: list.asp
'*  版数		: 004
'*  機能概要	: 検索条件表示
'*  備考		:
'*  更新履歴	: 2005/03/17 Ver 001 版数を001とする  by yamamura 
'*				: 2005/06/21 Ver 002 発注数量出力対応  by toho大森
'*				: 2005/06/27 Ver 003 検索条件既定値クッキー対応  by toho大森
'*				: 2008/01/16 Ver 8.1.16 新環境バグ対応＊エラー画面のバグ修正 by 飯塚
'*				: 2011/04/22 Ver 11.4.22 検索条件「ﾒﾆｭｰ分類1・2」、ｶﾚﾝﾀﾞｰ表示の追加 by 高木
'*				: 2011/07/18 Ver 11.4.22 Cookie値がｾｯﾄされてないためのバグ修正(出力順変更時の表示項目) by 高木
'************************************************************************
	
	'■ 変数宣言
	Dim aplngLogonKigyoCd	'ﾛｸﾞｵﾝ企業CD
	Dim aplngLogonTenpoCd	'ﾛｸﾞｵﾝ店舗CD
	Dim apintLogonComType	'ﾛｸﾞｵﾝ企業区分(3:本部 4:店舗)
	Dim apintErrCd			'ｴﾗｰｺｰﾄﾞ
	
	Dim apintMenuBunruiHacchuKbn	'--- ﾒﾆｭｰ分類発注区分
	
	'前画面入力値
	Dim apstrSelTenpoCd			'引継店舗CD
	Dim apstrSelBumonCd			'引継部門CD
	Dim apstrSelKamokuCd		'引継科目CD
	Dim apstrSelMenuBunrui1Cd	'引継ﾒﾆｭｰ分類1CD
	Dim apstrSelMenuBunrui2Cd	'引継ﾒﾆｭｰ分類2CD
	'店舗選択用配列/件数
	Dim aparrTenpoDataTbl()
	Dim apintTenpoDataCnt
	'部門選択用配列/件数
	Dim aparrBumonDataTbl()
	Dim apintBumonDataCnt
	'科目選択用配列/件数
	Dim aparrKamokuDataTbl()
	Dim apintKamokuDataCnt
	'--- ﾒﾆｭｰ分類1選択用配列/件数
	Dim aparrMenuBunrui1DataTbl()
	Dim apintMenuBunrui1DataCnt
	'--- ﾒﾆｭｰ分類2選択用配列/件数
	Dim aparrMenuBunrui2DataTbl()
	Dim apintMenuBunrui2DataCnt
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

// 指定日チェック(プレビューボタン押下時)
function afShiteiChk()
{
	// 指定日妥当チェック
	<% csChkDate "frmSearch.selYear",  "frmSearch.selMonth", "frmSearch.selDay" %>		     
	parent.fraCommand.preview.disabled=true;
	parent.fraCommand.preview.src="../images/preview_disable.gif";
	frmSearch.submit();
}

// 曜日名表示
function afGetYoubi()
{
	<% csGetDayname "frmSearch.selYear", "frmSearch.selMonth", "frmSearch.selDay", "idYobi" %>
	return true;
}

// ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳを開く
var helpWin;
function ajOpenHelp()
{
	ajCloseWin();
	helpWin = window.open("pop.asp","HelpWin","width=600,height=180,toolbar=no,menubar=no,scrollbars=no,statusbar=no,locationbar=no,resizable=yes");
}

// ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳを閉じる
function ajCloseWin()
{
	if (helpWin==null){return true;}
	helpWin.close();
}

function ajOnMenu()
{
	frmSearch.radTani[1].disabled=false;
	frmSearch.radTani[2].disabled=true;
	frmSearch.radTani[0].checked=true;
	
	asSetTani(0);
}

function ajOnSyokuzai(){
	frmSearch.radTani[1].disabled=true;
	frmSearch.radTani[2].disabled=false;
	frmSearch.radTani[0].checked=true;

	asSetTani(0);
}
//-->
</script>
</head>

<%
	'クッキー操作関数呼び出し
	Call csGetCookie
	Call csSetCookie
	'親子セレクトボックス
	Call csChgSecondListValue
	
	'主処理
	Call asMain
%>

<%
Sub asMain()

Dim xIdx
	
	'ｾｯｼｮﾝ情報を取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngLogonTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintLogonComType = CInt(Trim(CStr(Session("wk_ComType"))))
	
	'前画面入力値を取得
	apstrSelTenpoCd = Trim(CStr(Request("hidTenpoCd")))
	If apstrSelTenpoCd = "" Then
		apstrSelTenpoCd = "0"
	End If
	apstrSelBumonCd = Trim(CStr(Request("hidBumonCd")))
	If apstrSelBumonCd = "" Then
		apstrSelBumonCd = "0"
	End If
	apstrSelKamokuCd = Trim(CStr(Request("hidKamoku")))
	If apstrSelKamokuCd = "" Then
		apstrSelKamokuCd = "0"
	End If
	'--- ﾒﾆｭｰ分類発注区分
	apintMenuBunruiHacchuKbn = Trim(CStr(Request("hidMenuBunruiHacchuKbn")))
	If apintMenuBunruiHacchuKbn = "" Then
		apintMenuBunruiHacchuKbn = "0"
	End If
	'--- ﾒﾆｭｰ分類1
	apstrSelMenuBunrui1Cd = Trim(CStr(Request("hidMenuBunrui1")))
	If apstrSelMenuBunrui1Cd = "" Or apstrSelMenuBunrui1Cd = "NOSELECT" Then
		apstrSelMenuBunrui1Cd = "0"
	End If
	'--- ﾒﾆｭｰ分類2
	apstrSelMenuBunrui2Cd = Trim(CStr(Request("hidMenuBunrui2")))
	If apstrSelMenuBunrui2Cd = "" Or apstrSelMenuBunrui2Cd = "NOSELECT" Then
		apstrSelMenuBunrui2Cd = "0"
	End If
	'先頭の0を除去
	apstrSelTenpoCd = CStr(CLng(apstrSelTenpoCd))
	apstrSelBumonCd = CStr(CLng(apstrSelBumonCd))
	apstrSelKamokuCd = CStr(CLng(apstrSelKamokuCd))
	apstrSelMenuBunrui1Cd = CStr(CLng(apstrSelMenuBunrui1Cd))	'--- ﾒﾆｭｰ分類1
	apstrSelMenuBunrui2Cd = CStr(CLng(apstrSelMenuBunrui2Cd))	'--- ﾒﾆｭｰ分類2
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(list.asp):DB接続エラー(" & err.Description & ")", "Error", "ghr200")
		apintErrCd = 99
		Call asDispHTML()
		Exit Sub
	End If
	
	'店舗マスタを検索し、データを配列に格納
	If Not afGetTenpo() Then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If

	'部門マスタを検索し、データを配列に格納
	If Not afGetBumon() Then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If
	
	'科目マスタを検索し、データを配列に格納
	If Not afGetKamoku() Then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If

	'--- ﾒﾆｭｰ分類発注区分を取得
	If Not afGetMenuBunruiHacchuKbn() then
		Call cfCloseDatabase
		Call asDispHTML()
		Exit Sub
	End If
		
	'ﾒﾆｭｰ分類マスタを検索し、データを配列に格納（ﾒﾆｭｰ分類1・2）
	For xIdx = 1 to 2
		If Not afGetMenuBunrui(xIdx) Then
			Call cfCloseDatabase
			Call asDispHTML()
			Exit Sub
		End If
	Next
	
	'HTML作成
	Call asMakeHTML
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>


<%
Function afGetTenpo()
'************************************************************************
'*  関数名		: afGetTenpo() 
'*  版数		: 001
'*  機能概要	: 検索条件部の店舗名データセット
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2005/03/17 Ver 001 版数を001とする  by 山村
'*				: 2010/04/05 Ver 002 閉店店舗対応 by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrKitenbi

	afGetTenpo = False
	
	'本部ユーザ以外の場合データ取得を行わない
	If apintLogonComType <> 3 Then
		afGetTenpo = True
		Exit Function
	End If
	
	'基準日取得
	Select Case cfGetKijunbi(aplngLogonKigyoCd, xstrKitenbi, False)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):基準日取得エラー(" & err.Description & ")", "Error", "ghr200")
			apintErrCd = 99
			Exit Function
	End Select
	
	'店舗配列取得
	Select Case cfGetTenpo(aplngLogonKigyoCd, xstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗一覧取得エラー(" & err.Description & ")", "Error", "ghr200")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 1
			Exit Function
	End Select
	
	afGetTenpo = True
	
End Function
%>


<%
Function afGetBumon()
'************************************************************************
'*  関数名　　: Function afGetBumon()
'*  版数　　　: 001
'*  機能概要　: 検索条件部の部門名データセット
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/17 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql
	Dim xResult
	
	afGetBumon = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "  FROM M_部門"
	xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd
	If apintLogonComType = 4 Then
		xSql = xSql & "   AND 店舗CD = " & aplngLogonTenpoCd
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       店舗CD"
	xSql = xSql & "     , 部門CD"
	'SQL実行
	xResult=cfMkArraySearchData(xSql, apintBumonDataCnt, aparrBumonDataTbl, False)
	Select Case xResult 
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
			apintErrCd = 99
			Exit Function
	End Select
	
	If apintLogonComType = 3 Then
		'本部起動の場合、店舗-部門を親子セレクトボックス化
		cgstrSecondValueNm	= "valBumon"						'部門リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm   = "txtBumon"						'部門リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntBumon"						'部門リスト組織上位毎カウント JAVA格納配列名
		Call csMoveArray(aparrTenpoDataTbl, cgintFirst)			'配列セット(店舗)
		Call csMoveArray(aparrBumonDataTbl, cgintSecond)			'配列セット(部門)
		Call csMakeSecondArray(xResult, apintTenpoDataCnt,0,0,1,2)	'Java配列セット
	End If

	afGetBumon = True
	
End Function
%>


<%
Function afGetKamoku()
'************************************************************************
'*  関数名　　: Function afGetKamoku()
'*  版数　　　: 001
'*  機能概要　: 検索条件部の店舗名データセット
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/17 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql
	
	afGetKamoku = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 0 科目CD"
	xSql = xSql & "     , '指定なし'"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT 科目CD"
	xSql = xSql & "     , 科目名称"
	xSql = xSql & "  FROM M_科目"
	xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "   AND 集計区分 = 0"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       科目CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKamokuDataCnt, aparrKamokuDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKamoku(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 2
			Exit Function
	End Select
	
	afGetKamoku = True
	
End Function
%>


<%
Function afGetMenuBunruiHacchuKbn()
'************************************************************************
'*  関数名　　: Function afGetMenuBunruiHacchuKbn()
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ分類別発注区分の設定を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/22 Ver 001 版数を001とする  by 高木
'************************************************************************
Dim xSql
Dim xFlg
	
	afGetMenuBunruiHacchuKbn = False
	
	'SQL作成
	xSql = ""
	xSql = xSql		& "SELECT ﾒﾆｭｰ分類別発注区分"
	xSql = xSql		&  " FROM M_発注入力項目設定"
	xSql = xSql		& " WHERE 企業CD = " & aplngLogonKigyoCd

	'SQL実行
	xFlg = cfGetSearchData(xSql,apintMenuBunruiHacchuKbn,false)
	select case xFlg
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMenuBunruiHacchuKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
''			apintErrCd = 3
''			Exit Function
			apintMenuBunruiHacchuKbn = "0"
	end select
		
	afGetMenuBunruiHacchuKbn = True
	
End Function
%>


<%
Function afGetMenuBunrui(xKbn)
'************************************************************************
'*  関数名　　: Function afGetMenuBunrui()
'*  版数　　　: 001
'*  機能概要　: 検索条件部のメニュー分類名データセット
'*  引数　　　: xKbn:ﾒﾆｭｰ分類区分
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/04/22 Ver 001 版数を001とする  by 高木
'************************************************************************
Dim xSql
Dim xArray()
Dim xCnt
	
	afGetMenuBunrui = False
	
	'SQL作成
	xSql = ""
	'--- ﾒﾆｭｰ分類別発注区分によるﾘｽﾄ項目の違い（区分=1:"合計"を表示）
	if apintMenuBunruiHacchuKbn = "1" And xKbn = "1" then
		xSql = xSql & "SELECT 0 ﾒﾆｭｰ分類CD"
		xSql = xSql &     " , '合計'"
		xSql = xSql & " UNION "
	end if
	xSql = xSql		& "SELECT ﾒﾆｭｰ分類CD"
	xSql = xSql		&     " , ﾒﾆｭｰ分類名称"
	xSql = xSql		&  " FROM M_ﾒﾆｭｰ分類"
	xSql = xSql		& " WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql		&   " AND ﾒﾆｭｰ分類区分 = " & xKbn
	xSql = xSql		& " ORDER BY ﾒﾆｭｰ分類CD"
	
	'SQL実行
	If xKbn = "1" then
		Select Case cfMkArraySearchData(xSql, apintMenuBunrui1DataCnt, aparrMenuBunrui1DataTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetMenuBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				'--- ﾒﾆｭｰ分類別発注を行う場合、ﾒﾆｭｰ分類1の設定がなければｴﾗｰ
				if apintMenuBunruiHacchuKbn = "1" then
					apintErrCd = 4
					Exit Function
				else
					apintMenuBunrui1DataCnt = "0"
				end if
		End Select
	Else
		Select Case cfMkArraySearchData(xSql, apintMenuBunrui2DataCnt, aparrMenuBunrui2DataTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetMenuBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ghr200")
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				apintMenuBunrui2DataCnt = "0"
		End Select
	End If
			
	afGetMenuBunrui = True
	
End Function
%>


<%
Sub asMakeHTML
'************************************************************************
'*  関数名　　    : asMakeHTML()
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の表示
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付
'*  更新履歴　    : 2005/03/18 Ver 001 版数を001とする  by 山村
'*  更新履歴　    : 2005/06/21 Ver 002 発注数量出力対応  by toho大森
'*  更新履歴　    : 2005/06/27 Ver 003 検索条件既定値クッキー対応  by toho大森
'*				  : 2011/04/22 Ver 11.4.22 検索条件「ﾒﾆｭｰ分類1・2」、ｶﾚﾝﾀﾞｰ表示の追加 by 高木
'************************************************************************
	Dim xNowYear 
	Dim xNowMonth
	Dim xNowDay
	Dim xIdx
	Dim xOnload

	xNowYear  = CInt(DatePart("yyyy", Now))
	xNowMonth = CInt(DatePart("m", Now))
	xNowDay   = CInt(DatePart("d", Now))
	
	xOnload = ""
	If apintLogonComType = 3 Then
		xOnload="csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex," & apstrSelBumonCd & ",true,true,valBumon,txtBumon,cntBumon);"	
	End If

%>
<!--HTML本文開始-->
<script Language="JavaScript">
<!--
//出力順セット
function asSetOrder(chkNo){
	csSetCookie("DefaultOrder",chkNo);
}
//表示項目セット
function asSetTani(chkNo){
	csSetCookie("DefaultTani",chkNo);
}
//食材CD表示セット
function asSetDisp(chkNo){
	csSetCookie("DefaultDisp",chkNo);
}
//表示数値セット
function asSetCalc(chkNo){
	csSetCookie("DefaultCalc",chkNo);
}

//デフォルト表示設定
function asGetJoken(){
	var jchkNo

	//出力順取得
	jchkNo = csGetCookie("DefaultOrder");
	if (jchkNo==""){jchkNo=0;}
	if (jchkNo==0){
		frmSearch.radOrder[0].checked=true;
		frmSearch.radTani[1].disabled=false;
		frmSearch.radTani[2].disabled=true;
		frmSearch.radTani[0].checked=true;
	}else{
		frmSearch.radOrder[1].checked=true;
		frmSearch.radTani[1].disabled=true;
		frmSearch.radTani[2].disabled=false;
		frmSearch.radTani[0].checked=true;
	}

	//表示項目取得
	jchkNo = csGetCookie("DefaultTani");
	if (jchkNo==""){jchkNo=0;}
	if (jchkNo==0){
		frmSearch.radTani[0].checked=true;
	}else if (jchkNo==1){
		frmSearch.radTani[1].checked=true;
	}else{
		frmSearch.radTani[2].checked=true;
	}

	//食材CD表示取得
	jchkNo = csGetCookie("DefaultDisp");
	if (jchkNo==""){jchkNo=0;}
	if (jchkNo==0){
		frmSearch.radDisp[0].checked=true;
	}else{
		frmSearch.radDisp[1].checked=true;
	}

	//表示数値取得
	jchkNo = csGetCookie("DefaultCalc");
	if (jchkNo==""){jchkNo=0;}
	if (jchkNo==0){
		frmSearch.radCalc[0].checked=true;
	}else{
		frmSearch.radCalc[1].checked=true;
	}
}
-->
</script>

<body onload="asGetJoken();afGetYoubi();<%=xOnload%>" onunload="ajCloseWin();">
<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none;width:350px;z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<form action="crw.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table width="350px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td width="70px" bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">出力順</font>
		</td>
		<td nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<input type="radio" name="radOrder" value="0" onchange="asSetOrder(this.value)" checked onclick="ajOnMenu();">ﾒﾆｭｰ/食材
			<input type="radio" name="radOrder" value="1" onchange="asSetOrder(this.value)" onclick="ajOnSyokuzai();">食材/ﾒﾆｭｰ
		</td>
		<td width="80px" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<input type="reset" name="btnReset" value="リセット" style="width:100%" onclick="ajOnMenu();">
		</td>
	</tr>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">表示項目</font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<input type="radio" name="radTani" value="0" onchange="asSetTani(this.value)" checked>ﾒﾆｭｰ/食材
			<input type="radio" name="radTani" value="1" onchange="asSetTani(this.value)">ﾒﾆｭｰ
			<input type="radio" name="radTani" value="2" onchange="asSetTani(this.value)" disabled>食材
		</td>
	</tr>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">食材CD表示</font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<input type="radio" name="radDisp" value="0" onchange="asSetDisp(this.value)" checked>非表示
			<input type="radio" name="radDisp" value="1" onchange="asSetDisp(this.value)">表示
		</td>
	</tr>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">表示数値</font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<input type="radio" name="radCalc" value="0" onchange="asSetCalc(this.value)" checked>計算値
			<input type="radio" name="radCalc" value="1" onchange="asSetCalc(this.value)">発注数
		</td>
	</tr>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">基点納品日</font>
		</td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
	 		<select size="1" name="selYear" id="idSelYear" style="height:20px; width:55px;" onChange="afGetYoubi();">
				<%For xIdx = (xNowYear-1) To (xNowYear+1)%>
				<option value="<%=xIdx%>" <%If xIdx = xNowYear Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>年
	 		<select size="1" name="selMonth" id="idSelMonth" style="height:20px; width:40px;" onChange="afGetYoubi();">
				<%For xIdx = 1 To 12%>
				<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xNowMonth Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>月
	 		<select size="1" name="selDay" id="idSelDate" style="height:20px; width:40px;" onChange="afGetYoubi();">
	 			<%For xIdx = 1 To 31%>
	 			<option value="<%=cfZeroFmt(xIdx,2)%>" <%If xIdx = xNowDay Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>日&nbsp;
			<font id="idYobi"></font>&nbsp;
			<!---■ｶﾚﾝﾀﾞｰ表示-->
			<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14" 
				 onclick="csSetCalender('idSelYear','idSelMonth','idSelDate','基点納品日','<%=xNowYear & "/" & xNowMonth & "/" & xNowDay %>',afGetYoubi,'<%=Clng(xNowYear-1)%>','<%=Clng(xNowYear+1)%>');" >
		</td>
	</tr>
	<%If apintLogonComType = 3 Then%>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font></td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" name="selTenpo" style="width:100%" onchange="<%=xOnload%>">
				<%Call csMakeList(aparrTenpoDataTbl, 0, 1, apstrSelTenpoCd, True, apintTenpoDataCnt)%>	
			</select>
		</td>
	</tr>
	<%Else%>
	<input type="hidden" name="selTenpo" value="<% = aplngLogonTenpoCd %>">
	<%End If%>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">部門名</font></td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" name="selBumon" style="WIDTH:100%" align="left">
			<%
			If apintLogonComType <> 3 Then
				'店舗起動時
				Call csMakeList(aparrBumonDataTbl, 1, 2, apstrSelBumonCd, True, apintBumonDataCnt)
			End If
			%>
			</select>
		</td>
	</tr>
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">科目名</font></td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" name="selKamoku" style="WIDTH:100%" align="left">
				<%Call csMakeList(aparrKamokuDataTbl, 0, 1, apstrSelKamokuCd, True, apintKamokuDataCnt)%>	
			</select>
		</td>
	</tr>
	<!--■ﾒﾆｭｰ分類1-->
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">メニュー分類1</font></td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" name="selMenuBunrui1" style="WIDTH:100%" align="left">
				<%Call csMakeList(aparrMenuBunrui1DataTbl, 0, 1, apstrSelMenuBunrui1Cd, True, apintMenuBunrui1DataCnt)%>	
			</select>
		</td>
	</tr>
	<!--■ﾒﾆｭｰ分類2-->
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
			<font color="white">メニュー分類2</font></td>
		<td colspan="2" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
			<select size="1" name="selMenuBunrui2" style="WIDTH:100%" align="left">
				<%Call csMakeList(aparrMenuBunrui2DataTbl, 0, 1, apstrSelMenuBunrui2Cd, True, apintMenuBunrui2DataCnt)%>	
			</select>
		</td>
	</tr>
	</table>

	<input type="hidden" name="hidMenuBunruiHacchuKbn" value="<% = apintMenuBunruiHacchuKbn %>">
	
</form>
<a href="javascript:ajOpenHelp();">各項目の説明はここをクリックしてください</a>
</body>
</center>
</html>
<%
End Sub
%>



<%
Sub asDispHTML()
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/17 Ver 001 版数を001とする  by 山村
'*            : 2008/01/16 Ver 8.1.16 メッセージの引渡しを修正・ by 飯塚
'************************************************************************
%>
<script language="JavaScript">
<!--
function ajErrSet()
{
	parent.location.href="error.asp?hiErr=<%= apintErrCd%>";
}
//-->
</script>
<body onload="ajErrSet();">
</body>
</html>
<%
End Sub
%>
