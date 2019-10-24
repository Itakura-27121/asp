<%@ Language=VBScript %>
<% Option Explicit %>
<%

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/07/02 Rev 8.7.2 新規作成  by M.Iiduka
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajSettei(){

}
//表示件数セット
function asSetDispCnt()
{
	csSetCookie("DefaultKensu",frmSearch.selKensu.value);
}
//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=10;
		}		
	frmSearch.selKensu.value=apintKensu;
}

//-->
</script>
<%
Dim apstrShiireData()		'企業仕入先マスタデータ
Dim aplngShiireCnt			'店舗データ総数
Dim apstrDBunruiData()		'食材大分類マスタデータ
Dim aplngDBunruiCnt			'食材大分類データ総数
Dim apstrTBunruiData()		'食材中分類マスタデータ
Dim aplngTBunruiCnt			'食材中分類データ総数
Dim apstrTanniData()		'単位マスタデータ
Dim aplngTanniCnt			'単位データ総数
	
Dim aglngKigyoCd			'引継企業コード
dim agstrUserId				'引継ﾕｰｻﾞID
Dim aglngHyojiKensu			'検索結果表示件数
Dim agstrFrom				'検索FROM
Dim agstrTo					'検索To
Dim aglngShiiresakiCd		'仕入先コード	

Const CON_DEBUG=""
	
	call csGetCookie
	call csSetCookie
	
	'メイン
	call Main
	'DB接続解除
	call cfCloseDatabase

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(list.asp)" & err.Description, "Error","gmf350")
		exit sub
	end if

	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")

	'仕入先マスタを検索し、データを配列に格納
	if afSelect_ShiireM() = false then exit sub
	
	'食材大分類マスタを検索し、データを配列に格納
	if afSelect_DBunruiM() = false then exit sub
	
	'食材大分類マスタを検索し、データを配列に格納
	if afSelect_TBunruiM() = false then exit sub
	
	'単位マスタを検索し、データを配列に格納
	if afSelect_TanniM() = false then exit sub
	
%>
<center>
<body onload="ajSettei();asSetKensu();csChgSecondListValue(frmSearch.selTBunruiList,0,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);">

	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table align="center" width="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%	'検索結果表示件数%>
	<tr height="25px">
		<td NOWRAP WIDTH="100px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font></td>
		<td NOWRAP WIDTH="200px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
				<option value=50>50</option>
				<option value=100>100</option>
			</select>件</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
			<input type="button" value="入力リセット" style="WIDTH: 90px" id="reset1" name="resClear" 
			onclick="reset();ajSettei();asSetKensu();csChgSecondListValue(frmSearch.selTBunruiList,0,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);"></td></tr>
	<tr height="25px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">検索条件</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="radSettei" value="9" checked onclick="ajSettei();">全て
			<input type="radio" name="radSettei" value="0" onclick="ajSettei();">設定無し
			<input type="radio" name="radSettei" value="1" onclick="ajSettei();">設定有り</td></tr>
	<tr height="25px" id="idShiire">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入先名</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select id="selShiireList" name="selShiireList" style="width:100%">
			<%call csMakeList(apstrShiireData,0,1,null,true,aplngShiireCnt)%>
			</select></td></tr>
	<tr height="25px" id="idDBunrui">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">食材大分類</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select id="selDBunruiList" name="selDBunruiList" style="width:100%"
				onchange="csChgSecondListValue(frmSearch.selTBunruiList,this.selectedIndex,null,true,true,valTyubunrui,txtTyubunrui,cntTyubunrui);">
			<%call csMakeList(apstrDBunruiData,0,1,0,true,aplngDBunruiCnt)%>
			</select></td></tr>
	<tr height="25px" id="idTBunrui">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">食材中分類</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select id="selTBunruiList" name="selTBunruiList" style="width:100%">
			<%call csMakeList(apstrTBunruiData,0,1,0,true,aplngTBunruiCnt)%>
			</select></td></tr>
	<tr height="25px" id="idShokuzaiCd">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">企業食材コード</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<INPUT TYPE="TEXT" NAME="txtShokuzaiCdFrom" style="width:100px; text-align:right" maxlength="13">　～　
			<INPUT TYPE="TEXT" NAME="txtShokuzaiCdTo"  style="width:100px; text-align:right" maxlength="13"></td>
	</tr>
    <tr height="25px" id="idShokuzaiNm">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">企業食材名称</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			＊<INPUT TYPE="TEXT" NAME="txtShokuzaiNm" style="width:350px; text-align:left" maxlength="25">＊</td>
	</tr>
	<tr height="25px" id="idTanni">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">単位</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select id="selTanniList" name="selTanniList" style="width:100%">
			<%call csMakeList(apstrTanniData,0,1,null,true,aplngTanniCnt)%>
			</select></td></tr>
	<tr>
	</table>
	
	</form>
	</center>
</body>
</html>
<%
end sub
%>

<%
function afSelect_ShiireM()
'************************************************************************
'*  関数名　　: Sub afSelect_ShiireM() 
'*  版数　　　: 001
'*  機能概要　: 仕入先マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/07/02 Rev 8.7.2 新規作成  by M.Iiduka
'************************************************************************

	afSelect_ShiireM = false

	'HTML作成		
	xStr = "SELECT 仕入先CD,仕入先略称 FROM M_企業仕入先 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd  
	xStr = xStr & " ORDER BY 仕入先CD"

	'検索データの取得
	select case cfMkArraySearchData(xStr,aplngShiireCnt,apstrShiireData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afSelect_ShiireM(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff50")
		call asErrorHTML(SQL_NG)
		exit function
	end select

	afSelect_ShiireM = true
	
end function
%>

<%
function afSelect_DBunruiM()
'************************************************************************
'*  関数名　　: Sub afSelect_ShiireM() 
'*  版数　　　: 001
'*  機能概要　: 食材大分類マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/07/02 Rev 8.7.2 新規作成  by M.Iiduka
'************************************************************************

	afSelect_DBunruiM = false

	'HTML作成		
	xStr = "SELECT 大分類CD,大分類名称 FROM M_大分類 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd  
	xStr = xStr & " ORDER BY 大分類CD"

	'検索データの取得
	select case cfMkArraySearchData(xStr,aplngDBunruiCnt,apstrDBunruiData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afSelect_DBunruiM(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff50")	
		call asErrorHTML(SQL_NG)
		exit function
	end select

	afSelect_DBunruiM = true
	
end function
%>

<%
function afSelect_TBunruiM()
'************************************************************************
'*  関数名　　: Sub afSelect_TBunruiM() 
'*  版数　　　: 001
'*  機能概要　: 食材中分類マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/07/02 Rev 8.7.2 新規作成  by M.Iiduka
'************************************************************************
Dim xResult

	afSelect_TBunruiM = false

	'HTML作成		
	xStr = "SELECT 大分類CD,中分類CD,中分類名称 FROM M_中分類 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd  
	xStr = xStr & " ORDER BY 大分類CD,中分類CD"

	'検索データの取得
	xResult=cfMkArraySearchData(xStr,aplngTBunruiCnt,apstrTBunruiData,false)
	select case xResult
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afSelect_TBunruiM(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff50")
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	' 大分類と中分類で親子関係を作成
	cgstrSecondValueNm = "valTyubunrui"
	cgstrSecondTextNm  = "txtTyubunrui"
	cgstrSecondCountNm = "cntTyubunrui"
	Call csMoveArray(apstrDBunruiData, cgintFirst)
	Call csMoveArray(apstrTBunruiData, cgintSecond)
	Call csMakeSecondArray(xResult, aplngDBunruiCnt, 0, 0, 1, 2)
	Call csChgSecondListValue

	afSelect_TBunruiM = true
	
end function
%>

<%
function afSelect_TanniM()
'************************************************************************
'*  関数名　　: Sub afSelect_TanniM() 
'*  版数　　　: 001
'*  機能概要　: 単位マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/07/02 Rev 8.7.2 新規作成  by M.Iiduka
'************************************************************************

	afSelect_TanniM = false

	'HTML作成		
	xStr = "SELECT 単位CD,単位名称 FROM M_単位 "
	xStr = xStr & " ORDER BY 単位CD"

	'検索データの取得
	select case cfMkArraySearchData(xStr,aplngTanniCnt,apstrTanniData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afSelect_TanniM(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff50")
		call asErrorHTML(SQL_NG)
		exit function
	end select

	afSelect_TanniM = true
	
end function
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　	  : 2008/07/07 Rev 8.7.2 新規作成  by M.Iiduka
'************************************************************************
Dim xMsg

	select case cint(pErr)
	case 1
		xMsg="企業仕入先マスタにデータがありませんでした"
	case 2
		xMsg="大分類マスタにデータがありませんでした"
	case 3
		xMsg="単位マスタにデータがありませんでした"
	case else
		xMsg="データベースエラー(管理者に問い合わせてください)"
	end select
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=xMsg%></strong></font>
		</td>
	</tr>
	</table>
</body>
<script language="JavaScript">
<!--
	parent.fraCommand.afDisable();
//-->
</script>
</html>
<%
end sub
%>

