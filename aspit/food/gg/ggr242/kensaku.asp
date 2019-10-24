<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　	: kensaku.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示
'*  備考　　　　	:
'*  更新履歴　　	: 2010/04/01 Rev 10.4.1 SVF化 by M.Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", _
					"document.frmKensaku.TaisyoTo_Month", _
					"document.frmKensaku.TaisyoTo_Day","YoubiTo" %>
	return true;
}

//対象期間チェック
function afTaisyobiChk()
{
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
	<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>

	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
					 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>

	return true;
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

//クッキー保存
function asjSetCookie(){
		
	var xIdx;
	
	//検索条件
	for(xIdx=0; xIdx<2; xIdx++){
		if (frmKensaku.radKensakuJyoken[xIdx].checked == true){
			csSetCookie('KensakuJyoken',frmKensaku.radKensakuJyoken[xIdx].value);
		}
	}

	//部門がある場合
	if(frmKensaku.hidBumonFlg.value==1){
		//出力単位
		for(xIdx=0; xIdx<2; xIdx++){
			if (frmKensaku.radTanni[xIdx].checked == true){
				csSetCookie('RadTanni',frmKensaku.radTanni[xIdx].value);
			}
		}
	}
}

//クッキー保存値取得
function asjGetCookie(){

	//検索条件
	var xKensakuJyoken = "";
	xKensakuJyoken = csGetCookie("KensakuJyoken");
	if (xKensakuJyoken == ""){xKensakuJyoken = 0;}
	frmKensaku.radKensakuJyoken[xKensakuJyoken].checked = true;
	
	//部門がある場合
	if(frmKensaku.hidBumonFlg.value==1){
		//出力単位
		var xRadTanni = "";
		xRadTanni = csGetCookie("RadTanni");
		if (xRadTanni == ""){xRadTanni = 0;}
		frmKensaku.radTanni[xRadTanni].checked = true;
	}
}

//対象期間チェック
function afTaisyobiChk()
{
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	//年
	//対象年(From,To)大小比較チェック
	if (frmKensaku.TaisyoFrom_Year.value > frmKensaku.TaisyoTo_Year.value){
		alert("年の範囲指定が誤っています");
		frmKensaku.TaisyoFrom_Year.focus();
		return false;
	}

	//月	
	//対象年月	(From,To)大小比較チェック
	if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
		frmKensaku.TaisyoFrom_Month.focus();
		alert("月の範囲指定が誤っています");
		return false;
	}

	//日	
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
	<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>

	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
					 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>

	return true;

}

//-->
</script>

<%
Dim apFranchiserCd		'FCｻﾞｰCD(自企業)
Dim apFranchiseeData()	'FCｼﾞｰ
Dim apintSerCnt			'FCｼﾞｰ件数
Dim apSerResult			'FCｼﾞｰ検索結果
Dim apTenpoData()		'店舗
Dim apintTenpoCnt		'店舗件数
Dim apTenpoResult       '店舗検索結果
Dim agstrGatsudoFr
Dim agintBumonFlg       '部門有無(1:部門あり)
Dim agstrBumonTbl()		'部門保存配列
Dim aglngBumonCnt		'部門保存件数
Dim agstrBumonFlg       '戻り値
Dim agstrAllKigyoCd				'全抽出企業データ
Dim agstrAllKigyoTenpoCd        '全抽出店舗データ
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ

call csSetCookie
call csGetCookie

	'ﾒｲﾝ処理
	call asMain()
	'DB接続解除
	call cfCloseDatabase
	
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Rev 10.4.1 新規作成 by M.Iiduka
'************************************************************************
Dim xIdx

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	apFranchiserCd = Session("wk_ComCD")
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	'在庫ｺﾝﾄﾛｰﾙﾃﾞｰﾀ取得
	if (afGetKigyoM=false) then
		call asErrorHTML(agintError)
		exit sub
	end if
	
	'閉店店舗基準日取得
	select case cfGetKijunbi(apFranchiserCd,agstrGatsudoFr,false)
	case SQL_NG
		call asErrorHTML(99)
		exit sub
	end select
	
	'FC企業ﾏｽﾀの取得
	select case cfGetKigyoE(apFranchiserCd,agstrGatsudoFr,"",apintSerCnt,apFranchiseeData,false)
	case SQL_SUCCESS
		'全抽出企業CD格納
		agstrAllKigyoCd = ""
		For xIdx = 0 To apintSerCnt-1
			If CStr(apFranchiseeData(0,xIdx)) <> "0" Then
				If agstrAllKigyoCd <> "" Then
					agstrAllKigyoCd = agstrAllKigyoCd & ","
				End If
				agstrAllKigyoCd = agstrAllKigyoCd & CStr(apFranchiseeData(0,xIdx))
			End If
		Next
	case SQL_DATA_NONE
		call asErrorHTML(1)
		exit sub
	case SQL_NG
		call asErrorHTML(99)
		exit sub
	end select

	'店舗マスタの情報取得
	select case cfGetTenpoE(apFranchiserCd,agstrGatsudoFr,"",apintTenpoCnt,apTenpoData,false)
	case SQL_SUCCESS
		'全抽出企業CD+店舗CD格納
		agstrAllKigyoTenpoCd = ""
		For xIdx = 0 To apintTenpoCnt-1
			If CStr(apTenpoData(0,xIdx)) <> "0" Then
				If agstrAllKigyoTenpoCd <> "" Then
					agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & ","
				End If
				agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & Right("0000000" & CStr(apTenpoData(0,xIdx)),8) & Right("000" & CStr(apTenpoData(1,xIdx)),4)
			End If
		Next
		'親子ドロップダウンリスト用配列作成
		cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"								'店舗リストカウント JAVA格納配列名
		call csMoveArray(apFranchiseeData,cgintFirst)					'配列セット(企業)
		call csMoveArray(apTenpoData,cgintSecond)					    '配列セット(店舗)
		call csMakeSecondArray(0,apintSerCnt,2,3,1,2)	                'Java配列セット
	case SQL_DATA_NONE
		call asErrorHTML(2)
		exit sub
	case SQL_NG
		call asErrorHTML(99)
		exit sub
	end select
	
	'部門有無判定
	if (afGetBumon=false) then
		call asErrorHTML(agintError)
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML
	
End Sub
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
'*  更新履歴　	: 2010/04/01 Rev 10.4.1 新規作成 by M.Iiduka
'************************************************************************
Dim xSql
Dim xCount
Dim xTemp()
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = " SELECT M_在庫ｺﾝﾄﾛｰﾙ.企業CD FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD IN ( "
	xSql = xSql & "  SELECT M_店舗.企業CD FROM M_店舗 "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & "  WHERE FCｻﾞｰ企業CD=" & apFranchiserCd
	xSql = xSql & "  AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "  THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "  ELSE '9999/99/99' END)>='" & agstrGatsudoFr & "'"
	xSql = xSql & "  GROUP BY M_店舗.企業CD) "	
	xSql = xSql & "  OR 企業CD = " & apFranchiserCd & " "
	
	'検索データの取得
	apSerResult = cfMkArraySearchData(xSql,xCount,xTemp,false)		
	select case apSerResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 4
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(Err.Number,"afGetKigyoM(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggr242")
		agintError = 99
		exit function
	end select
	
	afGetKigyoM = true	'戻値セット
	
end function
%>

<%
function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門有無取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Rev 10.4.1 新規作成 by M.Iiduka
'************************************************************************
Dim apstrSql		'SQL文

	afGetBumon = false

	agintBumonFlg = 0
	'部門取得
	apstrSql = " SELECT M_部門.* "	
	apstrSql = apstrSql & "FROM (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
	apstrSql = apstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSql = apstrSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " ) M_店舗 "
	apstrSql = apstrSql & " INNER JOIN M_部門 "
	apstrSql = apstrSql & " ON M_部門.企業CD=M_店舗.企業CD "
	apstrSql = apstrSql & " AND M_部門.店舗CD=M_店舗.店舗CD "
	apstrSql = apstrSql & " WHERE M_店舗.FCｻﾞｰ企業CD=" & apFranchiserCd 
	apstrSql = apstrSql & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
	apstrSql = apstrSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
	apstrSql = apstrSql & " ELSE '9999/99/99' END)>='" & agstrGatsudoFr & "'"
	apstrSql = apstrSql & " UNION "
	apstrSql = apstrSql & " SELECT M_部門.* "	
	apstrSql = apstrSql & "FROM (SELECT M_店舗.*,M_店舗詳細.aspitデータ終了日付,M_企業修正.終了店舗表示期間 FROM M_店舗 "
	apstrSql = apstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSql = apstrSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " ) M_店舗 "
	apstrSql = apstrSql & " INNER JOIN M_部門 "
	apstrSql = apstrSql & " ON M_部門.企業CD=M_店舗.企業CD "
	apstrSql = apstrSql & " AND M_部門.店舗CD=M_店舗.店舗CD "
	apstrSql = apstrSql & "WHERE M_店舗.企業CD=" & apFranchiserCd 
	apstrSql = apstrSql & " AND (CASE WHEN M_店舗.aspitデータ終了日付<>'9999/99/99' "
	apstrSql = apstrSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_店舗.終了店舗表示期間,M_店舗.aspitデータ終了日付),111) "
	apstrSql = apstrSql & " ELSE '9999/99/99' END)>='" & agstrGatsudoFr & "'"
			   	
	agstrBumonFlg = cfMkArraySearchData(apstrSql,aglngBumonCnt,agstrBumonTbl,false)
	
	select case agstrBumonFlg
	case SQL_NG
	'ｴﾗｰ
		agintError = 99
		call csOutputLogTxt(Err.Number,"afGetBumon(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr242")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintBumonFlg = 0 '部門なし
	case SQL_SUCCESS
		agintBumonFlg = 1 '部門あり
	end select

	afGetBumon = true

End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Rev 10.4.1 新規作成 by M.Iiduka
'************************************************************************
Dim xIdx
Dim xSysDate

	xSysDate = Now
	
	cgstrSecondValueNm	= "valTenpo"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apFranchiseeData,cgintFirst)				'配列セット(企業)
	call csMoveArray(apTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apTenpoResult,apintSerCnt,2,3,1,2)	'Java配列セット

	call csChgSecondListValue

	call csOpenTenpoSubWin_select
%>
<!--HTML本文開始-->
<body onload="asjGetCookie();afGetYoubiFrom();afGetYoubiTo();csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);"
	onunload="afjWinClose();">
	<form action="../ggr240/crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	
	<!--検索条件ヘッダ-->
	<table height="100%" width="100%">
	<tr valign="middle"><td ALIGN="center">
	<table ALIGN="center" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<!--検索条件-->
	<tr height="20px">
		<td width="20%" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">検索条件</font></td>
		<td width="60%" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="radio" name="radKensakuJyoken" value="0" checked>店舗別
			<input type="radio" name="radKensakuJyoken" value="1">分類別</td>
		<td width="20%" bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="btnReset" 
			 onclick="reset();asjGetCookie();afGetYoubiFrom();afGetYoubiTo();csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);">
	<%if CInt(agintBumonFlg) = 1 then%>
	<!--出力単位-->
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">出力単位</font>
		</td>
		<td nowrap HEIGHT="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="radTanni" value="0" checked 
			    onclick="frmKensaku.radTanni.value=this.value;">店舗単位
			<input type="radio" name="radTanni" value="1" 
			    onclick="frmKensaku.radTanni.value=this.value;">部門単位</td>
		</td>
	</tr>
	<%else%>
		<input type="hidden" name="radTanni" value="0">
	<%end if%>
	<!--対象日-->
	<tr height="20px">
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">対象日</font></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<!--年From-->
			<select name="TaisyoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
<%
			for xIdx = cint(Year(xSysDate))-ZAIKO_YEARRANGE to cint(Year(xSysDate))
				if xIdx = Year(xSysDate) then	'システム年か？%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%				else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
%>
			</select>年
			
			<!--月From-->
			<select name="TaisyoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
<%
			for xIdx = 1 to  12
				if xIdx = cint(Month(xSysDate)) then	'システム月か？%>
					<option value="<%=cfZerofmt(xIdx,2)%>" selected><%=xIdx%></option>
<%				else%>
					<option value="<%=cfZerofmt(xIdx,2)%>"><%=xIdx%></option><%
				end if
			next 
%>
			</select>月
			
			<!--日From-->
			<select name="TaisyoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
<%
			for xIdx = 1 to  31
				if xIdx = cint(Day(xSysDate)) then	%>
					<option value="<%=cfZerofmt(xIdx,2)%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=cfZerofmt(xIdx,2)%>"><%=xIdx%></option><%
				end if			
			next 
%>
			</select>日&nbsp;<font id="YoubiFrom"></font>&nbsp;～
			<br>
			
			<!--年To-->
			<select name="TaisyoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
<%
			for xIdx = cint(Year(xSysDate))-ZAIKO_YEARRANGE to cint(Year(xSysDate))
				if xIdx = Year(xSysDate) then	'システム年か？%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%				else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
%>
			</select>年
			
			<!--月To-->
			<select name="TaisyoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
<%
			for xIdx = 1 to  12
				if xIdx = cint(Month(xSysDate)) then	'システム月か？%>
					<option value="<%=cfZerofmt(xIdx,2)%>" selected><%=xIdx%></option>
<%				else%>
					<option value="<%=cfZerofmt(xIdx,2)%>"><%=xIdx%></option><%
				end if
			next 
%>
			</select>月
			
			<!--日To-->
			<select name="TaisyoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
<%
			for xIdx = 1 to  31
				if xIdx = cint(Day(xSysDate)) then	%>
					<option value="<%=cfZerofmt(xIdx,2)%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=cfZerofmt(xIdx,2)%>"><%=xIdx%></option><%
				end if			
			next 
%>
			</select>日&nbsp;<font id="YoubiTo"></font>&nbsp;　
		</td></tr>
	<tr HEIGHT="20px">
	<!--企業-->
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">企業名(E)</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<select name="selKigyo" style="WIDTH:100%" 
			onchange="csChgSecondListValue(frmKensaku.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);afjWinClose();">
				<%call csMakeList(apFranchiseeData,0,1,null,false,apintSerCnt)%>
			</select></td></tr>
			<input type="hidden" name="hidkigyo">
	<tr HEIGHT="20px">
	<!--企業-->
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selTenpo" style="WIDTH:100%"></select></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="HEIGHT:20x; WIDTH:100%" 
			 onclick="if(frmKensaku.selKigyo.value=='0'){frmKensaku.hidkigyo.value='';}else{frmKensaku.hidkigyo.value=frmKensaku.selKigyo.value;};csOpenTenpoSubWin_select('frmKensaku.selTenpo',<%=apFranchiserCd%>,'<%=agstrGatsudoFr%>','',2,frmKensaku.hidkigyo.value,'',12);"  id=button1 name=button1>
		</td>
		</tr></table>
	</td></tr></table>	
		<input type="hidden" name="hidBumonFlg" value=<%=agintBumonFlg%>>
		<input type="hidden" name="hidAllKigyoCd" value="<% = agstrAllKigyoCd%>">
		<input type="hidden" name="hidAllKigyoTenpoCd" value="<% = agstrAllKigyoTenpoCd%>">
	</form>
</body>

</html>
<%
End Sub
%>


<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Rev 10.4.1 新規作成 by M.Iiduka
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../ggr240/error.asp?errorCd=<% = pErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
