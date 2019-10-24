<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　	: kensaku.asp
'*  版数　　　　	: 001
'*  機能概要　　	: ﾀｲﾄﾙ部表示
'*  備考　　　　	:
'*  更新履歴　　	: 2004/08/26 Ver 001 版数を001とする  by 山村
'*  　　　　		: 2009/07/16 Rev 9.7.16 部門別出力・分類別総合計出力対応 by M.Iiduka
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
//-->
</script>

<%
Dim apFranchiseeCd		'FCｼﾞｰCD(自企業)
Dim apFranchiserData()	'FCｻﾞｰ
Dim apintSerCnt			'FCｻﾞｰ件数
Dim apSerResult			'FCｻﾞｰ検索結果
Dim apTenpoData()		'店舗
Dim apintTenpoCnt		'店舗件数
Dim apTenpoResult       '店舗検索結果
Dim agstrGatsudoFr
Dim agintBumonFlg       '部門有無(1:部門あり)
Dim agstrBumonTbl()		'部門保存配列
Dim aglngBumonCnt		'部門保存件数
Dim agstrBumonFlg       '戻り値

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
'*  更新履歴　: 2004/08/26 Ver 001 版数を001とする  by 山村
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	apFranchiseeCd = Session("wk_ComCD")
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then exit sub
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	if Not(afGetTenpo) then exit sub
	
	'部門有無判定
	if (afGetBumon=false) then
		call asErrorHTML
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
'*  更新履歴　	: 2004/08/26 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT 0,'選択なし' FROM M_企業 WHERE 企業CD=" & apFranchiseeCd
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFranchiseeCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_企業.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apSerResult = cfMkArraySearchData(xSql,apintSerCnt,apFranchiserData,false)		
	select case apSerResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(Err.Number,"afGetKigyoM(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggr260")
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		if apintSerCnt<2 then
			call asErrorHTML(1)
			exit function
		end if
	end select
	
	afGetKigyoM = true	'戻値セット
	
end function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/08/26 Ver 001 版数を001とする  by 山村
'* 　         : 2009/07/16 Rev 9.7.16 閉店店舗非表示対応 by M.Iiduka
'************************************************************************
Dim xSql		'SQL文
Dim xTemp
Dim xTempData()
Dim xGatsudo
Dim xGatsudoTo

	afGetTenpo = false
	
	'本日月度の最終日取得(決算日より求める)
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & apFranchiseeCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggr260")
		call asErrorHTML(99)
		exit function
	end select

	call csGetGetudo(cfSetDatetime,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),agstrGatsudoFr,xGatsudoTo) '月度開始日取得

	afGetTenpo = false
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & ",M_店舗.店舗名称 FROM M_店舗"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_店舗.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " left join M_企業修正 "
	xSql = xSql & "   on  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " left join M_店舗詳細 "
	xSql = xSql & "   on  M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   and M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & apFranchiseeCd & " AND M_店舗.店舗区分=0"
	xSql = xSql & " and (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "       else '9999/99/99' end)>='" & agstrGatsudoFr & "'"
	xSql = xSql & " UNION SELECT M_店舗.企業CD,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & ",M_店舗.店舗名称 FROM M_店舗"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ" 
	xSql = xSql & " ON M_店舗.企業CD=M_在庫ｺﾝﾄﾛｰﾙ.企業CD" 
	xSql = xSql & " left join M_企業修正 "
	xSql = xSql & "   on  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " left join M_店舗詳細 "
	xSql = xSql & "   on  M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   and M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD=" & apFranchiseeCd & " AND M_店舗.店舗区分=0"
	xSql = xSql & " and (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	xSql = xSql & "       then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "       else '9999/99/99' end)>='" & agstrGatsudoFr & "'"
	xSql = xSql & " ORDER BY 1,2"

	apTenpoResult = cfMkArraySearchData(xSql,apintTenpoCnt,apTenpoData,false)
	select case apTenpoResult
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(Err.Number,"afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggr260")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(2)
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function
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
'*  更新履歴　: 2009/07/16 Rev 9.7.16 新規登録 by M.Iiduka
'************************************************************************
Dim apstrSql		'SQL文

	afGetBumon = false

	agintBumonFlg = 0
	'部門取得
	apstrSql = " SELECT * FROM M_部門 INNER JOIN"
	apstrSql = apstrSql & " (SELECT 企業CD,店舗CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFranchiseeCd & ") M_店舗 "
	apstrSql = apstrSql & " ON M_部門.企業CD=M_店舗.企業CD "
	apstrSql = apstrSql & " AND M_部門.店舗CD=M_店舗.店舗CD "
			   	
	agstrBumonFlg = cfMkArraySearchData(apstrSql,aglngBumonCnt,agstrBumonTbl,false)
	
	select case agstrBumonFlg
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afGetBumon(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr260")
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
'*  更新履歴　: 2004/08/26 Ver 001 版数を001とする  by 山村
'*  　　　　  : 2009/07/16 Rev 9.7.16 部門別出力・分類別総合計出力対応 by M.Iiduka
'************************************************************************
Dim xIdx
Dim xSysDate

	xSysDate = Now
	
	cgstrSecondValueNm	= "valTenpo"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apFranchiserData,cgintFirst)				'配列セット(企業)
	call csMoveArray(apTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apTenpoResult,apintSerCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue

	call csOpenTenpoSubWin
%>
<!--HTML本文開始-->
<body onload="asjGetCookie();afGetYoubiFrom();afGetYoubiTo();csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);"
	onunload="afjWinClose();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	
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
	<input type="hidden" name="hidBumonFlg" value=<%=agintBumonFlg%>>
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
			<font color="white">企業名(R)</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<select name="selFranchiser" style="WIDTH:100%" 
			onchange="csChgSecondListValue(frmKensaku.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);afjWinClose();">
				<%call csMakeList(apFranchiserData,0,1,null,false,apintSerCnt)%>
			</select></td></tr>
	<tr HEIGHT="20px">
	<!--企業-->
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selTenpo" style="WIDTH:100%"></select></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="HEIGHT:20x; WIDTH:100%" 
			 onclick="csOpenTenpoSubWinSFC('frmKensaku.selTenpo',<%=apFranchiseeCd%>,'<%=agstrGatsudoFr%>',frmKensaku.selFranchiser.value,1,0)"  id=button1 name=button1>
		</td>
		</tr></table>
	</td></tr></table>	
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
'*  更新履歴　: 2004/08/26 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = pErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
