<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2002/05/13 Ver 001 版数を001とする  by 中本
'*  　　　　		: 2009/07/16 Rev 9.7.16 部門別出力・分類別総合計出力対応 by M.Iiduka
'*  　　　　	    : 2010/04/01 Rev 10.4.1 SVF化 by M.Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aglngTenpoCd				'店舗ｺｰﾄﾞ

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO
Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agstrNendo
Dim agstrGetudo
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

Dim agintKBN					'店舗区分
Dim agstrTenpoTbl()				'店舗保存配列
Dim aglngTenpoCnt				'店舗保存件数
Dim agstrTenpoFlg               '戻り値

Dim agintBumonFlg               '部門有無(1:部門あり)
Dim agstrBumonTbl()				'部門保存配列
Dim aglngBumonCnt				'部門保存件数
Dim agstrBumonFlg               '戻り値

Dim agintTankaKbn               '単価計算区分
Dim agstrSimeYM					'締め年月
Dim agstrDate_F					'対象期間FROM
Dim agstrDate_T					'対象期間TO
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
-->
</script>
</head>

<%
call csSetCookie
call csGetCookie

	call asMain()
	
	call csOpenTenpoSubWin()
	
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
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML(agintError)
		exit sub
	end if

	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML(agintError)
		exit sub
	end if
	
	'在庫ｺﾝﾄﾛｰﾙﾃﾞｰﾀ取得
	if (afGetZaikoControl=false) then
		call asErrorHTML(agintError)
		exit sub
	end if
	
	'部門有無判定
	if (afGetBumon=false) then
		call asErrorHTML(agintError)
		exit sub
	end if
	
	call asMakeMonth

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    dim i
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = 99
		call csOutputLogTxt(Err.Number,"afGetHiduke(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr240")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agstrKessanM = right("00" & apstrData(0,0),2) '決算月
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	agstrNendo= left(agstrGetudo,4)
	
	call csGetGetudoDate(agstrGetudo,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDateG_F,agstrDateG_T)

	afGetHiduke = true

End function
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
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 中本
'* 　         : 2009/07/16 Rev 9.7.16 閉店店舗非表示対応 by M.Iiduka
'*  　　　    : 2010/04/01 Rev 10.4.1 SVF化 by M.Iiduka
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false


	'店舗ｺｰﾄﾞが本部か店舗か判断	
	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agintKBN,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = 99
		call csOutputLogTxt(Err.Number,"afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr240")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	if agintKBN = "1" then
		'店舗配列取得
		Select Case cfGetTenpo(aglngKigyoCd, agstrDateG_F, "", aglngTenpoCnt, agstrTenpoTbl, false)
			Case SQL_NG
				Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):店舗配列取得エラー" & err.Description & ")", "Error", "ggr240")
				apintError = SQL_NG
				Exit Function
				
			Case SQL_DATA_NONE,SQL_DATA_DEL
				apintError = 2
				Exit Function
				
		End Select
	end if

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
	apstrSql = " SELECT * FROM M_部門"
	apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd
	if agintKBN <> "1" then '店舗ログイン時
		apstrSql = apstrSql & " AND 店舗CD=" & aglngTenpoCd
	end if
			   	
	agstrBumonFlg = cfMkArraySearchData(apstrSql,aglngBumonCnt,agstrBumonTbl,false)
	
	select case agstrBumonFlg
	case SQL_NG
	'ｴﾗｰ
		agintError = 99
		call csOutputLogTxt(Err.Number,"afGetBumon(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr240")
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
function afGetZaikoControl()
'************************************************************************
'*  関数名　　: function afGetZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 締め年月・単価計算区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrY
	Dim apstrM
	
	afGetZaikoControl = false 
	
	apstrSql = " SELECT 締年月,単価計算区分 FROM M_在庫ｺﾝﾄﾛｰﾙ" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = 99
		call csOutputLogTxt(Err.Number,"afGetZaikoControl(kensaku.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", "ggr240")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 4
		exit function
	case SQL_SUCCESS
	end select
	
	'締め年月
	agstrSimeYM = apstrData(0,0)
	
	'締め年月対象期間From・To
	if isnull(agstrSimeYM) or agstrSimeYM = "" then
		apstrY = Datepart("yyyy",agstrGetudo& "/01")
		apstrM = right("00" & Datepart("m",agstrGetudo& "/01"),2)
	else
		apstrY = Datepart("yyyy",Dateadd("m",2,agstrSimeYM & "/01"))
		apstrM = right("00" & Datepart("m",Dateadd("m",2,agstrSimeYM & "/01")),2)
	end if
	call csGetGetudoDate(apstrY & "/" & apstrM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	
	'単価計算区分
	agintTankaKbn = apstrData(1,0)
	
	afGetZaikoControl = true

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
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 中本
'*  　　　　  : 2009/07/16 Rev 9.7.16 部門別出力・分類別総合計出力対応 by M.Iiduka
'************************************************************************
%>
	<!--HTML本文開始-->
	<body onload="asjGetCookie();afInnerHTML();" onunload="afjWinClose();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	
	<!--検索条件ヘッダ-->
<table height="100%" width="100%">
<tr valign="middle"><td ALIGN="center">
	<table ALIGN="center" WIDTH="95%" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<%if agintKBN = "1" then%>	
		<%'検索条件%>	
		<tr>
			<td width="20%" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">検索条件</font>
			</td>
			<td nowrap width="60%" HEIGHT="20px" bgcolor="<% = GG_TABLE_FIELD %>">
				<input type="radio" name="radKensakuJyoken" value="0" checked 
				    onclick="frmKensaku.radKensakuJyoken.value=this.value;">店舗別
				<input type="radio" name="radKensakuJyoken" value="1" 
				    onclick="frmKensaku.radKensakuJyoken.value=this.value;">分類別</td>
			</td>
			<td width="20%" bgcolor="<% = GG_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="btnReset" 
			onclick="reset();asjGetCookie();afInnerHTML();">
			</td>
		</tr>
	<%end if%>
	<%'出力単位%>
	<%if CInt(agintBumonFlg) = 1 then%>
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
	<%'対象日%>	
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">対象日</font>
		</td>
		<td nowrap HEIGHT="20px" bgcolor="<% = GG_TABLE_FIELD %>" id="idTaisyo" colspan="2">
		</td>
	</tr>
	<tr>
	<%'店舗%>
		<td HEIGHT="26px" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
	<%if agintKBN = "1" then%>	
		
		<td bgcolor="<% = GG_TABLE_FIELD %>">
			<select name="selTenpo" style="WIDTH: 100%">
				<%call csMakeList(agstrTenpoTbl,0,1,null,true,aglngTenpoCnt)%>
			</select>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>">
		<input type="button" value="店舗検索" style="HEIGHT:20x; WIDTH:80px" name="btnTenpo" 
		onclick="csOpenTenpoSubWinS('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=agstrDateG_F%>')">
		</td>
	<%else%>
		<td bgcolor="<% = GG_TABLE_FIELD %>">
		<%=Session("wk_BrcName")%>
		</td>
		<td width="20%" bgcolor="<% = GG_TABLE_FIELD %>">
		<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="btnReset" 
		onclick="reset();asjGetCookie();afInnerHTML();">
		</td>
		<input type="hidden" name="radKensakuJyoken" value="1">
		<input type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">
	<%end if%>
		<input type="hidden" name="hidTenpoKbn" value="<% = agintKBN %>">
		<input type="hidden" name="hidJyokenKbn" value="1">
		<input type="hidden" name="hidBumonFlg" value=<%=agintBumonFlg%>>
	</tr>
	</table>
</td></tr>
</table>	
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

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apintIdx            '添字
dim apIdx               '添字
dim apIdy               '添字
dim apstrData

%>
<script Language="JavaScript">
<!--
var agstrSysDate = "" + <%=left(agstrSysDate,4)%> + <%=mid(agstrSysDate,6,2)%> + <%=right(agstrSysDate,2)%>;
var agstrDateG   = "" + <%=left(agstrDateG_T,4)%> + <%=mid(agstrDateG_T,6,2)%> + <%=right(agstrDateG_T,2)%>;

var xTenpoKbn = <%=agintKBN%>;					//店舗区分
var xKigyoCd									//企業CD

function afInnerHTML()
{
var apstrHTML;
var apOnclick;

	apOnclick="onclick='afGetYoubiFrom();afGetYoubiTo();'";

	//対象日FROM
	apstrHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	<%	for apintIdx = cint(left(agstrDateG_F,4)) - ZAIKO_YEARRANGE to cint(left(agstrDateG_T,4))
	%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
	<%	next
	%>

	apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
	apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
	<%for apintIdx = 1 to 12%>	
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%next%>
	
	apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
		
	apstrHTML = apstrHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
	<%for apintIdx = 1 to 31%>	
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%next%>
	apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
	
	apstrHTML = apstrHTML + "&nbsp;～　<br>";
	
	//対象日TO
	apstrHTML = apstrHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	<%for apintIdx = cint(left(agstrDateG_F,4)) - ZAIKO_YEARRANGE to cint(left(agstrDateG_T,4))%>	
		apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
	<%next%>

	apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
	apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
	<%for apintIdx = 1 to 12%>	
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%next%>	
	
	apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
	
	apstrHTML = apstrHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
	<%for apintIdx = 1 to 31%>	
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%next%>	
	apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";

	idTaisyo.innerHTML=apstrHTML;
	
	frmKensaku.TaisyoFrom_Year.value=<% = left(agstrSysDate,4) %>;
	frmKensaku.TaisyoFrom_Month.value="<% = mid(agstrSysDate,6,2) %>";
	frmKensaku.TaisyoFrom_Day.value="<% = right(agstrSysDate,2) %>";
	frmKensaku.TaisyoTo_Year.value=<% = left(agstrSysDate,4) %>;
	frmKensaku.TaisyoTo_Month.value="<% = mid(agstrSysDate,6,2) %>";
	frmKensaku.TaisyoTo_Day.value="<% = right(agstrSysDate,2) %>";
	//曜日FROM・TO
	afGetYoubiFrom();
	afGetYoubiTo();
}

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
	
	//在庫締日＋２ヶ月度以降はエラー
//	if (eval(apstrChkDate) < eval(frmKensaku.TaisyoTo_Year.value)) {
//		frmKensaku.TaisyoTo_Year.focus();
//		alert("在庫管理日付より未来日付は入力できません");
//		return false;
//	}

	//月	
	//対象年月	(From,To)大小比較チェック
	if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
		frmKensaku.TaisyoFrom_Month.focus();
		alert("月の範囲指定が誤っています");
		return false;
	}

	//在庫締日＋２ヶ月度以降はエラー
//	if (apstrChkDate < frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
//		frmKensaku.TaisyoTo_Year.focus();
//		alert("在庫管理日付より未来日付は入力できません");
//		return false;
//	}

	//日	
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
	<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>

	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
					 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>

	//在庫締日＋２ヶ月度以降はエラー
//	if (afSysDateCompare(document.frmKensaku.TaisyoTo_Year,document.frmKensaku.TaisyoTo_Month,document.frmKensaku.TaisyoTo_Day)==false){return false};
		
	//}

	return true;

}

//在庫管理日付大小比較チェック
function afSysDateCompare(xTaisyoYear,xTaisyoMonth,xTaisyoDay)
{
	var xYear = document.frmKensaku.hidYear.value;
	var xMonth = document.frmKensaku.hidMonth.value;
	var xDay = document.frmKensaku.hidDay.value;
	var xDate;
	var xTaisyoTo;
	
	//在庫管理月のフォーマット
	xDate = xYear;
	if (xMonth.length == 1){
		xDate = xDate + "0" + xMonth;
	}else{
		xDate = xDate + xMonth;
	}
	
	//在庫管理日のフォーマット
	if (xDay.length == 1){
		xDate = xDate + "0" + xDay;
	}else{
		xDate = xDate + xDay;
	}
	
	//対象月TOのフォーマット
	xTaisyoTo = xTaisyoYear.value;
	if (xTaisyoMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xTaisyoMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xTaisyoMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xTaisyoDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xTaisyoDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xTaisyoDay.value;
	}

	//大小比較
//	if (eval(xTaisyoTo) > eval(xDate)){
//		alert("在庫管理日付より未来日付は入力できません");
//		return false;
//	}
	
	//未来日付は指定できない
//	xDate = "<%=Format(now,"yyyymmdd")%>"
//   if (eval(xTaisyoTo) > eval(xDate)){
//       alert("未来日付は指定できません");
//        return false;
//    }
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
	
	//本部ログイン
	if(frmKensaku.hidTenpoKbn.value==1){
		//検索条件
		for(xIdx=0; xIdx<2; xIdx++){
			if (frmKensaku.radKensakuJyoken[xIdx].checked == true){
				csSetCookie('KensakuJyoken',frmKensaku.radKensakuJyoken[xIdx].value);
			}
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

	//本部ログイン
	if(frmKensaku.hidTenpoKbn.value==1){
		//検索条件
		var xKensakuJyoken = "";
		xKensakuJyoken = csGetCookie("KensakuJyoken");
		if (xKensakuJyoken == ""){xKensakuJyoken = 0;}
		frmKensaku.radKensakuJyoken[xKensakuJyoken].checked = true;
	}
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
end sub
%>
