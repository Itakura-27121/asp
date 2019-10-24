<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数		: 002
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴	: 2001/08/09 Ver 001 版数を001とする  by 林田
'*				: 2010/03/11 Ver 002 閉店店舗対応 by 鈴木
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
<%
	'■ 変数宣言
	Dim aplngKigyoCd		'所属企業ｺｰﾄﾞ
	Dim aplngTenpoCd		'店舗ｺｰﾄﾞ
	Dim apstrSysDate		'ｼｽﾃﾑ日付
	Dim apintError			'ｴﾗｰ処理ｺｰﾄﾞ
	'店舗データ
	Dim aparrTenpoDataTbl()	'店舗保存配列
	Dim apintTenpoDataCnt	'店舗保存配列・件数
	Dim apstrKBN			'店舗区分
	'企業設定値
	Dim apstrKitenbi		'基点日
	Dim apstrDefYear		'初期表示年度
	Dim apstrDefMonth		'初期表示年月度
	Dim apstrDefDay			'初期表示年月日
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--

// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

var subWin

// ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

// 曜日名表示(From)
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", "document.frmKensaku.TaisyoFrom_Month", "document.frmKensaku.TaisyoFrom_Day","YoubiFrom" %>
	return true;
}

// 曜日名表示(To)
function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", "document.frmKensaku.TaisyoTo_Month", "document.frmKensaku.TaisyoTo_Day","YoubiTo" %>
	return true;
}

// 対象期間チェック(command.aspから呼び出し)
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	// クッキー保存処理
	asjSetCookie();
	
	asWindowClose();
	
	switch (frmKensaku.hidJyoken.value){
	case "1":
		//年 - 大小比較チェック
		if (frmKensaku.TaisyoFrom_Year.value > frmKensaku.TaisyoTo_Year.value){
			alert("年の範囲指定が誤っています");
			return false;
		}
		break;
		
	case "2":
		//月 - 大小比較チェック
		if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
			alert("月の範囲指定が誤っています");
			return false;
		}
		break;
		
	case "3":
		//日 - 妥当チェック
		<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
		<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>  
		//日 - 大小比較チェック
		<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
						 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>
		break;
	}
	
	// 未来日付チェック
	if (frmKensaku.TaisyoTo_Day != undefined) {
		if (afSysDateCompare(frmKensaku.TaisyoTo_Year, frmKensaku.TaisyoTo_Month, frmKensaku.TaisyoTo_Day) == false) {
			return false;
		}
	}
	
	//店舗選択ﾁｪｯｸ
	if (frmKensaku.selTenpoList.value==''){
		alert("店舗を選択してください")
		return false;
	}
	
	return true;
}

//システム日付大小比較チェック
function afSysDateCompare(xYear, xMonth, xDay)
{
	var xSysDate = <%= Format(Now(), "yyyymmdd")%>;
	var xTaisyoTo;
	
	xTaisyoTo = xYear.value;
	//対象月TOのフォーマット
	if (xMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonth.value;
	}
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDay.value;
	}

	//大小比較
	if (eval(xTaisyoTo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	
	return true;
}

// クッキー保存
function asjSetCookie(){		
	// 表示時間
	csSetCookie("Jikan", frmKensaku.hidJikan.value);
	// 出力順
	csSetCookie("Sort", frmKensaku.hidSort.value);
	// 出力条件
	csSetCookie("Jyoken", frmKensaku.hidJyoken.value);
}

// クッキー保存値取得
function asjGetCookie(){
	
	// 表示時間
	var xJikan = "";
	xJikan = csGetCookie("Jikan");
	if ((xJikan == "") || (xJikan == "0")) {xJikan = "2";}
	frmKensaku.hidJikan.value = xJikan
	frmKensaku.rdoJikan[(parseInt(xJikan)-1)].checked = true;
	
	// 出力順
	var xSort = csGetCookie("Sort");
	if ((xSort == "") || (xSort == "0")) {xSort = "3";}
	frmKensaku.hidSort.value = xSort
	frmKensaku.rdoSort[(parseInt(xSort)-1)].checked = true;

	// 出力条件
	//var xJyoken = csGetCookie("Jyoken");
	//if ((xJyoken == "") || (xJyoken == "0")) {xJyoken = "3";}
	//frmKensaku.hidJyoken.value = xJyoken
	//frmKensaku.rdoJyoken[(parseInt(xJyoken)-1)].checked = true;
	//afInnerHTML(parseInt(xJyoken));
	afInnerHTML(3);
}

//-->
</script>
<%
	'店舗検索ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	'クッキー処理
	Call csSetCookie
	Call csGetCookie
	
	'主処理
	Call asMain()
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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ｾｯｼｮﾝ/ｼｽﾞﾃﾑ値を取得
	aplngKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate = Left(cfSetDatetime(), 10)
	
	'店舗区分の取得
	If Not afGetTenpoKbn() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If Not afGetHiduke() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	If Not afGetTenpo() Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断
	xSql = ""
	xSql = xSql & "SELECT 店舗区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd
	Select Case cfGetSearchData(xSql, apstrKBN, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar030")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			apintError = 2
			Exit Function
	End Select

	afGetTenpoKbn = True

End Function
%>


<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタの設定値を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
    Dim xTemp
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	If apstrKBN = "1" Then
		xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	Else
		xSql = xSql & "     , ISNULL(M_企業修正.店舗売上初期日付, 0)"
	End If
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, True)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & "【SQL】" & xSql, "Error", "gar030")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintError = 1
			Exit Function
	End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xarrTempTbl(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xarrTempTbl(0,0),2)	'決算月
	xintNendoFlg  = CInt(xarrTempTbl(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xarrTempTbl(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CInt(xarrTempTbl(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(apstrSysDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrKitenbi, xTemp)
	
	'初期表示年月日を算出
	apstrDefDay = Format(DateAdd("d", (-1 * xintDefDay), apstrSysDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(apstrDefDay, xstrKessanD, xintGetudoFlg, apstrDefMonth)
	'初期表示年度を算出
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'正常終了
	afGetHiduke = True
End Function
%>


<%
Function afGetTenpo()
'************************************************************************
'*  関数名		: Function afGetTenpo() 
'*  版数		: 003
'*  機能概要	: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴　	: 2010/03/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx

	afGetTenpo = False
	
	'本部ﾛｸﾞｵﾝ時のみ店舗検索を実行
	If apstrKBN <> "1" Then
		afGetTenpo = True
		Exit Function
	End If
		
	'店舗検索実行
	Select Case cfGetTenpo(aplngKigyoCd, apstrKitenbi, 0, apintTenpoDataCnt, aparrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error", "gar030")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			apintError = 2
			Exit Function
	End Select
	
	'正常終了
	afGetTenpo = True
End Function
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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim xIdx
	
	'検索条件変更時処理
	Call afInnerHTML
	
%>
<body onload="asjGetCookie();" onunload="asWindowClose();">
<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	<table ALIGN="center" WIDTH="410px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<%'-- 表示時間(hidJikan - 1:来店時間 2:清算時間) --%>
	<tr>
		<td width="70px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="3">
			<font color="white">検索条件</font>
		</td>
		<td width="250px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="hidden" name="hidJikan" value="2">
			<input type="radio" value="1" name="rdoJikan" onclick="frmKensaku.hidJikan.value=1;">来店時間
			<input type="radio" value="2" name="rdoJikan" onclick="frmKensaku.hidJikan.value=2;" checked>精算時間
		</td>
		<td width="90px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="width:100%" name="btnReset" onclick="asWindowClose();reset();asjGetCookie();">
		</td>	
    </tr>
    <%'-- 出力順(hidSort - 1:客数順 2:金額順 3:時間順) --%>
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="hidden" name="hidSort" value="3">
			<input type="radio" value="1" name="rdoSort" onclick="frmKensaku.hidSort.value=1;">客数順
			<input type="radio" value="2" name="rdoSort" onclick="frmKensaku.hidSort.value=2;">金額順
			<input type="radio" value="3" name="rdoSort" onclick="frmKensaku.hidSort.value=3;" checked>時間順
		</td>
    </tr>
    <%'-- 出力条件(hidJyoken - 1:年度 2:月度 3:年月日) --%>
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="hidden" name="hidJyoken" value="3">
			<input type="radio" value="1" name="rdoJyoken" onclick="afInnerHTML(1);frmKensaku.hidJyoken.value=1;">年度
			<input type="radio" value="2" name="rdoJyoken" onclick="afInnerHTML(2);frmKensaku.hidJyoken.value=2;">月度
			<input type="radio" value="3" name="rdoJyoken" onclick="afInnerHTML(3);frmKensaku.hidJyoken.value=3;" checked>日
		</td>
    </tr>
    <%'-- 対象期間(TaisyoFrom_Year, TaisyoFrom_Month, TaisyoFrom_Day, TaisyoTo_Year, TaisyoTo_Month, TaisyoTo_Day) --%>
    <tr>
		<td width="70px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">対象期間</font>
		</td>
		<td width="340px" nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" id="idTaisyo">
		</td>
	</tr>
	<%'-- 店舗選択(selTenpoList - NOSELECT:選択なし、その他:選択店舗CDのCSV)  --%>
	<%If apstrKBN = "1" Then%>
	<tr>
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
			<select name="selTenpoList" style="width:100%" multiple size="3">
				<option selected value="NOSELECT">選択無し</option>
				<%For xIdx = 0 To (apintTenpoDataCnt - 1)%>
				<option value="<% = aparrTenpoDataTbl(0,xIdx)%>"><% = aparrTenpoDataTbl(1,xIdx) %></option>
				<%Next%>
			</select>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList',<%=aplngKigyoCd%>,'<%=apstrKitenbi%>',0,0)">
		</td>
	</tr>
	<%Else%>
	<input type="hidden" name="selTenpoList"        value="<%= cfZerofmt(aplngTenpoCd,4) %>">
	<%End If%>
	</table>
	<input type="hidden" name="selKigyoList"        value="<%= aplngKigyoCd %>">
	<input type="hidden" name="hidPrevFlg">
</form>
</body>
</html>
<%
End Sub
%>


<%
Sub afInnerHTML()
'************************************************************************
'*  関数名　　: Sub afInnerHTML() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/16 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim xIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
	//apFlg=1･･･年
	//apFlg=2･･･月
	//apFlg=3･･･日
	var apstrHTML;
	var apOnclick;
	
	
	if (apFlg==3) {
		apOnclick="onclick='afGetYoubiFrom();afGetYoubiTo();'";
	} else {
		apOnclick=""
	}
	
	// 対象FROM
	apstrHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	switch (apFlg) {
		case 1:
			<% for xIdx = cint(apstrDefYear) - URIAGE_YEARRANGE to CInt(apstrDefYear) %>
				apstrHTML = apstrHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
			<%	next %>	
			apstrHTML = apstrHTML + "</select>&nbsp;年度";
			break;
		case 2:
			<%	for xIdx = cint(left(apstrDefMonth,4)) - URIAGE_YEARRANGE to cint(left(apstrDefMonth,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
			<%	next %>	
		
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for xIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
			<%	next %>			
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
			break;
		default:
			<%	for xIdx = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(apstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
			<%	next %>	
		
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for xIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for xIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
			<%	next %>
			apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
			break;
	}
	apstrHTML = apstrHTML + "&nbsp;～　<br>";
	
	// 対象TO
	apstrHTML = apstrHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	switch (apFlg) {
		case 1:
			<%	for xIdx = cint(apstrDefYear) - URIAGE_YEARRANGE to cint(apstrDefYear) %>
				apstrHTML = apstrHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
			<%	next %>	
			apstrHTML = apstrHTML + "</select>&nbsp;年度";
			break;
		case 2:
			<%	for xIdx = cint(left(apstrDefMonth,4)) - URIAGE_YEARRANGE to cint(left(apstrDefMonth,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
			<%	next %>	
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";

			apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for xIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
			<%	next %>
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
			break;
		default:
			<%	for xIdx = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(apstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
			<%	next %>	
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for xIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for xIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
			<%	next %>
			apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";
			break;
	}
	
	idTaisyo.innerHTML=apstrHTML;
	
	switch (apFlg) {
		case 1:
			frmKensaku.TaisyoFrom_Year.value=<% = left(apstrDefYear,4) %>;
			frmKensaku.TaisyoTo_Year.value=<% = left(apstrDefYear,4) %>;
			break;
		case 2:
			frmKensaku.TaisyoFrom_Year.value="<% = left(apstrDefMonth,4) %>";
			frmKensaku.TaisyoFrom_Month.value="<% = right(apstrDefMonth,2) %>";
			frmKensaku.TaisyoTo_Year.value="<% = left(apstrDefMonth,4) %>";
			frmKensaku.TaisyoTo_Month.value="<% = right(apstrDefMonth,2) %>";
			break;
		default:
			frmKensaku.TaisyoFrom_Year.value=<% = left(apstrDefDay,4) %>;
			frmKensaku.TaisyoFrom_Month.value="<% = mid(apstrDefDay,6,2) %>";
			frmKensaku.TaisyoFrom_Day.value="<% = right(apstrDefDay,2) %>";
			frmKensaku.TaisyoTo_Year.value=<% = left(apstrDefDay,4) %>;
			frmKensaku.TaisyoTo_Month.value="<% = mid(apstrDefDay,6,2) %>";
			frmKensaku.TaisyoTo_Day.value="<% = right(apstrDefDay,2) %>";
			afGetYoubiFrom();
			afGetYoubiTo();
			break;
	}
}

//-->
</script>
<%
End Sub
%>



<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>