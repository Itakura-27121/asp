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
'*  ファイル名	: kensaku.asp
'*  版数		: 001
'*  機能概要	: 検索部表示
'*  備考		: ｻﾞｰ機能
'*  更新履歴	: 2010/03/15 Ver 001 版数を001とする by 鈴木
'************************************************************************
	'■ 変数宣言
	Dim apintError				'ｴﾗｰｺｰﾄﾞ
	Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
	Dim apstrDefYear			'初期表示年度
	Dim apstrDefMonth			'初期表示年月度
	Dim apstrDefDay				'初期表示年月日
	Dim apstrKitenbi			'基点日
	Dim apstrSysDate			'システム日付
	'企業選択用データ
	Dim aparrKigyoDataTbl()		'企業データ配列
	Dim apintKigyoDataCnt		'企業データ件数
	'店舗選択用データ
	Dim aparrTenpoDataTbl()		'店舗データ配列
	Dim apintTenpoDataCnt		'店舗データ件数
	
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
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
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","YoubiFrom" %>					
	return true;
}
// 曜日名表示(To)
function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", _
					"document.frmKensaku.TaisyoTo_Month", _
					"document.frmKensaku.TaisyoTo_Day","YoubiTo" %>				
	return true;
}

// 対象期間チェック(command.aspから呼び出し)
function afTaisyobiChk()
{
	// クッキー保存処理
	asjSetCookie();
	
	asWindowClose();
	
	switch (frmKensaku.hidJyoken.value){
	case "1":
		// 年 - 大小比較チェック
		if (frmKensaku.TaisyoFrom_Year.value > frmKensaku.TaisyoTo_Year.value){
			alert("年の範囲指定が誤っています");
			return false;
		}
		break;
		
	case "2":
		// 月 - 大小比較チェック
		if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
			alert("月の範囲指定が誤っています");
			return false;
		}
		break;
		
	case "3":
		// 日 - 妥当チェック
		<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
		<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>  
		// 日 - 大小比較チェック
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
	
	// 店舗選択ﾁｪｯｸ
	if (frmKensaku.selTenpoList.value==''){
		alert("店舗を選択してください")
		return false;
	}
	
	return true;
}

// システム日付大小比較チェック
function afSysDateCompare(xYear, xMonth, xDay)
{
	var xSysDate = <%= Format(Now(), "yyyymmdd")%>;
	var xTaisyoTo;
	
	xTaisyoTo = xYear.value;
	// 対象月TOのフォーマット
	if (xMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonth.value;
	}
	// 対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDay.value;
	}

	// 大小比較
	if (eval(xTaisyoTo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	
	return true;
}

// 店舗セレクトボックスを『選択なし』のみ選択状態にする
function asTenpoListNoSelect()
{
	var i
	for (i = 0; i < frmKensaku.selTenpoList.length - 1; i++) {
		if (frmKensaku.selTenpoList.options[i].value == "NOSELECT") {
			frmKensaku.selTenpoList.options[i].selected = true;
		} else {
			frmKensaku.selTenpoList.options[i].selected = false;
		}
	}
}

// 店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vOwnerKigyoCd, vKitenbi)
{
	asWindowClose();
	var jKigyouCd = frmKensaku.selKigyoList.options[frmKensaku.selKigyoList.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList', vOwnerKigyoCd, vKitenbi, 0, 2, jKigyouCd, undefined, 12)
}

// クッキー保存
function asjSetCookie(){
	// 出力順
	csSetCookie("Sort", frmKensaku.hidSort.value);
	// グラフ区分
	csSetCookie("KbnGrf", frmKensaku.hidKbnGrf.value);
	// 出力条件
	csSetCookie("Jyoken", frmKensaku.hidJyoken.value);
}

// クッキー保存値取得
function asjGetCookie(){
	
	// 出力順
	var xOrder = csGetCookie("Sort");
	if ((xOrder == "") || (xOrder == "0")) {xOrder = "3";}
	frmKensaku.hidSort.value = xOrder;
	frmKensaku.rdoSort[(parseInt(xOrder)-1)].checked = true;
	
	// グラフ区分
	var xKbnGrf = csGetCookie("KbnGrf");
	if ((xKbnGrf == "") || (xKbnGrf == "0")) {xKbnGrf = "1";}
	frmKensaku.hidKbnGrf.value = xKbnGrf;
	frmKensaku.rdoKbnGrf[(parseInt(xKbnGrf)-1)].checked = true;
	
	// 出力条件
	//var xJyoken = csGetCookie("Jyoken");
	//if ((xJyoken == "") || (xJyoken == "0")) {xJyoken = "3";}
	//frmKensaku.rdoJyoken[(parseInt(xJyoken)-1)].checked = true;
	//afInnerHTML(parseInt(xJyoken));
	afInnerHTML(3);
}

//-->
</script>
</head>

<%
	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	'クッキー処理
	Call csSetCookie
	Call csGetCookie
	'親子セレクトボックス
	Call csChgSecondListValue
	
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　	: Sub asMain() 
'*  版数　　　	: 001
'*  機能概要　	: メイン処理
'*  引数　　　	: 無し
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴	: 2010/03/15 Ver 001 版数を001とする by 鈴木
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ｾｯｼｮﾝ/ｼｽﾞﾃﾑ値を取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))	'ﾛｸﾞｵﾝ企業CD
	apstrSysDate      = Left(cfSetDatetime(),10)				'ｼｽﾃﾑ日付
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If Not afGetHiduke() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'検索条件の企業データ取得
	If Not afGetKigyo() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	If Not afGetTenpo() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'HTML作成
	Call asMakeHTML()
	
End Sub
%>


<%
Function afGetHiduke()
'************************************************************************
'*  関数名		: Function afGetHiduke() 
'*  版数		: 001
'*  機能概要	: 決算日取得
'*  引数		: 無し
'*  戻り値		: True:成功、False:失敗
'*  備考		:
'*  更新履歴	: 2010/03/15 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempData()
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
    Dim xTemp
	
On Error Resume Next
	
	afGetHiduke = False
	
	'企業データを取得
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngLogonKigyoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, True)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar042")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			apintError = 1
			Exit Function
	End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xarrTempData(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xarrTempData(0,0),2)	'決算月
	xintNendoFlg  = CInt(xarrTempData(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xarrTempData(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CInt(xarrTempData(4,0))				'初期日付
	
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
Function afGetKigyo()
'************************************************************************
'*  関数名		: Function afGetKigyo() 
'*  版数　　	: 001
'*  機能概要	: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　	: 無し
'*  戻り値　	: True:成功、False:失敗
'*  備考		: FCｻﾞｰ企業を検索
'*  更新履歴	: 2010/03/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoE(aplngLogonKigyoCd, apstrKitenbi, 0, apintKigyoDataCnt, aparrKigyoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","gar042")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			Exit Function
	End Select
	
	'正常終了
	afGetKigyo = True
End Function
%>


<%
Function afGetTenpo()
'************************************************************************
'*  関数名　	: Function afGetTenpo() 
'*  版数　　	: 001
'*  機能概要	: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　	: 無し
'*  戻り値　	: True:成功、False:失敗
'*  備考　　	:
'*  更新履歴	: 2010/03/15 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx

	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpoE(aplngLogonKigyoCd, apstrKitenbi, 0, apintTenpoDataCnt, aparrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error","gar042")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 2
			Exit Function
	End Select
	
	'企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm   = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(aparrKigyoDataTbl, cgintFirst)					'配列セット(企業)
	Call csMoveArray(aparrTenpoDataTbl, cgintSecond)				'配列セット(店舗)
	Call csMakeSecondArray(SQL_SUCCESS,apintKigyoDataCnt,2,3,1,2)	'Java配列セット
	
	'正常終了
	afGetTenpo = True
End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　	: asMakeHTML() 
'*  版数　　　	: 001
'*  機能概要　	: HTML作成
'*  引数　　　	: 無し
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴	: 2010/03/15 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	Dim xChgSelTenpo
	
	'検索条件変更時処理
	Call afInnerHTML
	
	'セレクトボックス自動生成処理を設定
	xChgSelTenpo = "csChgSecondListValue(frmKensaku.selTenpoList, frmKensaku.selKigyoList.selectedIndex, null, false, true, valTenpo, txtTenpo, cntTenpo);"
	
	'HTML文作成
%>
<body onload="asjGetCookie();<%= xChgSelTenpo%>" onunload="asWindowClose();">
<form action="../gar040/crw.asp" method="post" name="frmKensaku" target="fraPreview" onsubmit="return false">
	<table ALIGN="center" width="410px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<%'-- 出力順(hidSort - 1:客数順 2:金額順 3:時間順) --%>
	<tr>
		<td width="70px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
			<font color="white">検索条件</font>
		</td>
		<td width="340px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="hidden" name="hidSort" value="1">
			<input type="radio" value="1" name="rdoSort" onclick="frmKensaku.hidSort.value=1;" checked>コード順
			<input type="radio" value="2" name="rdoSort" onclick="frmKensaku.hidSort.value=2;">数量順
			<input type="radio" value="3" name="rdoSort" onclick="frmKensaku.hidSort.value=3;">金額順
			<input type="radio" value="4" name="rdoSort" onclick="frmKensaku.hidSort.value=4;">粗利順
		</td>
    </tr>
    <%'-- 出力条件(rdoJyoken - 1:年度 2:月度 3:年月日) --%>
	<tr>
		<td width="250px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="hidden" name="hidJyoken" value="3">
			<input type="radio" value="1" name="rdoJyoken" onclick="frmKensaku.hidJyoken.value=1;afInnerHTML(1);">年度
			<input type="radio" value="2" name="rdoJyoken" onclick="frmKensaku.hidJyoken.value=2;afInnerHTML(2);">月度
			<input type="radio" value="3" name="rdoJyoken" onclick="frmKensaku.hidJyoken.value=3;afInnerHTML(3);" checked>日
		</td>
		<td width="90px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="width:100%" name="btnReset" onclick="asWindowClose();reset();asjGetCookie();">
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
	<!--企業名(selKigyoList - 0:選択なし、その他:選択企業CD)-->
	<tr height="23px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">企業名(E)</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="width:100%" align="left" onchange="<%= xChgSelTenpo%>asWindowClose();asTenpoListNoSelect();">
				<%Call csMakeList(aparrKigyoDataTbl, 0, 1, null, False, apintKigyoDataCnt)%>	
			</select>
		</td>
	</tr>
	<%'-- 店舗選択(selTenpoList - NOSELECT:選択なし、その他:選択店舗CDのCSV)  --%>
	<tr>
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
			<select name="selTenpoList" style="width:100%" multiple size="3">
				<option selected value="NOSELECT">選択無し</option>
			</select>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" onclick="asOnClickSearchTenpo(<%= aplngLogonKigyoCd%>,'<%=apstrKitenbi%>')">
		</td>
	</tr>
	<%'-- グラフ出力区分(hidKbnGrf - 1:金額 2:原価 3:粗利) --%>
	<tr>
		<td width="70px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
			<font color="white">グラフ表示</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="hidden" name="hidKbnGrf" value="3">
			<input type="radio" value="1" name="rdoKbnGrf" onclick="frmKensaku.hidKbnGrf.value=1;" checked>金額
			<input type="radio" value="2" name="rdoKbnGrf" onclick="frmKensaku.hidKbnGrf.value=2;">原価
			<input type="radio" value="3" name="rdoKbnGrf" onclick="frmKensaku.hidKbnGrf.value=3;">粗利
		</td>
	</tr>
	<%'-- グラフ１ページ表示列数(selGrfRowCnt - 1～40)  --%>
	<tr>
		
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			１頁&nbsp;
			<select size="1" name="selGrfRowCnt" style="width:50px">
				<%For xIdx = 1 To 40%>
				<option value="<%=xIdx%>" <%If xIdx = 40 Then Response.Write("selected") End If%>><%=xIdx%></option>
				<%Next%>
			</select>
			列
		</td>
    </tr>
	</table>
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
'*  関数名　　	: asErrorHTML() 
'*  版数　　　	: 001
'*  機能概要　	: DBエラー時のHTML文作成
'*  引数　　　	: 無し
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴	: 2010/03/15 Ver 001 版数を001とする by 鈴木
'************************************************************************
	
	'HTML作成
%>
<script language="JavaScript">
<!--
function ajSetHTML()
{
	top.location.href = "../gar040/error.asp?errorCd=<%= apintError%>";
}
//-->
</script>
<body onload="ajSetHTML();"></body>
</html>
<%	
End Sub
%>