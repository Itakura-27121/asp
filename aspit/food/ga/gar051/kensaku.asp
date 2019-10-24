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
'*  機能概要	: 検索画面を表示
'*  備考		: FCｼﾞｰ機能
'*  更新履歴	: 2010/04/06 Ver 001 新規作成 by 鈴木
'*　　　　　　　: 2011/02/10 Rev 11.2.10 総売上表示対応 by 神田
'************************************************************************
	
	'■ 変数宣言
	Dim apintErrCd			'ｴﾗｰ処理ｺｰﾄﾞ
	Dim aplngLogonKigyoCd	'ﾛｸﾞｵﾝ企業ｺｰﾄﾞ
	Dim aplngLogonTenpoCd	'ﾛｸﾞｵﾝ店舗ｺｰﾄﾞ
	Dim apstrUserId			'ﾕｰｻﾞID
	Dim apstrSysDate		'ｼｽﾃﾑ日付
	'店舗選択用データ
	Dim aparrTenpoDataTbl()	'店舗保存配列
	Dim apintTenpoDataCnt	'店舗保存件数
	'企業選択用データ
	Dim aparrKigyoDataTbl()	'企業保存配列
	Dim apintKigyoDataCnt	'企業保存件数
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
	<% csGetDayname "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day","YoubiFrom" %>
	return true;
}

// 曜日名表示(To)
function afGetYoubiTo()
{
	<% csGetDayname "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day","YoubiTo" %>
	return true;
}

// 対象期間チェック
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
		
		// システム日付以降はエラー
		apstrChkDate = frmKensaku.hidSysYear.value + "/" + frmKensaku.hidGatudo.value;
		if (apstrChkDate < frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
			alert("今月度以降は入力できません");
			return false;
		}

	case "3":
	case "4":
		//日 - 妥当チェック
		<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
		<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>  
		//日 - 大小比較チェック
		<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
						 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>
		// 未来日付チェック
		if (afSysDateCompare(frmKensaku.TaisyoTo_Year, frmKensaku.TaisyoTo_Month, frmKensaku.TaisyoTo_Day) == false) {
			return false;
		}
		break;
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
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList', vOwnerKigyoCd, vKitenbi, 0, 1, jKigyouCd, undefined, 12)
}

// クッキー保存
function asjSetCookie(){
	// 検索条件
	csSetCookie("Sort", frmKensaku.hidSort.value);
	// 出力条件
	csSetCookie("Jyoken", frmKensaku.hidJyoken.value);
	// 出力順
	csSetCookie("Sequence", frmKensaku.hidSequence.value);
	// 表示金額
	csSetCookie("Uriage", frmKensaku.hidUriage.value);
	// 累計表示
	csSetCookie("Ruikei", frmKensaku.hidRuikei.value);
	// 既存店合計
	csSetCookie("Kizon", frmKensaku.hidKizon.value);
	// 出力フォーマット
	csSetCookie("rdoFormat", frmKensaku.hidFormat.value);
	csSetCookie("chkFormat", frmKensaku.chkFormat.checked);
}

// クッキー保存値取得
function asjGetCookie(){
	
	// 検索条件
	var xSort = csGetCookie("Sort");
	if ((xSort == "") || (xSort == "0")) {xSort = "1";}
	frmKensaku.hidSort.value = xSort;
	frmKensaku.rdoSort[(parseInt(xSort)-1)].checked = true;
	
	// 出力条件
	var xJyoken = csGetCookie("Jyoken");
	if ((xJyoken == "") || (xJyoken == "0")) {xJyoken = "3";}
	frmKensaku.hidJyoken.value = xJyoken;
	frmKensaku.rdoJyoken[(parseInt(xJyoken)-1)].checked = true;
	if (parseInt(xJyoken)==4){xJyoken = 3};
	afInnerHTML(parseInt(xJyoken)); //範囲選択セレクトの表示を更新
	
	// 出力条件
	var xSequence = csGetCookie("Sequence");
	if ((xSequence == "") || (xSequence == "0")) {xSequence = "1";}
	frmKensaku.hidSequence.value = xSequence;
	frmKensaku.rdoSequence[(parseInt(xSequence)-1)].checked = true;

	// 表示金額
	var xUriage = csGetCookie("Uriage");
	if ((xUriage == "") || (xUriage == "0")) {xUriage = "1";}
	frmKensaku.hidUriage.value = xUriage;
	frmKensaku.rdoUriage[(parseInt(xUriage)-1)].checked = true;
	
	// 累計表示
	var xRuikei = csGetCookie("Ruikei");
	if (xRuikei == "") {xRuikei = "1";}
	if (xRuikei == "1") {
		frmKensaku.hidRuikei.value = "1";
		frmKensaku.rdoRuikei[0].checked = true;
	} else {
		frmKensaku.hidRuikei.value = "0";
		frmKensaku.rdoRuikei[1].checked = true;
	}
	
	// 既存店合計
	var xKizon = csGetCookie("Kizon");
	if (xKizon == "") {xKizon = "0";}
	frmKensaku.hidKizon.value = xKizon;
	frmKensaku.rdoKizon[parseInt(xKizon)].checked = true;
	
	// 出力ﾌｫｰﾏｯﾄ
	var xrdoFormat = csGetCookie("rdoFormat");
	var xchkFormat = csGetCookie("chkFormat");
	if (xrdoFormat == "") {xrdoFormat = "0";}
	frmKensaku.hidFormat.value = xrdoFormat;
	frmKensaku.rdoFormat[parseInt(xrdoFormat)].checked = true;
	frmKensaku.chkFormat.checked = (xchkFormat == "true");
	
}

-->
</script>
</head>
<%
	'店舗検索ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	'クッキー処理
	Call csSetCookie
	Call csGetCookie
	'親子セレクトボックス
	Call csChgSecondListValue
	
	'主処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : ﾒｲﾝ処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'ｾｯｼｮﾝ/ｼｽﾃﾑ値を取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngLogonTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrUserId  = Trim(CStr(Session("LogonId")))
	apstrSysDate = Left(cfSetDatetime(), 10)
	
	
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
	Call asMakeHTML
	
End Sub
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
	xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngLogonKigyoCd
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, True)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & "【SQL】" & xSql, "Error", "gar051")
			apintErrCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintErrCd = 1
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
Function afGetKigyo()
'************************************************************************
'*  関数名		: Function afGetKigyo() 
'*  版数　　	: 001
'*  機能概要	: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　	: 無し
'*  戻り値　	: True:成功、False:失敗
'*  備考		: FCｻﾞｰ企業を検索
'*  更新履歴	: 2010/03/15 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'企業配列取得
	Select Case cfGetKigyoR(aplngLogonKigyoCd, apstrKitenbi, 0, apintKigyoDataCnt, aparrKigyoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","gar051")
			apintErrCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 1
			Exit Function
	End Select
	
	'正常終了
	afGetKigyo = True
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
		
	'店舗検索を実行
	Select Case cfGetTenpoR(aplngLogonKigyoCd, apstrKitenbi, 0, apintTenpoDataCnt, aparrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error", "gar051")
			apintErrCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 2
			Exit Function
	End Select
	
	'企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm   = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(aparrKigyoDataTbl, cgintFirst)					'配列セット(企業)
	Call csMoveArray(aparrTenpoDataTbl, cgintSecond)				'配列セット(店舗)
	Call csMakeSecondArray(SQL_SUCCESS,apintKigyoDataCnt,0,0,1,2)	'Java配列セット
	
	'正常終了
	afGetTenpo = True
End Function
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  版数        : 003
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/07/25 Ver 001 版数を001とする  by 林田
'*              : 2006/06/15 Ver 6.6.16 検索条件の「業態別」「地区別」に「店舗別」追加
'*              :                       検索条件に「店舗順、金額順、客数順、客単価順」追加 by T.Yoshimura
'*				: 2010/04/16 Ver 003 新ﾌｫｰﾏｯﾄ追加 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xChgSelTenpo
	
	Call afInnerHTML()
	
	'セレクトボックス自動生成処理を設定
	xChgSelTenpo = "csChgSecondListValue(frmKensaku.selTenpoList, frmKensaku.selKigyoList.selectedIndex, null, false, true, valTenpo, txtTenpo, cntTenpo);asTenpoListNoSelect();"
	
	'HTML作成開始
%>
<body onload="asjGetCookie();<%= xChgSelTenpo%>" onunload="asWindowClose();">
<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	<table align="center" width="410px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<%'-- 検索条件(hidSort - 1:業態別 2:地区別 3:店舗別) --%>
	<tr height="21px">
		<td width="90px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="4" nowrap>
			<font color="white">検索条件<br>()内は前年対比</font>
		</td>
		<td width="200px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="hidden" name="hidSort" value="1">
			<input type="radio" value="1" name="rdoSort" onclick="frmKensaku.hidSort.value=1;" checked>業態別
			<input type="radio" value="2" name="rdoSort" onclick="frmKensaku.hidSort.value=2;">地区別
			<input type="radio" value="3" name="rdoSort" onclick="frmKensaku.hidSort.value=3;">店舗別
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="width:100%" onclick="asWindowClose();reset();asjGetCookie();<%= xChgSelTenpo%>">
		</td>	
    </tr>
    <%'-- 出力条件(hidJyoken - 1:年度 2:月度 3:日(同日) 4:日(同曜日)) --%>
	<tr height="21px">
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="hidden" name="hidJyoken" value="3">
			<input type="radio" value="1" name="rdoJyoken" onclick="frmKensaku.hidJyoken.value=1;afInnerHTML(1);">年度
			<input type="radio" value="2" name="rdoJyoken" onclick="frmKensaku.hidJyoken.value=2;afInnerHTML(2);">月度
			<input type="radio" value="3" name="rdoJyoken" onclick="frmKensaku.hidJyoken.value=3;afInnerHTML(3);" checked>日(同日)
			<input type="radio" value="4" name="rdoJyoken" onclick="frmKensaku.hidJyoken.value=4;afInnerHTML(3);">日(同曜日)		
		</td>
    </tr>
    <%'-- 出力順(hidSequence - 1:店舗順 2:金額順 3:客数順 4:客単価順) --%>
	<tr height="21px">
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="hidden" name="hidSequence" value="1">
			<input type="radio" value="1" name="rdoSequence" onclick="frmKensaku.hidSequence.value=1;" checked>店舗順
			<input type="radio" value="2" name="rdoSequence" onclick="frmKensaku.hidSequence.value=2;">金額順
			<input type="radio" value="3" name="rdoSequence" onclick="frmKensaku.hidSequence.value=3;">客数順
			<input type="radio" value="4" name="rdoSequence" onclick="frmKensaku.hidSequence.value=4;">客単価順
		</td>
    </tr>
    <%'-- 表示金額(hidUriage - 1:純売上 2:総売上) --%>
	<tr height="21px">
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="hidden" name="hidUriage" value="1">
			<input type="radio" value="1" name="rdoUriage" onclick="frmKensaku.hidUriage.value=1;" checked>純売上
			<input type="radio" value="2" name="rdoUriage" onclick="frmKensaku.hidUriage.value=2;">総売上
		</td>
    </tr>
    <%'-- 対象期間(TaisyoFrom_Year, TaisyoFrom_Month, TaisyoFrom_Day, TaisyoTo_Year, TaisyoTo_Month, TaisyoTo_Day) --%>
    <tr height="21px">
		<td  bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">対象期間</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo">
		</td>
	</tr>
	<!--企業名(selKigyoList - 0:選択なし、その他:選択企業CD)-->
	<tr height="21px">
		<td  bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap height="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<select size="1" name="selKigyoList" style="width:100%" align="left" onchange="asWindowClose();<%= xChgSelTenpo%>">
				<%Call csMakeList(aparrKigyoDataTbl, 0, 1, null, False, apintKigyoDataCnt)%>	
			</select>
		</td>
	</tr>
	<%'-- 店舗選択(selTenpoList - NOSELECT:選択なし、その他:選択店舗CDのCSV)  --%>
	<tr height="21px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select name="selTenpoList" style="width:100%" multiple size="3">
				<option selected value="NOSELECT">選択無し</option>
			</select>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" onclick="asOnClickSearchTenpo(<%= aplngLogonKigyoCd%>,'<%=apstrKitenbi%>');">
		</td>
	</tr>
	<%'-- 累計表示(hidRuikei - 1:有 0:無)  --%>
	<tr height="21px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">累計表示</font></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="hidden" name="hidRuikei" value="1">
			<input type="radio" value="1" name="rdoRuikei" onclick="frmKensaku.hidRuikei.value=1;" checked>有
			<input type="radio" value="0" name="rdoRuikei" onclick="frmKensaku.hidRuikei.value=0;">無&nbsp;※年度表示では累計表示はありません
		</td>
	</tr>
	<%'-- 既存店合計(hidKizon - 0:不要 1:店舗単位除外 2:日付単位除外)  --%>
	<tr height="21px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">既存店合計</font></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="hidden" name="hidKizon" value="0">
			<input type="radio" value="0" name="rdoKizon" onclick="frmKensaku.hidKizon.value=0;" checked>不要
			<input type="radio" value="1" name="rdoKizon" onclick="frmKensaku.hidKizon.value=1;">店舗単位除外
			<input type="radio" value="2" name="rdoKizon" onclick="frmKensaku.hidKizon.value=2;">日付単位除外
		</td>
	</tr>
	<%'-- 出力ﾌｫｰﾏｯﾄ(hidFormat - 0:No.1 1:No.2, chkFormat - on:原価が税込)  --%>
	<tr height="21px">
		<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">出力ﾌｫｰﾏｯﾄ</font></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="hidden" name="hidFormat" value="0">
			<input type="radio" value="0" name="rdoFormat" onclick="frmKensaku.hidFormat.value=0;" checked>No.1
			<input type="radio" value="1" name="rdoFormat" onclick="frmKensaku.hidFormat.value=1;">No.2（
			<input type="checkbox" name="chkFormat" >
			売上データ：原価金額が税込）
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidProcId"    value="1">
	<input type="hidden" name="hidSysYear"   value="<%= DatePart("yyyy",now) %>">
	<input type="hidden" name="hidGatudo"    value="<%= right(apstrDefMonth,2) %>">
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
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : ｴﾗｰHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../gar050/error.asp?errorCd=<% = apintErrCd%>";
}
-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>

