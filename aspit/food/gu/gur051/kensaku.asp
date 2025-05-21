<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 売掛元帳の検索画面を作成
'*  備考        :
'*  更新履歴    : 2004/04/15 Ver 001 版数を001とする  by toho大森
'*              : 2004/08/02 Rev 4.8.2 表示区分の初期値変更  by 山村
'*              : 2009/10/15 Rev 9.10.15 金額表示区分の切替機能追加 by 鈴木
'*              : 2011/09/16 Rev 11.9.16 金額非表示、帳票タイトル選択追加対応 by y.ikematsu
'*              : Rev 14.3.28 企業名セレクトのサイズ拡大(3⇒5)、企業検索機能追加 by 森川
'*              : Rev 16.10.4 No.16_036 売掛元帳機能追加対応 by 佐藤
'*              : Rev 17.1.4 画面タイトル変更など  by 土井
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 24.1.24 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'*              : Rev 25.5.21 V2A9-1234 売掛伝票一覧の対象日表示期間の不具合改修の件（s-1406） by メーダーヴィ
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Selling_StyleSheet %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//対象日チェック(プレビューボタン押下時)
function afTaishobiChk()
{
	// クッキー保存
	asjSetCookie()
	
	//企業セレクト未選択の場合、選択無しを自動的に選択
	var xFlgNoSelected = true;
	for (apIdx=0; apIdx<=(frmKensaku.selKigyo.length-1) ; apIdx++)
	{
		if (frmKensaku.selKigyo.options[apIdx].selected == true){
			xFlgNoSelected = false;
			break;
		}	 
	}
	if (xFlgNoSelected == true) {
		frmKensaku.selKigyo.options[0].selected = true;
	}
	
	//日付の妥当性チェック
	<% csChkDate "frmKensaku.TaishoFrom_Year","frmKensaku.TaishoFrom_Month","frmKensaku.TaishoFrom_Day" %>
	<% csChkDate "frmKensaku.TaishoTo_Year","frmKensaku.TaishoTo_Month","frmKensaku.TaishoTo_Day" %>

	//大小比較チェック
	<% csDatecompare "frmKensaku.TaishoFrom_Year","frmKensaku.TaishoFrom_Month","frmKensaku.TaishoFrom_Day","frmKensaku.TaishoTo_Year","frmKensaku.TaishoTo_Month","frmKensaku.TaishoTo_Day" %>

	return true;
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "frmKensaku.TaishoFrom_Year","frmKensaku.TaishoFrom_Month","frmKensaku.TaishoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "frmKensaku.TaishoTo_Year","frmKensaku.TaishoTo_Month","frmKensaku.TaishoTo_Day","YoubiTo" %>
	return true;
}

//対象期間From,To変更
function afSet_FromTo()
{

	//対象日From：前回締日
	var apstrShimeDay;
	
	//未選択フラグ
	var xFlgNoSelected = true;
	
	//選択企業の締日を取得
	for (apIdx=0; apIdx<=(frmKensaku.selKigyo.length-1) ; apIdx++)
	{
		if (frmKensaku.selKigyo.options[apIdx].selected == true){
		    apstrShimeDay = frmKensaku.elements["hidShimebi" + apIdx].value;
			xFlgNoSelected = false;
			break;
		}	 
	}
	
	//未選択の場合処理を抜ける
	if (xFlgNoSelected == true) {
		return false;
	}
	
	var apFrom_Year = Number(apstrShimeDay.substr(0,4));
	var apFrom_Month = Number(apstrShimeDay.substr(5,2));
	var apFrom_Day = Number(apstrShimeDay.substr(8,2));
	if(apstrShimeDay.substr(8,2)=="99"){
	    apFrom_Month=++apFrom_Month;
		if (apFrom_Month=="13"){
		    apFrom_Month=1;
		    apFrom_Year=++apFrom_Year;}
		apFrom_Day=1;}
	else{
		apFrom_Day=++apFrom_Day;}
		
	for (apIdx=0; apIdx<=(frmKensaku.TaishoFrom_Year.length-1) ; apIdx++)
	{
		if (frmKensaku.TaishoFrom_Year.options[apIdx].value == apFrom_Year){
		    frmKensaku.TaishoFrom_Year.options[apIdx].selected = true;
		    break;
		}	 
	}
	for (apIdx=0; apIdx<=(frmKensaku.TaishoFrom_Month.length-1) ; apIdx++)
	{
		if (frmKensaku.TaishoFrom_Month.options[apIdx].value == apFrom_Month){
		    frmKensaku.TaishoFrom_Month.options[apIdx].selected = true;
		    break;
		}	 
	}
	for (apIdx=0; apIdx<=(frmKensaku.TaishoFrom_Day.length-1) ; apIdx++)
	{
		if (frmKensaku.TaishoFrom_Day.options[apIdx].value == apFrom_Day){
		    frmKensaku.TaishoFrom_Day.options[apIdx].selected = true;
		    break;
		}	 
	}

	//対象日To：システム日付
	var apstrSys = new Date()
	var apstrTo = new Date();
		apstrTo.setYear(Number(apFrom_Year));
		apstrTo.setMonth(Number(apFrom_Month));
		apstrTo.setDate(Number(apFrom_Day-1));
	if (apstrTo<apstrSys && frmKensaku.selKigyo.selectedIndex!=0){
		var apstrTo_Year = apstrTo.getFullYear();
		var apstrTo_Month = apstrTo.getMonth()+1;
		var apstrTo_Day = apstrTo.getDate();}
	else{
		var apstrTo_Year = apstrSys.getFullYear();
		var apstrTo_Month = apstrSys.getMonth()+1;
		var apstrTo_Day = apstrSys.getDate();}

	for (apIdx=0; apIdx<=(frmKensaku.TaishoTo_Year.length-1) ; apIdx++)
	{
		if (frmKensaku.TaishoTo_Year.options[apIdx].value == apstrTo_Year){
		    frmKensaku.TaishoTo_Year.options[apIdx].selected = true;
		    break;
		}	 
	}
	for (apIdx=0; apIdx<=(frmKensaku.TaishoTo_Month.length-1) ; apIdx++)
	{
		if (frmKensaku.TaishoTo_Month.options[apIdx].value == apstrTo_Month){
		    frmKensaku.TaishoTo_Month.options[apIdx].selected = true;
		    break;
		}	 
	}
	for (apIdx=0; apIdx<=(frmKensaku.TaishoTo_Day.length-1) ; apIdx++)
	{
		if (frmKensaku.TaishoTo_Day.options[apIdx].value == apstrTo_Day){
		    frmKensaku.TaishoTo_Day.options[apIdx].selected = true;
		    break;
		}	 
	}

	afGetYoubiFrom();
	afGetYoubiTo();
	return true;
}

//******** add-start Rev 9.10.15 By 鈴木 金額表示区分追加
//クッキー保存
function asjSetCookie(){
	//金額表示区分
	if (frmKensaku.rdoDispMoneyKbn[0] != undefined) {
		if (frmKensaku.rdoDispMoneyKbn[0].checked == true) {
			csSetCookie('gur050_Tanka',"0");
		} else {
			csSetCookie('gur050_Tanka',"1");
		}
	}
	//表示区分
	if (frmKensaku.rdoDisp[0] != undefined) {
		if (frmKensaku.rdoDisp[0].checked == true) {
			csSetCookie('gur050_disp',"0");
		} else {
			if (frmKensaku.rdoDisp[1].checked == true) {
				csSetCookie('gur050_disp',"1");
			} else {
				csSetCookie('gur050_disp',"2");
			}
		}
	}
	
}

//クッキー保存値取得
function asjGetCookie(){
	//金額表示区分
	if (frmKensaku.rdoDispMoneyKbn[0] != undefined) {
		var xTanka = "";
		xTanka = csGetCookie("gur050_Tanka");
		if (xTanka == "1") {
			frmKensaku.rdoDispMoneyKbn[0].checked = false
			frmKensaku.rdoDispMoneyKbn[1].checked = true
		} else {
			frmKensaku.rdoDispMoneyKbn[0].checked = true
			frmKensaku.rdoDispMoneyKbn[1].checked = false
		}
	}
	//表示区分
	if (frmKensaku.rdoDisp[0] != undefined) {
		var xDisp = "";
		xDisp = csGetCookie("gur050_disp");
		if (xDisp == "1") {
			frmKensaku.rdoDisp[0].checked = false
			frmKensaku.rdoDisp[1].checked = true
			frmKensaku.rdoDisp[2].checked = false
		} else {
			if (xDisp == "0") {
				frmKensaku.rdoDisp[0].checked = true
				frmKensaku.rdoDisp[1].checked = false
				frmKensaku.rdoDisp[2].checked = false
			} else {
				frmKensaku.rdoDisp[0].checked = false
				frmKensaku.rdoDisp[1].checked = false
				frmKensaku.rdoDisp[2].checked = true
			}
		}
	}
}
//******** add-end   Rev 9.10.15 By 鈴木

// --- add sta Rev 11.9.16 --- 
function asjSetListFrameSize(jFlg){

	if (jFlg != 1){
		// 金額表示区分非表示の場合、リストの高さを狭くする
		parent.document.getElementById("fraParent").rows = "230px,*";
	}

}
// --- add end Rev 11.9.16 --- 

var subWin;
//企業・店舗検索ｻﾌﾞｳｨﾝﾄﾞｳ CLOSE処理
function asSubWinClose(){

	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
//企業検索ｻﾌﾞｳｨﾝﾄﾞｳを開く
function asOpenKigyoSubWin(apstrKigyo, vChoaiFlg){
	var url	
	var option
	url = '../../gu/gur051/kigyo/kigyo_serch.asp?selKigyo=' + apstrKigyo + "&isChoai=" + vChoaiFlg;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

-->
</script>

</head>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID

Dim agstrKigyoDataTbl()			'企業保存配列
Dim agintKigyoDataCnt			'企業保存配列・件数
Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim agstrEigyoDataTbl()			'営業所保存配列
Dim agintEigyoCnt				'営業所数
	
	'***** add-start Rev 9.10.15 By 鈴木 金額表示区分追加
	Dim apblnFlgDispMoneyKbn
	
	Call csSetCookie
	Call csGetCookie
	'***** add-end   Rev 9.10.15 By 鈴木

    '***** add-start Rev 24.1.24 by 村山
    Dim agintChoaiFlg     '帳合先モジュール判定用フラグ
    If Request("isChoai") = "1" Then
        agintChoaiFlg = 1
    Else
        agintChoaiFlg = 0
    End If
    '***** add-end   Rev 24.1.24 by 村山
		
	call asMain()
	call csOpenSiireSubWin()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/15 Ver 001 版数を001とする  by toho大森
'*            : 2024/01/24 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = Session.SessionID

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

    '検索条件の営業所データ取得(帳合先ユーザログインの場合は不要)
    if agintChoaiFlg = 0 then
	    if (afGetEigyo=false) then
		    call asErrorHTML
		    exit sub
	    end if
    end if
	
	'検索条件の企業データ取得
	if (afGetKigyo=false) then
		call asErrorHTML
		exit sub
	end if
	
	'表示金額区分の表示フラグを取得
	If (afGetFlgDispMoneyDispKbn = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Function afGetFlgDispMoneyDispKbn()
'************************************************************************
'*  関数名　　: Function afGetFlgDispMoneyDispKbn() 
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/10/15 Ver 001 版数を001とする by 鈴木
'*  　　　　　: 2011/09/16 Rev 11.9.16 金額非表示、帳票タイトル選択追加対応 by y.ikematsu
'*            : 2024/01/24 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xarrTempData()
	Dim xlngTempCnt

	afGetFlgDispMoneyDispKbn = False
	
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT M_店舗.店舗CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  INNER JOIN M_店舗仕入先選択 ON "
	xSql = xSql & "    M_店舗.店舗CD = M_店舗仕入先選択.店舗CD AND M_店舗.企業CD = M_店舗仕入先選択.企業CD "
	xSql = xSql & "  INNER JOIN M_企業仕入先 ON "
	xSql = xSql & "    M_店舗.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & " WHERE M_店舗.企業CD IN ("
	For xIdx = 0 To Ubound(agstrKigyoDataTbl, 2)
		If xIdx <> 0 Then
			xSql = xSql & ","
		End If
		xSql = xSql & agstrKigyoDataTbl(0, xIdx)
	Next
	xSql = xSql & " ) "
	xSql = xSql & "   AND M_店舗.FC区分 = 1"
	xSql = xSql & "   AND M_企業仕入先.店舗仕入単価設定区分 <> 1 " 
    If agintChoaiFlg = 1 Then
        xSql = xSql & " AND EXISTS ("
        xSql = xSql & "     SELECT *"
        xSql = xSql & "     FROM M_ﾄｰﾎｰ取引帳合先店舗関連"
        xSql = xSql & "     WHERE"
        xSql = xSql & "         M_ﾄｰﾎｰ取引帳合先店舗関連.帳合仕入先CD = " & aglngKigyoCd
        xSql = xSql & "         AND M_ﾄｰﾎｰ取引帳合先店舗関連.企業CD = M_企業仕入先.企業CD"
        xSql = xSql & "         AND M_ﾄｰﾎｰ取引帳合先店舗関連.メーカー仕入先CD = M_企業仕入先.仕入先CD"
        xSql = xSql & "         AND M_ﾄｰﾎｰ取引帳合先店舗関連.メーカー仕入先CD = M_店舗仕入先選択.仕入先CD"
        xSql = xSql & " )"
    Else
        xSql = xSql & " AND M_店舗仕入先選択.仕入先CD = " & aglngKigyoCd
	    xSql = xSql & " AND M_企業仕入先.仕入先CD = " & aglngKigyoCd
    End If

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xlngTempCnt, xarrTempData, True)
		Case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetFlgDispMoneyDispKbn(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			Exit Function
	End Select
	
	'フラグ設定
	apblnFlgDispMoneyKbn = (xlngTempCnt <> 0)
	
	'正常終了
	afGetFlgDispMoneyDispKbn = True
End Function
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/12/04 Ver 001 版数を001とする  by 不老
'*            : 2024/01/24 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
dim xSql	'SQL文
dim agblnResultFlg	'結果フラグ
dim aplngIdx	'ループカウンタ

	afGetKigyo = false
    xSql = ""
			   
    If agintChoaiFlg = 1 Then
        '帳合先モジュールの場合
        xSql = xSql & " SELECT"
        xSql = xSql & "     M_企業.企業CD"
        xSql = xSql & "     , M_企業.企業略称"
        xSql = xSql & "     , MIN("
        xSql = xSql & "         CASE"
        xSql = xSql & "             WHEN MAX買掛.締年月日 IS NULL"
        xSql = xSql & "                 THEN convert(VARCHAR, M_企業仕入先.締日)"
        xSql = xSql & "             ELSE MAX買掛.締年月日"
        xSql = xSql & "             END"
        xSql = xSql & "     )"
        xSql = xSql & " FROM"
        xSql = xSql & "     M_企業選択 WITH (NOLOCK)"
        xSql = xSql & "     INNER JOIN M_ﾄｰﾎｰ取引帳合先店舗関連 WITH (NOLOCK)"
        xSql = xSql & "         ON M_企業選択.仕入先CD = M_ﾄｰﾎｰ取引帳合先店舗関連.メーカー仕入先CD"
        xSql = xSql & "         AND M_企業選択.企業CD = M_ﾄｰﾎｰ取引帳合先店舗関連.企業CD"
        xSql = xSql & "     INNER JOIN M_企業 WITH (NOLOCK)"
        xSql = xSql & "         ON M_企業.企業CD = M_ﾄｰﾎｰ取引帳合先店舗関連.企業CD"
        xSql = xSql & "     LEFT JOIN M_企業仕入先 WITH (NOLOCK)"
        xSql = xSql & "         ON M_企業仕入先.企業CD = M_企業選択.企業CD"
        xSql = xSql & "         AND M_企業仕入先.仕入先CD = M_企業選択.仕入先CD"
        xSql = xSql & "     LEFT JOIN ("
        xSql = xSql & "         SELECT"
        xSql = xSql & "             企業CD"
        xSql = xSql & "             , 仕入先CD"
        xSql = xSql & "             , MAX(買掛締年月日) AS 締年月日"
        xSql = xSql & "         FROM"
        xSql = xSql & "             S_買掛締F WITH (NOLOCK)"
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "             企業CD"
        xSql = xSql & "             , 仕入先CD"
        xSql = xSql & "     ) MAX買掛"
        xSql = xSql & "         ON M_企業選択.仕入先CD = MAX買掛.仕入先CD"
        xSql = xSql & "         AND M_企業選択.企業CD = MAX買掛.企業CD"
        xSql = xSql & " WHERE"
        xSql = xSql & "     M_ﾄｰﾎｰ取引帳合先店舗関連.帳合仕入先CD = " & aglngKigyoCd
        xSql = xSql & " GROUP BY"
        xSql = xSql & "     M_企業.企業CD"
        xSql = xSql & "     , M_企業.企業略称"
        xSql = xSql & " ORDER BY"
        xSql = xSql & "     M_企業.企業CD"
    Else
        '帳合先モジュールでない場合
        xSql = xSql & " SELECT"
        xSql = xSql & "     M_企業仕入先.企業CD"
        xSql = xSql & "     , M_企業.企業略称"
        xSql = xSql & "     , CASE"
        xSql = xSql & "         WHEN MAX買掛.締年月日 IS NULL"
        xSql = xSql & "             THEN convert(VARCHAR, M_企業仕入先.締日)"
        xSql = xSql & "         ELSE MAX買掛.締年月日"
        xSql = xSql & "         END"
        xSql = xSql & " FROM"
        xSql = xSql & "     M_企業選択 WITH (NOLOCK)"
        xSql = xSql & "     INNER JOIN M_企業仕入先 WITH (NOLOCK)"
        xSql = xSql & "         ON M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
        xSql = xSql & "         AND M_企業選択.企業CD = M_企業仕入先.企業CD"
        xSql = xSql & "     INNER JOIN M_企業 WITH (NOLOCK)"
        xSql = xSql & "         ON M_企業仕入先.企業CD = M_企業.企業CD"
        xSql = xSql & "     LEFT JOIN ("
        xSql = xSql & "         SELECT"
        xSql = xSql & "             企業CD"
        xSql = xSql & "             , 仕入先CD"
        xSql = xSql & "             , MAX(買掛締年月日) AS 締年月日"
        xSql = xSql & "         FROM"
        xSql = xSql & "             S_買掛締F WITH (NOLOCK)"
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "             企業CD"
        xSql = xSql & "             , 仕入先CD"
        xSql = xSql & "     ) MAX買掛"
        xSql = xSql & "         ON M_企業選択.仕入先CD = MAX買掛.仕入先CD"
        xSql = xSql & "         AND M_企業選択.企業CD = MAX買掛.企業CD"
        xSql = xSql & " WHERE"
        xSql = xSql & "     M_企業仕入先.仕入先CD = " & aglngKigyoCd
        xSql = xSql & " ORDER BY"
        xSql = xSql & "     M_企業仕入先.企業CD"
    End If

	agblnResultFlg = cfMkArraySearchData(xSql, agintKigyoDataCnt, agstrKigyoDataTbl, True)
	select case agblnResultFlg
		case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetKigyo(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			agintError = 99
			exit function
		case SQL_DATA_NONE
			agintError = 1
			exit function
		case SQL_SUCCESS
	end select

	afGetKigyo = true
	
End function
%>

<%
function afGetEigyo()
'************************************************************************
'*  関数名　　: function afGetEigyo() 
'*  機能概要　: 検索条件の営業所データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/12/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'結果フラグ

	afGetEigyo = false
			   
	xSql = " SELECT 営業所CD,営業所略称 FROM M_仕入先営業所"
	xSql = xSql & " WHERE M_仕入先営業所.仕入先CD=" & aglngKigyoCd 
	xSql = xSql & " ORDER BY M_仕入先営業所.営業所CD"

	xResult = cfMkArraySearchData(xSql, agintEigyoCnt,agstrEigyoDataTbl,True)
	if xResult = SQL_NG then
		Call csOutputLogTxt(Err.number, "afGetEigyo(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		agintError = 99
		exit function
	end if

	afGetEigyo = true
	
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/15 Ver 001 版数を001とする  by toho大森
'*  　　　　　: 2009/10/15 Ver 002 表示単位を追加 by 鈴木
'*  　　　　　: 2011/09/16 Rev 11.9.16 金額非表示、帳票タイトル選択追加対応 by y.ikematsu
'*            : Rev 16.10.4 No.16_036 売掛元帳機能追加対応 by 佐藤
'*            : Rev 24.1.24 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintLastDate
Dim apintYear_From
Dim apintMonth_From
Dim apintDay_From
Dim apstrSql
Dim apintYear_To
Dim apintMonth_To
Dim apintDay_to
Dim apintTemp
Dim apstrTemp
' --- add sta Rev 11.9.16 --- 
Dim xMoneyKbn
' --- add end Rev 11.9.16 --- 
	
	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
	
	apintYear_From  = Year(Format(dateadd("m",-1,now),"yyyy/mm/dd"))
	apintMonth_From = Month(Format(dateadd("m",-1,now),"yyyy/mm/dd"))
	apintDay_From   = 1
	apintYear_To  = Year(Date())
	apintMonth_To = Month(Date())
	apintDay_To   = Day(Date())
	
	xMoneyKbn = 0
	If apblnFlgDispMoneyKbn Then
		'金額表示区分表示
		xMoneyKbn = 1
	End If

    '全企業CD取得
    Dim xIdx
    Dim xTempKigyoCode
    Const X_IDX_KIGYO_CODE = 0 '企業CD
    For xIdx = 0 To UBound(agstrKigyoDataTbl, 2)
        If xIdx = 0 Then
            xTempKigyoCode = agstrKigyoDataTbl(X_IDX_KIGYO_CODE, xIdx)
        Else
            xTempKigyoCode = xTempKigyoCode & ", " & agstrKigyoDataTbl(X_IDX_KIGYO_CODE, xIdx)
        End If
    Next

%>
	
	<!--HTML本文開始-->
	<body onload="frmKensaku.selKigyo.focus();afGetYoubiFrom();afGetYoubiTo();asjGetCookie();asjSetListFrameSize('<%=xMoneyKbn%>');">
<% ' --- add sta Rev 11.9.16 --- %>
	<%'*****カレンダーページ*******************************************%>
	<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
	</div>
	<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
	</div>
<% ' --- add end Rev 11.9.16 --- %>
	
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<!--ボタン部-->
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELLING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELLING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELLING_TABLE_BORDERCOLORLIGHT %>">
<%if agintChoaiFlg = 0 then %>
    <tr>
		<td WIDTH="70px" bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">営業所</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
		<select name="selEigyo" style="WIDTH: 100%">
			<option selected value="NOSELECT">選択無し</option>
<%	for i=0 to agintEigyoCnt-1	%>
			<option value="<%=agstrEigyoDataTbl(0,i)%>"><%=agstrEigyoDataTbl(1,i)%></option>
<%	next	%>
			<option value="0">未設定(営業所無)</option>
		</select></td></tr>
<% end if %>
	<tr>
		<td bgcolor="<% = REFFER_TABLE_TITLE_SEARCH %>" style="cursor:pointer;" nowrap>
		<%'検索用の背景色はgj系と同じものを使用 %>
			<font color="white">企業名</font>
			<img src="../images/megane.gif" id="btnKigyoSearch" name="btnKigyoSearch" alt="企業検索" WIDTH="17px" HEIGHT="17px"
			onclick="asSubWinClose();asOpenKigyoSubWin('frmKensaku.selKigyo', <%=agintChoaiFlg %>, );">
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<select name="selKigyo" style="WIDTH: 100%" multiple size="5" onChange="afSet_FromTo();">
				<option selected value="0">選択無し</option>
			<%
				for i=0 to agintKigyoDataCnt-1
			%>
					<option value="<% = agstrKigyoDataTbl(0,i)%>"><% = agstrKigyoDataTbl(1,i) %></option>
			<%
				next
			%>
			</select>
				<INPUT type="hidden" name="hidShimebi0" value="<%=left(Format(dateadd("d",-1,left(Format(dateadd("m",-1,now),"yyyy/mm/dd"),8) & "01"),"yyyy/mm/dd"),8) & "99"%>">
				<%
				aplngIdx = 0
				Do until aplngIdx > ubound(agstrKigyoDataTbl,2)  
					if len(agstrKigyoDataTbl(2,aplngIdx))=2 then
						if cint(agstrKigyoDataTbl(2,aplngIdx))>day(date) then
							agstrKigyoDataTbl(2,aplngIdx) = year(dateadd("m",-2,date)) & "/" & right ("0" & month(dateadd("m",-2,date)),2) & "/" & right("0" & agstrKigyoDataTbl(2,aplngIdx),2)
						else
							agstrKigyoDataTbl(2,aplngIdx) = year(dateadd("m",-1,date)) & "/" & right ("0" & month(dateadd("m",-1,date)),2) & "/" & right("0" & agstrKigyoDataTbl(2,aplngIdx),2)
						end if	
					end if
				%>
					<INPUT type="hidden" name="hidShimebi<%=aplngIdx+1%>" value="<% = agstrKigyoDataTbl(2,aplngIdx) %>">
				<%		
					aplngIdx = aplngIdx + 1
				Loop
				%>
		</td>
    </tr>
    
    <tr>
		<td bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">対象日</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<!--年From-->
			<select size="1" id="idTaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = apintYear_From then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月From-->
			<select size="1" id="idTaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = 1 to  12
		
				if aplngIdx = apintMonth_From then	'システム月か？%>
					<option value="<%=Right("0" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=Right("0" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			
			<!--日From-->
			<select size="1" id="idTaishoFrom_Day" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = apintDay_From then	%>
					<option value="<%=Right("0" & aplngIdx, 2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=Right("0" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="YoubiFrom"></font>
<% ' --- add sta Rev 11.9.16 --- %>
			<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
				 onclick="csSetCalender('idTaishoFrom_Year','idTaishoFrom_Month','idTaishoFrom_Day','売上日(FROM)',null,afGetYoubiFrom,'<%=Clng(aplngYear_First)%>','<%=Clng(aplngYear_Last)%>');
					      csSetCloseCalender();">
<% ' --- add end Rev 11.9.16 --- %>
			&nbsp;～　<br>
			
			<!--年To-->
			<select size="1" id="idTaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = apintYear_To then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月To-->
			<select size="1" id="idTaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = apintMonth_To then	'システム月か？%>
					<option value="<%=Right("0" & aplngIdx, 2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=Right("0" & aplngIdx, 2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
			<!--日To-->
			<select size="1" id="idTaishoTo_Day" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = 1 to  31
				if (aplngIdx = apintDay_to) then	%>
					<option value="<%=Right("0" & aplngIdx, 2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=Right("0" & aplngIdx, 2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="YoubiTo"></font>
<% ' --- add sta Rev 11.9.16 --- %>
			<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
				 onclick="csSetCalender('idTaishoTo_Year','idTaishoTo_Month','idTaishoTo_Day','売上日(TO)',null,afGetYoubiTo,'<%=Clng(aplngYear_First)%>','<%=Clng(aplngYear_Last)%>');
					      csSetCloseCalender();">
<% ' --- add end Rev 11.9.16 --- %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">表示区分</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<input name="rdoDisp" type="radio" value="0" id=radio1 style="display:none"><!--残高金額-->
			<input name="rdoDisp" type="radio" value="1" checked id=radio2>全伝票
			<input name="rdoDisp" type="radio" value="2" id=radio3 >差異伝票のみ
		</td>
	</tr>
<%'***** add-start Ver002 By 鈴木 金額表示区分追加%>
	<%If apblnFlgDispMoneyKbn Then%>
	<tr>
		<td bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">金額表示区分</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<input name="rdoDispMoneyKbn" type="radio" value="0" checked>本部金額
			<input name="rdoDispMoneyKbn" type="radio" value="1">店舗金額
		</td>
	</tr>
	<%Else%>
	<input name="rdoDispMoneyKbn" type="hidden" value="0">
	<%End If%>
<%'***** add-end   Ver002 By 鈴木%>

<% ' --- add sta Rev 11.9.16 --- %>
<!--
	<tr>
		<td bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap><font color="white">帳票タイトル</font></td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<input name="rdoListTitle" type="radio" value="0" checked>売掛元帳
			<input name="rdoListTitle" type="radio" value="1">請求書
		</td>
	</tr>
        -->
<% ' --- add end Rev 11.9.16 --- %>
	<tr>
		<td bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">出力単位</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" width="220px">
			<select name="selMeisai" style="WIDTH: 120px">
			<option value="2">店舗合計</option>
			<option selected value="0">伝票単位</option>
			<option value="1">伝票明細単位</option>
			</select>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" width="120px">
		<input type="button" style="WIDTH: 100px" name="btnReset" value="入力リセット" onclick="reset();afGetYoubiFrom();afGetYoubiTo();asjGetCookie();">
		</td>
	</tr>
	</table>
	<input name="allKigyoCode" type="hidden" value="<%cwStr(xTempKigyoCode) %>">
    <input name="isChoai" type="hidden" value="<%=agintChoaiFlg%>" >
	<%if agintChoaiFlg = 1 then %>
        <input type="hidden" name="selEigyo" value="NOSELECT" >
    <%end if %>
	</form>
	</body>

	</html>
<%

End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/15 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>