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
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示する
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by ?a?J
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by ?N?c
'*              : 2006/05/30 Ver 003 HTML整理　by 山村
'*              : 2009/05/12 Ver 9.5.12 FCオーナー企業名表示対応
'*              : 2010/03/20 Ver 10.3.20 SVF化 by M.Iiduka
'*              : 2010/05/13 Rev 10.5.13 業者情報の出力選択を追加 by 鈴木
'*              : 2011/05/23 Rev 11.5.23 CK在庫対応(企業機能追加) by 神田
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
'■変数宣言
Dim apintErrCd			'エラーコード
Dim aplngGyoshaCd		'ログオン仕入先CD
Dim apintEigyoCd		'ログオン営業所CD
Dim apintKigyoCd		'ログオン企業CD
Dim apintKidouFlg		'起動元ﾌﾗｸﾞ(0:仕入先起動 , 9:企業起動)
'企業一覧用変数
Dim aparrKigyoDataTbl()
Dim apintKigyoDataCnt
Dim aplngKigyoCdText	'企業CD(ｶﾝﾏ区切り編集)
'店舗一覧用変数
Dim aparrTenpoDataTbl()
Dim apintTenpoDataCnt
'科目一覧用変数
Dim apstrKamokuDataTbl()
Dim apintKamokuDataCnt
'仕入先一覧用変数
Dim apstrShiireDataTbl()
Dim apintShiireDataCnt
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script Language="JavaScript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

// 対象日チェック
function afTaishobiChk()
{
	// クッキー保存
	asjSetCookie();
	
	// 日付の妥当性チェック
	<% csChkDate "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day" %>
	<% csChkDate "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>
	// 大小比較チェック
	<% csDatecompare "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>
	
	//仕入先CDの編集
	if (document.frmKensaku.selShiire){
		
		var jShiireValue = document.frmKensaku.selShiire[document.frmKensaku.selShiire.selectedIndex].value;
		var jIdx
		if (jShiireValue == 'NOSELECT'){
			
			for (jIdx = 1; jIdx < document.frmKensaku.selShiire.length; jIdx++){
				if (jIdx == 1){
					jShiireValue = document.frmKensaku.selShiire[jIdx].value;
				}else{
					jShiireValue = jShiireValue + ',' + document.frmKensaku.selShiire[jIdx].value;
				}
			}
		}
		document.frmKensaku.hidSelShiireCd.value = jShiireValue;
	}
	
	return true;
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","YoubiFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day","YoubiTo" %>
	return true;
}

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

// 店舗検索ウィンドウを開く
function asOpenTenpoSubWin(apstrTenpo,apstrKigyo,apstrBaseDate){
	var url
	var option
	url = '../subwin/tenpo_heiten/tenpo_heiten.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrBaseDate;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//仕入先検索ｳｨﾝﾄﾞｳを開く
function asOpenShiireWin(vKigyoCd,vShiireForm){

	var url
	var option
	url = '../subwin/shiire_zaiko/shiire_zaiko.asp?selShiire=' + vShiireForm + '&apstrKigyo=' + vKigyoCd;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//仕入先ﾛｸﾞｲﾝ時のみ
//ｶﾚﾝﾀﾞｰ表示時ﾌﾚｰﾑ枠ｾｯﾄ
function asSetFrameSize(vFlg){

<%If Cstr(Trim(SESSION("PROCID"))) = "GJR089" Then%>
	if (vFlg == 0){
		parent.document.getElementById("fraParent").rows = "180px,*";
	}else{
		parent.document.getElementById("fraParent").rows = "130px,*";
	}
<%End If%>
}
//ｶﾚﾝﾀﾞｰ非表示時関数
function asCloseCalenderFnc(){
	asSetFrameSize(1);
}

// クッキー保存
function asjSetCookie()
{
	// 出力企業
	if (document.frmKensaku.chkOutput){
		var xChkOutput = 0
		if (document.frmKensaku.chkOutput.checked == true) {
			xChkOutput = 1
		}
		csSetCookie("OutputChk", xChkOutput);
	}
	
	// 出力情報(控)
	if (document.frmKensaku.chkHikaeInfo){
		var xHikaeInfo = 0
		if (document.frmKensaku.chkHikaeInfo.checked == true) {
			xHikaeInfo = 1
		}
		csSetCookie("HikaeInfo", xHikaeInfo);
	}
}

// クッキー取得
function asjGetCookie()
{
	// 出力企業
	if (document.frmKensaku.chkOutput){
		if (csGetCookie("OutputChk") == 1) {
			document.frmKensaku.chkOutput.checked = true;
			document.frmKensaku.hidOutput.value = 1;
		}
	}
	
	// 出力情報(控)
	if (document.frmKensaku.chkHikaeInfo){
		if (csGetCookie("HikaeInfo") == 1) {
			document.frmKensaku.chkHikaeInfo.checked = true;
			document.frmKensaku.hidHikaeInfo.value = 1;
		}
	}
}

//hidden値設定
function asSetChkBoxHidden(vChkObjct,vHiddenObj){

	if (vChkObjct.checked == true){
		vHiddenObj.value = 1;
	}else{
		vHiddenObj.value = 0;
	}
}

//-->
</script>
</head>

<%
	'共通JavaScript関数の呼出
	Call csSetCookie
	Call csGetCookie
	Call csChgSecondListValue()
	Call csOpenKigyoSubWin2()
	Call csOpenTenpoSubWin()
	
	'主処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'セッション値のセット
	aplngGyoshaCd = CLng(Trim(Session("wk_ComCD")))
	apintEigyoCd  = CInt(Trim(Session("wk_BrcCD")))
	apintKigyoCd  = Clng(Trim(Session("wk_ComCD")))
	apintKidouFlg = Cint(Right(Trim(SESSION("PROCID")),1))
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(kensaku.asp):DB接続ｴﾗｰ:" & err.Description, "Error", SESSION("PROCID"))
		apintErrCd = 99
		Call asErrorHTML
		Exit Sub
	End If
	

	'各ﾃﾞｰﾀ取得
	If apintKidouFlg = 0 Then
	'** 仕入先ﾛｸﾞｲﾝ時 ***********

		'検索条件の企業データ取得
		If Not afGetKigyo() Then
			Call asErrorHTML
			Call cfCloseDatabase
			Exit Sub
		End If

		'検索条件の店舗データ取得
		If Not afGetShiireTenpo() Then
			Call asErrorHTML
			Call cfCloseDatabase
			Exit Sub
		End If

		'検索条件の科目データ取得
		If Not afGetKamoku() Then
			Call asErrorHTML
			Call cfCloseDatabase
			Exit Sub
		End If

	Else
	'** 企業ﾛｸﾞｲﾝ時 ***************

		'検索条件の仕入先データ取得
		If Not afGetShiireData() Then
			Call asErrorHTML
			Call cfCloseDatabase
			Exit Sub
		End If

		'検索条件の店舗データ取得
		If Not afGetKigyoTenpo() Then
			Call asErrorHTML
			Call cfCloseDatabase
			Exit Sub
		End If

	End If

    'データベース接続解除
	Call cfCloseDatabase

	'HTML作成
	Call asMakeHTML
	
End Sub
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名		: function afGetKigyo() 
'*  版数		: 002
'*  機能概要	: 検索条件の企業データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*				: 2001/04/02 Ver 002 企業の表示対象の修正 by 山村
'*				: Rev.11.09.26 営業所指定ログイン時、対象外の企業が表示されるバグを修正(gjr250を引用) by 田坂
'************************************************************************
	Dim xSql
	Dim xIdx
	
	afGetKigyo = False
	
	xSql = ""
	xSql = xSql & "SELECT DISTINCT "
	xSql = xSql & "       M_店舗仕入先選択.企業CD"
	xSql = xSql & "     , M_企業.企業略称 "
	xSql = xSql & "  FROM M_店舗仕入先選択"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_仕入先営業所設定"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業仕入先"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業.企業CD "
	xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD = " & aplngGyoshaCd
	If apintEigyoCd <> 0 Then
		xSql = xSql & " AND M_仕入先営業所設定.営業所CD = " & apintEigyoCd
	end if
	xSql = xSql & " ORDER BY 1"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKigyoDataCnt, aparrKigyoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'企業CD(ｶﾝﾏ区切り編集)
	aplngKigyoCdText = ""
	For xIdx = 0 To Ubound(aparrKigyoDataTbl,2)
		If xIdx = 0 Then
			aplngKigyoCdText = aplngKigyoCdText & aparrKigyoDataTbl(0,xIdx)
		Else
			aplngKigyoCdText = aplngKigyoCdText & "," & aparrKigyoDataTbl(0,xIdx)
		End If
	Next
	
	afGetKigyo = True
End Function
%>

<%
Function afGetShiireTenpo()
'************************************************************************
'*  関数名		: Function afGetShiireTenpo() 
'*  版数		: 003
'*  機能概要	: 検索条件の店舗データ取得(仕入先ﾛｸﾞｲﾝ時)
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*				: 2006/05/29 Ver 002 店舗を絞込むように修正  by 山村
'*				: 2009/05/12 Ver 9.5.12 閉店店舗対応  by 片平
'*  　　　　　　: 2011/05/23 Rev 11.5.23 店舗ﾃﾞｰﾀが存在しなくてもｴﾗｰにしない by 神田
'************************************************************************
	Dim xSql
	Dim xResult
	
	afGetShiireTenpo = False
	
	xSql = ""
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗仕入先選択"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD" 
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM M_仕入先営業所設定"
	xSql = xSql & "         WHERE 仕入先CD = " & aplngGyoshaCd
	xSql = xSql & "       ) M_仕入先営業所設定"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD   = M_仕入先営業所設定.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD   = M_仕入先営業所設定.店舗CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD = " & aplngGyoshaCd
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111) "
	xSql = xSql & "             ELSE '9999/99/99' END"
	xSql = xSql & "       ) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	If apintEigyoCd = 0 Then
		xSql = xSql & "   AND M_仕入先営業所設定.仕入先CD Is Null"
	Else
		xSql = xSql & "   AND M_仕入先営業所設定.営業所CD = " & apintEigyoCd
	End If
	xSql = xSql & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
	'SQL実行
	xResult = cfMkArraySearchData(xSql,apintTenpoDataCnt,aparrTenpoDataTbl,false)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetShiireTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
'			apintErrCd = 2
'			Exit Function
	End Select
	
	'親子セレクトボックス生成
	cgstrSecondValueNm	= "valTenpo"							'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtTenpo"							'店舗リストボックスTEXT  JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"							'店舗リスト企業毎カウントJAVA格納配列名
	Call csMoveArray(aparrKigyoDataTbl,cgintFirst)				'配列セット(企業)
	Call csMoveArray(aparrTenpoDataTbl,cgintSecond)				'配列セット(店舗)
	Call csMakeSecondArray(xResult,apintKigyoDataCnt,0,0,1,2)	'Java配列セット
	
	afGetShiireTenpo = True
	
End Function
%>

<%
Function afGetKamoku()
'************************************************************************
'*  関数名		: Function afGetKamoku() 
'*  版数		: 003
'*  機能概要	: 検索条件の科目データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2011/05/23 Ver 001 版数を001とする by 神田
'************************************************************************
	Dim xSql
	Dim xResult
	
	afGetKamoku = False
	
	xSql = ""
	xSql = xSql & "SELECT M_科目.企業CD"
	xSql = xSql & "     , M_科目.科目CD"
	xSql = xSql & "     , M_科目.科目名称"
	xSql = xSql & "  FROM M_科目"
	xSql = xSql & " WHERE M_科目.企業CD IN (" & aplngKigyoCdText & ")"
	xSql = xSql & "   AND M_科目.集計科目CD = 0"
	xSql = xSql & " ORDER BY M_科目.企業CD,M_科目.科目CD"
	'SQL実行
	xResult = cfMkArraySearchData(xSql,apintKamokuDataCnt,apstrKamokuDataTbl,false)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKamoku(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 2
			Exit Function
	End Select

	'親子セレクトボックス生成
	cgstrSecondValueNm	= "valKamoku"							'科目リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtKamoku"							'科目リストボックスTEXT  JAVA格納配列名
	cgstrSecondCountNm	= "cntKamoku"							'科目リスト企業毎カウントJAVA格納配列名
	Call csMoveArray(aparrKigyoDataTbl,cgintFirst)				'配列セット(企業)
	Call csMoveArray(apstrKamokuDataTbl,cgintSecond)			'配列セット(科目)
	Call csMakeSecondArray(xResult,apintKigyoDataCnt,0,0,1,2)	'Java配列セット
	
	afGetKamoku = True
	
End Function
%>

<%
Function afGetShiireData()
'************************************************************************
'*  関数名		: Function afGetShiireData() 
'*  版数		: 001
'*  機能概要	: 検索条件の仕入先データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2011/05/23 Ver 001 版数を001とする by 神田
'************************************************************************
	Dim xSql
	Dim xResult
	
	afGetShiireData = False

	xSql = ""
	xSql = xSql & " SELECT M_食材在庫情報_卸.業者CD"
	xSql = xSql & "      , M_仕入先.仕入先略称"
	xSql = xSql & "   FROM M_食材在庫情報_卸"
	xSql = xSql & "  INNER JOIN"
	xSql = xSql & "        M_仕入先"
	xSql = xSql & "     ON M_食材在庫情報_卸.業者CD = M_仕入先.仕入先CD"
	xSql = xSql & " WHERE M_食材在庫情報_卸.企業CD = " & apintKigyoCd
	xSql = xSql & "   AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
	xSql = xSql & " GROUP BY M_食材在庫情報_卸.業者CD,M_仕入先.仕入先略称"
	'SQL実行
	xResult = cfMkArraySearchData(xSql,apintShiireDataCnt,apstrShiireDataTbl,false)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetShiireData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 3
			Exit Function
	End Select
	
	afGetShiireData = True
	
End Function
%>

<%
Function afGetKigyoTenpo()
'************************************************************************
'*  関数名		: Function afGetKigyoTenpo() 
'*  版数		: 001
'*  機能概要	: 検索条件の店舗データ取得(企業ﾛｸﾞｲﾝ時)
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2011/05/23 Ver 001 版数を001とする by 神田
'************************************************************************
	Dim xSql
	Dim xResult
	
	afGetKigyoTenpo = False

	xSql = ""
	xSql = xSql & "SELECT M_店舗.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.企業CD = " & apintKigyoCd
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111) "
	xSql = xSql & "             ELSE '9999/99/99' END"
	xSql = xSql & "       ) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	xSql = xSql & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
	'SQL実行
	xResult = cfMkArraySearchData(xSql,apintTenpoDataCnt,aparrTenpoDataTbl,false)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyoTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 3
			Exit Function
	End Select
	
	afGetKigyoTenpo = True
	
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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2009/05/12 Ver 9.5.12 FCオーナー企業名表示対応 by 片平
'*  　　　　　: Rev.11.09.26 営業所指定ログイン時、対象外の企業が表示されるバグを修正 by 田坂
'************************************************************************
	Dim xIdx
	Dim xDay
	Dim xYear
	Dim xMonth
	Dim xChgSelTenpo
	Dim xChgSelKamoku

	xYear  = DatePart("yyyy",now)
	xMonth = DatePart("m",now)
	xDay   = DatePart("d",now)

	xChgSelTenpo  = ""
	xChgSelKamoku = ""
	If apintKidouFlg = 0 Then
	'** 仕入先ﾛｸﾞｲﾝ時 ***********
		'店舗ｾﾚｸﾄﾎﾞｯｸｽ生成処理
		xChgSelTenpo  = "csChgSecondListValue(frmKensaku.selTenpo ,frmKensaku.selKigyo.selectedIndex ,null ,true ,true ,valTenpo ,txtTenpo ,cntTenpo);"
		xChgSelKamoku = "csChgSecondListValue(frmKensaku.selKamoku ,frmKensaku.selKigyo.selectedIndex ,null ,true ,true ,valKamoku ,txtKamoku ,cntKamoku);"
	End If
%>
<body onload="frmKensaku.TaishoFrom_Year.focus();afGetYoubiFrom();afGetYoubiTo();asjGetCookie();<%= xChgSelTenpo%><%=xChgSelKamoku%>" style="margin:0px; padding:0px;">

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<form action method="POST" name="frmKensaku">
	<table height="100%" width="100%" align="center">
	<tr>
		<td>
			<table width="430px" border="1" cellspacing="1" cellpadding="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
			<%'--売上日選択--%>
			<tr height="43px">
				<td nowrap width="90px" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">売上日</font>
				</td>
				<td nowrap width="340px" bgcolor="<% = REFER_TABLE_FIELD %>">
					<select size="1" name="TaishoFrom_Year" id="idTaishoFrom_Year" style="height:20px; width:55px" onChange="afGetYoubiFrom();">
						<%For xIdx = (xYear - 1) To (xYear + 1)%>
						<option value="<%=xIdx%>" <%If xIdx = xYear Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>年				
					<select size="1" name="TaishoFrom_Month" id="idTaishoFrom_Month" style="height:20px; width:40px" onChange="afGetYoubiFrom();">
						<%For xIdx = 1 To  12%>
						<option value="<%=Right("0" & xIdx,2)%>" <%If xIdx = xMonth Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>月	
					<select size="1" name="TaishoFrom_Day" id="idTaishoFrom_Day" style="height:20px; width:40px" onChange="afGetYoubiFrom();">
						<%For xIdx = 1 To  31%>
						<option value="<%=Right("0" & xIdx,2)%>" <%If xIdx = xDay Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>日
					<font id="YoubiFrom"></font>
					<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
					 onclick="asSetFrameSize(0);
					          csSetCalender('idTaishoFrom_Year','idTaishoFrom_Month','idTaishoFrom_Day','売上日',null,afGetYoubiFrom,'<%=Clng(xYear - 1)%>','<%=Clng(xYear + 1)%>');
					          csSetCloseCalender(asCloseCalenderFnc);">&nbsp;～<br>

					<select size="1" name="TaishoTo_Year" id="idTaishoTo_Year" style="height:20px; width:55px" onChange="afGetYoubiTo();">
						<%For xIdx = (xYear - 1) To (xYear + 1)%>
						<option value="<%=xIdx%>" <%If xIdx = xYear Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>年				
					<select size="1" name="TaishoTo_Month" id="idTaishoTo_Month" style="height:20px; width:40px" onChange="afGetYoubiTo();">
						<%For xIdx = 1 To  12%>
						<option value="<%=Right("0" & xIdx,2)%>" <%If xIdx = xMonth Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>月
					<select size="1" name="TaishoTo_Day" id="idTaishoTo_Day" style="height:20px; width:40px" onChange="afGetYoubiTo();">
						<%For xIdx = 1 To  31%>
						<option value="<%=Right("0" & xIdx,2)%>" <%If xIdx = xDay Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>日
					<font id="YoubiTo"></font>
					<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
					 onclick="asSetFrameSize(0);
					          csSetCalender('idTaishoTo_Year','idTaishoTo_Month','idTaishoTo_Day','売上日',null,afGetYoubiTo,'<%=Clng(xYear - 1)%>','<%=Clng(xYear + 1)%>');
					          csSetCloseCalender(asCloseCalenderFnc);">
				</td>
			</tr>
<%
If apintKidouFlg = 0 Then
'▽ 仕入先ﾛｸﾞｲﾝ時 ▽▽▽▽
%>
			<%'--企業選択--%>
			<tr height="22px">
				<td nowrap bgcolor="<% = REFFER_TABLE_TITLE_SEARCH %>" style="cursor:pointer;"
				 onclick="asSubWinClose();csOpenKigyoSubWin('frmKensaku.selKigyo',<% = apintEigyoCd %>);">
					<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
					<tr>
						<td align="left">
							<font color="white">企業名</font>
						</td align="right">
						<td align="right">
							<img src="../images/megane.gif" width="17px" height="17px">
						</td>
						<td width="10px"></td>
					</tr>
					</table>
				</td>
				<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>">
					<select name="selKigyo" style="width:100%"
					 onchange="asSubWinClose();<%= xChgSelTenpo%><%=xChgSelKamoku%>" onfocus="<%= xChgSelTenpo%><%=xChgSelKamoku%>">
						<%Call csMakeList(aparrKigyoDataTbl, 0, 1, Null, True, apintKigyoDataCnt)%>
					</select>
				</td>
			</tr>
			<%'--店舗選択--%>
			<tr height="22px">
				<td nowrap bgcolor="<% = REFFER_TABLE_TITLE_SEARCH %>" style="cursor:pointer;"
				 onclick="asSubWinClose();asOpenTenpoSubWin('frmKensaku.selTenpo',frmKensaku.selKigyo.value,'<%=Format(Now(), "yyyy/mm/dd")%>');">
					<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
					<tr>
						<td align="left">
							<font color="white">店舗名</font>
						</td align="right">
						<td align="right">
							<img src="../images/megane.gif" width="17px" height="17px">
						</td>
						<td width="10px"></td>
					</tr>
					</table>
				</td>
				<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>">
					<select name="selTenpo" style="width:100%"></select>
				</td>
			</tr>
			<%'--科目選択--%>
			<tr height="22px">
				<td nowrap bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">科目名</font>
				</td>
				<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>">
					<select name="selKamoku" style="width:100%"></select>
				</td>
			</tr>
<%
'△ 仕入先ﾛｸﾞｲﾝ時 △△△△
Else
'▽ 企業ﾛｸﾞｲﾝ時 ▽▽▽▽
%>
			<%'--仕入先選択--%>
			<tr height="22px">
				<td nowrap bgcolor="<% = REFFER_TABLE_TITLE_SEARCH %>" style="cursor:pointer;"
				 onclick="asSubWinClose();asOpenShiireWin(<%=apintKigyoCd%>,'frmKensaku.selShiire');">
					<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
					<tr>
						<td align="left">
							<font color="white">仕入先名</font>
						</td align="right">
						<td align="right">
							<img src="../images/megane.gif" width="17px" height="17px">
						</td>
						<td width="10px"></td>
					</tr>
					</table>
					<input type="hidden" name="hidSelShiireCd">
				</td>
				<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>">
					<select name="selShiire" style="width:100%">
						<%Call csMakeList(apstrShiireDataTbl, 0, 1, Null, True, apintShiireDataCnt)%>
					</select>
				</td>
			</tr>
			<%'--店舗選択--%>
			<tr height="22px">
				<td nowrap bgcolor="<% = REFFER_TABLE_TITLE_SEARCH %>" style="cursor:pointer;"
				 onclick="asSubWinClose();
				          csOpenTenpoOnlySubWinS('frmKensaku.selTenpo',<%=apintKigyoCd%>,'<%=Format(Now(), "yyyy/mm/dd")%>','undefined','9');">
					<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0;">
					<tr>
						<td align="left">
							<font color="white">店舗名</font>
						</td align="right">
						<td align="right">
							<img src="../images/megane.gif" width="17px" height="17px">
						</td>
						<td width="10px"></td>
					</tr>
					</table>
				</td>
				<td nowrap bgcolor="<% = REFER_TABLE_FIELD %>">
					<select name="selTenpo" style="width:100%">
						<%Call csMakeList(aparrTenpoDataTbl, 0, 1, Null, True, apintTenpoDataCnt)%>
					</select>
				</td>
			</tr>
<%
'△ 企業ﾛｸﾞｲﾝ時 △△△△
End If
%>
			<%'--出力区分--%>
			<tr height="22px">
				<td nowrap bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">出力区分</font>
				</td>
				<td bgcolor="<% = REFER_TABLE_FIELD %>">
					<select name="selKbn" style="width:100px">
						<option selected value="0">確定分のみ</option>
						<option value="1">全て</option>
					</select>
				</td>
			</tr>
<%
If apintKidouFlg = 0 Then
'▽ 仕入先ﾛｸﾞｲﾝ時 ▽▽▽▽
%>
			<%'--出力企業--%>
			<tr height="22px">
				<td nowrap bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">出力企業</font>
				</td>
				<td bgcolor="<% = REFER_TABLE_FIELD %>">
					<input type="checkbox" name="chkOutput" id="idchkOutput" onclick="asSetChkBoxHidden(document.frmKensaku.chkOutput,document.frmKensaku.hidOutput)">
					<label for="idchkOutput">FCｵｰﾅｰ企業名優先</label>
					<input type="hidden" name="hidOutput" value="0">
				</td>
			</tr>
			<%'--出力情報(控)--%>
			<tr height="22px">
				<td nowrap bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">出力情報(控)</font>
				</td>
				<td bgcolor="<% = REFER_TABLE_FIELD %>">
					<input type="checkbox" name="chkHikaeInfo" id="idchkHikaeInfo" onclick="asSetChkBoxHidden(document.frmKensaku.chkHikaeInfo,document.frmKensaku.hidHikaeInfo);">
					<label for="idchkHikaeInfo">業者情報(控の商品情報に業者食材CD、食材名を表示)</label>
					<input type="hidden" name="hidHikaeInfo" value="0">
				</td>
			</tr>
<%
'△ 仕入先ﾛｸﾞｲﾝ時 △△△△
End If
%>
			</table>
		</td>
	</tr>	
	</table>
	<input type="hidden" name="hidHakkoKbn"      value="0">
	<input type="hidden" name="hidGyoshaCd"      value="<% = aplngGyoshaCd %>">
	<input type="hidden" name="hidGyoshaEigyoCd" value="<% = apintEigyoCd %>">
	<input type="hidden" name="hidUserId"        value="<% = Session("LogonID") %>">
	<input type="hidden" name="hidPhase"         value="0">
	<input type="hidden" name="hidSessionId"     value="">	
	<input type="hidden" name="hidSysTime"       value="">	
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
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = apintErrCd %>";
}
-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>