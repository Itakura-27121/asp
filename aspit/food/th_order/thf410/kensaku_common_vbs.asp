<!-- kensaku_common_vbs.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku_common_vbs.asp
'*  機能概要    : 検索画面の共通関数
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(棚卸ｶﾚﾝﾀﾞｰ区分取得) by tamura
'*              : Rev 14.7.2   M_発注支援基本設定のマスタチェック追加 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
%>

<%
'■ 変数宣言
Dim agintTenpoHonbuFlg	'店舗起動or本部起動
'前々棚卸日/前棚卸日
Dim apOverTanaoroshi()

Dim apintBumonExistsFlag


Function afMainInit()
'************************************************************************
'*  ファイル名  : Function afMainInit
'*  機能概要    : 初期処理
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(棚卸ｶﾚﾝﾀﾞｰ区分取得) by tamura
'*              : Rev 14.7.2   M_発注支援基本設定のマスタチェック追加 by 吉村
'************************************************************************
	
	afMainInit = False

	apstrUserId			= Trim(CStr(Session("LogonID")))
	apintFcKbn			= Right(Trim(CStr(SESSION("PROCID"))), 1)
	apintTenpoKbn		= 9
	apstrCreateDate		= cfSetDatetime()
	apintComType = CInt(Trim(CStr(Session("wk_ComType"))))
	apintBumonExistsFlag = 0

	aplngKigyoCd		= Trim(CStr(Session("wk_ComCD")))
	'--- 店舗CD(店舗ﾛｸﾞｲﾝ時考慮)
	'If Cstr(Session("wk_ComType")) = CON_TENPO Then
	If Request("selTenpo") <> "" Then
		aplngTenpoCd	= Trim(CStr(Request("selTenpo")))
	Else
		aplngTenpoCd	= Session("wk_BrcCD")
	End If
	
	If Not(afGetTenpoIdx(aplngTenpoCd)) Then
		Exit Function
	End If
	If Trim(Request("selBumon")) <> "" Then
		apintBackPhase = 1
	Else
		apintBackPhase = 0
	End If
	
	
	apintYearReferenceFrom = Trim(Cint(Request("selYearReferenceFrom")))
	apintMonthReferenceFrom = Trim(Cint(Request("selMonthReferenceFrom")))
	apintDayReferenceFrom = Trim(Cint(Request("selDayReferenceFrom")))
	
	apintYearReferenceTo = Trim(Cint(Request("selYearReferenceTo")))
	apintMonthReferenceTo = Trim(Cint(Request("selMonthReferenceTo")))
	apintDayReferenceTo = Trim(Cint(Request("selDayReferenceTo")))
	
	apintYearCalculationFrom = Trim(Cint(Request("selYearCalculationFrom")))
	apintMonthCalculationFrom = Trim(Cint(Request("selMonthCalculationFrom")))
	apintDayCalculationFrom = Trim(Cint(Request("selDayCalculationFrom")))
	
	apintYearCalculationTo = Trim(Cint(Request("selYearCalculationTo")))
	apintMonthCalculationTo = Trim(Cint(Request("selMonthCalculationTo")))
	apintDayCalculationTo = Trim(Cint(Request("selDayCalculationTo")))
	
	'戻るより遷移した初期値セット
	'部門CD (店舗CD & 部門CD)
	If Trim(Request("syokiSelBumon")) <> "" And Trim(Request("syokiSelBumon")) <> "NOSELECT" Then
		aplngBumonCd = Trim(Request("syokiSelBumon"))
	Else
		aplngBumonCd = 0
	End If
	'発注分類CD (業態CD & 店舗CD & 発注分類CD)
	If Trim(Request("syokiSelBunrui")) <> "" And Trim(Request("syokiSelBunrui")) <> "NOSELECT" Then
		apintSelBunrui = Trim(Request("syokiSelBunrui"))
	Else
		apintSelBunrui = 0
	End If
	'仕入先CD (0 & 仕入先CD)
	If Trim(Request("syokiSelShiire")) <> "" And Trim(Request("syokiSelShiire")) <> "NOSELECT" Then
		apintSelShiire = Trim(Request("syokiSelShiire"))
	Else
		apintSelShiire = 0
	End If
	
	'--- DB接続
	If Not cfConnectDatabase() Then
		apstrMessage = MSG_ERR001
		Exit Function
	End If
	
	'チェック等処理
	If afCheckList() Then
		afMainInit = True
	End If
	
	'サブタイトルセット
	apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, "thf410", False)
	
	'--- DB接続解除
	Call cfCloseDatabase()
	
End Function

Function afCheckList()
'************************************************************************
'*  関数名		: Function afCheckList() 
'*  機能概要	: 初期処理(存在チェック等)
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
    Dim xTenpoCd_HacchuBunrui '発注分類存在チェック用店舗ＣＤ
    
    If Cstr(Session("wk_ComType")) = CON_TENPO Then
    '店舗ログイン時
        xTenpoCd_HacchuBunrui = Session("wk_BrcCD")
	Else
	    xTenpoCd_HacchuBunrui = 0
    End If

 	afCheckList = False

	'検索条件の日付ﾃﾞｰﾀ取得
	If Not (afGetHiduke) Then
		Exit Function
	End If
	
	'発注基本マスタの登録ﾁｪｯｸ
	If Not afIsExsistHacchuKihon_HacchuShien() Then
		'発注支援を使用しない設定になっています。当機能のご利用を希望される際は、アスピット担当営業までご相談ください。
		Exit Function
	End If
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster_Param(apintFcKbn, aplngKigyoCd, apstrUserId, False) Then
		apstrMessage = MSG_ERR001
		Exit Function
	End If

	'店舗リストデータの存在ﾁｪｯｸ
	If Not cfIsExistTenpoList_Param(apintFcKbn, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenDay, False) Then
		'店舗リストが存在しません
		apstrMessage = Replace(MSG_INF006,"{0}","店舗マスタ")
		Exit Function
	End If
	
	'■仕入先リストデータの存在チェック
	If Not cfIsExistShiiresakiList_Param(apintFcKbn, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenDay, False) Then
		'仕入先リストが存在しません
		apstrMessage = Replace(MSG_INF005, "{0}", "仕入先")
		Exit Function
	End If

	'■部門リストデータの存在チェック
	If cfIsExistBumonList_Param(apintFcKbn, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenDay, False) Then
		apintBumonExistsFlag = 1
	End If
	
	If cStr(apintComType) = CON_HONBU Then
		aplngTenpoCd = 0
	End If

	'■発注分類リストデータの存在チェック
    If Not cfIsExistHacchuBunruiHacchuList_Param(xTenpoCd_HacchuBunrui, "",1,"",0, False) Then
		apstrMessage = "発注分類が登録されていません"
		Exit Function
	End If
	
	
	'M_食材管理設定の存在チェック
	If Not afIsExistSyokuzaiKanriSettei() Then
		Exit Function
	End If
	
	'M_発注支援基本設定の存在チェック
	If Not afIsExistHacchuShienKihonSettei() Then
		apstrMessage = "発注支援基本設定データが登録されていません。<br>食材管理設定画面で登録してください。"
		Exit Function
	End If
	
	'発注基本設定の存在チェック	
	If Not afIsExistHacchuKihonSettei() Then
		Exit Function
	End If
	
	'G_棚卸Fの存在チェック
	If Not afIsExistTanaoroshiZaikoF() Then
		Exit Function
	End If
	
	'棚卸ｶﾚﾝﾀﾞｰ区分取得
	If Not afGetTanaoroshiCalenderKbn() Then
		Exit Function
	End If
	
	afCheckList = True

End Function

Function afGetHiduke()
'************************************************************************
'*  関数名		: Function afGetHiduke() 
'*  機能概要	: 決算日取得
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
Dim xSql		
Dim xCnt		
Dim xData()		
Dim xKessanD	'--- 決算日
Dim xKessanM	'--- 決算月
Dim xNendoFlg	'--- 年度ﾌﾗｸﾞ
Dim xGetudoFlg  '--- 月度ﾌﾗｸﾞ
Dim xNendo		'--- 年度
Dim xDefMonth	'--- 月度
Dim xTo
Dim xstrSysDate
    
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate = left(apstrCreateDate,10)
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		決算月"
	xSql = xSql & "		,決算日"
	xSql = xSql & "		,年度ﾌﾗｸﾞ"
	xSql = xSql & "		,月度ﾌﾗｸﾞ"
	xSql = xSql & " FROM M_企業"
	xSql = xSql & " WHERE"
	xSql = xSql & "		企業CD = " & aplngKigyoCd

	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetHiduke(kensaku_common_vbs.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", Session("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF009
		Exit Function
	Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	xKessanD = right("00" & xData(1,0),2)	'決算日
	xKessanM = right("00" & xData(0,0),2)	'決算月
	xNendoFlg = cint(xData(2,0))			'年度ﾌﾗｸﾞ
	xGetudoFlg = cint(xData(3,0))			'月度ﾌﾗｸﾞ
	
	'月度を検索
	Call csGetGetudo(xstrSysDate, xKessanD, xGetudoFlg, xDefMonth)
	'年度を検索
	Call csGetGetudoDate(xDefMonth,xKessanD,xGetudoFlg,apstrKitenDay,xTo)
	'年度を検索
	xNendo = cfGetTaisyoNendo(xDefMonth,xKessanM,xKessanD,xNendoFlg,xGetudoFlg)
	
	afGetHiduke = True

End Function
%>

<%
Function afGetTenpoIdx(ByRef rTenpoCd)
'************************************************************************
'*	関数名		: afGetTenpoIdx 
'*	機能概要	: 表示順を取得
'*	引数		: rTenpoCd	:店舗CD
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xTenpCd
	
	afGetTenpoIdx = False
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     表示順 "
	xSql = xSql & " FROM MT_店舗選択表示 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
	xSql = xSql & " AND 表示店舗CD = " & aplngTenpoCd

	'SQL実行
	Select Case cfGetSearchData(xSql,xTenpCd,True)
	Case SQL_NG
		apstrDetail = "afGetTenpoIdx(kensaku_common_vbs.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", Session("PROCID"))
		Exit Function
	End Select
	
	rTenpoCd = xTenpCd

	afGetTenpoIdx = True
	
End Function


Function afIsExsistHacchuKihon_HacchuShien()
'************************************************************************
'*  関数名		: Function afIsExsistHacchuKihon_HacchuShien()
'*  機能概要	: 発注基本マスタの登録チェック
'*  引数		: 
'*  戻り値		: True 成功 False 失敗
'*  備考		: 
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	
	afIsExsistHacchuKihon_HacchuShien = False
	
	xSql = ""
	'企業設定
	xSql = xSql & "  SELECT 発注支援区分 FROM M_発注ｺﾝﾄﾛｰﾙ "
	xSql = xSql & "  WHERE M_発注ｺﾝﾄﾛｰﾙ.企業CD =" & aplngKigyoCd
	xSql = xSql & "  AND 発注支援区分 <> 0"
	xSql = xSql & "  AND 発注支援方式_週間必要数量発注方式 <> 0"
	
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afIsExistSyokuzaiKanriSettei(kensaku_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorDisp(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorDisp(8)
			Exit Function
	End Select
	
	afIsExsistHacchuKihon_HacchuShien = True
	
End Function


Function afIsExistHacchuShienKihonSettei()
'************************************************************************
'*  関数名      : Function afIsExistHacchuShienKihonSettei()
'*  機能概要    : M_発注支援基本設定の存在チェック
'*  引数        : 
'*  戻り値      : True 成功 False 失敗
'*  備考        : 
'*  更新履歴    : Rev 14.7.2   M_発注支援基本設定のマスタチェック追加 by 吉村
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	
	afIsExistHacchuShienKihonSettei = False
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [店舗CD]"
	xSql = xSql & " FROM [M_発注支援基本設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = " & aplngKigyoCd
	If Cstr(Session("wk_ComType")) = CON_TENPO Then
		xSql = xSql & " AND [店舗CD] IN (0, " & Session("Wk_BrcCD") & ")"
	End If
	
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Case SQL_NG
	'エラー時
		Call csOutputLogTxt(err.number, "afIsExistHacchuShienKihonSettei(kensaku_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asErrorDisp(99)
		Exit Function
	Case SQL_DATA_NONE
		Call asErrorDisp(7)
		Exit Function
	End Select
	
	afIsExistHacchuShienKihonSettei = True
	
End Function


Function afIsExistTanaoroshiZaikoF()
'************************************************************************
'*  関数名		: Function afIsExistTanaoroshiZaikoF()
'*  機能概要	: G_棚卸Fの存在チェック
'*  引数		: 
'*  戻り値		: True 成功 False 失敗
'*  備考		: 
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	
	afIsExistTanaoroshiZaikoF = False
	
	xSql = ""
	xSql = xSql & " SELECT TOP 1 G_棚卸F.企業CD FROM G_棚卸F "
	xSql = xSql & " WHERE G_棚卸F.企業CD = " & aplngKigyoCd
	If Cstr(Session("wk_ComType")) = CON_TENPO Then
		xSql = xSql & " AND G_棚卸F.店舗CD = " & Session("Wk_BrcCD")
	End If
	
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afIsExistTanaoroshiZaikoF(kensaku_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorDisp(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorDisp(6)
			Exit Function
	End Select
	
	afIsExistTanaoroshiZaikoF = True
	
End Function


Function afIsExistHacchuKihonSettei()
'************************************************************************
'*  関数名		: Function afIsExistHacchuKihonSettei()
'*  機能概要	: M_発注基本設定の存在チェック
'*  引数		: 
'*  戻り値		: True 成功 False 失敗
'*  備考		: 
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.8.7   店舗毎の初期表示予測日数が正しく取得出来ていなかったのを修正 by 田坂
'************************************************************************
	Dim xSql
	
	afIsExistHacchuKihonSettei = False
	
	xSql = ""
	xSql = xSql & "SELECT TOP 1 初期表示予測日数 "
	xSql = xSql & "  FROM M_発注基本設定 "
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND (店舗CD = " & Session("wk_BrcCD") & " OR 店舗CD = 0) "
	xSql = xSql & " ORDER BY 店舗CD DESC"

	'検索データの取得
	Select Case cfGetSearchData(xSql,apintSyokiHyojiYosokuNissu,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afIsExistHacchuKihonSettei(kensaku_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorDisp(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorDisp(5)
			Exit Function
	End Select
	
	afIsExistHacchuKihonSettei = True
	
End Function


Function afIsExistSyokuzaiKanriSettei()
'************************************************************************
'*  関数名		: Function afIsExistSyokuzaiKanriSettei()
'*  機能概要	: M_食材管理設定の存在チェック
'*  引数		: 
'*  戻り値		: True 成功 False 失敗
'*  備考		: 
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	
	afIsExistSyokuzaiKanriSettei = False
	
	xSql = ""
	'企業設定
	xSql = xSql & "  SELECT TOP 1 M_食材管理設定.企業CD FROM M_食材管理設定 "
	xSql = xSql & "  WHERE M_食材管理設定.企業CD =" & aplngKigyoCd
	xSql = xSql & "  AND 発注支援計算方法 <> 0"
	
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afIsExistSyokuzaiKanriSettei(kensaku_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorDisp(99)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorDisp(4)
			Exit Function
	End Select
	
	afIsExistSyokuzaiKanriSettei = True
	
End Function


Function afGetTanaoroshiCalenderKbn()
'************************************************************************
'*  関数名　　: Function afGetTanaoroshiCalenderKbn() 
'*  機能概要　: M_在庫ｺﾝﾄﾛｰﾙより棚卸ｶﾚﾝﾀﾞｰ区分を取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 14.2.14  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim apOverTanaoroshi()

	on error resume next

	afGetTanaoroshiCalenderKbn = False

	xSql = ""
	xSql = xSql & " SELECT 棚卸ｶﾚﾝﾀﾞｰ使用区分 "
	xSql = xSql & " FROM M_在庫ｺﾝﾄﾛｰﾙ "
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	
	'検索データの取得
	Select Case cfGetSearchData(xSql,apintTanaoroshiCalenderKbn,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetTanaoroshiCalenderKbn(kensaku_common_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorDisp(99)
			Exit Function
		Case SQL_DATA_NONE
			apintTanaoroshiCalenderKbn = 0
	End Select
	
	afGetTanaoroshiCalenderKbn = True

End Function
%>
<%
Sub asHTMLHeaderKensaku_Webkit()
'************************************************************************
'*  関数名		: Sub asHTMLHeader_Webkit() 
'*  版数		: 001
'*  機能概要	: 検索画面ヘッダHTML文作成(Webkitブラウザ用)
'*  引数		: xDispPhase : フェーズ
'*  備考		:
'*	更新履歴    : Rev 12.10.22  新規作成 by tamura
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
<link rel="StyleSheet" type="text/css" href="<%= TH_CSS %>">
<link rel="StyleSheet" type="text/css" href="<%= P_CON_CSS_THF410%>">
<title><%=P_CON_TITLE%></title>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/ecl.js"></script>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
<%
End Sub
%>
<%
Sub asMakeErrorHtml(ByVal vMessage)
'************************************************************************
'*	関数名		: Sub asMake_MessageHtml
'*	機能概要	: メッセージ画面のHTML作成
'*	引数		: ByVal vMessage メッセージ
'*				: ByVal vHeight 高さ
'*	備考		:
'*  更新履歴　　: Rev 12.10.22 新規作成 by tamura
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
%>
<html>
<%Call asHTMLHeaderKensaku_Webkit%>
<header class="global-header">
<table width="100%">
<tr>
	<td width="5px">
	</td>
	<td align="left">
        <table>
        <tr>
		    <td>
		        <div id="divArrowBtnTop" style="width:70px; height:48px; position:relative; top:0px; left:0px;">
					<canvas id="canvasArrowBtnTop" width="100px" height="48px"></canvas>
					<span class="arrowBtn" onclick="if(afConfirmChangePage()){frmBackTop.submit();}">トップ</span>
					<script>
					<!--
					cfArrowBoxFill("canvasArrowBtnTop", 90, 48, 16, 4, "left");
					cfArrowBoxStroke("canvasArrowBtnTop", 90, 48, 16, 4, "left", "dimgray");
					-->
					</script>
		        </div>
		    </td>
		    <td>
		        <div id="divArrowBtnMenu" style="width:85px; height:48px; position:relative; top:0px; left:0px;">
					<canvas id="canvasArrowBtnMenu" width="95px" height="48px"></canvas>
					<span class="arrowBtn" onclick="if(afConfirmChangePage()){frmBackMenu.submit();}">メニュー</span>
					<script>
					<!--
					cfArrowBoxFill("canvasArrowBtnMenu", 110, 48, 16, 4, "left");
					cfArrowBoxStroke("canvasArrowBtnMenu", 110, 48, 16, 4, "left", "dimgray");
					-->
					</script>
		        </div>
		    </td>
		</tr>
		</table>
	</td>
</tr>
</table>

</header>
<body>
<div>
	<table width="100%" height="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<span class="forMessage"><%= vMessage%><br></span>
			</td>
		</tr>
	</table>
</div>
</body>
<%'ﾄｯﾌﾟ画面に戻る%>
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmBackTop" target="_self" onsubmit="return false">
</form>
<%'ﾒﾆｭｰ画面に戻る%>
<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmBackMenu" target="_self">
</form>
<script Language="JavaScript">
<!--
Function afConfirmChangePage(){
	return true;
}
//-->
</script>
<%
End Sub
%>
<%
Function afSearhTenpo_KensakuHtml(xKigyoCode, xSelectId, xDivIdReturnPage, xKijunbi)
'************************************************************************
'*  ?O????		: Function cfSearhTenpo_KensakuHtml()
'*  ?A??		: 001
'*  ?@?\?T?v	: ?X?U???o?a?E?IHTML?d?i?￢
'*  ?o??		: xKigyoCode      ?F?e?A?R?[?h
'*				: xSelectId       ?F?X?U???o?IID
'*				: xDivIdReturnPage?F?s?e?a?y?[?W?IDivId
'*  ?s?e?l		: ?X?U???o?a?E?IHTML
'*  ?o?l		:
'*  ?X?V???d	: 2011/03/17 Ver 001 ?V?K?i?￢ by ?e?O
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
Dim xWidth
	Select Case cfGetDeviceTypeWithoutOS
		Case G_CON_DEVICE_TABLET
		'タブレット
		xWidth = "500px"
		Case G_CON_DEVICE_SMARTPHONE
		'スマートフォン
		xWidth = "100%"
	End Select

	Call asSearchTenpo_JavaScript(xKigyoCode, xSelectId, xDivIdReturnPage, "meisai_ipad.asp", xKijunbi)
%>

<div id="divSearchPage_Tenpo2" class="slide">
    
    <%'ヘッダ部%>
    <div class="global-header">
	    <table align="center" width="500px">
	    <tr>
	        <td align="left">
	            <table>
	            <tr>
	                <td>
	                    <div id="divSearchTenpo_ReturnBtn" style="width:80px; height:48px; position:relative; top:0px; left:0px;">
	                    <canvas id="canvasSearchTenpo_ReturnBtn" width="80px" height="48px"></canvas>
	                    <span id="fontSearchTenpo_ReturnBtn" class="arrowBtn" onclick="cfSearchTenpo_Clear();cfSearchTenpo_Return();">戻　る</span>
	                    <script>
	                    <!--
	                    cfArrowBoxFill("canvasSearchTenpo_ReturnBtn", 80, 48, 16, 4, "left");
	                    cfArrowBoxStroke("canvasSearchTenpo_ReturnBtn", 80, 48, 16, 4, "left", "dimgray");
	                    -->
	                    </script>
	                    </div>
	                </td>
	            </tr>
	            </table>
	        </td>
	    </tr>
	    </table>
	</div>
	
	<%'メイン部%>
	<div class="global-main">
		
		<%'検索部%>
		<div id="divSearchTenpo_KensakuBlock">
			<form name="frmSearchTenpo">
				<table align="center" class="tbl_radius tbl_shadow tbl_border" width="<%=xWidth%>">
				<tr class="cell_searchtitle">
				    <td width="100%" colspan="2">
				        店舗検索
				    </td>
				</tr>
				<tr>
				    <td class="cell_header" width="25%">表示件数</td>
				    <td class="cell_field" width="*">
						<table>
						<tr>
							<td width="80px">
								<select id="selSearchTenpo_Kensu" style="width:100%;">
								    <option value="5">5</option>
								    <option value="10" selected>10</option>
								    <option value="20">20</option>
								    <option value="50">50</option>
								</select>
							</td>
							<td width="25px" align="center">
								件
							</td>
						</tr>
						</table>
				    </td>
				</tr>
				<tr>
				    <td class="cell_header">コード</td>
				    <td class="cell_field">
						<table>
						<tr>
							<td width="60px">
								<input id="txtSearchTenpo_CodeFrom" name="txtSearchTenpo_CodeFrom" type="text" pattern="[0-9]*" style="width:100%" maxlength="4" />
							</td>
							<td width="25px" align="center">
								～
							</td>
							<td width="60px">
								<input id="txtSearchTenpo_CodeTo" name="txtSearchTenpo_CodeTo" type="text" pattern="[0-9]*" style="width:100%" maxlength="4" />
							</td>
						</tr>
						</table>
				    </td>
				</tr>
				<tr>
				    <td class="cell_header">略称</td>
				    <td class="cell_field">
				        <table width="100%">
				        <tr>
				            <td width="20px" align="center">※</td>
				            <td width="*"><input id="txtSearchTenpo_Name" name="txtSearchTenpo_Name" type="text" style="width:100%" /></td>
				            <td width="20px" align="center">※</td>
				        </tr>
				        </table>
				    </td>
				</tr>
				<tr class="cell_searchtitle">
				    <td width="100%" colspan="2" align="right" style="padding:5px 5px 5px 5px;">
				        <table width="100px" id="tblSearchTenpo_SearchBtn" class="tblSearchBtn" onclick="cfSearchTenpo_BeginSearch(0, 0);">
				        <tr>
				            <td><img src="../../common/ajax/images/megane.png"></td>
				            <td>検　索</td>
				        </tr>
				        </table>
				    </td>
				</tr>
				</table>
			</form>
		</div>
		
		<%'明細部%>
		<div id="divSearchTenpo_MeisaiBlock" style="margin-top:10px;">
			
		</div>
	</div>
	
	<%'通信中画像%>
	<div id="divSearchTenpo_Wait" style="top:360px; height:50%; display:none;">
		<table width="100%">
		<tr>
			<td>
				<table class="tbl_radius tbl_border" align="center">
				<tr>
					<td style="padding:10px; background: white;">
						<img src="../../common/ajax/images/wait.gif" style="width:30px;height:30px;" WIDTH="32" HEIGHT="32">
					</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
	</div>
	
</div>
<%
End Function
%>
