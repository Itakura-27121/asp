
<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->


<!--#INCLUDE FILE="../tgf410/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf410/const.asp"-->
<!--#INCLUDE FILE="../tgf410/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tgf410/meisai_ajax_search_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索実行、プレビュー処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*			    : Rev 15.2.5  在庫照会からの遷移機能追加 by 末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
    '■変数宣言
    Dim objBASP
    Dim xstrMsg
    Dim xSQL_Preview

    '＜検索条件表示用＞
    Dim xintTenpoID             '-- 店舗ID
    Dim xintTenpo               '-- 店舗CD
    Dim xstrTenpoNm             '-- 店舗名称
    Dim xintBumon               '-- 部門CD
    Dim xstrBumonNm             '-- 部門名称
    Dim xstrProductionDate      '-- 生産日

    Dim xstrShokuzaiCd_FromList '-- 食材ｺｰﾄﾞFrom
    Dim xstrShokuzaiCd_To       '-- 食材ｺｰﾄﾞTo
    Dim xintShokuzaiKbn         '-- 食材ｺｰﾄﾞ条件
    Dim xstrShokuzaiNm          '-- 食材名称
    Dim xintHacchuBunrui        '-- 発注分類
    Dim xstrHacchuBunruiNm      '-- 発注分類名称
    Dim xintHBunruiKbn          '-- 発注分類区分
    Dim xintDaiBunruiList       '-- 食材大分類
    Dim xintChuBunruiList       '-- 食材中分類
    Dim xintInputData           '-- 入力

    Dim xintSelKensu            '-- 表示件数
    Dim xintInputType           '-- 生産数入力方法
    Dim xintSort                '-- 表示順
    Dim xintZeihyojiKbn         '-- 税表示区分

    '＜検索結果表示用＞
    '-- ページ制御
    Dim aplngDispPage           '-- 表示のページ数
    Dim aplngMeisaiDispCnt      '-- 表示件数（明細セレクト）
    Dim aparrDisplayCount(6)    '-- 表示件数セレクト
    aparrDisplayCount(0) = 5
    aparrDisplayCount(1) = 10
    aparrDisplayCount(2) = 15
    aparrDisplayCount(3) = 20
    aparrDisplayCount(4) = 25
    aparrDisplayCount(5) = 50
    aparrDisplayCount(6) = 100
		
    Dim apintHanseihinAllCnt
	
    Dim xobjSvf     '帳票エンジン
    Dim rptServer
    Dim fName
    Dim bRunSuccess
    Dim bHeaderAdded
    Dim iWhichRpt

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If

	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
	Call asRequestDataSet()
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
		
	'--------------------------------------------------
	' メイン処理（データ取得、作成）
	'--------------------------------------------------
	Call asMeisai_Search_Main()
	
	'--------------------------------------------------------
	' 返却データ作成（HTML作成）
	'--------------------------------------------------------
	Response.Clear()

	Select Case apintResult
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE			'-- 処理タイムアウト
		Call afReturnErrorHtml("timeout","")
	Case P_CON_MEISAI_RESULT_ERROR						'-- エラー発生
		Call afReturnErrorHtml("err","")
	Case P_CON_MEISAI_RESULT_DATA_NONE					'-- データ無し
		Call afReturnErrorHtml("data_none","")
	Case P_CON_MEISAI_RESULT_SHIME_ALREADY				'-- 在庫締済み
		Call afReturnErrorHtml("mishime",xstrMsg)
	Case P_CON_MEISAI_RESULT_SHIME_NONE					'-- 在庫締未処理
		Call afReturnErrorHtml("mishime",xstrMsg)
	Case P_CON_MEISAI_RESULT_SHIME_PROCESSING			'-- 在庫締処理中
		Call afReturnErrorHtml("shime_processing","")
	
	Case P_CON_MEISAI_RESULT_SUCCESS					'-- 処理成功

		Select Case apintOutputPDFFlg
		Case P_CON_SHORI_MODE_MEISAI, P_CON_SHORI_MODE_PAGEMOVE, P_CON_SHORI_MODE_TRANSIT
		'◆検索実行、ページ遷移◆
		
			'-- 操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(false,apstrSysDate)
			End If

			Call asCreateHtml_Meisai_Search()

		Case P_CON_SHORI_MODE_PREVIEW
		'◆プレビュー◆	
			If Not(asOpenReportHTML()) Then 
				Response.End	
			End if

		End Select

	End Select

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
    Dim xstrRequest
	
    '----------------------------------------------
    '　セッション/システム値/初期値を取得
    '----------------------------------------------
    apstrSessionID      = Session.SessionID
    apstrSysDate        = cfSetDatetime()	
    aplngTenpoCd        = Trim(CStr(Session("wk_BrcCD")))
    apintFcMode         = G_CON_FC_MODE_NORMAL
	
    apintResult	        = ""

    '----------------------------------------------
    '　リクエスト値の取得
    '----------------------------------------------
    Set objBASP = Server.CreateObject("BASP21")

    apstrLogName            = cfRequestToCStr("strLogName")
    apintKessanDay          = cfRequestToCStr("hidKessanDay")
    apintGatsudoFlg         = cfRequestToCStr("hidGatsudoFlg")
    apstrKitenDay           = cfRequestToCStr("strKitenDay")
	
    apintOutputPDFFlg       = cfRequestToCLng("intOutputPDFFlg", 0)
    apstrStartUpDateTime    = cfRequestToCStrWithBASP("strStartUpDateTime", objBASP)
	

    Select Case apintOutputPDFFlg
    Case P_CON_SHORI_MODE_MEISAI, P_CON_SHORI_MODE_PREVIEW, P_CON_SHORI_MODE_TRANSIT
    '◆検索実行、プレビュー◆
        xintTenpoID             = cfRequestToCLng("intTenpo", 0)
        xintTenpo               = cfRequestToCLng("intTenpo", 0)
        xintBumon               = cfRequestToCLng("intBumon", 0)
        If xintBumon = -1 Then xintBumon = 0
        xstrProductionDate      = cfRequestToCStr("strProductionDate")

        xstrShokuzaiCd_FromList = cfRequestToCStr("strShokuzaiCd_From")
        xstrShokuzaiCd_To       = cfRequestToCStr("strShokuzaiCd_To")
        xintShokuzaiKbn         = cfRequestToCLng("intShokuzaiKbn", 0)
        xstrShokuzaiNm          = cfRequestToCStrWithBASP("strShokuzaiNm", objBASP)

        xstrRequest             = cfRequestToCStr("intHacchuBunrui")    '-- 業態CD(4)+店舗CD(4)+発注分類CD(4)
        If xstrRequest = "0" Then
            xintHacchuBunrui    = 0
            xintHBunruiKbn      = 0
        Else
            xintHacchuBunrui = CLng(Right(xstrRequest, 4))
            If CLng(Left(xstrRequest, 4)) = 0 Then
            '-- 店舗発注分類
                xintHBunruiKbn = 1
            Else
            '-- 業態発注分類
                xintHBunruiKbn = 2
            End If
        End If
				
        xintDaiBunruiList   = cfRequestToCStrWithBASP("strDaiBunrui", objBASP)
        xintChuBunruiList   = cfRequestToCStr("strChuBunrui")
        xintInputData       = cfRequestToCLng("intInputData", 0)
        
        xintSelKensu        = cfRequestToCLng("intSelKensu", 0)
        xintInputType       = cfRequestToCLng("intInputType", 0)
        xintSort            = cfRequestToCLng("intSort", 0)
        xintZeihyojiKbn     = cfRequestToCInt("intZeihyojiKbn", 0)

    Case P_CON_SHORI_MODE_PAGEMOVE
    '◆ページ遷移◆
        apstrZaikoShimeYM           = cfRequestToCStr("hidZaikoShimeYM")
        apintMZaikoCtrlFlg          = cfRequestToCStr("hidMZaikoCtrlFlg")
        apstrNextZaikoShimeDay      = cfRequestToCStr("hidNextZaikoShimeDay")

        xintTenpoID                 = cfRequestToCLng("hidTenpoID", 0)
        aplngTenpoCd                = cfRequestToCLng("intTenpo", 0)
        xstrTenpoNm                 = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
        xintBumon                   = cfRequestToCLng("intBumon", 0)
        xstrBumonNm                 = cfRequestToCStrWithBASP("strBumonNm", objBASP)
        xstrProductionDate          = cfRequestToCStr("strProductionDate")
        xintInputType               = cfRequestToCLng("intInputType", 0)
        xintSort                    = cfRequestToCLng("intSort", 0)
        xintZeihyojiKbn             = cfRequestToCInt("intZeihyojiKbn", 0)

        xstrDataList_SyokuzaiCd	    = cfRequestToCStr("strDataList_SyokuzaiCd")
        xstrDataList_Input_Recip    = cfRequestToCStr("strDataList_Input_Recip")
        xstrDataList_Input_Zaiko    = cfRequestToCStr("strDataList_Input_Zaiko")
		
        apstrZaikoShimeJyokyoYM     = cfRequestToCStr("hidZaikoShimeJyokyoYM")
        apstrZaikoShimeJyokyoStatus = cfRequestToCStr("hidZaikoShimeJyokyoStatus")

    End Select
	
    '-- ページ遷移による表示ページの制御用変数セット
    aplngDispPage           = cfRequestToCLng("lngDispPage", 0)         '-- 表示のページ数
    aplngMeisaiDispCnt      = cfRequestToCLng("lngMeisaiDispCnt", 0)    '-- 表示件数（明細セレクト）
    apintHanseihinAllCnt    = cfRequestToCLng("lngHanseihinAllCnt", 0)  '-- 検索結果データ件数
	
	
	Set objBASP = Nothing
	
End Sub

Sub asMeisai_Search_Main
'************************************************************************
'*	関数名		: Sub asMeisai_Search_Main
'*	機能概要	: データ取得、データ登録
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************

	Select Case apintOutputPDFFlg
	Case P_CON_SHORI_MODE_MEISAI, P_CON_SHORI_MODE_PREVIEW, P_CON_SHORI_MODE_TRANSIT
	'◆検索実行、プレビュー◆
        If apintOutputPDFFlg = P_CON_SHORI_MODE_PREVIEW Then
            Call csCollectOperationLog("記入表出力")
        Else
    		Call csCollectOperationLog("検索実行")
        End If
		
		'----------------------------------------------
 		' 在庫締状況チェック ※プレビュー時は実施しない
		'----------------------------------------------
		If ((apintOutputPDFFlg = P_CON_SHORI_MODE_MEISAI) Or (apintOutputPDFFlg = P_CON_SHORI_MODE_TRANSIT)) Then
			If Not(afGetZaikoShimeJyokyo(apstrZaikoShimeJyokyoYM, apstrZaikoShimeJyokyoStatus)) Then
				Exit Sub
			End If
			If (apstrZaikoShimeJyokyoStatus = "1") Then
				apintResult = P_CON_MEISAI_RESULT_SHIME_PROCESSING
				Exit Sub
			End If
		End If
		
		'----------------------------------------------
		'　データ取得
		'	- 在庫締チェック
		'	- 店舗名称、部門名称
		'----------------------------------------------
		If Not(afGetData_Meisai_Search()) Then 
			Exit Sub
		End If

		'操作監視履歴(検索開始)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteLog(False,apstrSysDate)
		End If
	
		'----------------------------------------------
		'　ワークテーブルのデータ作成
		'----------------------------------------------
		If Not(afCreateWK_Meisai_Search(aplngLogonKigyoCd,aplngTenpoCd)) Then
			Exit Sub
		End If
	Case P_CON_SHORI_MODE_PAGEMOVE
	'◆ページ遷移◆
	
		'--------------------------------------------------
		' ワークテーブル「生産数」の更新
		'--------------------------------------------------
		If Not(afUpdateWK_Seisansu(apstrSessionID, _
									apstrStartUpDateTime, _
									xstrDataList_SyokuzaiCd, _
									xstrDataList_Input_Recip, _
									xstrDataList_Input_Zaiko, _
									apstrLogName)) Then
	
			Exit Sub
		End If
	End Select

	'----------------------------------------------
	'　表示データ取得
	'----------------------------------------------				
	If Not (afCreateSQL()) Then 
		Exit Sub
	End if
	
	apintResult = P_CON_MEISAI_RESULT_SUCCESS

End Sub

Function afGetData_Meisai_Search()
'************************************************************************
'*  関数名      : Function afGetData_Meisai_Search
'*  機能概要    : データ取得（在庫締、店舗名称、部門名称）
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************

	afGetData_Meisai_Search = False

	If apintOutputPDFFlg <> P_CON_SHORI_MODE_PREVIEW Then
		'----------------------------------------------
		'　在庫締取得、締チェック
		'----------------------------------------------				
		If Not(afZaikoShimeChk(xstrProductionDate)) Then 
			Exit Function
		End If
	End If
	
	'----------------------------------------------
	'　店舗名称取得
	'----------------------------------------------				
	If apintFcMode <> G_CON_FC_MODE_NORMAL Or apstrComType <> CON_TENPO Then
		If Not(afGetTenpo(aplngTenpoCd, xstrTenpoNm)) Then 
			Exit Function
		End If
	End If
	
	'----------------------------------------------
	'　部門名称取得
	'----------------------------------------------
	xstrBumonNm = ""
	If xintBumon = 0 Then
		xstrBumonNm = "未設定"
	Else
		If Not(afGetBumonNm(xstrBumonNm)) Then 
			Exit Function
		End If
	End If

	'----------------------------------------------
	'　発注分類名称取得
	'----------------------------------------------
	xstrHacchuBunruiNm = ""
	If xintHacchuBunrui = 0 Then
		xstrHacchuBunruiNm = "選択なし"
	Else
		If Not(afGetHacchuBunruiNm(xstrHacchuBunruiNm)) Then 
			Exit Function
		End If
	End If	
	
	afGetData_Meisai_Search = True

End Function

Function afZaikoShimeChk(ByRef rProductionDate)
'************************************************************************
'*  関数名      : Function afZaikoShimeChk
'*  機能概要    : 在庫締チェック
'*  引数        : ByRef rProductionDate  : 生産日(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
		
	Dim xDateFrom
	Dim xDateTo
	Dim xTemp
	
	afZaikoShimeChk = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & " LEFT(CONVERT(varchar, DATEADD(month, 1, [締年月] + '/01'), 111), 7)"
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH (NOLOCK)"	
	xSql = xSql & " WHERE M_在庫ｺﾝﾄﾛｰﾙ.企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afZaikoShimeChk(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apintMZaikoCtrlFlg	= 1					'-- 在庫ｺﾝﾄﾛｰﾙﾏｽﾀあり
		apstrZaikoShimeYM	= xTempTbl(0, 0)
		
        '次回在庫締日取得・在庫管理対象期間、開始日取得
        Call csGetGetudoDate(apstrZaikoShimeYM, apintKessanDay, apintGatsudoFlg, xDateFrom, apstrNextZaikoShimeDay)

        '在庫管理対象期間、終了日取得
        Call csGetGetudoDate(Format(dateadd("m", 1, apstrNextZaikoShimeDay),"yyyy/mm/dd"), apintKessanDay, apintGatsudoFlg, xTemp, xDateTo)


		'＜在庫締判定＞
		If xDateFrom > rProductionDate Then
		'-- 在庫締済み
			apintResult = P_CON_MEISAI_RESULT_SHIME_ALREADY
			xstrMsg		= Left(apstrZaikoShimeYM, 4) & "年" & Mid(dateadd("m", -1, apstrZaikoShimeYM & "/01"),6 ,2) &"月度まで在庫締め済みのため、" & _
							"指定生産日での生産入力は行えません。"
			Set xParameterList = Nothing
			Exit Function
		ElseIf xDateTo < rProductionDate Then
		'-- 在庫未締
			apintResult = P_CON_MEISAI_RESULT_SHIME_NONE
			xstrMsg		= Left(xTempTbl(0,0), 4) & "年" & Right(xTempTbl(0,0), 2) &"月度の在庫締処理が行われていないため、" & _
							"『" & dateadd("m", 2, xDateFrom) & "』以降の生産入力は行えません。"
			Set xParameterList = Nothing
			Exit Function
		End If			
				
		afZaikoShimeChk	= True
    Case SQL_DATA_NONE
		apintMZaikoCtrlFlg = 0	'-- 在庫ｺﾝﾄﾛｰﾙﾏｽﾀなし
		apstrNextZaikoShimeDay = "0000/00/00"
		
		afZaikoShimeChk	= True
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetTenpo(ByRef rTenpoCd, ByRef rTenpoNm)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗名称を取得
'*  引数        : ByRef rTenpoCd  : 選択店舗CD(OUT)
'*		        : ByRef rTenpoNm  : 選択店舗名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
	
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", xintTenpo, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rTenpoCd	= xTempTbl(0,0)
		rTenpoNm	= xTempTbl(1,0)
		
		afGetTenpo = True
    Case SQL_DATA_NONE
		apintResult = P_CON_MEISAI_RESULT_ERROR
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetBumonNm(ByRef rBumonNm)
'************************************************************************
'*  関数名      : Function afGetBumonNm
'*  機能概要    : 部門名称を取得
'*  引数        : ByRef rBumonNm  : 選択部門名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode

	afGetBumonNm = False

	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & " [部門名称]"
	xSql = xSql & " FROM [M_部門] WITH (NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [部門CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xintBumon, 4, 0)				'部門CD…Numeric(4, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetBumonNm(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rBumonNm		= xTempTbl(0,0)
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing

	afGetBumonNm	= True

End Function

Function afGetHacchuBunruiNm(ByRef rHacchuBunruiNm)
'************************************************************************
'*  関数名      : Function afGetHacchuBunruiNm
'*  機能概要    : 発注分類名称を取得
'*  引数        : ByRef rHacchuBunruiNm  : 選択選択発注分類名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
	Dim xGyotaiCd
	Dim xTenpoCd_H

	afGetHacchuBunruiNm = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & " [発注分類名称]"
	If xintHBunruiKbn = 1 Then
		xSql = xSql & " FROM [M_発注分類] WITH (NOLOCK)"
	Else
		xSql = xSql & " FROM [M_業態発注分類] WITH (NOLOCK)"
	End If
	xSql = xSql & " WHERE [企業CD] = ?"
	If xintHBunruiKbn = 1 Then
		xSql = xSql & " AND [店舗CD] = ?"
	Else
		xSql = xSql & " AND [業態CD] = ?"
	End If
	xSql = xSql & " AND [発注分類CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	If xintHBunruiKbn = 1 Then
		Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)									'店舗CD…Numeric(4, 0)
	Else
		Call xParameterList.AddNumeric(Left(cfRequestToCStr("intHacchuBunrui"), 4), 4, 0)	'業態CD…Numeric(4, 0)
	End If
	
	Call xParameterList.AddNumeric(xintHacchuBunrui, 4, 0)		'発注分類CD…Numeric(4, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHacchuBunruiNm(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rHacchuBunruiNm	= xTempTbl(0,0)
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing

	afGetHacchuBunruiNm	= True

End Function

Function afCreateWK_Meisai_Search(vKigyoCd, vTenpoIndex)
'************************************************************************
'*	関数名		: Sub afCreateWK_Meisai_Search
'*  機能概要    : ワークテーブル作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*			    : Rev 15.2.5  在庫照会からの遷移機能追加 by 末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt
Dim xResultCode
Dim xIdx
Dim xPara
Dim xstrList
Dim xstrArrShokuzai
Dim xstrOrderByItems
Dim xRecipeRyo
Dim xJoinOrderBook


	afCreateWK_Meisai_Search = false
	
	Set xParameterList = New ParameterList
	
	'----------------------------------------------
	'　ワークテーブルのデータ削除
	'----------------------------------------------
	xSql = ""	
	xSql = xSql & "DELETE FROM [SVG_半製品生産入力]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrSessionID, 20)			'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(apstrStartUpDateTime, 19)	'作成日時…Varchar(19)
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afCreateWK_Meisai_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
		Set xParameterList = Nothing
		Exit Function
    End If

	xParameterList.Clear()
	
	'----------------------------------------------
	'　ワークテーブルのデータ作成
	'----------------------------------------------
	xSql = ""	
	xSql = xSql & "INSERT INTO SVG_半製品生産入力 "
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "     , 大分類名称"
	If xintSort = P_CON_MEISAI_SORT_DAIBUNRUI_SYOKUZAI Then
		xSql = xSql & "     , 中分類CD"
	Else
		xSql = xSql & "     , 中分類CD"
		xSql = xSql & "     , 中分類名称"
	End If
	xSql = xSql & "     , 発注分類名称"
	xSql = xSql & "     , 生産日"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , レシピ登録数"
	xSql = xSql & "     , 在庫単位名"
	xSql = xSql & "     , 生産数_レシピ登録単位"
	xSql = xSql & "     , 生産数_在庫単位"
	xSql = xSql & "     , 更新前生産数_在庫単位"
	xSql = xSql & "     , レシピ表示区分"
	xSql = xSql & "     ) "
	
	xSql = xSql & "SELECT ? "	'-- SESSIONID
	xSql = xSql & "     , ? "	'-- 作成日時
	Call xParameterList.AddVarchar(apstrSessionID, 20)
	Call xParameterList.AddVarchar(apstrStartUpDateTime, 19)

	xSql = xSql & "     , 店舗使用食材.企業CD"
	xSql = xSql & "     , 店舗使用食材.企業名称"
	xSql = xSql & "     , 店舗使用食材.店舗CD"
	xSql = xSql & "     , 店舗使用食材.店舗名称"

	xSql = xSql & "     , ? "	'-- 部門CD
	xSql = xSql & "     , ? "	'-- 部門名称
	Call xParameterList.AddNumeric(xintBumon, 4, 0)
	Call xParameterList.AddVarchar(xstrBumonNm, 50)
	
	xSql = xSql & "     , 店舗使用食材.大分類CD"
	xSql = xSql & "     , ISNULL(M_大分類.大分類名称,'未設定') "
	If xintSort = P_CON_MEISAI_SORT_DAIBUNRUI_SYOKUZAI Then
	'-- 「大分類CD、食材CD」順の場合、中分類情報を登録しない（帳票表示制御仕様）
		xSql = xSql & "     , -999 中分類CD"
	Else
		xSql = xSql & "     , 店舗使用食材.中分類CD"
		xSql = xSql & "     , ISNULL(M_中分類.中分類名称,'未設定') "
	End If	

	xSql = xSql & "     , ? "	'-- 発注分類名称
	xSql = xSql & "     , ? "	'-- 生産日
	Call xParameterList.AddVarchar(xstrHacchuBunruiNm, 20)
	Call xParameterList.AddVarchar(xstrProductionDate, 50)

	xSql = xSql & "     , 店舗使用食材.企業食材CD"
	xSql = xSql & "     , 店舗使用食材.企業食材名称"
	xSql = xSql & "     , "
	xRecipeRyo = xRecipeRyo & "     		  CASE WHEN 店舗ﾚｼﾋﾟ登録数_共通.ﾚｼﾋﾟ登録数 Is Null THEN "
	xRecipeRyo = xRecipeRyo & "     				CASE WHEN ﾚｼﾋﾟ登録数_新.ﾚｼﾋﾟ登録数 Is Null THEN "
	xRecipeRyo = xRecipeRyo & "     						IsNull(ﾚｼﾋﾟ登録数_共通.ﾚｼﾋﾟ登録数, 0) "
	xRecipeRyo = xRecipeRyo & "     					ELSE "
	xRecipeRyo = xRecipeRyo & "     						ﾚｼﾋﾟ登録数_新.ﾚｼﾋﾟ登録数 "
	xRecipeRyo = xRecipeRyo & "     					END "
	xRecipeRyo = xRecipeRyo & "     			ELSE "
	xRecipeRyo = xRecipeRyo & "     				店舗ﾚｼﾋﾟ登録数_共通.ﾚｼﾋﾟ登録数 "
	xRecipeRyo = xRecipeRyo & "     	END "
	xSql = xSql & xRecipeRyo & " レシピ登録数 "
	
	xSql = xSql & "     , ISNULL(M_単位.単位名称, '')  AS 在庫単位名"
	xSql = xSql & "     , ROUND(ISNULL(G_生産入庫F.入庫数量, 0) / (" & xRecipeRyo & "), 3) 生産数_レシピ登録単位 "
	xSql = xSql & "     , ISNULL(G_生産入庫F.入庫数量, 0)  AS 生産数_在庫単位"
	xSql = xSql & "     , ISNULL(G_生産入庫F.入庫数量, 0)  AS 更新前生産数_在庫単位"
	xSql = xSql & "     , CASE WHEN 店舗ﾚｼﾋﾟ登録数_共通.ﾚｼﾋﾟ登録数 Is Null THEN 0 ELSE 1 END レシピ表示区分"

	'-- ◆[店舗使用食材]
	xSql = xSql & " FROM ("
	xSql = xSql & cfGetTenpoShiyoSyokuzaiSqlSubQuery()
	xSql = xSql & "		) 店舗使用食材"
	'-- ◆[M_大分類]
	xSql = xSql & " LEFT JOIN M_大分類 WITH (NOLOCK) "
	xSql = xSql & " ON	店舗使用食材.企業CD   = M_大分類.企業CD "
	xSql = xSql & " AND	店舗使用食材.大分類CD = M_大分類.大分類CD "
	'-- ◆[M_中分類]
	xSql = xSql & " LEFT JOIN M_中分類 WITH (NOLOCK) "
	xSql = xSql & " ON	店舗使用食材.企業CD   = M_中分類.企業CD "
	xSql = xSql & " AND	店舗使用食材.大分類CD = M_中分類.大分類CD "
	xSql = xSql & " AND	店舗使用食材.中分類CD = M_中分類.中分類CD "
	'-- ◆[M_単位]
	xSql = xSql & " LEFT JOIN M_単位 WITH (NOLOCK) "
	xSql = xSql & " ON	店舗使用食材.本部在庫単位 = M_単位.単位CD "
	'-- ◆[G_生産入庫F]
	xSql = xSql & " LEFT JOIN G_生産入庫F WITH (NOLOCK) "
	xSql = xSql & " ON	店舗使用食材.企業CD = G_生産入庫F.企業CD "
	xSql = xSql & " AND	店舗使用食材.店舗CD = G_生産入庫F.店舗CD "
	xSql = xSql & " AND	G_生産入庫F.部門CD = ? "
	xSql = xSql & " AND	G_生産入庫F.生産日 = ? " 
	xSql = xSql & " AND	G_生産入庫F.生産区分 = 1"
	xSql = xSql & " AND	店舗使用食材.企業食材CD = G_生産入庫F.企業食材CD "

	Call xParameterList.AddNumeric(xintBumon, 4, 0)			'-- 部門CD
	Call xParameterList.AddVarchar(xstrProductionDate, 50)	'-- 生産日
	
	'-- ◆[店舗ﾚｼﾋﾟ登録数_共通]
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "		SELECT"
	xSql = xSql & "			企業CD, 店舗CD, ﾒﾆｭｰCD, MAX(ﾚｼﾋﾟ登録数) AS ﾚｼﾋﾟ登録数"
	xSql = xSql & "		FROM M_店舗ﾚｼﾋﾟ WITH (NOLOCK) "
    xSql = xSql & "		WHERE M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 1"
    xSql = xSql & "		AND M_店舗ﾚｼﾋﾟ.新旧区分 = 0"
    xSql = xSql & "		GROUP BY"
    xSql = xSql & "			企業CD, 店舗CD, ﾒﾆｭｰCD"
	xSql = xSql & "		) 店舗ﾚｼﾋﾟ登録数_共通"
	xSql = xSql & " ON	店舗使用食材.企業CD = 店舗ﾚｼﾋﾟ登録数_共通.企業CD "
	xSql = xSql & " AND	店舗使用食材.店舗CD = 店舗ﾚｼﾋﾟ登録数_共通.店舗CD "
	xSql = xSql & " AND	店舗使用食材.企業食材CD = 店舗ﾚｼﾋﾟ登録数_共通.ﾒﾆｭｰCD "
	
	'-- ◆[ﾚｼﾋﾟ登録数_新]
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "		SELECT"
	xSql = xSql & "			企業CD, ﾒﾆｭｰCD, MAX(ﾚｼﾋﾟ登録数) AS ﾚｼﾋﾟ登録数"
	xSql = xSql & "		FROM M_ﾚｼﾋﾟ WITH (NOLOCK) "
    xSql = xSql & "		WHERE M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 1"
    xSql = xSql & "		AND M_ﾚｼﾋﾟ.新旧区分 = 2"
    xSql = xSql & "		GROUP BY"
    xSql = xSql & "			企業CD, ﾒﾆｭｰCD"
	xSql = xSql & "		) ﾚｼﾋﾟ登録数_新"
	xSql = xSql & " ON	店舗使用食材.企業CD = ﾚｼﾋﾟ登録数_新.企業CD "
	xSql = xSql & " AND	店舗使用食材.企業食材CD = ﾚｼﾋﾟ登録数_新.ﾒﾆｭｰCD "
	xSql = xSql & " AND	店舗使用食材.新半製品開始日 <= ?" 

	Call xParameterList.AddVarchar(xstrProductionDate, 50)	'-- 生産日
	
	'-- ◆[ﾚｼﾋﾟ登録数_共通]
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "		SELECT"
	xSql = xSql & "			企業CD, ﾒﾆｭｰCD, MAX(ﾚｼﾋﾟ登録数) AS ﾚｼﾋﾟ登録数"
	xSql = xSql & "		FROM M_ﾚｼﾋﾟ WITH (NOLOCK) "
    xSql = xSql & "		WHERE M_ﾚｼﾋﾟ.ﾒﾆｭｰ区分 = 1"
    xSql = xSql & "		AND M_ﾚｼﾋﾟ.新旧区分 = 0"
    xSql = xSql & "		GROUP BY"
    xSql = xSql & "			企業CD, ﾒﾆｭｰCD"
	xSql = xSql & "		) ﾚｼﾋﾟ登録数_共通"
	xSql = xSql & " ON	店舗使用食材.企業CD = ﾚｼﾋﾟ登録数_共通.企業CD "
	xSql = xSql & " AND	店舗使用食材.企業食材CD = ﾚｼﾋﾟ登録数_共通.ﾒﾆｭｰCD "
	
	xJoinOrderBook = ""
	Select Case xintHBunruiKbn
	Case 1
	'-- 店舗発注分類選択時
		'-- ◆[店舗発注分類]
		xJoinOrderBook = xJoinOrderBook & " INNER JOIN M_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
		xJoinOrderBook = xJoinOrderBook & " ON	店舗使用食材.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
		xJoinOrderBook = xJoinOrderBook & " AND	店舗使用食材.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
		xJoinOrderBook = xJoinOrderBook & " AND	M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
		xJoinOrderBook = xJoinOrderBook & " AND	店舗使用食材.企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
		xSql = xSql & xJoinOrderBook
		Call xParameterList.AddNumeric(xintHacchuBunrui, 4, 0)	'-- 発注分類CD
		
	Case 2
	'-- 業態発注分類選択時
		'-- ◆[業態発注分類]
		xJoinOrderBook = xJoinOrderBook & " LEFT JOIN M_店舗 WITH (NOLOCK) "
		xJoinOrderBook = xJoinOrderBook & " ON	店舗使用食材.企業CD = M_店舗.企業CD "
		xJoinOrderBook = xJoinOrderBook & " AND	店舗使用食材.店舗CD = M_店舗.店舗CD "
		xJoinOrderBook = xJoinOrderBook & " INNER JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
		xJoinOrderBook = xJoinOrderBook & " ON	M_店舗.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
		xJoinOrderBook = xJoinOrderBook & " AND	M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
		xJoinOrderBook = xJoinOrderBook & " AND	M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
		xJoinOrderBook = xJoinOrderBook & " AND	店舗使用食材.企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
		xSql = xSql & xJoinOrderBook
		Call xParameterList.AddNumeric(xintHacchuBunrui, 4, 0)	'-- 発注分類CD

	Case Else
	End Select

	
	'-- ●[企業CD]
    xSql = xSql & " WHERE 店舗使用食材.企業CD = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)
	'-- ●[店舗CD]
    xSql = xSql & " AND 店舗使用食材.店舗CD = ?"
    Call xParameterList.AddNumeric(vTenpoIndex, 4, 0)

    xSql = xSql & " AND 店舗使用食材.半製品区分 = 1"
    xSql = xSql & " AND 店舗使用食材.ロス管理対象区分 = 1"
    xSql = xSql & " AND 店舗使用食材.配送部門CD = 0"

	'-- ●[食材コード]
	Select Case xintShokuzaiKbn
	Case P_CON_MEISAI_SYOKUZAI_VALUE
		'-- 値指定
		IF (xstrShokuzaiCd_FromList <> "") Then
		   xSql = xSql & " AND 店舗使用食材.企業食材CD = ? "
		   Call xParameterList.AddVarchar(xstrShokuzaiCd_FromList, 13)
		End If	
		
	Case P_CON_MEISAI_SYOKUZAI_VALUES
		'-- 複数指定
		IF (xstrShokuzaiCd_FromList <> "") Then
			xstrArrShokuzai = Split(xstrShokuzaiCd_FromList, ",")

			For xIdx = 0 To UBound(xstrArrShokuzai)
			    If (xIdx = 0) Then
			        xPara = "?"
			    Else
			        xPara = xPara & ",?"
			    End If
			    Call xParameterList.AddVarchar(xstrArrShokuzai(xIdx), 13)
			Next

			xSql = xSql & " AND 店舗使用食材.企業食材CD in (" & xPara & ")"		
		End If	
				
	Case P_CON_MEISAI_SYOKUZAI_FRONTMATCH
		'-- 前方一致
		IF (xstrShokuzaiCd_FromList <> "") Then
		   xSql = xSql & " AND 店舗使用食材.企業食材CD LIKE ? "
		   Call xParameterList.AddVarchar(xstrShokuzaiCd_FromList & "%", 14)
		End If
		
	Case P_CON_MEISAI_SYOKUZAI_FANGE
		'-- 範囲指定
		IF (xstrShokuzaiCd_FromList <> "") Then
		   xSql = xSql & " AND 店舗使用食材.企業食材CD >= ? "
		   Call xParameterList.AddVarchar(xstrShokuzaiCd_FromList, 13)
		End If

		IF (xstrShokuzaiCd_To <> "") Then
		   xSql = xSql & " AND 店舗使用食材.企業食材CD <= ? "
		   Call xParameterList.AddVarchar(xstrShokuzaiCd_To, 13)
		End If
	
	End Select
    
	'-- ●[食材名称]
    IF (xstrShokuzaiNm <> "") Then
		xSql = xSql & " AND (店舗使用食材.企業食材名称 LIKE ? "
		xSql = xSql & "		OR 店舗使用食材.企業食材ｶﾅ名称 LIKE ?) "
		Call xParameterList.AddVarchar("%" & xstrShokuzaiNm & "%", 52)
		Call xParameterList.AddVarchar("%" & xstrShokuzaiNm & "%", 52)
    End If
    
	'-- ●[大分類CD]
    IF (xintDaiBunruiList <> 0) Then
		xstrList = Split(xintDaiBunruiList, ",")
		For xIdx = 0 To UBound(xstrList)
		    If (xIdx = 0) Then
		        xPara = "?"
		    Else
		        xPara = xPara & ",?"
		    End If
		    Call xParameterList.AddNumeric(xstrList(xIdx), 4, 0)
		Next
		xSql = xSql & " AND 店舗使用食材.大分類CD in (" & xPara & ")"
    End If

	'-- ●[中分類CD]
    IF (xintChuBunruiList <> 0) Then
		xstrList = ""
		xstrList = Split(xintChuBunruiList, ",")
		'-- 大分類CD
		For xIdx = 0 To UBound(xstrList)
		    If (xIdx = 0) Then
		        xPara = "?"
		    Else
		        xPara = xPara & ",?"
		    End If
		    Call xParameterList.AddNumeric(CLng(Left(xstrList(xIdx), 4)), 4, 0)
		Next
		xSql = xSql & " AND 店舗使用食材.大分類CD in (" & xPara & ")"
		'-- 中分類CD
		For xIdx = 0 To UBound(xstrList)
		    If (xIdx = 0) Then
		        xPara = "?"
		    Else
		        xPara = xPara & ",?"
		    End If
		    Call xParameterList.AddNumeric(CLng(Mid(xstrList(xIdx),5)), 4, 0)
		Next
		xSql = xSql & " AND 店舗使用食材.中分類CD in (" & xPara & ")"
    End If

	'-- ●[入力]
	Select Case xintInputData
	Case P_CON_MEISAI_DATA_ALL
	Case P_CON_MEISAI_DATA_INPUT
		   xSql = xSql & " AND IsNull(G_生産入庫F.入庫数量, 0) > 0"
	Case P_CON_MEISAI_DATA_NONE
		   xSql = xSql & " AND IsNull(G_生産入庫F.入庫数量, 0) = 0"
	End Select
	
	'-- ●[レシピ登録量<>0]
	xSql = xSql & " AND (" & xRecipeRyo & ") <> 0"
	
	'-- ●[取扱終了日]
	xSql = xSql & " AND 店舗使用食材.取扱終了日_在庫 >= ?"
	Call xParameterList.AddVarchar(xstrProductionDate, 50)	'-- 生産日

	'INSERT実行	 	
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, apintHanseihinAllCnt, "afCreateWK_Meisai_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
		Set xParameterList = Nothing
		Exit Function
    End If

	xParameterList.Clear()	
	
	'-- データがない場合
	If apintHanseihinAllCnt = 0 Then 
		apintResult = P_CON_MEISAI_RESULT_DATA_NONE
		Exit Function
	End If
	'----------------------------------------------
	'　ワークテーブルの表示順を登録
	'----------------------------------------------
	Select Case xintSort
	Case P_CON_MEISAI_SORT_DAIBUNRUI_SYOKUZAI				'-- 大分類ＣＤ、食材ＣＤ
		xstrOrderByItems = "大分類CD,企業食材CD"
	Case P_CON_MEISAI_SORT_DAIBUNRUI_CHUBUNRUI_SYOKUZAI		'-- 大分類ＣＤ、中分類ＣＤ、食材ＣＤ
		xstrOrderByItems = "大分類CD,中分類CD,企業食材CD"
	Case P_CON_MEISAI_SORT_OB_ORDER							'-- ＯＢ優先順
		xstrOrderByItems = "優先順位,SVG_半製品生産入力.企業食材CD"
	Case Else	''P_CON_MEISAI_SORT_SYOKUZAI				'-- 食材ＣＤ
		xstrOrderByItems = "企業食材CD"
	End Select
	xSql = ""	
	xSql = xSql & " UPDATE [SVG_半製品生産入力] SET"
	xSql = xSql & "		[表示順] = DispOrder.表示順"
	xSql = xSql & " FROM [SVG_半製品生産入力] WK_TBL"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & "		SELECT"
	xSql = xSql & "			 SVG_半製品生産入力.SESSIONID"
	xSql = xSql & "			,SVG_半製品生産入力.作成日時"
	xSql = xSql & "			,SVG_半製品生産入力.企業食材CD"
	xSql = xSql & "			,ROW_NUMBER() OVER (ORDER BY " & xstrOrderByItems & " ) 表示順"
    xSql = xSql & "		FROM [SVG_半製品生産入力] "
	If xintSort = P_CON_MEISAI_SORT_OB_ORDER Then
		xJoinOrderBook = Replace(xJoinOrderBook, "店舗使用食材", "SVG_半製品生産入力")

		'-- 【OB優先順】ｵｰﾀﾞｰﾌﾞｯｸﾏｽﾀをJoin
		xSql = xSql & xJoinOrderBook
		Call xParameterList.AddNumeric(xintHacchuBunrui, 4, 0)	'-- 発注分類CD
	End If
	xSql = xSql & "		WHERE SVG_半製品生産入力.[SESSIONID] = ?"
	xSql = xSql & "		AND SVG_半製品生産入力.[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrSessionID, 20)			'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(apstrStartUpDateTime, 19)	'-- 作成日時…Varchar(19)
	xSql = xSql & "		) DispOrder"
	xSql = xSql & " ON	WK_TBL.SESSIONID = DispOrder.SESSIONID"
	xSql = xSql & " AND	WK_TBL.作成日時 = DispOrder.作成日時"
	xSql = xSql & " AND	WK_TBL.企業食材CD = DispOrder.企業食材CD"

	xSql = xSql & "	WHERE WK_TBL.[SESSIONID] = ?"
	xSql = xSql & "	AND WK_TBL.[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrSessionID, 20)			'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(apstrStartUpDateTime, 19)	'-- 作成日時…Varchar(19)

	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "afCreateWK_Meisai_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	Set xParameterList = Nothing    
    
	afCreateWK_Meisai_Search = true

End Function

Function afCreateSQL()
'************************************************************************
'*	関数名		: Function afCreateSQL()
'*	機能概要	: 明細取得SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xStart
	Dim xEnd
	Dim xResultCode

	afCreateSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
    '----------------------------------------------
     xSql = ""
	Select Case apintOutputPDFFlg
	Case P_CON_SHORI_MODE_MEISAI, P_CON_SHORI_MODE_PAGEMOVE, P_CON_SHORI_MODE_TRANSIT
	'◆検索実行、ページ遷移◆

		'-- 表示対象取得（「表示順」）
		xStart	= (aplngDispPage - 1) * aplngMeisaiDispCnt + 1	'-- (表示ページ - 1) * 表示件数 + 1
		xEnd	= aplngDispPage * aplngMeisaiDispCnt			'-- 表示ページ * 表示件数
			
        xSql = xSql & "SELECT "
        xSql = xSql & "	  企業食材CD "
        xSql = xSql & " , 企業食材名称 "
        xSql = xSql & " , レシピ登録数 "
        xSql = xSql & " , 在庫単位名 "
        xSql = xSql & " , 生産数_レシピ登録単位 "
        xSql = xSql & " , 生産数_在庫単位 "
        xSql = xSql & " , 大分類CD "
        xSql = xSql & " , 大分類名称 "
        xSql = xSql & " , 中分類CD "
        xSql = xSql & " , 中分類名称 "
        xSql = xSql & " , レシピ表示区分 "
		
		'-- ◆FROM
		xSql = xSql & "  FROM SVG_半製品生産入力 "

		'-- ●WHERE
		xSql = xSql & " WHERE SESSIONID = ? "
		xSql = xSql & "   AND 作成日時 = ? "
		xSql = xSql & "   AND 表示順 >= ? "
		xSql = xSql & "   AND 表示順 <= ? "
		Call xParameterList.AddVarchar(apstrSessionID, 20)			'-- SESSIONID…Varchar(20)
		Call xParameterList.AddVarchar(apstrStartUpDateTime, 19)	'-- 作成日時…Varchar(19)
		Call xParameterList.AddNumeric(xStart, 4, 0)				'-- 表示順From…Numeric(4, 0)
		Call xParameterList.AddNumeric(xEnd, 4, 0)					'-- 表示順To…Numeric(4, 0)
	
		'** ORDER BY **
		xSql = xSql & " ORDER BY 表示順"

		xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintHanseihinListCnt, apstrHanseihinList, "afCreateSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
		Select Case xResultCode
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			apintResult = P_CON_MEISAI_RESULT_ERROR
			Set xParameterList = Nothing  
			Exit Function
		Case Else
			'SQL_NG
			apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
            Set xParameterList = Nothing
            Exit Function
		End Select

	Case P_CON_SHORI_MODE_PREVIEW	
	'◆プレビュー◆
        xSql = xSql & "SELECT * "

		'-- ◆FROM
		xSql = xSql & "  FROM SVG_半製品生産入力 "

		'-- ●WHERE
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & "   AND 作成日時 = '" & apstrStartUpDateTime & "' "

		'** ORDER BY **
		xSql = xSql & " ORDER BY 表示順"

        '帳票データの存在チェック
        apintResult = csIsReportDataExist(xSql, False)
          
        Select Case apintResult
        Case SQL_NG
            'SQLエラー
			Call csOutputSqlLogError_Param("afCreateSQL(meisai_ajax_search.asp):", xSql, xParameterList)
			apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        Case SQL_DATA_NONE
            'データ無し
			apintResult = P_CON_MEISAI_RESULT_DATA_NONE
            Exit Function
        Case Else
			xSQL_Preview = xSql
        End Select
        	
    End Select

	Set xParameterList = Nothing

	afCreateSQL	= True

End Function

Function asOpenReportHTML()
'************************************************************************
'*	関数名		: Function asOpenReportHTML
'*	機能概要	: 帳票表示HTMLの作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xPDFFileNm
	
	asOpenReportHTML = False
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	Select Case xintSort
	Case P_CON_MEISAI_SORT_DAIBUNRUI_SYOKUZAI, P_CON_MEISAI_SORT_DAIBUNRUI_CHUBUNRUI_SYOKUZAI
		xPDFFileNm = "tgf410_2.xml"
	Case Else
		xPDFFileNm = "tgf410_1.xml"
	End Select
	xobjSvf.pLayoutFileName = xPDFFileNm

	'データ抽出SQL
	xobjSvf.pSql = xSQL_Preview
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")	

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CLng(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示
		%>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tgf410/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
		//-->
		</script>
	<%		
	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If

	asOpenReportHTML = True
	
	
End Function

%>
