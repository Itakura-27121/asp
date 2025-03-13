<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_ForAjax.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_order.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf170/const.asp"-->
<!--#INCLUDE FILE="../thf170/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../thf170/meisai_js.asp"-->
<!--#INCLUDE FILE="../thf170/UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14.10.15 IE9のバグ対策 by 田坂
'*              : Rev 16.1.7   発注日指定検索時に変数未定義エラーとなる不具合対応 by 森川
'*              : Rev 21.8.16  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No23 by 吉村
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
	
	Dim aparrHatchuHyojiKomoku()                                '明細表示項目ﾃﾞｰﾀ
    Dim apstrCreateDateTime                                     'ワーク作成日時
    Dim aparrMeisaiData()                                       '明細データ
    Dim apProcessingResult	                                    '処理結果(P_CON_AJAX_RESULT_～～が格納される)

    Dim apTekiyo_DisplayFlag                                    '摘要表示フラグ(True：表示、False：非表示)
    Dim apShokuNoAnshin_DisplayFlag                             '食の安心情報表示フラグ(True：表示、False：非表示))
    Dim apIsExistInputData                                      '入力中データ有無フラグ(True：入力中データ有り、False：入力中データ無し)
    Dim apUpdateResultCount                                     '更新結果件数
    
    Dim objBASP
    Set objBASP = Server.CreateObject("BASP21")
    
    '【ページ遷移用】
    Dim apintMeisai_SqlResult       'SELECT実行結果
    Dim apintPageHoukou
    Dim aplngRcdNumber
    
    '【発注関連共通関数用】
    Dim apObjVbs_Order
    Set apObjVbs_Order = New vbs_order
    Call apObjVbs_Order.SetRequiredItem(Request("strLogName"),apblnConst_DebugMode)
    
    
    '--------------------------------------------------------
    Dim apintTenpoCD
    Dim apstrHacchuSoteibi
    Dim aplngMaxDisplayCount
    Dim apstrHyojijunSql
    Dim apstrKigyoShokuzaiCD_From	'コード(From)
	Dim apstrKigyoShokuzaiCD_To		'コード(To)
	Dim apstrKigyoShokuzaiCD_Multi	'コード(複数)

	'【本部ログイン時、店舗CD検索用】
	Dim apstrKitenDay
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	
	Call csMonitorLog("meisai_ajax_search.asp", "START")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apintShokuzaiCDShiteiMethod	= apRequestDataMap.GetInt("intShokuzaiCDShiteiMethod", G_CON_SHITEI_METHOD_VALUE_THF170)
	apstrKigyoShokuzaiCD_From	= apRequestDataMap.GetStr("strKigyoShokuzaiCD_From")
	apstrKigyoShokuzaiCD_To		= apRequestDataMap.GetStr("strKigyoShokuzaiCD_To")
	apstrKigyoShokuzaiCD_Multi	= apRequestDataMap.GetStr("strKigyoShokuzaiCD_Multi")
	apstrKigyoSyokuzaiName		= apRequestDataMap.GetStr("strKigyoSyokuzaiName")
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apintTenpoCD				= apRequestDataMap.GetInt("idTenpoSelector", 0)
	apintFcMode					= apRequestDataMap.GetInt("idSelect_Common_Mode", 0)
	apstrKitenDay				= apRequestDataMap.GetStr("idSelect_Common_KitenDay")
	apintPageHoukou				= apRequestDataMap.GetInt("intPageHoukou", 0)
	aplngRcdNumber				= apRequestDataMap.GetInt("lngRcdNumber", 0)
	aplngMaxDisplayCount		= apRequestDataMap.Getlng("lngSaidaiKensu", 0)
	apstrHyojijunSql 			= cfRequestToCStrWithBASP("strHyojijunSql", objBASP)
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	apProcessingResult = P_CON_AJAX_RESULT_SUCCESS
	
	'店舗Indexから店舗CD取得
	apintTenpoCD = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apintTenpoCD, apblnConst_DebugMode)
	
	If apintShokuzaiCDShiteiMethod = G_CON_SHITEI_METHOD_MULTIPLE_THF170 Then
		apstrKigyoShokuzaiCD_Multi = Replace(apstrKigyoShokuzaiCD_Multi, vbLf, ",")
	End If

	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Select Case apProcessingResult
	Case P_CON_AJAX_RESULT_SUCCESS	                    '処理成功
		Call asCreateHtml_Meisai_Search()

	Case P_CON_AJAX_RESULT_WAKETABLE_UPDATE            'ワークテーブル更新成功
		Call asUpdateWakeTable()
    Case Else   '各種エラー(javascript側でメッセージを表示)
	    Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End Select
	Set apRequestDataMap = Nothing
	Set apObjVbs_Order = Nothing
	
	Call csMonitorLog("meisai_ajax_search.asp", "END" & vbCrLf)
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************

     Call csMonitorLog("meisai_ajax_search.asp", "asMain_MeisaiSearch")

	 Select Case CInt(Request("intShoriMode"))
     Case P_CON_SHORI_MODE_SEARCH,P_CON_SHORI_MODE_SEARCH_ENTERD    '検索or発注入力済
    	'作成日時をセット
		apstrCreateDateTime = cfSetDatetime()
    
		'アクションログ出力(検索開始)
        Call asPutUserActionLog_Search_Start(Request("intShoriMode") _
                                            ,apintTenpoCD _
                                            ,Request("intBumonCD") _
                                            ,Request("intShiteiKamokuCD") _
                                            ,Request("intHidukeShitei") _
                                            ,Request("idNouhinDate") _
                                            ,Left(apstrCreateDateTime,10) _
                                            ,apintDisplayCount _
                                            ,apstrHyojijunSql _
                                            ,Request("intHatchuBunruiCD") _
                                            ,Request("lngShiiresakiCD") _
                                            ,Request("intHaisoPatternCD") _
                                            ,Request("intDaiBunruiCD") _
                                            ,Request("intChuBunruiCD") _
                                            ,apintShokuzaiCDShiteiMethod _
                                            ,apstrKigyoShokuzaiCD_From _
                                            ,apstrKigyoShokuzaiCD_To _
                                            ,apstrKigyoShokuzaiCD_Multi _
                                            ,apstrKigyoSyokuzaiName _
                                            )
        If Request("intBumonCD") = "0" Then
            '店舗の部門存在判定検証処理
            If Not afValidateExistsBumon() Then
                Exit Sub
            End If
        Else
            Dim xlngHacchuBunruiCD
            xlngHacchuBunruiCD = CLng(Request("intHatchuBunruiCD"))
            If xlngHacchuBunruiCD <> 0 And xlngHacchuBunruiCD <> 99998 And xlngHacchuBunruiCD <> 99999 Then
                '部門CDと発注分類CDとの妥当性検証処理
                If Not afValidateBumonHacchuBunrui() Then
                    Exit Sub
                End If
            End If
        End If

		
		'発注想定日チェック
		'【納品日】ﾗﾍﾞﾙ判断
		Select Case Cint(Request("intHidukeShitei"))
		    case P_CON_NOUHINBI_SHITEI	'納品日
		    	apstrHacchuSoteibi = apObjVbs_Order.cfGetHatchuSoteibi()
			case P_CON_HACCHUBI_SHITEI,P_CON_TYOKKINNOUHINBI_SHITEI			'発注日 '直近納品日
			    If Request("idNouhinDate") < apObjVbs_Order.cfGetHatchuSoteibi() Then
	                apProcessingResult = P_CON_AJAX_RESULT_SEARCH_HATCHUSOTEIBI_PAST
	                Exit Sub
	            End If
	            apstrHacchuSoteibi = Request("idNouhinDate")
		End Select
		
		'明細部の表示前処理
	    If Not afPrepareDisplayMeisai() Then
	        Exit Sub
	    End If
		
		'明細表示項目取得
	     If Not afGetMeisaiHyojiKomoku() Then
	         Exit Sub
	     End If
	     
	   'ワークデータ作成
	    If Not afCreateWorkData() Then
	       Exit Sub
	    End If
	    
	    'ワークデータ取得
		If Not afGetWorkData() Then
	    	Exit Sub
		End If
		
		 'アクションログ出力(検索終了)
        Call asPutUserActionLog_Search_End(aplngRecordCnt)
	    
	Case P_CON_SHORI_MODE_UPDATE_WORK_HATCHURYO    '発注量フォーカスアウト
		'作成日時をセット(取得)
	    apstrCreateDateTime = Request("hidCreateDateTime")
	    
	    'ﾃｰﾌﾞﾙ更新処理
		 If Not afUpdateWH_HatchuNyuryokuKoshin2014() Then
			Exit Sub
		End If	
		
		apProcessingResult = P_CON_AJAX_RESULT_WAKETABLE_UPDATE
	Case Else		'画面遷移時

		'作成日時をセット(取得)
	    apstrCreateDateTime = Request("hidCreateDateTime")
		
		'明細部の表示前処理
	    If Not afPrepareDisplayMeisai() Then
	        Exit Sub
	    End If
		
		'明細表示項目取得
        If Not afGetMeisaiHyojiKomoku() Then
            Exit Sub
        End If
        
        'ワークデータ取得
		If Not afGetWorkData() Then
	    	Exit Sub
		End If
	End Select
	
End Sub

Function afValidateExistsBumon()
'************************************************************************
'*  関数名      : afValidateExistsBumon
'*  機能概要    : 店舗の部門存在判定検証処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 部門CDが0の時に呼び出す想定
'*              : 部門マスタが存在するならば、部門の指定は必須なので不正
'*              : 異常時はログ出力＆apProcessingResultへの結果コード設定を実施
'*              : ★★★注意★★★
'*              : この関数を修正する場合、th_order配下の他機能の同名関数も修正が必要
'*              : ・thf020\meisai_ajax.asp
'*              : ・thf170\meisai_ajax_search.asp ※このファイル
'*              : ・thf410\meisai_ctrl.asp
'*  更新履歴    : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
    
    afValidateExistsBumon = False
    
    Set xParameterList = New ParameterList
    
    xSql = "SELECT * FROM [M_部門] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [終了日付] >= ?"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)          '店舗CD
    Call xParameterList.AddVarchar(apstrKitenDay, 10)           '終了日付
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afValidateExistsBumon", xSql, xParameterList)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateExistsBumon(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '不正
        apProcessingResult = G_CON_RESULT_CODE_NG
        Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ajax_search.asp):部門の指定は必須です。", "Error", apstrLogName)
        Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ajax_search.asp):REQUEST_METHOD        ＝ " & Request.ServerVariables("REQUEST_METHOD"), "Error", apstrLogName)
        Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ajax_search.asp):Request.Form          ＝ " & Request.Form, "Error", apstrLogName)
    Case SQL_DATA_NONE
        'ＯＫ
        afValidateExistsBumon = True
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    Set xParameterList = Nothing
    
End Function

Function afValidateBumonHacchuBunrui()
'************************************************************************
'*  関数名      : afValidateBumonHacchuBunrui
'*  機能概要    : 部門CDと発注分類CDとの妥当性検証処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 部門CDと発注分類CDの両方が指定された時に呼び出す想定
'*              : 部門CDによって発注分類CDが制限されるケースで、定義外の組み合わせならば不正
'*              : 異常時はログ出力＆apProcessingResultへの結果コード設定を実施
'*              : ★★★注意★★★
'*              : この関数を修正する場合、th_order配下の他機能の同名関数も修正が必要
'*              : ・thf020\meisai_ajax.asp
'*              : ・thf110\meisai_ajax.asp
'*              : ・thf170\meisai_ajax_search.asp ※このファイル
'*              : ・thf410\meisai_ctrl.asp
'*  更新履歴    : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
    
    afValidateBumonHacchuBunrui = False
    
    Set xParameterList = New ParameterList
    
    xSql = "SELECT * FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [発注分類表示制御使用ﾌﾗｸﾞ_部門] = 1"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afValidateBumonHacchuBunrui", xSql, xParameterList)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateBumonHacchuBunrui(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '検査続行
        xParameterList.Clear()
        
        xSql = "SELECT * FROM [M_部門発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        xSql = xSql & " AND [部門CD] = ?"
        xSql = xSql & " AND [発注分類CD] = ?"
        xSql = xSql & " AND [業店判断ﾌﾗｸﾞ] = ?"
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = [M_部門発注分類選択].[企業CD]"
        xSql = xSql & " AND [M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門] = 1"
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0) '部門CD
        Call xParameterList.AddNumeric(Right(Request("intHatchuBunruiCD"),4), 4, 0) '発注分類CD
        Call xParameterList.AddNumeric(CfIIf(Request("intHatchuBunruiTempoGyotaiKubun")="1",0,1), 1, 0) '業店判断ﾌﾗｸﾞ テーブル定義上：業態発注分類→0、店舗発注分類→1 のため、値を反転
        Call csSQLMonitorLog("meisai_ajax_search.asp", "afValidateBumonHacchuBunrui", xSql, xParameterList)
        
        xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateBumonHacchuBunrui(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            'ＯＫ
            afValidateBumonHacchuBunrui = True
        Case SQL_DATA_NONE
            '不正
            apProcessingResult = P_CON_AJAX_RESULT_BUMON_HACCHUBUNRUI_NONE
            Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ajax_search.asp):選択した部門-発注分類の設定が存在しません。", "Error", apstrLogName)
            Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ajax_search.asp):部門CD                ＝ " & Request("intBumonCD"), "Error", apstrLogName)
            Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ajax_search.asp):発注分類CD            ＝ " & Request("intHatchuBunruiCD"), "Error", apstrLogName)
            Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ajax_search.asp):REQUEST_METHOD        ＝ " & Request.ServerVariables("REQUEST_METHOD"), "Error", apstrLogName)
            Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ajax_search.asp):Request.Form          ＝ " & Request.Form, "Error", apstrLogName)
        Case Else
            'SQL_NG
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        End Select
    Case SQL_DATA_NONE
        'ＯＫ
        afValidateBumonHacchuBunrui = True
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    Set xParameterList = Nothing
    
End Function

'************************************************************************
'*  関数名      : afPrepareDisplayMeisai
'*  機能概要    : 明細部の表示前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afPrepareDisplayMeisai()
	
	afPrepareDisplayMeisai = False
	Call csMonitorLog("meisai_ajax_search.asp", "afPrepareDisplayMeisai")
	
    '摘要管理マスタ情報を取得
    If Not afGetM_TekiyoKanri() Then
        Exit Function
    End If

    '企業修正マスタ情報を取得
    If Not afGetM_KigyoShusei() Then
        Exit Function
    End If

    afPrepareDisplayMeisai = True
End Function


'************************************************************************
'*  関数名      : afGetM_TekiyoKanri
'*  機能概要    : 摘要管理マスタ情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afGetM_TekiyoKanri()
	Dim xSql
	Dim xParameterList
	
    afGetM_TekiyoKanri = False
    Call csMonitorLog("meisai_ajax_search.asp", "afGetM_TekiyoKanri")
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_摘要管理 AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
    xSql = xSql & "    AND M.摘要区分 <> 0"
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetM_TekiyoKanri", xSql, xParameterList)
	Select Case cfIsExistData_Param(xSql, xParameterList,"afGetM_TekiyoKanri(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
        apProcessingResult = P_CON_AJAX_RESULT_ERROR
	Case SQL_SUCCESS
        apTekiyo_DisplayFlag = True
		afGetM_TekiyoKanri = True
	Case Else
        'SQL_DATA_NONE
        apTekiyo_DisplayFlag = False
		afGetM_TekiyoKanri = True
	End Select
	Set xParameterList = Nothing

End Function

'************************************************************************
'*  関数名      : afGetM_KigyoShusei
'*  機能概要    : M_企業修正 情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afGetM_KigyoShusei()
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xTempTable()
	
    afGetM_KigyoShusei = False
    Call csMonitorLog("meisai_ajax_search.asp", "afGetM_KigyoShusei")
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    M.食の安心情報ｻｰﾋﾞｽ使用区分 "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_企業修正 AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetM_KigyoShusei", xSql, xParameterList)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList,xTempCnt, xTempTable, "afGetM_KigyoShusei(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
        apProcessingResult = P_CON_AJAX_RESULT_ERROR
	Case Else
		'SQL_SUCCESS
        apShokuNoAnshin_DisplayFlag = CBool(xTempTable(0,0)) '食の安心情報ｻｰﾋﾞｽ使用区分
		afGetM_KigyoShusei = True
	End Select
	Set xParameterList = Nothing

End Function


Function afGetMeisaiHyojiKomoku()
'************************************************************************
'*  関数名      : afGetMeisaiHyojiKomoku
'*  機能概要    : 明細表示項目取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	
	afGetMeisaiHyojiKomoku = False
	Call csMonitorLog("meisai_ajax_search.asp", "afGetMeisaiHyojiKomoku")
	Set xParameterList = New ParameterList
	
    '発注基本マスタで設定された発注入力用の表示項目データを取得
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      MNT_発注表示項目.項目ID "
    xSql = xSql & "    , ISNULL(MNT_特別ﾗﾍﾞﾙ置換.置換ﾗﾍﾞﾙ, MNT_発注表示項目.表示項目名) AS 表示項目名 "
    xSql = xSql & "    , MNT_発注表示項目.項目説明DIVID "
    xSql = xSql & "    , MNT_発注表示項目.TBL項目名  "
    xSql = xSql & "FROM "
    xSql = xSql & "    MNT_発注表示項目 WITH (NOLOCK)  "
    xSql = xSql & "    INNER JOIN M_企業別発注表示項目設定 WITH (NOLOCK)  "
    xSql = xSql & "        ON M_企業別発注表示項目設定.項目ID = MNT_発注表示項目.項目ID  "
    xSql = xSql & "        AND M_企業別発注表示項目設定.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    xSql = xSql & "    LEFT JOIN MNT_特別ﾗﾍﾞﾙ置換 WITH (NOLOCK) "
    xSql = xSql & "        ON MNT_特別ﾗﾍﾞﾙ置換.元ﾗﾍﾞﾙ = MNT_発注表示項目.表示項目名  "
    xSql = xSql & "        AND MNT_特別ﾗﾍﾞﾙ置換.企業CD = M_企業別発注表示項目設定.企業CD  "
    xSql = xSql & "        AND MNT_特別ﾗﾍﾞﾙ置換.企業区分 = 3  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    MNT_発注表示項目.表示区分 = 1  "
    xSql = xSql & "    AND MNT_発注表示項目.発注週間入力区分 = 0  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_企業別発注表示項目設定.表示順 "
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetMeisaiHyojiKomoku1", xSql, xParameterList)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrHatchuHyojiKomoku, "afGetMeisaiHyojiKomoku(meisai_ajax_search.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
        apProcessingResult = P_CON_AJAX_RESULT_ERROR
	Case SQL_DATA_NONE
        xParameterList.Clear()
        '無い場合は標準表示項目データを取得
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      MNT_発注表示項目.項目ID "
        xSql = xSql & "    , ISNULL(MNT_特別ﾗﾍﾞﾙ置換.置換ﾗﾍﾞﾙ, MNT_発注表示項目.表示項目名) AS 表示項目名 "
        xSql = xSql & "    , MNT_発注表示項目.項目説明DIVID "
        xSql = xSql & "    , MNT_発注表示項目.TBL項目名  "
        xSql = xSql & "FROM "
        xSql = xSql & "    MNT_発注表示項目 WITH (NOLOCK) "
        xSql = xSql & "    LEFT JOIN MNT_特別ﾗﾍﾞﾙ置換 WITH (NOLOCK) "
        xSql = xSql & "        ON MNT_特別ﾗﾍﾞﾙ置換.元ﾗﾍﾞﾙ = MNT_発注表示項目.表示項目名  "
        xSql = xSql & "        AND MNT_特別ﾗﾍﾞﾙ置換.企業CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        xSql = xSql & "        AND MNT_特別ﾗﾍﾞﾙ置換.企業区分 = 3  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    MNT_発注表示項目.表示区分 = 1  "
        xSql = xSql & "    AND MNT_発注表示項目.発注週間入力区分 = 0  "
        xSql = xSql & "    AND MNT_発注表示項目.標準表示項目区分 <> 0 "
        xSql = xSql & "ORDER BY "
        xSql = xSql & "    MNT_発注表示項目.表示順 "
        
        Call csSQLMonitorLog("meisai_ajax.asp", "afGetMeisaiHyojiKomoku2", xSql, xParameterList)
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrHatchuHyojiKomoku, "afGetMeisaiHyojiKomoku(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
	    Case SQL_NG
            apProcessingResult = P_CON_AJAX_RESULT_ERROR
	    Case SQL_DATA_NONE
	    	'表示可能な項目が存在しません。<BR>ヘルプデスクにご連絡ください。
            apProcessingResult = P_CON_AJAX_RESULT_SEARCH_MNT_HATCHUHYOJIKOMOKU_NODATA
	    Case Else
		    'SQL_SUCCESS
		    afGetMeisaiHyojiKomoku = True
	    End Select
	Case Else
		'SQL_SUCCESS
		afGetMeisaiHyojiKomoku = True
	End Select
	Set xParameterList = Nothing
	
End Function


'************************************************************************
'*  関数名      : afCreateWorkData
'*  機能概要    : ワークデータ作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afCreateWorkData()
	
	afCreateWorkData = False
    Call csMonitorLog("meisai_ajax_search.asp", "afCreateWorkData")
    
    '【食材データ取得用】
    Dim xArrShokuzaiData()  '食材データ配列
    Dim xResultValue        '戻り値

    '【配送可能な配送パターン取得用】
    Dim xargShiiresakiCD                '引数用仕入先CD(引継ぎ仕入先CD=0の場合、"")
    Dim xargHaisoBumonCD                '引数用配送部門CD(引継ぎ配送部門CD=0の場合、"")
    Dim xHaisoPatternList_Shiiresaki()  '仕入先の配送パターン配列
    Dim xHaisoPatternCount_Shiiresaki   '仕入先の配送パターン件数
    Dim xHaisoPatternList_HaisoBumon()  '配送部門の配送パターン配列
    Dim xHaisoPatternCount_HaisoBumon   '配送部門の配送パターン件数
    Dim xHaisoPatternList_HaisoOK       '配送可能な配送パターン配列

    '-----------------------------
    ' 食材データを取得
    '-----------------------------
    xResultValue = apObjVbs_Order.cfGetShokuzaiData(apintTenpoCD _
                                                   ,Request("intBumonCD") _
                                                   ,0 _
                                                   ,apstrHacchuSoteibi _
                                                   ,""_
                                                   ,aparrHatchuHyojiKomoku _
                                                   ,Request("intHatchuBunruiTempoGyotaiKubun") _
                                                   ,Request("intHatchuBunruiCD") _
                                                   ,Request("intDaiBunruiCD") _
                                                   ,Request("intChuBunruiCD") _
                                                   ,Request("lngShiiresakiCD") _
                                                   ,Request("intHaisoBumonCD") _
                                                   ,Request("intHaisoPatternCD") _
                                                   ,apstrKigyoShokuzaiCD_From _
                                                   ,apstrKigyoShokuzaiCD_To _
                                                   ,apstrKigyoShokuzaiCD_Multi _
                                                   ,apintShokuzaiCDShiteiMethod _
                                                   ,apstrKigyoSyokuzaiName _
                                                   ,aplngMaxDisplayCount _
                                                   ,xArrShokuzaiData)
    Select Case xResultValue
    Case -99
        apProcessingResult = P_CON_AJAX_RESULT_ERROR
        Exit Function
    Case 0
        apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
        Exit Function
    Case Else
        If xResultValue > aplngMaxDisplayCount Then
            apProcessingResult = P_CON_AJAX_RESULT_SEARCH_MAX_COUNT_OVER
            Exit Function
        End If
    End Select

    '--------------------------------
    ' 配送可能な配送パターンを取得
    '--------------------------------
    ' 仕入先の配送パターンデータを取得
    If CInt(Request("intHaisoBumonCD")) = 0 Then
        '※検索部の仕入先リストで、配送部門が選択されている場合は処理しない
        If CLng(Request("lngShiiresakiCD")) = 0 Then
            xargShiiresakiCD = ""
        Else
            xargShiiresakiCD = Request("lngShiiresakiCD")
        End If
        xHaisoPatternCount_Shiiresaki = apObjVbs_Order.cfGetShiiresakiHaisoPattern("" _
                                                                                  ,Session("Wk_ComCd") _
                                                                                  ,apintTenpoCD _
                                                                                  ,Request("intBumonCD") _
                                                                                  ,apstrHacchuSoteibi _
                                                                                  ,xargShiiresakiCD _
                                                                                  ,Request("intHaisoPatternCD") _
                                                                                  ,"" _
                                                                                  ,"" _
                                                                                  ,xHaisoPatternList_Shiiresaki)
        Select Case xHaisoPatternCount_Shiiresaki
        Case -99    '処理エラー
            apProcessingResult = P_CON_AJAX_RESULT_ERROR
            Exit Function
        Case 0      'データ無し
        Case Else   'データ有り
            '配送可能な配送パターン配列にセット
            If Not afSetHaisoPatternList_HaisoOK(True,xHaisoPatternList_Shiiresaki,xHaisoPatternList_HaisoOK) Then
                apProcessingResult = P_CON_AJAX_RESULT_ERROR
                Exit Function
            End If
        End Select
    End If

    ' 配送部門の配送パターンデータを取得
    If CLng(Request("lngShiiresakiCD")) = 0 Then
        '※検索部の仕入先リストで、仕入先が選択されている場合は処理しない
        If CInt(Request("intHaisoBumonCD")) = 0 Then
            xargHaisoBumonCD = ""
        Else
            xargHaisoBumonCD = Request("intHaisoBumonCD")
        End If
        xHaisoPatternCount_HaisoBumon = apObjVbs_Order.cfGetHaisobumonHaisoPattern("" _
                                                                                  ,Session("Wk_ComCd") _
                                                                                  ,apintTenpoCD _
                                                                                  ,Request("intBumonCD") _
                                                                                  ,apstrHacchuSoteibi _
                                                                                  ,xargHaisoBumonCD _
                                                                                  ,Request("intHaisoPatternCD") _
                                                                                  ,"" _
                                                                                  ,"" _
                                                                                  ,xHaisoPatternList_HaisoBumon)
        Select Case xHaisoPatternCount_HaisoBumon
        Case -99    '処理エラー
            apProcessingResult = P_CON_AJAX_RESULT_ERROR
            Exit Function
        Case 0      'データ無し
        Case Else   'データ有り
            '配送可能な配送パターン配列にセット
            If Not afSetHaisoPatternList_HaisoOK(False,xHaisoPatternList_HaisoBumon,xHaisoPatternList_HaisoOK) Then
                apProcessingResult = P_CON_AJAX_RESULT_ERROR
                Exit Function
            End If
        End Select
    End If

    '配送可能な配送パターンが無い場合は検索データ無し
    If Not IsArray(xHaisoPatternList_HaisoOK) Then
        apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
        Exit Function
    End If

    '-----------------------------------------------
    ' 発注入力用ワークテーブルに登録
    '-----------------------------------------------
    If Not afInsertWH_HatchuNyuryokuKoshin2014(xArrShokuzaiData,xHaisoPatternList_HaisoOK) Then
        apProcessingResult = P_CON_AJAX_RESULT_ERROR
        Exit Function
    End If

    '-----------------------------------------------
    ' 発注実績データを取得し、ワークテーブルを更新する
    '-----------------------------------------------
    If Not afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork() Then
		apProcessingResult = P_CON_AJAX_RESULT_ERROR
		Exit Function
    End If

    afCreateWorkData = True

End Function



'************************************************************************
'*  関数名      : afSetHaisoPatternList_HaisoOK
'*  機能概要    : 配送パターンをチェックし配送可能な配送パターン配列を生成する
'*  引数        : vShiiresakiFlag            ：仕入先フラグ(True:仕入先、False:配送部門)
'*              : vHaisoPatternList()        ：配送パターンリスト
'*              : vHaisoPatternList_HaisoOK()：配送可能な配送パターンリスト
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14. 8.25 直近納品日不具合対応 by安田
'************************************************************************
Function afSetHaisoPatternList_HaisoOK(ByVal vShiiresakiFlag,ByVal vHaisoPatternList(),ByRef vHaisoPatternList_HaisoOK)
    Dim xIdx
    Dim xDayLoop
    Dim xDayLoopMax
    Dim xNohinbiForCheck_Start         'チェック用納品日(開始日)
    Dim xNohinbiForCheck               'チェック用納品日
    Dim xResult
    Dim xHachuJokyo 
    
    Call csMonitorLog("meisai_ajax_search.asp", "afSetHaisoPatternList_HaisoOK")
	
	Select Case Cint(Request("intHidukeShitei"))
	    case P_CON_NOUHINBI_SHITEI  		'納品日
	    	 xDayLoopMax = 0
   			 xNohinbiForCheck_Start = Request("idNouhinDate")
   		case P_CON_HACCHUBI_SHITEI  		'発注日
	    	 xDayLoopMax = 6
   			 xNohinbiForCheck_Start = Request("idNouhinDate")
		case Else							'直近納品日
			'発注日～４週間先までの間で直近納品日を取得し配送可能かチェック
   		 	 xDayLoopMax = 27
   			 xNohinbiForCheck_Start = Request("idNouhinDate")
	End Select


    '配送パターン単位でループ
    For xIdx = 0 To Ubound(vHaisoPatternList,2)
        'チェック用納品日を1日ずつ加算しながらループ
        For xDayLoop = 0 To xDayLoopMax
        
        	xHachuJokyo = True
            xNohinbiForCheck = Format(DateAdd("d",xDayLoop,xNohinbiForCheck_Start),"yyyy/mm/dd")
			
			If  Cint(Request("intHidukeShitei")) = P_CON_HACCHUBI_SHITEI Then
		  		If Not(afHachuJokyoHandan(vShiiresakiFlag, xIdx, vHaisoPatternList, xNohinbiForCheck)) Then
		  			xHachuJokyo = False
		  		End If
			End If

            If vShiiresakiFlag And xHachuJokyo Then
                '仕入先の場合
                '指定の仕入先配送パターンが指定納品日で配送可能かチェックする
                xResult = apObjVbs_Order.cfCheckShiiresakiHaisoPossible(apstrCreateDateTime _
                                                                       ,"" _
                                                                       ,Session("Wk_ComCd") _
                                                                       ,apintTenpoCD _
                                                                       ,Request("intBumonCD") _
                                                                       ,vHaisoPatternList(0,xIdx) _
                                                                       ,vHaisoPatternList(5,xIdx) _
                                                                       ,vHaisoPatternList(6,xIdx) _
                                                                       ,vHaisoPatternList(1,xIdx) _
                                                                       ,vHaisoPatternList(2,xIdx) _
                                                                       ,vHaisoPatternList(3,xIdx) _
                                                                       ,vHaisoPatternList(4,xIdx) _
                                                                       ,xNohinbiForCheck _
                                                                       ,apstrHacchuSoteibi _
                                                                       ,"" _
                                                                       ,vHaisoPatternList_HaisoOK)
                Select Case xResult
                Case -99    '処理エラー
                    Exit Function
                'Case 0      '配送不可
                Case 1      '配送可能
                     If  Cint(Request("intHidukeShitei")) <> P_CON_HACCHUBI_SHITEI Then
                        Exit For
                    End If
                End Select
                
            ElseIf xHachuJokyo Then
                '配送部門の場合
                '指定の配送部門配送パターンが指定納品日で配送可能かチェックする
                xResult = apObjVbs_Order.cfCheckHaisobumonHaisoPossible(apstrCreateDateTime _
                                                                       ,"" _
                                                                       ,Session("Wk_ComCd") _
                                                                       ,apintTenpoCD _
                                                                       ,Request("intBumonCD") _
                                                                       ,vHaisoPatternList(6,xIdx) _
                                                                       ,vHaisoPatternList(0,xIdx) _
                                                                       ,vHaisoPatternList(5,xIdx) _
                                                                       ,vHaisoPatternList(1,xIdx) _
                                                                       ,vHaisoPatternList(2,xIdx) _
                                                                       ,vHaisoPatternList(3,xIdx) _
                                                                       ,vHaisoPatternList(4,xIdx) _
                                                                       ,xNohinbiForCheck _
                                                                       ,apstrHacchuSoteibi _
                                                                       ,"" _
                                                                       ,vHaisoPatternList_HaisoOK)
                Select Case xResult
                Case -99    '処理エラー
                    Exit Function
                'Case 0      '配送不可
                Case 1      '配送可能
                    If  Cint(Request("intHidukeShitei")) <> P_CON_HACCHUBI_SHITEI Then
                        Exit For
                    End If
                End Select
            End If
        Next
    Next

    afSetHaisoPatternList_HaisoOK = True
End Function


'************************************************************************
'*  関数名      : afInsertWH_HatchuNyuryokuKoshin2014
'*  機能概要    : ワークテーブル登録
'*  引数        : vArrShokuzaiData         ：食材データ配列
'*              : vHaisoPatternList_HaisoOK：配送可能な配送パターン配列
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afInsertWH_HatchuNyuryokuKoshin2014(ByVal vArrShokuzaiData,ByVal vHaisoPatternList_HaisoOK)
    Dim xIdx_Shokuzai
    Dim xIdx_HaisoPattern
    Dim xIdx_Bumon
    Dim xSql
    Dim xTempCnt
    Dim xParameterList

    '単価計算用
    Dim xTempNohinbi                        '納品日
    Dim xTempHanseihinKubun                 '半製品区分
    Dim xTempHaisoBumonCD                   '配送部門CD
    Dim xTempTenpoTankaTekiyoFlag           '店舗単価適用ﾌﾗｸﾞ
    Dim xTempTenpoBaika                     '店舗売価
    Dim xTempHonbuBaika                     '本部売価
    Dim xTempShinFurikaeTankaKaishibi       '新振替単価開始日
    Dim xTempFurikaeTankaTekiyoKubun        '振替単価適用区分
    Dim xTempFurikaeTanka                   '振替単価
    Dim xTempShinFurikaeTankaTekiyoKubun    '新振替単価適用区分
    Dim xTempShinFurikaeTanka               '新振替単価
    Dim xTempShinHanseihinKaishibi          '新半製品開始日
    Dim xTempHanseihinGenka                 '半製品原価
    Dim xTempShinHanseihinGenka             '新半製品原価
    Dim xTempTanka                          '単価
    Dim xTempHatyuTanka                     '発注単価
    
    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWH_HatchuNyuryokuKoshin2014-1")
    Set xParameterList = New ParameterList
    
    '配送OKの配送パターン単位でループ
    For xIdx_HaisoPattern = 0 To Ubound(vHaisoPatternList_HaisoOK,2)
        For xIdx_Shokuzai = 0 To Ubound(vArrShokuzaiData,2)
            '配送情報が一致するかチェック
            '仕入先  (配送パターン配列.配送区分 = 0)の場合、仕入先CD、  配送パターンCD    が一致すること、食材データに配送部門が指定されていないこと
            '配送部門(配送パターン配列.配送区分 = 1)の場合、配送部門CD、本部配送パターンCDが一致すること
            If    (vHaisoPatternList_HaisoOK(9,xIdx_HaisoPattern) = 0 _
                   And CLng(vHaisoPatternList_HaisoOK(0,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(11,xIdx_Shokuzai)) _
                   And CLng(vHaisoPatternList_HaisoOK(3,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(22,xIdx_Shokuzai))) _
                   And CLng(vArrShokuzaiData(12,xIdx_Shokuzai)) = 0 _
               Or (vHaisoPatternList_HaisoOK(9,xIdx_HaisoPattern) = 1 _
                   And CLng(vHaisoPatternList_HaisoOK(8,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(12,xIdx_Shokuzai)) _
                   And CLng(vHaisoPatternList_HaisoOK(3,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(22,xIdx_Shokuzai))) Then

                   xTempNohinbi = vHaisoPatternList_HaisoOK(6,xIdx_HaisoPattern)    '納品日

                '＠配送パターン配列．納品日 が ＠食材データ配列の開始日、終了日内であるかチェック
                '開始日 <= 納品日 < 終了日
                If vArrShokuzaiData(24,xIdx_Shokuzai) <= xTempNohinbi _
                   And xTempNohinbi < vArrShokuzaiData(25,xIdx_Shokuzai) Then

                   '単価を計算
                    xTempHanseihinKubun              = CInt(vArrShokuzaiData(26,xIdx_Shokuzai)) '半製品区分
                    xTempHaisoBumonCD                = CInt(vArrShokuzaiData(12,xIdx_Shokuzai)) '配送部門CD
                    xTempTenpoTankaTekiyoFlag        = CInt(vArrShokuzaiData(27,xIdx_Shokuzai)) '店舗単価適用ﾌﾗｸﾞ
                    xTempTenpoBaika                  = CCur(vArrShokuzaiData(28,xIdx_Shokuzai)) '店舗売価
                    xTempHonbuBaika                  = CCur(vArrShokuzaiData(29,xIdx_Shokuzai)) '本部売価
                    xTempShinFurikaeTankaKaishibi    = vArrShokuzaiData(30,xIdx_Shokuzai)       '新振替単価開始日
                    xTempFurikaeTankaTekiyoKubun     = CInt(vArrShokuzaiData(31,xIdx_Shokuzai)) '振替単価適用区分
                    xTempFurikaeTanka                = CCur(vArrShokuzaiData(32,xIdx_Shokuzai)) '振替単価
                    xTempShinFurikaeTankaTekiyoKubun = CInt(vArrShokuzaiData(33,xIdx_Shokuzai)) '新振替単価適用区分
                    xTempShinFurikaeTanka            = CCur(vArrShokuzaiData(34,xIdx_Shokuzai)) '新振替単価
                    xTempShinHanseihinKaishibi       = vArrShokuzaiData(35,xIdx_Shokuzai)       '新半製品開始日
                    xTempHanseihinGenka              = CCur(vArrShokuzaiData(36,xIdx_Shokuzai)) '半製品原価
                    xTempShinHanseihinGenka          = CCur(vArrShokuzaiData(37,xIdx_Shokuzai)) '新半製品原価

                    Select Case xTempHanseihinKubun '半製品区分
                    Case 0  '食材の場合
                        Select Case xTempHaisoBumonCD '配送部門CD
                        Case 0      '仕入先の場合
                            Select Case xTempTenpoTankaTekiyoFlag '店舗単価適用ﾌﾗｸﾞ
                            Case 1      '店舗単価適用する
                                xTempTanka = xTempTenpoBaika
                            Case Else   '店舗単価適用しない
                                xTempTanka = xTempHonbuBaika
                            End Select
                        Case Else   '配送部門の場合
                            If xTempNohinbi < xTempShinFurikaeTankaKaishibi Then
                                '納品日 < 新振替単価開始日
                                Select Case xTempFurikaeTankaTekiyoKubun '振替単価適用区分
                                Case 0  'UP率
                                    Select Case xTempTenpoTankaTekiyoFlag '店舗単価適用ﾌﾗｸﾞ
                                    Case 1      '店舗単価適用する
                                        xTempTanka = xTempTenpoBaika
                                    Case Else   '店舗単価適用しない
                                        xTempTanka = xTempHonbuBaika
                                    End Select
                                    xTempTanka = xTempTanka * (1 + xTempFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    Select Case xTempTenpoTankaTekiyoFlag '店舗単価適用ﾌﾗｸﾞ
                                    Case 1      '店舗単価適用する
                                        xTempTanka = xTempTenpoBaika
                                    Case Else   '店舗単価適用しない
                                        xTempTanka = xTempHonbuBaika
                                    End Select
                                    xTempTanka = xTempTanka + xTempFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempFurikaeTanka
                                End Select
                            Else
                                '新振替単価開始日 <= 納品日
                                Select Case xTempShinFurikaeTankaTekiyoKubun '新振替単価適用区分
                                Case 0  'UP率
                                    Select Case xTempTenpoTankaTekiyoFlag '店舗単価適用ﾌﾗｸﾞ
                                    Case 1      '店舗単価適用する
                                        xTempTanka = xTempTenpoBaika
                                    Case Else   '店舗単価適用しない
                                        xTempTanka = xTempHonbuBaika
                                    End Select
                                    xTempTanka = xTempTanka * (1 + xTempShinFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    Select Case xTempTenpoTankaTekiyoFlag '店舗単価適用ﾌﾗｸﾞ
                                    Case 1      '店舗単価適用する
                                        xTempTanka = xTempTenpoBaika
                                    Case Else   '店舗単価適用しない
                                        xTempTanka = xTempHonbuBaika
                                    End Select
                                    xTempTanka = xTempTanka + xTempShinFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempShinFurikaeTanka
                                End Select
                            End If
                        End Select
                    Case 1  '半製品の場合
                        If xTempNohinbi < xTempShinHanseihinKaishibi Then
                            '納品日 < 新半製品開始日
                            If xTempNohinbi < xTempShinFurikaeTankaKaishibi Then
                                '納品日 < 新振替単価開始日
                                Select Case xTempFurikaeTankaTekiyoKubun '振替単価適用区分
                                Case 0  'UP率
                                    xTempTanka = xTempHanseihinGenka * (1 + xTempFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    xTempTanka = xTempHanseihinGenka + xTempFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempFurikaeTanka
                                End Select
                            Else
                                '新振替単価開始日 <= 納品日
                                Select Case xTempShinFurikaeTankaTekiyoKubun '新振替単価適用区分
                                Case 0  'UP率
                                    xTempTanka = xTempHanseihinGenka * (1 + xTempShinFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    xTempTanka = xTempHanseihinGenka + xTempShinFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempShinFurikaeTanka
                                End Select
                            End If
                        Else
                            '新半製品開始日 <= 納品日
                            If xTempNohinbi < xTempShinFurikaeTankaKaishibi Then
                                '納品日 < 新振替単価開始日
                                Select Case xTempFurikaeTankaTekiyoKubun '振替単価適用区分
                                Case 0  'UP率
                                    xTempTanka = xTempShinHanseihinGenka * (1 + xTempFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    xTempTanka = xTempShinHanseihinGenka + xTempFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempFurikaeTanka
                                End Select
                            Else
                                '新振替単価開始日 <= 納品日
                                Select Case xTempShinFurikaeTankaTekiyoKubun '新振替単価適用区分
                                Case 0  'UP率
                                    xTempTanka = xTempShinHanseihinGenka * (1 + xTempShinFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    xTempTanka = xTempShinHanseihinGenka + xTempShinFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempShinFurikaeTanka
                                End Select
                            End If
                        End If
                    End Select

                    '単価を小数点第3位で四捨五入(小数点第2位まで表示)
                    xTempTanka = Fix((xTempTanka+0.005)*100)/100

                    '発注単価 = 単価 * 入数
                    xTempHatyuTanka = xTempTanka * vArrShokuzaiData(5,xIdx_Shokuzai)

                        'ワークテーブルに登録
                        xParameterList.Clear
                        xSql = ""
                        xSql = xSql & "INSERT INTO WH_発注入力更新2014 (  "
                        xSql = xSql & "    WH_発注入力更新2014.作成日時 "
                        xSql = xSql & "    , WH_発注入力更新2014.AspitID "
                        xSql = xSql & "    , WH_発注入力更新2014.企業CD "
                        xSql = xSql & "    , WH_発注入力更新2014.店舗CD "
                        xSql = xSql & "    , WH_発注入力更新2014.部門CD "
                        xSql = xSql & "    , WH_発注入力更新2014.納品日 "
                        xSql = xSql & "    , WH_発注入力更新2014.指定科目CD "
                        xSql = xSql & "    , WH_発注入力更新2014.食材CD "
                        xSql = xSql & "    , WH_発注入力更新2014.業者食材CD "
                        xSql = xSql & "    , WH_発注入力更新2014.食材名 "
                        xSql = xSql & "    , WH_発注入力更新2014.食材ｶﾅ名 "
                        xSql = xSql & "    , WH_発注入力更新2014.規格 "
                        xSql = xSql & "    , WH_発注入力更新2014.入数 "
    '                   xSql = xSql & "    , WH_発注入力更新2014.発注締済量 "
    '                   xSql = xSql & "    , WH_発注入力更新2014.ID "
    '                   xSql = xSql & "    , WH_発注入力更新2014.検索時発注量 "
    '                   xSql = xSql & "    , WH_発注入力更新2014.発注量 "
                        xSql = xSql & "    , WH_発注入力更新2014.発注量制限数 "
                        xSql = xSql & "    , WH_発注入力更新2014.小数発注 "
                        xSql = xSql & "    , WH_発注入力更新2014.発注単位 "
                        xSql = xSql & "    , WH_発注入力更新2014.単価単位 "
                        xSql = xSql & "    , WH_発注入力更新2014.発注単価 "
                        xSql = xSql & "    , WH_発注入力更新2014.単価 "
    '                   xSql = xSql & "    , WH_発注入力更新2014.金額 "
    '                   xSql = xSql & "    , WH_発注入力更新2014.締済金額 "
    '                   xSql = xSql & "    , WH_発注入力更新2014.前週実績 "
    '                   xSql = xSql & "    , WH_発注入力更新2014.前回発注日 "
    '                   xSql = xSql & "    , WH_発注入力更新2014.前回実績 "
                        xSql = xSql & "    , WH_発注入力更新2014.仕入先CD "
                        xSql = xSql & "    , WH_発注入力更新2014.配送部門CD "
                        xSql = xSql & "    , WH_発注入力更新2014.仕入先名 "
                        xSql = xSql & "    , WH_発注入力更新2014.営業所CD "
                        xSql = xSql & "    , WH_発注入力更新2014.大分類CD "
                        xSql = xSql & "    , WH_発注入力更新2014.大分類名 "
                        xSql = xSql & "    , WH_発注入力更新2014.科目CD "
                        xSql = xSql & "    , WH_発注入力更新2014.中分類CD "
                        xSql = xSql & "    , WH_発注入力更新2014.中分類名 "
                        xSql = xSql & "    , WH_発注入力更新2014.発注分類CD "
                        xSql = xSql & "    , WH_発注入力更新2014.優先順位 "
                        xSql = xSql & "    , WH_発注入力更新2014.食材表示指定色 "
                        xSql = xSql & "    , WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD "
                        xSql = xSql & "    , WH_発注入力更新2014.配送ﾊﾟﾀｰﾝ名称 "
                        xSql = xSql & "    , WH_発注入力更新2014.発注日 "
     '                  xSql = xSql & "    , WH_発注入力更新2014.摘要区分 "
     '                  xSql = xSql & "    , WH_発注入力更新2014.摘要CD "
     '                  xSql = xSql & "    , WH_発注入力更新2014.摘要名称 "
     '                  xSql = xSql & "    , WH_発注入力更新2014.摘要文言 "
                        xSql = xSql & "    , WH_発注入力更新2014.更新ﾌﾗｸﾞ "
                        xSql = xSql & "    , WH_発注入力更新2014.ﾕｰｻﾞID "
                        xSql = xSql & ")  "
                        xSql = xSql & "VALUES (  "
                        xSql = xSql & "    ?"   '作成日時
                        xSql = xSql & "    , ?" 'AspitID
                        xSql = xSql & "    , ?" '企業CD
                        xSql = xSql & "    , ?" '店舗CD
                        xSql = xSql & "    , ?" '部門CD
                        xSql = xSql & "    , ?" '納品日
                        xSql = xSql & "    , ?" '指定科目CD
                        xSql = xSql & "    , ?" '食材CD
                        xSql = xSql & "    , ?" '業者食材CD
                        xSql = xSql & "    , ?" '食材名
                        xSql = xSql & "    , ?" '食材ｶﾅ名
                        xSql = xSql & "    , ?" '規格
                        xSql = xSql & "    , ?" '入数
    '                   xSql = xSql & "    , ?" '発注締済量
    '                   xSql = xSql & "    , ?" 'ID
    '                   xSql = xSql & "    , ?" '検索時発注量
    '                   xSql = xSql & "    , ?" '発注量
                        xSql = xSql & "    , ?" '発注量制限数
                        xSql = xSql & "    , ?" '小数発注
                        xSql = xSql & "    , ?" '発注単位
                        xSql = xSql & "    , ?" '単価単位
                        xSql = xSql & "    , ?" '発注単価
                        xSql = xSql & "    , ?" '単価
    '                   xSql = xSql & "    , ?" '金額
    '                   xSql = xSql & "    , ?" '締済金額
    '                   xSql = xSql & "    , ?" '前週実績
    '                   xSql = xSql & "    , ?" '前回発注日
    '                   xSql = xSql & "    , ?" '前回実績
                        xSql = xSql & "    , ?" '仕入先CD
                        xSql = xSql & "    , ?" '配送部門CD
                        xSql = xSql & "    , ?" '仕入先名
                        xSql = xSql & "    , ?" '営業所CD
                        xSql = xSql & "    , ?" '大分類CD
                        xSql = xSql & "    , ?" '大分類名
                        xSql = xSql & "    , ?" '科目CD
                        xSql = xSql & "    , ?" '中分類CD
                        xSql = xSql & "    , ?" '中分類名
                        xSql = xSql & "    , ?" '発注分類CD
                        xSql = xSql & "    , ?" '優先順位
                        xSql = xSql & "    , ?" '食材表示指定色
                        xSql = xSql & "    , ?" '配送ﾊﾟﾀｰﾝCD
                        xSql = xSql & "    , ?" '配送ﾊﾟﾀｰﾝ名称
                        xSql = xSql & "    , ?" '発注日
    '                   xSql = xSql & "    , ?" '摘要区分
    '                   xSql = xSql & "    , ?" '摘要CD
    '                   xSql = xSql & "    , ?" '摘要名称
    '                   xSql = xSql & "    , ?" '摘要文言
                        xSql = xSql & "    , ?" '更新ﾌﾗｸﾞ
                        xSql = xSql & "    , ?" 'ﾕｰｻﾞID
                        xSql = xSql & ")  "

                        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)                             '作成日時
                        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                              'AspitID
                        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                           '企業CD
                        Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)                         '店舗CD
                        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)                 '部門CD
                        Call xParameterList.AddVarchar(vHaisoPatternList_HaisoOK(6,xIdx_HaisoPattern), 10)  '納品日       【配送可能な配送パターン配列】
                        Call xParameterList.AddNumeric(Request("intShiteiKamokuCD"), 4, 0)                  '指定科目CD
                        Call xParameterList.AddVarchar(vArrShokuzaiData(0,xIdx_Shokuzai), 13)               '食材CD
                        Call xParameterList.AddVarchar(vArrShokuzaiData(1,xIdx_Shokuzai), 13)               '業者食材CD
                        Call xParameterList.AddVarchar(vArrShokuzaiData(2,xIdx_Shokuzai), 50)               '食材名
                        Call xParameterList.AddVarchar(vArrShokuzaiData(3,xIdx_Shokuzai), 50)               '食材ｶﾅ名
                        Call xParameterList.AddVarchar(vArrShokuzaiData(4,xIdx_Shokuzai), 20)               '規格
                        Call xParameterList.AddMoney(vArrShokuzaiData(5,xIdx_Shokuzai))                     '入数
    '                   Call xParameterList.AddMoney(0)                                                     '発注締済量   【発注実績更新項目】
    '                   Call xParameterList.AddVarchar("NEW", 32)                                           'ID           【発注実績更新項目】
    '                   Call xParameterList.AddMoney(0)                                                     '検索時発注量 【発注実績更新項目】
    '                   Call xParameterList.AddMoney(0)                                                     '発注量       【発注実績更新項目】
                        Call xParameterList.AddMoney(vArrShokuzaiData(38,xIdx_Shokuzai))                    '発注量制限数
                        Call xParameterList.AddNumeric(vArrShokuzaiData(6,xIdx_Shokuzai), 1, 0)             '小数発注
                        Call xParameterList.AddVarchar(vArrShokuzaiData(7,xIdx_Shokuzai), 8)                '発注単位
                        Call xParameterList.AddVarchar(vArrShokuzaiData(8,xIdx_Shokuzai), 8)                '単価単位
                        Call xParameterList.AddMoney(xTempHatyuTanka)                                       '発注単価
                        Call xParameterList.AddMoney(xTempTanka)                                            '単価
    '                   Call xParameterList.AddMoney(0)                                                     '金額         【発注実績更新項目】
    '                   Call xParameterList.AddMoney(0)                                                     '締済金額     【発注実績更新項目】
    '                   Call xParameterList.AddMoney(0)                                                     '前週実績     【発注実績更新項目】
    '                   Call xParameterList.AddVarchar('', 10)                                              '前回発注日   【発注実績更新項目】
    '                   Call xParameterList.AddMoney(0)                                                     '前回実績     【発注実績更新項目】
                        If CInt(vArrShokuzaiData(12,xIdx_Shokuzai)) = 0 Then
                            Call xParameterList.AddNumeric(vArrShokuzaiData(11,xIdx_Shokuzai), 8, 0)        '仕入先CD
                            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWH_HatchuNyuryokuKoshin2014-2")
                        Else
                            '配送部門の食材は0固定
                            Call xParameterList.AddNumeric(0, 8, 0)                                         '仕入先CD
                            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWH_HatchuNyuryokuKoshin2014-3")
                        End If
                        Call xParameterList.AddNumeric(vArrShokuzaiData(12,xIdx_Shokuzai), 8, 0)            '配送部門CD
                        Call xParameterList.AddVarchar(vArrShokuzaiData(13,xIdx_Shokuzai), 50)              '仕入先名
                        Call xParameterList.AddNumeric(vHaisoPatternList_HaisoOK(2,xIdx_HaisoPattern), 3, 0)'営業所CD     【配送可能な配送パターン配列】
                        Call xParameterList.AddNumeric(vArrShokuzaiData(14,xIdx_Shokuzai), 4, 0)            '大分類CD
                        Call xParameterList.AddVarchar(vArrShokuzaiData(15,xIdx_Shokuzai), 50)              '大分類名
                        Call xParameterList.AddNumeric(vArrShokuzaiData(16,xIdx_Shokuzai), 4, 0)            '科目CD
                        Call xParameterList.AddNumeric(vArrShokuzaiData(17,xIdx_Shokuzai), 4, 0)            '中分類CD
                        Call xParameterList.AddVarchar(vArrShokuzaiData(18,xIdx_Shokuzai), 50)              '中分類名
                        Call xParameterList.AddNumeric(vArrShokuzaiData(19,xIdx_Shokuzai), 4, 0)            '発注分類CD
                        Call xParameterList.AddNumeric(vArrShokuzaiData(20,xIdx_Shokuzai), 4, 0)            '優先順位
                        Call xParameterList.AddVarchar(vArrShokuzaiData(21,xIdx_Shokuzai), 30)              '食材表示指定色
                        Call xParameterList.AddNumeric(vArrShokuzaiData(22,xIdx_Shokuzai), 4, 0)            '配送ﾊﾟﾀｰﾝCD
                        Call xParameterList.AddVarchar(vArrShokuzaiData(23,xIdx_Shokuzai), 50)              '配送ﾊﾟﾀｰﾝ名称
                        Call xParameterList.AddVarchar(vHaisoPatternList_HaisoOK(7,xIdx_HaisoPattern), 10)  '発注日       【配送可能な配送パターン配列】
    '                   Call xParameterList.AddNumeric(0, 1, 0)                                             '摘要区分     【発注実績更新項目】
    '                   Call xParameterList.AddNumeric(0, 4, 0)                                             '摘要CD       【発注実績更新項目】
    '                   Call xParameterList.AddVarchar("", 30)                                              '摘要名称     【発注実績更新項目】
    '                   Call xParameterList.AddVarchar("", 60)                                              '摘要文言     【発注実績更新項目】
                        Call xParameterList.AddNumeric(0, 1, 0)                                             '更新ﾌﾗｸﾞ
                        Call xParameterList.AddVarchar(Session("LogonID"), 8)                               'ﾕｰｻﾞID

                        Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWH_HatchuNyuryokuKoshin2014", xSql, xParameterList)
                        If Not(cfExecSql_Param(xSql, xParameterList, xTempCnt, "afInsertWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", Request("strLogName"),apblnConst_DebugMode)) Then
                            'DBアクセスエラー
                            Set xParameterList = Nothing
                            Exit Function
                        End If
                End If
            End If
        Next 'xIdx_Shokuzai
    Next 'xIdx_HaisoPattern

    afInsertWH_HatchuNyuryokuKoshin2014 = True
End Function


Function afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork()
'************************************************************************
'*  関数名      : afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork
'*  機能概要    : WH_発注入力更新2014内の発注実績項目を更新する
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
    Dim xSql
    Dim xTempCnt
    Dim xIdx

    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList

    On Error Resume Next
    
    Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork")
    xSql = ""
    xSql = xSql & "UPDATE WH_発注入力更新2014  "
    xSql = xSql & "SET "
    xSql = xSql & "    WH_発注入力更新2014.発注締済量     = ISNULL(WK_発注締済.発注数量, 0) "
    xSql = xSql & "    , WH_発注入力更新2014.ID           = ISNULL(CONVERT(VARCHAR, WK_発注入力.ID), 'NEW') "
    xSql = xSql & "    , WH_発注入力更新2014.検索時発注量 = ISNULL(WK_発注入力.発注数量, 0) "
    xSql = xSql & "    , WH_発注入力更新2014.発注量       = ISNULL(WK_発注入力.発注数量, 0) "
    xSql = xSql & "    , WH_発注入力更新2014.金額         = ROUND(ISNULL(WK_発注入力.発注数量, 0) * 入数 * 単価 + 0.49, 0)  "
    xSql = xSql & "    , WH_発注入力更新2014.締済金額     = ROUND(ISNULL(WK_発注締済.発注数量, 0) * 入数 * 単価 + 0.49, 0)  "
    xSql = xSql & "    , WH_発注入力更新2014.摘要区分     = ISNULL(WK_摘要管理.摘要区分, 0) "
    xSql = xSql & "    , WH_発注入力更新2014.摘要CD       = ISNULL(WK_摘要.摘要CD, 0)  "
    xSql = xSql & "    , WH_発注入力更新2014.摘要文言     = ISNULL(WK_摘要.摘要文言, '')  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_発注入力更新2014  "

    '【検索時発注量】
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              企業CD "
    xSql = xSql & "            , 店舗CD "
    xSql = xSql & "            , 部門CD "
    xSql = xSql & "            , 納品日 "
    xSql = xSql & "            , 科目CD "
    xSql = xSql & "            , 企業食材CD "
    xSql = xSql & "            , 仕入先CD  "
    xSql = xSql & "            , 本部配送部門CD "
    xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "            , 発注締ﾌﾗｸﾞ "
    xSql = xSql & "            , ID "
    xSql = xSql & "            , 発注数量  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            H_発注F "
    xSql = xSql & "    ) AS WK_発注入力  "
    xSql = xSql & "        ON WK_発注入力.企業CD = WH_発注入力更新2014.企業CD  "
    xSql = xSql & "        AND WK_発注入力.店舗CD = WH_発注入力更新2014.店舗CD  "
    xSql = xSql & "        AND WK_発注入力.部門CD = WH_発注入力更新2014.部門CD  "
    xSql = xSql & "        AND WK_発注入力.納品日 = WH_発注入力更新2014.納品日  "
    xSql = xSql & "        AND WK_発注入力.科目CD = CASE "
    xSql = xSql & "                                    WHEN WH_発注入力更新2014.指定科目CD = WH_発注入力更新2014.科目CD  "
    xSql = xSql & "                                    THEN 0  "
    xSql = xSql & "                                    ELSE WH_発注入力更新2014.指定科目CD  "
    xSql = xSql & "                                 END "
    xSql = xSql & "        AND WK_発注入力.企業食材CD = WH_発注入力更新2014.食材CD  "
    xSql = xSql & "        AND WK_発注入力.仕入先CD = WH_発注入力更新2014.仕入先CD  "
    xSql = xSql & "        AND WK_発注入力.本部配送部門CD = WH_発注入力更新2014.配送部門CD "
    xSql = xSql & "        AND WK_発注入力.配送ﾊﾟﾀｰﾝCD = WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "        AND WK_発注入力.発注締ﾌﾗｸﾞ = 0  "

    '【発注締済】
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              企業CD "
    xSql = xSql & "            , 店舗CD "
    xSql = xSql & "            , 部門CD "
    xSql = xSql & "            , 納品日 "
    xSql = xSql & "            , 科目CD "
    xSql = xSql & "            , 企業食材CD "
    xSql = xSql & "            , 仕入先CD  "
    xSql = xSql & "            , 本部配送部門CD "
    xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "            , 発注締ﾌﾗｸﾞ "
    xSql = xSql & "            , SUM(発注数量) AS 発注数量  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            H_発注F  "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            企業CD "
    xSql = xSql & "            , 店舗CD "
    xSql = xSql & "            , 部門CD "
    xSql = xSql & "            , 納品日 "
    xSql = xSql & "            , 科目CD "
    xSql = xSql & "            , 企業食材CD "
    xSql = xSql & "            , 仕入先CD  "
    xSql = xSql & "            , 本部配送部門CD "
    xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "            , 発注締ﾌﾗｸﾞ "
    xSql = xSql & "    ) AS WK_発注締済  "
    xSql = xSql & "        ON WK_発注締済.企業CD = WH_発注入力更新2014.企業CD  "
    xSql = xSql & "        AND WK_発注締済.店舗CD = WH_発注入力更新2014.店舗CD  "
    xSql = xSql & "        AND WK_発注締済.部門CD = WH_発注入力更新2014.部門CD  "
    xSql = xSql & "        AND WK_発注締済.納品日 = WH_発注入力更新2014.納品日  "
    xSql = xSql & "        AND WK_発注締済.科目CD = CASE "
    xSql = xSql & "                                    WHEN WH_発注入力更新2014.指定科目CD = WH_発注入力更新2014.科目CD  "
    xSql = xSql & "                                    THEN 0  "
    xSql = xSql & "                                    ELSE WH_発注入力更新2014.指定科目CD  "
    xSql = xSql & "                                 END "
    xSql = xSql & "        AND WK_発注締済.企業食材CD = WH_発注入力更新2014.食材CD  "
    xSql = xSql & "        AND WK_発注締済.仕入先CD = WH_発注入力更新2014.仕入先CD  "
    xSql = xSql & "        AND WK_発注締済.本部配送部門CD = WH_発注入力更新2014.配送部門CD "
    xSql = xSql & "        AND WK_発注締済.配送ﾊﾟﾀｰﾝCD = WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "        AND WK_発注締済.発注締ﾌﾗｸﾞ = 1  "


    '【適用区分】
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              企業CD "
    xSql = xSql & "            , 仕入先CD "
    xSql = xSql & "            , 摘要区分 "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_摘要管理 "
    xSql = xSql & "    ) AS WK_摘要管理  "
    xSql = xSql & "        ON WK_摘要管理.企業CD = WH_発注入力更新2014.企業CD  "
    xSql = xSql & "        AND WK_摘要管理.仕入先CD = WH_発注入力更新2014.仕入先CD  "

    '【適用】
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              H_発注F.企業CD "
    xSql = xSql & "            , H_発注F.店舗CD "
    xSql = xSql & "            , H_発注F.部門CD "
    xSql = xSql & "            , H_発注F.納品日 "
    xSql = xSql & "            , H_発注F.科目CD "
    xSql = xSql & "            , H_発注F.企業食材CD "
    xSql = xSql & "            , H_発注F.仕入先CD "
    xSql = xSql & "            , H_発注F.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "            , H_発注F.発注締ﾌﾗｸﾞ "
    xSql = xSql & "            , H_発注F.摘要CD "
    xSql = xSql & "            , H_発注F.摘要文言 "
    xSql = xSql & "        FROM "
    xSql = xSql & "            H_発注F  "
    xSql = xSql & "            LEFT JOIN M_摘要名称  "
    xSql = xSql & "                ON M_摘要名称.企業CD = H_発注F.企業CD  "
    xSql = xSql & "                AND M_摘要名称.仕入先CD = H_発注F.仕入先CD  "
    xSql = xSql & "                AND M_摘要名称.摘要CD = H_発注F.摘要CD "
    xSql = xSql & "    ) AS WK_摘要  "
    xSql = xSql & "        ON WK_摘要.企業CD = WH_発注入力更新2014.企業CD  "
    xSql = xSql & "        AND WK_摘要.店舗CD = WH_発注入力更新2014.店舗CD  "
    xSql = xSql & "        AND WK_摘要.部門CD = WH_発注入力更新2014.部門CD  "
    xSql = xSql & "        AND WK_摘要.納品日 = WH_発注入力更新2014.納品日  "
    xSql = xSql & "        AND WK_摘要.科目CD = WH_発注入力更新2014.指定科目CD  "
    xSql = xSql & "        AND WK_摘要.科目CD = CASE "
    xSql = xSql & "                                WHEN WH_発注入力更新2014.指定科目CD = WH_発注入力更新2014.科目CD  "
    xSql = xSql & "                                THEN 0  "
    xSql = xSql & "                                ELSE WH_発注入力更新2014.指定科目CD  "
    xSql = xSql & "                             END "
    xSql = xSql & "        AND WK_摘要.企業食材CD = WH_発注入力更新2014.食材CD  "
    xSql = xSql & "        AND WK_摘要.仕入先CD = WH_発注入力更新2014.仕入先CD  "
    xSql = xSql & "        AND WK_摘要.配送ﾊﾟﾀｰﾝCD = WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "        AND WK_摘要.発注締ﾌﾗｸﾞ = 0 "

    xSql = xSql & "WHERE "
    xSql = xSql & "    WH_発注入力更新2014.作成日時 = ? "
    xSql = xSql & "    AND WH_発注入力更新2014.AspitID = ? "
    xSql = xSql & "    AND WH_発注入力更新2014.企業CD = ? "
    xSql = xSql & "    AND WH_発注入力更新2014.店舗CD = ? "
    xSql = xSql & "    AND WH_発注入力更新2014.部門CD = ? "

    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork", xSql, xParameterList)
    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode) Then
        'DBアクセスエラー
		apProcessingResult = P_CON_AJAX_RESULT_ERROR
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing
    afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork = True

End Function


Function afGetWorkData()
'************************************************************************
'*  関数名      : afGetWorkData
'*  機能概要    : ワークデータ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xSql_From
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
	
	afGetWorkData = False
    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkData1")
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      CASE  "
    xSql = xSql & "        WHEN W.摘要CD <> 0 OR W.摘要文言 <> '' "
    xSql = xSql & "            THEN '有'  "
    xSql = xSql & "            ELSE ''  "
    xSql = xSql & "        END  AS 摘要 "
    xSql = xSql & "    , W.食材名 + CASE ISNULL(W.規格, '')  "
    xSql = xSql & "                    WHEN '' THEN ''  "
    xSql = xSql & "                    ELSE '【' + W.規格 + '】'  "
    xSql = xSql & "                    END AS '食材名【規格】' "
    xSql = xSql & "    , W.納品日 "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "    , CASE W.更新ﾌﾗｸﾞ  "
    xSql = xSql & "        WHEN 1 THEN '＊'  "
    xSql = xSql & "        ELSE ''  "
    xSql = xSql & "        END AS '＊マーク' "
    xSql = xSql & "    , W.発注量 " ' 5
    xSql = xSql & "    , W.発注締済量 "
    xSql = xSql & "    , W.発注量 + W.発注締済量 AS 合計発注量 "
    xSql = xSql & "    , W.発注単位 "
    xSql = xSql & "    , W.入数 "
    xSql = xSql & "    , W.単価 "               '10
    xSql = xSql & "    , W.発注単価 "
    xSql = xSql & "    , W.金額 "
    xSql = xSql & "    , W.前週実績 "
    xSql = xSql & "    , W.前回発注日 "
    xSql = xSql & "    , W.前回実績 "           '15
    xSql = xSql & "    , W.仕入先名 "
    xSql = xSql & "    , W.大分類名 "
    xSql = xSql & "    , W.中分類名 "
    xSql = xSql & "    , W.単価単位 "
    xSql = xSql & "    , W.食材CD "             '20
    xSql = xSql & "    , W.業者食材CD "
    xSql = xSql & "    , W.食材ｶﾅ名 "
    xSql = xSql & "    , W.ID "
    xSql = xSql & "    , W.検索時発注量 "
    xSql = xSql & "    , W.発注量制限数 "       '25
    xSql = xSql & "    , W.小数発注 "
    xSql = xSql & "    , W.締済金額 "
    xSql = xSql & "    , W.仕入先CD "
    xSql = xSql & "    , W.配送部門CD "
    xSql = xSql & "    , W.営業所CD "           '30
    xSql = xSql & "    , W.大分類CD "
    xSql = xSql & "    , W.科目CD "
    xSql = xSql & "    , W.中分類CD "
    xSql = xSql & "    , W.発注分類CD "
    xSql = xSql & "    , W.優先順位 "           '35
    xSql = xSql & "    , W.食材表示指定色 "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , W.発注日 "
    xSql = xSql & "    , W.摘要区分 "

    xSql_From = ""
    xSql_From = xSql_From & "FROM "
    xSql_From = xSql_From & "    WH_発注入力更新2014 AS W  "
    xSql_From = xSql_From & "WHERE "
    xSql_From = xSql_From & "    W.作成日時 = ? "
    xSql_From = xSql_From & "    AND W.AspitID = ? "
    xSql_From = xSql_From & "    AND W.企業CD = ? "
    xSql_From = xSql_From & "    AND W.店舗CD = ? "
    xSql_From = xSql_From & "    AND W.部門CD = ? "

    Select Case CInt(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SEARCH_ENTERD,P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD
         xSql_From = xSql_From & "    AND W.検索時発注量 > 0 "
         Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkData2")
    End Select

    xSql = xSql & xSql_From
    xSql = xSql & "ORDER BY "
    xSql = xSql & "      "  & apstrHyojijunSql
    'If  Cint(Request("intHidukeShitei")) = P_CON_HACCHUBI_SHITEI Then
    '	xSql = xSql & "    , W.納品日, W.納品日"
    '	'xSql = xSql & "   ,   "
    'End If


    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)     '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)          '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0) '部門CD

    Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetWorkData1", xSql, xParameterList)
    'apintMeisai_SqlResult = cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrMeisaiData, "afGetWorkData(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
	apintMeisai_SqlResult = cfMkSearchTbl_Param(xSql, xParameterList, apintPageHoukou, apintDisplayCount, aplngRcdNumber, aplngRecordCnt, aparrMeisaiData, "afGetWorkData(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
	Select Case apintMeisai_SqlResult
	Case SQL_NG
        apProcessingResult = P_CON_AJAX_RESULT_ERROR
    	Set xParameterList = Nothing
        Exit Function
	Case SQL_DATA_NONE
        apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
    	Set xParameterList = Nothing
        Exit Function
	Case Else
		'SQL_SUCCESS
	End Select


    '未更新データの存在有無を取得
    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkData3")
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & xSql_From
    xSql = xSql & "    AND W.更新ﾌﾗｸﾞ = 1 "
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetWorkData2", xSql, xParameterList)
	Select Case cfIsExistData_Param(xSql, xParameterList, "afGetWorkData(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG
        apProcessingResult = P_CON_AJAX_RESULT_ERROR
    	Set xParameterList = Nothing
        Exit Function
	Case SQL_DATA_NONE
        apIsExistInputData = False
	Case Else
		'SQL_SUCCESS
        apIsExistInputData = True
	End Select
	
	afGetWorkData = True
	Set xParameterList = Nothing
	
End Function



Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : asCreateHtml_Meisai_Search()
'*  機能概要    : 検索処理結果HTMLを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14.10.15 IE9のバグ対策 by 田坂
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No23 by 吉村
'************************************************************************
    'MNT_発注表示項目.項目IDの値
    'Const CON_OBSETTEI              = 1
    Const CON_TEKIYO                = 2
    'Const CON_SHOKUZAICD            = 3
    Const CON_SHOKUZAIMEI           = 4
    Const CON_NOHIMBI               = 5
    'Const CON_HAISOPATTERNCD        = 6
    Const CON_HAISOPATTERN          = 7
    Const CON_HATCHURYO             = 8
    Const CON_HATCHUSHIMEZUMIRYO    = 9
    'Const CON_GOKEIHATCHURYO        = 10
    'Const CON_HATCHUTANICD          = 11
    Const CON_HATCHUTANI            = 12
    Const CON_IRISU                 = 13
    'Const CON_TANKA                 = 14
    Const CON_HATCHUTANKA           = 15
    Const CON_KINGAKU               = 16
    'Const CON_ZENSHUJISSEKI         = 17
    'Const CON_ZENKAIHATCHUBI        = 18
    'Const CON_ZENKAIJISSEKI         = 19
    'Const CON_SHIIRESAKICD          = 20
    'Const CON_SHIIRESAKIMEI         = 21
    'Const CON_DAIBUNRUICD           = 22
    'Const CON_DAIBUNRUIMEI          = 23
    'Const CON_CHUBUNRUICD           = 24
    'Const CON_CHUBUNRUIMEI          = 25
    'Const CON_TANICD                = 26
    'Const CON_TANIMEI               = 27

    'インデックス
    Dim xIdx_X  '横軸
    Dim xIdx_Y  '縦軸
	Dim xIdx_X_Bumon

    '【明細用変数】
    Dim xClassMeisaiHeader          'クラス(ヘッダー)(td)
    Dim xClassMeisaiHeader_span     'クラス(ヘッダー)(span)
    Dim xIdkMeisaiHeader_span       'クラス(ヘッダー)(id)
    Dim xClassMeisai                'クラス(明細)
    Dim xControl                    'コントロール
    Dim xClassRowColor              '明細1行の色
    Dim xStyleRowColor              '明細1行の色(IE8で背景色が出ない対策)
    Dim xBeforeShokuzaiCD           '1つ前の食材CD
    Dim xShokuzaiBackColor          '食材の背景色

    '【表示＆hiddenで使う項目】
    Dim xNohimbi                    '納品日
    Dim xShokuzaiCD                 '食材CD
    Dim xShiiresakiCD               '仕入先CD
    Dim xHaisoBumonCD               '配送部門CD
    Dim xHaisoPatternCD             '配送パターンCD
    Dim xHatchuTanka                '発注単価
    Dim xKingaku                    '金額

    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div id='idFixedAreaMeisai' class="FixedAreaMeisai"><!--固定エリア開始-->
<table style="table-layout:fixed;width:100%;margin-left:-2px;">
<tr>
<td id='idtdMeisaiTop1' style='background-color:White'>
<br />
<%
'--------------------------------------------------
' ページ遷移部
'--------------------------------------------------


	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数

	Dim xIdx

	xSearchResult = apintMeisai_SqlResult
	
	' 現在ページ
	xPage = aplngRcdNumber/apintDisplayCount + 1
	' 総ページ数
	xPageMax = (aplngRecordCnt + apintDisplayCount - 1) \ apintDisplayCount
	' ボタン表示制御
	If xSearchResult = BUTTON_BACK Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xSearchResult = BUTTON_NEXT Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>

    <div id="divMeisaiPageButtons">
	    <table width="100%">
	        <tr>
		        <td width="45px">
			        <img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			         onclick="asReDisplay_MeisaiSearch(this);" />
		        </td>
		        <td width="45px">
			        <img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			         onclick="asReDisplay_MeisaiSearch(this);" />
		        </td>
		        <td width="140px" class="cell_right">
                    <select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
					<% If aplngRecordCnt > 0 Then %>
					<%	For xIdx = 1 To xPageMax %>
						<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
					<%	Next %>
					<% Else %>
						<option value="0" selected>0</option>
					<% End If %>
					</select>
			        /<% = xPageMax %>ページ
		        </td>
		        <td width="60px" class="cell_left">
			        （<%=aplngRecordCnt%>件）
		        </td>
		        <td width="45px">
                    <%If xVisibleBtnNext = "visible" Then%>
			            <a href="#" id="imgPageNext_MeisaiSearch" onclick="asReDisplay_MeisaiSearch(this);"><img id="idMeisai_PageNext" src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" /></a>
                    <%Else%>
			             <img id="imgPageNext_MeisaiSearch" src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" 
			             onclick="asReDisplay_MeisaiSearch(this);"/>
                    <%End If%>
		        </td>
		        <td width="45px">
			        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			         onclick="asReDisplay_MeisaiSearch(this);" />
		        </td>
		        <td width="200px" class="cell_right">
			        表示件数
			        <select id="intMeisaiDisplayCount" class="selNum3" onchange="asReDisplay_MeisaiSearch(this);">
			        <% For xIdx = 0 To UBound(aparrMaxCount) %>
				        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			        <% Next %>
			        </select>
			        件
		        </td>
                <td class="cell_right" width="250px">
                    <span class="BoldRed">　＊</span>マークは未更新を表しています。
                </td>
                <td style="width:*;">&nbsp; 
                </td>
	        </tr>
	    </table>
	    <input type="hidden" id="hidCurrentPage"          value="<%' = xPage %>" />
	    <input type="hidden" id="hidMaxPage"              value="<% = xPageMax %>" />
	    <input type="hidden" id="lngRecordCnt"		 	  value="<% = aplngRecordCnt %>" />
	    <input type="hidden" id="strSourceId" />
	    <input type="hidden" id="intPageHoukou"  name="intPageHoukou"     value="<%= apintPageHoukou %>" />	<%'ページ方向%>
		<input type="hidden" id="lngRcdNumber"   name="lngRcdNumber"     value="<%= aplngRcdNumber %>" />	<%'検索開始場所%>
    </div>
</td>
</tr>
</table>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
    <table id='idMeisaiHeader' class="tbl_radius tbl_shadow tbl_border" style="table-layout:fixed;">
    <!--明細ヘッダ-->
        <thead>
        <tr>
            <%For xIdx_X = 0 To Ubound(aparrHatchuHyojiKomoku,2)
                xClassMeisaiHeader       = ""    'クラス(ヘッダー)(td)
                xClassMeisaiHeader_span  = ""    'クラス(ヘッダー)(span)
                xIdkMeisaiHeader_span    = ""    'クラス(ヘッダー)(id)

                If aparrHatchuHyojiKomoku(2,xIdx_X) <> "0" Then
                    '項目説明divIDに設定が存在する場合(MNT_発注表示項目.項目説明divIDのDefault値="0")、項目説明リンクを設定する
                    xClassMeisaiHeader_span   = "spanDescriptionLink"
                    xIdkMeisaiHeader_span     = aparrHatchuHyojiKomoku(2,xIdx_X)
                End If

                Select Case CInt(aparrHatchuHyojiKomoku(0,xIdx_X))
                Case CON_TEKIYO             '摘要
                    If apTekiyo_DisplayFlag Then
                        'M_摘要管理が存在する場合のみ表示
                        xClassMeisaiHeader = "TEKIYO_Width"
                    End If
                Case CON_SHOKUZAIMEI        '食材名
                        xClassMeisaiHeader = "SHOKUZAIMEI_Width"
                Case CON_NOHIMBI            '納品日
                        xClassMeisaiHeader = "NOHIMBI_Width"
                        Dim xNohimbiForSmartPhoneHeader
                        xNohimbiForSmartPhoneHeader = aparrHatchuHyojiKomoku(1,xIdx_X)
                Case CON_HAISOPATTERN       '配送パターン名称
                        xClassMeisaiHeader = "HAISOPATTERN_Width"
                Case CON_HATCHURYO          '発注量
                        xClassMeisaiHeader = "HATCHURYO_Width"
                Case CON_HATCHUSHIMEZUMIRYO '発注締済量
                        xClassMeisaiHeader = "HATCHUSHIMEZUMIRYO_Width"
                Case CON_HATCHUTANI         '発注単位
                        xClassMeisaiHeader = "HATCHUTANI_Width"
                Case CON_IRISU              '入数
                    xClassMeisaiHeader = "IRISU_Width"
                Case CON_HATCHUTANKA        '発注単価
                    xClassMeisaiHeader = "HATCHUTANKA_Width"
                Case CON_KINGAKU            '金額
                    xClassMeisaiHeader = "KINGAKU_Width"
                End Select%>

                <%If Len(xClassMeisaiHeader) Then%>
	                        <th class="sub_cell_header cell_center <%=xClassMeisaiHeader%>">
                                <span class='<%=xClassMeisaiHeader_span%>' id='<%=xIdkMeisaiHeader_span%>'><%=aparrHatchuHyojiKomoku(1,xIdx_X) %></span>
	                        </th>
                <%End If%>
            <% Next %>
        </tr>
        </thead>
    </table>
</div><!--固定エリア終了-->

<table class="tbl_radius tbl_shadow tbl_border"  id='idMeisaiTable'>
<!--明細-->
<tbody id='idMeisaitbody'>
<%For xIdx_Y = 0 To UBound(aparrMeisaiData,2)%>
<tr>
<%For xIdx_X = 0 To Ubound(aparrHatchuHyojiKomoku,2)
                    xClassMeisai = ""
                    xControl = ""
                    xShokuzaiBackColor = ""

                    'DB登録用
                    xNohimbi        = aparrMeisaiData(2,XIdx_Y)     '納品日
                    xShokuzaiCD     = aparrMeisaiData(20,XIdx_Y)    '食材CD
                    xShiiresakiCD   = aparrMeisaiData(28,XIdx_Y)    '仕入先CD
                    xHaisoBumonCD   = aparrMeisaiData(29,XIdx_Y)    '配送部門CD
                    xHaisoPatternCD = aparrMeisaiData(37,XIdx_Y)    '配送パターンCD

                    '合計金額計算用
                    xHatchuTanka    = aparrMeisaiData(11,XIdx_Y)    '発注単価
                    xKingaku        = aparrMeisaiData(12,XIdx_Y)    '金額

                    Select Case CInt(aparrHatchuHyojiKomoku(0,XIdx_X))
                    Case CON_TEKIYO                             '摘要
                        If apTekiyo_DisplayFlag Then
                            'M_摘要管理が存在する場合のみ表示
                            xClassMeisai = "TEKIYO_Meisai TEKIYO_Width"
                            xControl = aparrMeisaiData(0,XIdx_Y)
                        End If
                    Case CON_SHOKUZAIMEI                        '食材名称
                        If ((apTekiyo_DisplayFlag And CInt(aparrMeisaiData(39,XIdx_Y)) <> 0) Or apShokuNoAnshin_DisplayFlag) Then
                            '摘要or食の安心情報を表示の場合はリンク表示
                            xClassMeisai = "SHOKUZAIMEI_Meisai_link"
                        Else
                            '摘要and食の安心情報を非表示の場合はラベル表示
                            xClassMeisai = "SHOKUZAIMEI_Meisai"
                        End If

                        xClassMeisai = xClassMeisai & " SHOKUZAIMEI_Width"
                        xClassMeisai = xClassMeisai & " clsShokuzaiMeisho clsShokuzaiLink"
                        xControl = aparrMeisaiData(1,XIdx_Y)
                            
                        'オーダーブックで色指定されている場合、背景色を設定
                        If Len(aparrMeisaiData(36,XIdx_Y)) Then
                            xShokuzaiBackColor = "style='background:linear-gradient(to bottom, " & aparrMeisaiData(36,XIdx_Y) & ", " & aparrMeisaiData(36,XIdx_Y) & ");filter:"";'bgcolor=" & aparrMeisaiData(36,XIdx_Y)
                        End If
                   Case CON_NOHIMBI                            '納品日
                        xClassMeisai = "NOHIMBI_Meisai"
                        xClassMeisai = xClassMeisai & " NOHIMBI_Width"
                        xControl = Right(xNohimbi,5)
                    Case CON_HAISOPATTERN                       '配送パターン名称
                        xClassMeisai = "HAISOPATTERN_Meisai"
                        xClassMeisai = xClassMeisai & " HAISOPATTERN_Width"
                        xControl = aparrMeisaiData(3,XIdx_Y)
                    Case CON_HATCHURYO                          '発注量
                        xClassMeisai = "HATCHURYO_Meisai HATCHURYO_Width"
                        xControl = "<span id='idUpdateMark_X0_Y" & XIdx_Y & "' class='UpdateMark_0 BoldRed'>" & aparrMeisaiData(4,XIdx_Y) & "</span>"
                        xControl = xControl & "<input type='text' id='idHatchuryo_X0_Y" & XIdx_Y & "' class='HATCHURYO_text txtNum8 clsBumonHatchuryo_0' maxlength='9' value='" & afDispHatchuryo(aparrMeisaiData(4,XIdx_Y),aparrMeisaiData(5,XIdx_Y)) & "' data-amount='" & afDispHatchuryo(aparrMeisaiData(4,XIdx_Y),aparrMeisaiData(5,XIdx_Y)) & "'/>"
                        

                    Case CON_HATCHUSHIMEZUMIRYO                 '発注締済量
                        xClassMeisai = "HATCHUSHIMEZUMIRYO_Meisai"
                        xClassMeisai = xClassMeisai & " HATCHUSHIMEZUMIRYO_Width"
                        xControl = "<span id=""idHatchuShimeZumiRyo_Y" & XIdx_Y & """>" & aparrMeisaiData(6,XIdx_Y) & "</span>"
                    Case CON_HATCHUTANI                         '発注単位名称
                        xClassMeisai = "HATCHUTANI_Meisai"
                        xClassMeisai = xClassMeisai & " HATCHUTANI_Width"
                        xControl = aparrMeisaiData(8,XIdx_Y)
                    Case CON_IRISU                              '入数
                        xClassMeisai = "IRISU_Meisai IRISU_Width"
                        xControl = aparrMeisaiData(9,XIdx_Y)
                    Case CON_HATCHUTANKA                        '発注単価
                        xClassMeisai = "HATCHUTANKA_Meisai HATCHUTANKA_Width"
                        xControl = Fix((aparrMeisaiData(11,XIdx_Y)+0.005)*100)/100
                    Case CON_KINGAKU                            '金額
                        xClassMeisai = "KINGAKU_Meisai KINGAKU_Width"
                        xControl = "<span id=""idcalcKingaku_Y" & XIdx_Y & """ class=""calcKingaku"">" & FormatNumber(aparrMeisaiData(12,XIdx_Y), 0, -1, 0, -1) & "</span>"
                    End Select

                    If Len(xClassMeisai) Then
                        If xBeforeShokuzaiCD <> aparrMeisaiData(20,XIdx_Y) Then
                            '食材CDブレイク時に色を変える
                            If xClassRowColor = "cell_field" Then
                                xClassRowColor = "cell_field_odd"
                                xStyleRowColor = ""
                            Else
                                xClassRowColor = "cell_field"
                                xStyleRowColor = " style='background-color:#E6E6FA'" '一部の環境でIE8の場合、グラデーションが効かない場合がある対策
                            End If
                            xBeforeShokuzaiCD = aparrMeisaiData(20,XIdx_Y)
                        End If
If Len(xShokuzaiBackColor) Then%>
<%'IE9のバグ対策 大量データを表示する場合、タグの間に半角スペースがあるとTableが崩れることがある%>
<!--オーダーブックで食材に色が設定されている場合-->
<td class="<%= xClassMeisai & " " & xClassRowColor%>" & <%=xShokuzaiBackColor%>>
<%=xControl%>
</td>
<%Else%>
<td class="<%= xClassRowColor & " " & xClassMeisai%>" <%=xStyleRowColor%>>
<%=xControl%>
</td>
<%End If
                    End If
                Next 'xIdx_X
%>
<!--DB登録用食材毎のhidden項目-->
<input type=hidden id='idhidNohimbi_Y<%=xIdx_Y%>'           class='clshidNohimbi'            value='<%=xNohimbi%>'                  /><!--納品日-->
<input type=hidden id='idhidShokuzaiCD_Y<%=xIdx_Y%>'        class='clshidShokuzaiCD'         value='<%=xShokuzaiCD%>'               /><!--食材CD-->
<input type=hidden id='idhidShiiresakiCD_Y<%=xIdx_Y%>'      class='clshidShiiresakiCD'       value='<%=xShiiresakiCD%>'             /><!--仕入先CD-->
<input type=hidden id='idhidHaisoBumonCD_Y<%=xIdx_Y%>'      class='clshidHaisoBumonCD'       value='<%=xHaisoBumonCD%>'             /><!--配送部門CD-->
<input type=hidden id='idhidHaisoPatternCD_Y<%=xIdx_Y%>'    class='clshidHaisoPatternCD'     value='<%=xHaisoPatternCD%>'           /><!--配送パターンCD-->

<!--DB登録用食材毎のhidden項目(csv形式)-->
<input type=hidden id='strNohimbiCsv'                           value=''          /><!--納品日-->
<input type=hidden id='strShokuzaiCDCsv'                        value=''          /><!--食材CD-->
<input type=hidden id='lngShiiresakiCDCsv'                      value=''          /><!--仕入先CD-->
<input type=hidden id='lngHaisoBumonCDCsv'                      value=''          /><!--配送部門CD-->
<input type=hidden id='intHaisoPatternCDCsv'                    value=''          /><!--配送パターンCD-->
<input type=hidden id='lngHatchuryoCsv'                         value=''          /><!--配送部門CD-->
<input type=hidden id='intBumonCDCsv'                           value=''          /><!--配送パターンCD-->

<!--DB登録用部門毎のhidden項目-->
<input type=hidden id='idBeforeHatchuryo_X0_Y<%=XIdx_Y%>'   class='clsBeforeHatchuryo_0'   value='<%=afDispHatchuryo(aparrMeisaiData(4,XIdx_Y),aparrMeisaiData(5,XIdx_Y))%>'/><!--編集前発注量-->
<input type=hidden id='idKensakujiHatchuryo_X0_Y<%=XIdx_Y%>' class='clsKensakujiHatchuryo_0' value='<%=afDispHatchuryo(aparrMeisaiData(4,XIdx_Y),aparrMeisaiData(24,XIdx_Y))%>'/>
<input type=hidden id='idWorkUpdateFlag_X0_Y<%=XIdx_Y%>'    class='clshidWorkUpdateFlag_0' value='False'                        /><!--ワーク更新対象フラグ-->
<input type=hidden id='idhidBumonCD_X0_Y<%=XIdx_Y%>'        class='clshidBumonCD_0'        value='<%=Request("intBumonCD")%>'   /><!--部門CD-->

<!--合計金額計算用のhidden項目-->
<input type=hidden id='idhidHatchuTanka_Y<%=xIdx_Y%>'   class='clshidHatchuTanka'        value='<%=xHatchuTanka%>'              /><!--発注単価-->
<input type=hidden id='idhidKingaku_Y<%=xIdx_Y%>'       class='clshidKingaku'            value='<%=xKingaku%>'                  /><!--金額-->

<!--食材レイヤ表示用のhidden項目-->
<input type=hidden class='clshidTekiyoKubun'        value='<%=aparrMeisaiData(39,XIdx_Y)%>'/>  <!--摘要区分-->
<input type=hidden class='clshidGyoshaShokuzaiCD'   value='<%=aparrMeisaiData(21,XIdx_Y)%>'/>  <!--業者食材CD-->

<!--発注量入力チェック用のhidden項目-->
<input type=hidden id='idhidHatchuryoSeigensu_Y<%=xIdx_Y%>' class='clshidHatchuryoSeigensu'  value='<%=aparrMeisaiData(25,XIdx_Y)%>'/><!--発注量制限数-->
<input type=hidden id='idhidShosuHatchu_Y<%=xIdx_Y%>'       class='clshidShosuHatchu'        value='<%=aparrMeisaiData(26,XIdx_Y)%>'/><!--小数発注-->
</tr>
<% Next 'xIdx_Y%>
</tbody>
</table>

    <!--食材レイヤ表示用のhidden項目-->
    <input type=hidden id='hidShokuNoAnshin_DisplayFlag'    value='<%=apShokuNoAnshin_DisplayFlag%>'/>              <!--食の安心情報表示フラグ-->
<%
    If Request("strHatchuBunruiMeisho") <> "" Then
        '食材名称をデコード
        Dim xTempHatchuBunruiMeisho
        xTempHatchuBunruiMeisho = cfRequestToCStrWithBASP("strHatchuBunruiMeisho", objBASP)
    End If
%>
    <!--オーダーブック用hidden項目-->
    <input type=hidden id='hidHatchuBunruiMeisho'               value='<%=xTempHatchuBunruiMeisho%>'/>                          <!--発注分類名称-->

    <!--hidden項目-->
    <input type=hidden id='hidCreateDateTime'                   value='<%=apstrCreateDateTime%>' />                             <!--ワーク登録日時-->
    <input type=hidden id='hidMeisaiDataCount'                  value='<%=Ubound(aparrMeisaiData,2)+1%>' />                     <!--明細データ数-->
    <input type=hidden id='hidIsExistInputData'                 value='<%=apIsExistInputData%>' />                              <!--入力中データ有無-->
    <input type=hidden id='hidShoriMode'                        value='<%=Request("intShoriMode")%>' />                         <!--処理モード(検索・発注入力済検索)-->

	<input type="hidden" id="hidMeisaiSearchResult" value="0" />
	
<%
Call asCreateJavascriptHtml_Meisai2()
End Sub

'************************************************************************
'*  関数名      : afDispHatchuryo
'*  機能概要    : 表示用発注量を生成
'*  引数        : vMark：""：更新されていない、"*"：更新されている
'*              : vHatchuryo：発注量
'*  戻り値      : 表示用発注量
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afDispHatchuryo(ByVal vMark,ByVal vHatchuryo)
    Dim xTempHatchuryo

 ' If vMark = "" And vHatchuryo = 0 Then
   If vHatchuryo = 0 Then
        xTempHatchuryo = ""
    Else
        xTempHatchuryo = vHatchuryo
    End If
    afDispHatchuryo = xTempHatchuryo
End Function



'************************************************************************
'*  関数名      : afUpdateWH_HatchuNyuryokuKoshin2014
'*  機能概要    : WH_発注入力更新2014を更新する
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : ページ遷移時、更新押下時に使用
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afUpdateWH_HatchuNyuryokuKoshin2014()
    Dim xSql
    Dim xTempCnt
    Dim xIdx
    Dim xHatchuryo

    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList
    Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-1")

    On Error Resume Next
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "UPDATE [WH_発注入力更新2014] SET  "
        xSql = xSql & "    [発注量] = ? "
        xSql = xSql & "    , [金額] = ROUND(? * 発注単価 + 0.49,0)"
        xSql = xSql & "    , [更新ﾌﾗｸﾞ] = CASE 検索時発注量 WHEN ? THEN 0 ELSE 1 END "
        xSql = xSql & "WHERE "
        xSql = xSql & "    [作成日時] = ? "
        xSql = xSql & "    AND [AspitID] = ? "
        xSql = xSql & "    AND [企業CD] = ? "
        xSql = xSql & "    AND [店舗CD] = ? "
        xSql = xSql & "    AND [部門CD] = ? "
        xSql = xSql & "    AND [納品日] = ? "
        xSql = xSql & "    AND [指定科目CD] = ? "
        xSql = xSql & "    AND [食材CD] = ? "
        xSql = xSql & "    AND [仕入先CD] = ? "
        xSql = xSql & "    AND [配送部門CD] = ? "
        xSql = xSql & "    AND [配送ﾊﾟﾀｰﾝCD] = ? "

        If xarrHatchuryo(xIdx) = "" Then
            xHatchuryo = 0
            Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-2")
        Else
            xHatchuryo = xarrHatchuryo(xIdx)
            Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-3")
        End If

        Call xParameterList.AddMoney(Request("lngHatchuryoCsv"))                '発注量
        Call xParameterList.AddMoney(Request("lngHatchuryoCsv"))                '発注量
        Call xParameterList.AddMoney(Request("lngHatchuryoCsv"))                '発注量

        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)                 '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)               '企業CD
        Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)                      '店舗CD
        Call xParameterList.AddNumeric(Request("intBumonCDCsv"), 4, 0)          '部門CD
        Call xParameterList.AddVarchar(Request("strNohimbiCsv"), 10)            '納品日
        Call xParameterList.AddNumeric(Request("intShiteiKamokuCD"), 4, 0)      '指定科目CD
        Call xParameterList.AddVarchar(Request("strShokuzaiCDCsv"), 13)         '食材CD
        Call xParameterList.AddNumeric(Request("lngShiiresakiCDCsv"), 8, 0)     '仕入先CD
        Call xParameterList.AddNumeric(Request("lngHaisoBumonCDCsv"), 8, 0)     '配送部門CD
        Call xParameterList.AddNumeric(Request("intHaisoPatternCDCsv"), 4, 0)   '配送ﾊﾟﾀｰﾝCD

        Call csSQLMonitorLog("meisai_ajax_search.asp", "afUpdateWH_HatchuNyuryokuKoshin2014", xSql, xParameterList)
        If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode) Then
            'DBアクセスエラー
            apProcessingResult = P_CON_AJAX_RESULT_ERROR
            Set xParameterList = Nothing
            Exit Function
        End If

    apProcessingResult = P_CON_AJAX_RESULT_SUCCESS

    Set xParameterList = Nothing
    afUpdateWH_HatchuNyuryokuKoshin2014 = True

End Function

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apProcessingResult %>" />
<%	
End Sub

Sub asUpdateWakeTable()
'************************************************************************
'*  関数名      : Sub asUpdateWakeTable()
'*  機能概要    : ワークテーブル更新正常終了のHTMLを出力する(画面遷移時)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<%	
End Sub
%>
<%
'************************************************************************
'*  関数名      : afHachuJokyoHandan
'*  機能概要    : 発注状況判断
'*  引数        : vShiiresakiFlag(True:仕入先、False：配送部門)
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 発注日指定時、配送パターンの発注日取得
'*  更新履歴    : Rev 14. 8.25 直近納品日不具合対応 by安田
'*              : Rev 16.1.7   発注日指定検索時に変数未定義エラーとなる不具合対応 by 森川
'************************************************************************
Function afHachuJokyoHandan(ByVal vShiiresakiFlag, ByVal vIdx, ByVal vHaisoPatternList(), ByVal vNohinbiForCheck)
	Dim xSql
	Dim xResult
    Dim xRingiSetteiKubun              '臨時設定区分
    Dim xRingiShimeJikanSetteiKubun    '臨時締時間設定区分
    Dim xHatchubiKirikaeJikan		   '発注切替時間
    Dim xShimeJikan					   '締時間
    Dim xTempShimeDate
    Dim xDummy
    Dim xstrCheckDate				   'チェック用日付
	Dim xstrCheckTime				   'チェック用時間
	Dim xstrHachubi
	Dim xTemp

    afHachuJokyoHandan = false
    Call csMonitorLog("meisai_ajax_search.asp", "afHachuJokyoHandan")
    
    xSql = xSql
    xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	Select Case cfGetSearchData_Param(xSql, Nothing,xHatchubiKirikaeJikan, "afSetHaisoPatternList_HaisoOK(meisai_ajax.search.asp)", Request("strLogName"), apblnConst_DebugMode)
		Case SQL_NG,SQL_DATA_NONE
	        Exit Function
	    Case SQL_SUCCESS
	End Select
	
	'発注日切替時間>=作成日時
	if cstr(xHatchubiKirikaeJikan) >= cstr(mid(apstrCreateDateTime,12,5)) then
	'システム日付－1 & 時刻に２４を加える
		xTemp = 24 + int(left(mid(apstrCreateDateTime,12,5),2)) 
		xstrCheckTime = xTemp & right(mid(apstrCreateDateTime,12,5),3)
		xstrCheckDate = left(dateadd("d",-1,apstrCreateDateTime),10)

	else
	'システム日付
		xstrCheckTime = mid(apstrCreateDateTime,12,5)
		xstrCheckDate = left(apstrCreateDateTime,10)
	end if

    if vShiiresakiFlag then
	'仕入先
		'締時間取得
		xShimeJikan = apObjVbs_Order.cfGetShiireShimeTime(Session("Wk_ComCd") _
                                             ,apintTenpoCD _
                                             ,vHaisoPatternList(0,vIdx) _
                                             ,vHaisoPatternList(6,vIdx) _
                                             ,vHaisoPatternList(1,vIdx) _
                                             ,apstrHacchuSoteibi _
                                             ,xDummy)
        Select Case xShimeJikan
        Case SQL_NG
  	      Exit Function
   		Case "0"      'データ無し
   		Case Else   'データ有り
        End Select
	
		
		'表示用納品日の最終発注日締時間を取得する
		xResult = apObjVbs_Order.cfGetShiiresakiHacchuDateTime(Session("Wk_ComCd") _
		                                       	,apintTenpoCD _
		                                       	,vHaisoPatternList(0,vIdx) _
		                                      	,vHaisoPatternList(6,vIdx) _
		                                       	,vHaisoPatternList(1,vIdx) _
		                                       	,vHaisoPatternList(2,vIdx) _
		                                       	,vHaisoPatternList(3,vIdx) _
		                                       	,vHaisoPatternList(4,vIdx) _
		                                       	,vNohinbiForCheck _
		                                       	,xRingiSetteiKubun _
		                                       	,xRingiShimeJikanSetteiKubun)
	else
	'配送部門
			'締時間取得
            xShimeJikan = apObjVbs_Order.cfGetHaisoShimeTime(Session("Wk_ComCd") _
                                              ,apintTenpoCD _
                                              ,vHaisoPatternList(0,vIdx) _
                                              ,vHaisoPatternList(1,vIdx) _
                                              ,apstrHacchuSoteibi _
                                              ,xDummy)
            Select Case xShimeJikan
            Case SQL_NG
                Exit Function
    		Case "0"      'データ無し
    		Case Else   'データ有り
            End Select
		
			'表示用納品日の最終発注日締時間を取得する
			xResult = apObjVbs_Order.cfGetHaisobumonHacchuDateTime(Session("Wk_ComCd") _
		                                        ,apintTenpoCD _
		                                        ,vHaisoPatternList(6,vIdx) _
		                                        ,vHaisoPatternList(0,vIdx) _
		                                        ,vHaisoPatternList(1,vIdx) _
		                                        ,vHaisoPatternList(2,vIdx) _
		                                        ,vHaisoPatternList(3,vIdx) _
		                                        ,vHaisoPatternList(4,vIdx) _
		                                        ,vNohinbiForCheck _
		                                        ,xRingiSetteiKubun _
		                                        ,xRingiShimeJikanSetteiKubun)
	end if
	
	Select Case CStr(xResult)
	   	Case "-99"      '処理エラー
	       exit function
	   	Case Else
			Select Case left(xRingiSetteiKubun,1)
			Case "0"
				'基本設定
				'締時間チェック
		    	if xRingiShimeJikanSetteiKubun = "" then
		    	else
		    		if xHatchubiKirikaeJikan >= xShimeJikan then
		    			xTempShimeDate = Format(DateAdd("d",1,right(xRingiSetteiKubun,10)),"yyyy/mm/dd")
		    		else
		    			xTempShimeDate = right(xRingiSetteiKubun,10)
		    		end if
			    	if xTempShimeDate & " " & xShimeJikan <= xstrCheckDate & " " & xstrCheckTime then
			    	else
			    		xstrHachubi = right(xRingiSetteiKubun,10)	'発注日の設定
			    		if apstrHacchuSoteibi = xstrHachubi then
			    			afHachuJokyoHandan = true
			    		end if
			    	end if
			    end if
		    Case "1"
		       '休日設定
		    Case "2"
		       '臨時設定
			   '締時間チェック
				if xHatchubiKirikaeJikan >= xShimeJikan then
					xTempShimeDate = Format(DateAdd("d",1,right(xRingiSetteiKubun,10)),"yyyy/mm/dd")
				else
					xTempShimeDate = right(xRingiSetteiKubun,10)
				end if
			   	if xTempShimeDate & " " & xShimeJikan <= xstrCheckDate & " " & xstrCheckTime then
			   	else
			   		xstrHachubi = right(xRingiSetteiKubun,10)	'発注日の設定
			   		if apstrHacchuSoteibi = xstrHachubi then
			   			afHachuJokyoHandan = true
			   		end if
			   	end if
		   	End Select
		End Select
End Function
%>
