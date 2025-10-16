<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb50/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : meisaiAjax_registLayer.asp
'*  機能概要    : 新規登録レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'*              : Rev 19.8.23  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*              : Rev 21.11.18 No.215 スマレジとの売上連携対応（s-1091） by 鈴木
'*              : Rev 25.9.17  V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'************************************************************************
    
    Dim aglngKigyoCD
    Dim aglngTenpoCD
    Dim agstrUriagebi
    Dim agstrReceiptNo
    Dim aglngTorikeshiKbn
    Dim agstrControl
    Dim aglngTabMode
    Dim agstrKigyoName
    Dim agstrTenpoName    
    Dim agReceiptInfoDataList
    Dim agReceiptPage
    Dim agKaikeiDate    
    Dim agRegisterNo   
    Dim agSelTenpo
    Dim agTabMode
    Dim agReducedTaxRateFlg

    Dim xstrSecond

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    If apRequestDataMap.GetLng("hidKigyoCD", 0) = 0 Then
        xstrSecond = "_Second"
    Else
        xstrSecond = ""
    End If
    aglngKigyoCD                = apRequestDataMap.GetLng("hidKigyoCD" & xstrSecond, 0)
    aglngTenpoCD                = apRequestDataMap.GetLng("hidTenpoCD" & xstrSecond, 0)
    agstrUriagebi               = apRequestDataMap.GetStr("hidUriagebi" & xstrSecond)
    agstrReceiptNo              = apRequestDataMap.GetStr("hidReceiptNo" & xstrSecond)
    aglngTabMode                = apRequestDataMap.GetLng("hidTabMode" & xstrSecond, 0)
    agReceiptPage               = apRequestDataMap.GetLng("hidReceiptPage" & xstrSecond, 1)
    agKaikeiDate                = apRequestDataMap.GetStr("hidKaikeiDate" & xstrSecond)
    agRegisterNo                = apRequestDataMap.GetStr("hidRegisterNo" & xstrSecond)

    apstrDateType               = apRequestDataMap.GetStr("hidDateType" & xstrSecond)
    apstrDateKikan              = apRequestDataMap.GetStr("hidDateKikan" & xstrSecond)
    apstrTenpoDispNo            = apRequestDataMap.GetStr("hidTenpoDispNo" & xstrSecond)
    apstrTantoushaCodeFrom      = apRequestDataMap.GetStr("hidTantoushaCodeFrom" & xstrSecond)
    apstrTantoushaCodeTo        = apRequestDataMap.GetStr("hidTantoushaCodeTo" & xstrSecond)
    apstrTantoushaCode          = apRequestDataMap.GetStr("hidTantoushaCode" & xstrSecond)
    aplngTantoushaCodeMethod    = apRequestDataMap.GetLng("hidTantoushaCodeMethod" & xstrSecond, G_CON_SHITEI_METHOD_VALUE)
    apstrTantoushaName          = apRequestDataMap.GetStr("hidTantoushaName" & xstrSecond)
    apdateUpdateDateFrom        = apRequestDataMap.GetStr("hidDateFrom" & xstrSecond)
    apdateUpdateDateTo          = apRequestDataMap.GetStr("hidDateTo" & xstrSecond)
    aplngDisplayCount           = apRequestDataMap.GetLng("hidDisplayCount" & xstrSecond, P_CON_MAX_COUNT_DEFAULT)
    aplngDispOrder              = apRequestDataMap.GetLng("hidDispOrder" & xstrSecond, P_CON_DISP_ORDER_URIAGE)
    aplngReason                 = apRequestDataMap.GetLng("hidReasonKensaku" & xstrSecond, P_CON_REASON_ALL)
    agSelTenpo                  = apRequestDataMap.GetLng("hidSelTenpo" & xstrSecond, 0)
    aplngCurrentPage            = apRequestDataMap.GetLng("hidCurrentPage" & xstrSecond, 1)
    aglngTorikeshiKbn           = apRequestDataMap.GetLng("hidTorikeshiKbn" & xstrSecond, P_CON_MENU_TORIKESHI)
    apchkKbn_Before_Kaikei      = apRequestDataMap.GetStr("hidKbn_Before_Kaikei" & xstrSecond)
    apchkKbn_After_Kaikei       = apRequestDataMap.GetStr("hidKbn_After_Kaikei" & xstrSecond)
    apchkKbn_Handy_Menu         = apRequestDataMap.GetStr("hidKbn_Handy_Menu" & xstrSecond)
    apchkKbn_POS_Menu           = apRequestDataMap.GetStr("hidKbn_POS_Menu" & xstrSecond)
    agTabMode                   = apRequestDataMap.GetLng("hidTabMode" & xstrSecond, P_CON_TAB_RECEIPTINFO)
    
    aplngFcMode = CLng(Right(SESSION("PROCID"),1))

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Select Case aglngTorikeshiKbn
    Case P_CON_MENU_TORIKESHI
        agstrControl = "ﾒﾆｭｰ取消"
    Case P_CON_BEFORE_KAIKEI
        agstrControl = "会計前一括取消"
    Case P_CON_AFTER_KAIKEI
        agstrControl = "会計後一括取消"
    Case P_CON_ALL_TORIKESHI
        agstrControl = "一括取消復旧"
    Case P_CON_CHANGE_URIAGE_KBN
        agstrControl = "売上区分変更"
    End Select

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    
    '--------------------------------------------------------
    ' データ取得処理が何かあれば
    '--------------------------------------------------------

    'とりあえずエラー判定入れておく
    If apRequestDataMap.GetBool("blnIsError") Then
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    If Not afGetKigyoTenpoName() Then
    End If

    Select Case aglngTabMode
    Case P_CON_TAB_RECEIPTINFO
        If Not afGetReceiptInfo() Then
        End If
    Case P_CON_TAB_MEISAI
        If Not afGetMeisai() Then
        End If
    Case P_CON_TAB_REASON
        If Not afGetReason() Then
        End If       
    End Select

End Sub

Function afGetKigyoTenpoName()
'************************************************************************
'*	関数名			: Function afGetKigyoTenpoName
'*	機能概要		: 店舗名リストの取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 16.2.4 新規作成 by 力久
'************************************************************************
	Dim xSql
    Dim xDBResult
    Dim xParameterList
    Dim xListCnt
    Dim xListTbl()

	afGetKigyoTenpoName = False

	'SQL文
    Set xParameterList = New ParameterList
	
	xSql = "    SELECT"
    xSql = xSql & "  M_企業.企業略称"
    xSql = xSql & ", M_店舗.店舗名称"
    xSql = xSql & " FROM"
    xSql = xSql & "  M_店舗"
    xSql = xSql & "  INNER JOIN M_企業"
    xSql = xSql & "    ON M_店舗.企業CD = M_企業.企業CD"
    xSql = xSql & " WHERE"
    xSql = xSql & "  M_店舗.企業CD = ?"
    Call xParameterList.AddNumeric(aglngKigyoCD, 8, 0) '企業CD
    xSql = xSql & "  AND M_店舗.店舗CD = ?" 
    Call xParameterList.AddNumeric(aglngTenpoCD, 4, 0) '店舗CD

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKigyoTenpoName(meisaiAjax_registLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        agstrKigyoName = xDBResult.RecordTbl(0, 0)
        agstrTenpoName = xDBResult.RecordTbl(1, 0)
    Case SQL_DATA_NONE 
        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Call csOutputSqlLogError_Param("afGetKigyoTenpoName(meisaiAjax_registLayer.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
    Set xParameterList = Nothing
	afGetKigyoTenpoName = True
	
End Function

Function afGetReceiptInfo()
'************************************************************************
'*	関数名			: Function afGetReceiptInfo
'*	機能概要		: レシート詳細の取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 16.2.4 新規作成 by 力久
'************************************************************************
	Dim xSql
    Dim xParameterList
    Dim xSqlTargetTableHF

	afGetReceiptInfo = False
    
    xSqlTargetTableHF = cfGetJissekiDataSubQuery("A_取消レシートHF", apdateUpdateDateFrom, apdateUpdateDateTo, aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, aglngKigyoCD, agSelTenpo,"",agblnDebugMode )

	'SQL文
    Set xParameterList = New ParameterList
	
    xSql = "	SELECT	"
    xSql = xSql & "	  A_取消レシートHF.取消元ﾚｼｰﾄNo	"
    xSql = xSql & "	  , A_取消レシートHF.会計日時	"
    xSql = xSql & "	  , A_取消レシートHF.ﾚｼﾞ担当者CD	"
    xSql = xSql & "	  , A_取消レシートHF.ﾚｼﾞ担当者名	"
    xSql = xSql & "	  , A_取消レシートHF.伝票No	"
    xSql = xSql & "	  , A_取消レシートHF.ﾃｰﾌﾞﾙNo	"
    xSql = xSql & "	  , A_取消レシートHF.客数	"
    xSql = xSql & "	  , A_取消レシートHF.席料	"
    xSql = xSql & "	  , A_取消レシートHF.ｻｰﾋﾞｽ料	"
    xSql = xSql & "	  , A_取消レシートHF.外税消費税	"
    xSql = xSql & "	  , A_取消レシートHF.内税消費税	"
    xSql = xSql & "	  , A_取消レシートHF.端数値引金額	"
    xSql = xSql & "	  , A_取消レシートHF.単品値引金額	"
    xSql = xSql & "	  , A_取消レシートHF.小計値引金額	"
    xSql = xSql & "	  , A_取消レシートHF.合計後値引金額	"
    xSql = xSql & "	  , A_取消レシートHF.取消金額	"
    xSql = xSql & "	  , A_取消レシートHF.取消後合計金額 	"
    xSql = xSql & "	  , A_取消レシートHF.取消区分	"
    xSql = xSql & "	FROM	" & xSqlTargetTableHF
    xSql = xSql & "	WHERE	"
    xSql = xSql & "	  A_取消レシートHF.企業CD = ? 	"
    Call xParameterList.AddNumeric(aglngKigyoCD, 8, 0) '企業CD
    xSql = xSql & "	  AND A_取消レシートHF.店舗CD = ? 	"
    Call xParameterList.AddNumeric(aglngTenpoCD, 4, 0) '店舗CD
    xSql = xSql & "	  AND A_取消レシートHF.売上日 = ? 	"
    Call xParameterList.AddVarchar(agstrUriagebi, 19) '売上日
    xSql = xSql & "	  AND A_取消レシートHF.会計日時 = ? 	"
    Call xParameterList.AddVarchar(agKaikeiDate, 19) '会計日時
    xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞNo = ? 	"
    Call xParameterList.AddVarchar(agRegisterNo, 13) 'レジNo
    xSql = xSql & "	  AND A_取消レシートHF.ﾚｼｰﾄNo = ? 	"
    Call xParameterList.AddVarchar(agstrReceiptNo, 21) 'レシートNo
    xSql = xSql & "	GROUP BY	"
    xSql = xSql & "	  A_取消レシートHF.企業CD	"
    xSql = xSql & "	  , A_取消レシートHF.店舗CD	"
    xSql = xSql & "	  , A_取消レシートHF.取消元ﾚｼｰﾄNo	"
    xSql = xSql & "	  , A_取消レシートHF.会計日時	"
    xSql = xSql & "	  , A_取消レシートHF.ﾚｼﾞ担当者CD	"
    xSql = xSql & "	  , A_取消レシートHF.ﾚｼﾞ担当者名	"
    xSql = xSql & "	  , A_取消レシートHF.伝票No	"
    xSql = xSql & "	  , A_取消レシートHF.ﾃｰﾌﾞﾙNo	"
    xSql = xSql & "	  , A_取消レシートHF.客数	"
    xSql = xSql & "	  , A_取消レシートHF.席料	"
    xSql = xSql & "	  , A_取消レシートHF.ｻｰﾋﾞｽ料	"
    xSql = xSql & "	  , A_取消レシートHF.外税消費税	"
    xSql = xSql & "	  , A_取消レシートHF.内税消費税	"
    xSql = xSql & "	  , A_取消レシートHF.端数値引金額	"
    xSql = xSql & "	  , A_取消レシートHF.単品値引金額	"
    xSql = xSql & "	  , A_取消レシートHF.小計値引金額	"
    xSql = xSql & "	  , A_取消レシートHF.合計後値引金額	"
    xSql = xSql & "	  , A_取消レシートHF.取消区分	"
    xSql = xSql & "	  , A_取消レシートHF.取消金額	"
    xSql = xSql & "	  , A_取消レシートHF.取消後合計金額	"
    xSql = xSql & "	  , A_取消レシートHF.取消区分	"

    Set agReceiptInfoDataList = cfSelectArrayData(xSql, xParameterList, "afGetReceiptInfo(meisaiAjax_registLayer.asp)")
    Select Case agReceiptInfoDataList.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE 
        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Call csOutputSqlLogError_Param("afGetReceiptInfo(meisaiAjax_registLayer.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If agReceiptInfoDataList.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
    Set xParameterList = Nothing
	afGetReceiptInfo = True
	
End Function

Function afGetMeisai()
'************************************************************************
'*	関数名			: Function afGetMeisai
'*	機能概要		: 明細の取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 16.2.4 新規作成 by 力久
'*                  : Rev 19.8.23  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
	Dim xSql
    Dim xParameterList
    Dim xSqlTargetTableMF

	afGetMeisai = False
        
    xSqlTargetTableMF = cfGetJissekiDataSubQuery("A_取消レシートMF", apdateUpdateDateFrom, apdateUpdateDateTo, aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, aglngKigyoCD, agSelTenpo,"",agblnDebugMode )

	'SQL文
    Set xParameterList = New ParameterList
	
    xSql = "	SELECT"
    xSql = xSql & "	  行番号"
    xSql = xSql & "	  , ﾒﾆｭｰCD"
    xSql = xSql & "	  , ﾒﾆｭｰ名称"
    xSql = xSql & "	  , 数量"
    xSql = xSql & "	  , 金額"
    xSql = xSql & "	  , CASE 消費税区分	"
    xSql = xSql & "	    WHEN 0 THEN '外税'"
    xSql = xSql & "	    WHEN 1 THEN '内税'"
    xSql = xSql & "	    WHEN 2 THEN '非課税'"
    xSql = xSql & "	    ELSE ''"
    xSql = xSql & "	    END"
    xSql = xSql & "	  , CASE 消費税率区分	"
    xSql = xSql & "	    WHEN 0 THEN '軽減'"
    xSql = xSql & "	    WHEN 1 THEN '標準'"
    xSql = xSql & "	    ELSE ''"
    xSql = xSql & "	    END"
    xSql = xSql & "	  , CASE ﾒﾆｭｰ取消区分"
    xSql = xSql & "	    WHEN 2 THEN 'ﾊﾝﾃﾞｨ取消'"
    xSql = xSql & "	    WHEN 3 THEN 'POS取消'"
    xSql = xSql & "	    ELSE ''"
    xSql = xSql & "	    END"
    xSql = xSql & "	  , (SELECT"
    xSql = xSql & "         軽減税率開始日"
    xSql = xSql & "         FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & "         WHERE ID = 1"
    xSql = xSql & "     )"
    xSql = xSql & "	FROM " & xSqlTargetTableMF
    xSql = xSql & "	WHERE"
    xSql = xSql & "	  A_取消レシートMF.企業CD = ? 	"
    Call xParameterList.AddNumeric(aglngKigyoCD, 8, 0) '企業CD
    xSql = xSql & "	  AND A_取消レシートMF.店舗CD = ? 	"
    Call xParameterList.AddNumeric(aglngTenpoCD, 4, 0) '店舗CD
    xSql = xSql & "	  AND A_取消レシートMF.売上日 = ? 	"
    Call xParameterList.AddVarchar(agstrUriagebi, 19) '売上日
    xSql = xSql & "	  AND A_取消レシートMF.会計日時 = ? 	"
    Call xParameterList.AddVarchar(agKaikeiDate, 19) '会計日時
    xSql = xSql & "	  AND A_取消レシートMF.ﾚｼﾞNo = ? 	"
    Call xParameterList.AddVarchar(agRegisterNo, 13) 'レジNo
    xSql = xSql & "	  AND A_取消レシートMF.ﾚｼｰﾄNo = ? 	"
    Call xParameterList.AddVarchar(agstrReceiptNo, 21) 'レシートNo

    Set agReceiptInfoDataList = cfSelectArrayData(xSql, xParameterList, "afGetMeisai(meisaiAjax_registLayer.asp)")
    Select Case agReceiptInfoDataList.Code
    Case SQL_SUCCESS
        Const X_CON_TAX_RATE_DAY = 8    '軽減税率開始日取得用
        agReducedTaxRateFlg = agstrUriagebi >= agReceiptInfoDataList.RecordTbl(X_CON_TAX_RATE_DAY, 0)
    Case SQL_DATA_NONE 
    Case Else
        'SQL_NG
        If agReceiptInfoDataList.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
    Set xParameterList = Nothing
	afGetMeisai = True
	
End Function

Function afGetReason()
'************************************************************************
'*	関数名			: Function afGetReason
'*	機能概要		: 理由の取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 16.2.4 新規作成 by 力久
'************************************************************************
	Dim xSql
    Dim xResultCode
    Dim xParameterList
    Dim xSqlTargetTableHF

	afGetReason = False
        
    xSqlTargetTableHF = cfGetJissekiDataSubQuery("A_取消レシートHF", apdateUpdateDateFrom, apdateUpdateDateTo, aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, aglngKigyoCD, agSelTenpo,"",agblnDebugMode )

	'SQL文
    Set xParameterList = New ParameterList
	
    xSql = "	SELECT"
    xSql = xSql & "	  理由"
    xSql = xSql & "	FROM " & xSqlTargetTableHF
    xSql = xSql & "	WHERE"
    xSql = xSql & "	  A_取消レシートHF.企業CD = ? 	"
    Call xParameterList.AddNumeric(aglngKigyoCD, 8, 0) '企業CD
    xSql = xSql & "	  AND A_取消レシートHF.店舗CD = ? 	"
    Call xParameterList.AddNumeric(aglngTenpoCD, 4, 0) '店舗CD
    xSql = xSql & "	  AND A_取消レシートHF.売上日 = ? 	"
    Call xParameterList.AddVarchar(agstrUriagebi, 19) '売上日
    xSql = xSql & "	  AND A_取消レシートHF.会計日時 = ? 	"
    Call xParameterList.AddVarchar(agKaikeiDate, 19) '会計日時
    xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞNo = ? 	"
    Call xParameterList.AddVarchar(agRegisterNo, 13) 'レジNo
    xSql = xSql & "	  AND A_取消レシートHF.ﾚｼｰﾄNo = ? 	"
    Call xParameterList.AddVarchar(agstrReceiptNo, 21) 'レシートNo

    Set agReceiptInfoDataList = cfSelectArrayData(xSql, xParameterList, "afGetReason(meisaiAjax_registLayer.asp)")
    Select Case agReceiptInfoDataList.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE 
        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Call csOutputSqlLogError_Param("afGetReason(meisaiAjax_registLayer.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If agReceiptInfoDataList.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
	afGetReason = True
	
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : レシート情報レイヤのhtml
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

%>
        <form id="frmReceipt" name="frmReceipt">

            <% Call asCreateHtml_MeisaiSearch_Header() %>
            <div id="divTab" style="width:100%;">
                <table style="width:131px" class="tbl_TabHead common_search_cell_header cell_tab_on cell_tab"  id="cell_ReceiptInfo" onclick="asRePopupReceiptLayer(<% cwStr(P_CON_TAB_RECEIPTINFO) %>)">
                    <tr>
                        <td class=" cell_center">レシート詳細</td>
                    </tr>
                </table>
                <table style="width:131px" class="tbl_TabHead common_search_cell_header cell_tab_off cell_tab" id="cell_Meisai" onclick="asRePopupReceiptLayer(<% cwStr(P_CON_TAB_MEISAI) %>)">
                    <tr>
                        <td class=" cell_center">　明　　細　</td>
                    </tr>
                </table>
                <table style="width:131px" class="tbl_TabHead common_search_cell_header cell_tab_off cell_tab" id="cell_Reason"  onclick="asRePopupReceiptLayer(<% cwStr(P_CON_TAB_REASON) %>)">
                    <tr>
                        <td class=" cell_center">　理　　由　</td>
                    </tr>
                </table>
                        <td class="td-noborder" width="*" nowrap>
                            <div style="width: 100%" >
                                <img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgClear_Receipt" name="imgClear_Receipt" alt="クリア" class="img_right img_button img_hidden" />
                            </div>
                        </td>
            </div>

            <% 
            Select Case aglngTabMode
            Case P_CON_TAB_RECEIPTINFO
                Call asCreateHtml_MeisaiSearch_ReceiptInfo()
            Case P_CON_TAB_MEISAI
                If agReceiptInfoDataList.RecordCnt > 0 Then
                    Call asCreateHtml_MeisaiSearch_Meisai()
                Else
%>
                    <div class="messageBlock" style="margin-top:20px; margin-bottom:20px;">
                        <div class="forMessage" style="width:810px; text-align:center;">明細データはありません。</div>
                    </div>
<%
                End If
            Case P_CON_TAB_REASON
                Call asCreateHtml_MeisaiSearch_Reason()
            End Select
            %>

            <div style="width: 100%">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" id="imgUpdate_Receipt" name="imgUpdate_Receipt" class="img_button right img_hidden" style="margin: 10px 10px 0px 0px;"
                    alt="更新" title="更新" />
            </div>
            <% Call asCreateHtml_MeisaiSearch_Hidden() %>
        </form>
<%   
End Sub

Sub asCreateHtml_MeisaiSearch_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Header()
'*  機能概要    : 検索条件部のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'*              : Rev 19.8.23  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
%>

            <table>
                <%If aplngFcMode = "1" Then%>
                    <tr height="30px" width="100%">
                        <td width="80px">
                            <span class="cell_left">
                            </span>
                        </td>
                        <td width="270px">
                            <span class="cell_left">
                            </span>
                        </td>
                        <td width="80px">
                            <span class="cell_left">
                                企業名(R)
                            </span>
                        </td>
                        <td width="270px">
                            <span class="cell_left">
                                <span style="width:50px;">：</span><% cwStr(agstrKigyoName) %>
                            </span>
                        </td>
                    </tr>
                <%End If %>
                <tr height="30px" width="100%">
                    <td width="90px">
                        <span class="cell_left">
                            売上日
                        </span>
                    </td>
                    <td width="270px">
                        <span class="cell_left">
                            <span style="width:50px;">：</span><% cwStr(cfFormatDateNengappi(agstrUriagebi)) & afGetWeekDay(agstrUriagebi) %>
                        </span>
                    </td>
                    <td width="90px">
                        <span class="cell_left">
                            店舗
                        </span>
                    </td>
                    <td width="270px">
                        <span class="cell_left">
                            <span style="width:50px;">：</span><% cwStr(agstrTenpoName) %>
                        </span>
                    </td>
                </tr>
                <tr height="30px" width="100%">
                    <td>
                        <span class="cell_left">
                            レシートＮｏ
                        </span>
                    </td>
                    <td>
                        <span class="cell_left">
                            <span style="width:50px;">：</span><% cwStr(agstrReceiptNo) %>
                        </span>
                    </td>
                    <td>
                        <span class="cell_left">
                            操作内容
                        </span>
                    </td>
                    <td>
                        <span class="cell_left">
                            <span style="width:50px;">：</span><% cwStr(agstrControl) %>
                        </span>
                    </td>
                </tr>
            </table>
            <div class="nodisp messageBlock" id="divmessageBlock" style="margin-top:20px; margin-bottom:20px;">
                <span class="forMessage" id="idLabelMessage" style="width:100%; text-align:center;"></span>
            </div>
<%  
End Sub

Sub asCreateHtml_MeisaiSearch_ReceiptInfo()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_ReceiptInfo()
'*  機能概要    : レシート詳細部のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'*              : Rev 19.8.23  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************

    Const X_CON_ORIGIN_RECEIPT_NO = 0       '元レシートNo
    Const X_CON_KAIKEI_DATE = 1             '会計日時
    Const X_CON_TANTOUSHA_CD = 2            'レジ担当者CD
    Const X_CON_TANTOUSHA_NAME = 3          'レジ担当者名
    Const X_CON_DENPYOU_NO = 4              '伝票No
    Const X_CON_TABLE_NO = 5                'テーブルNo
    Const X_CON_NUMBER_OF_GUEST = 6         '客数
    Const X_CON_FEE_FOR_TABLE = 7           '席料
    Const X_CON_SERVICE = 8                 'サービス料
    Const X_CON_OUT_TAX = 9                 '外税消費税
    Const X_CON_IN_TAX = 10                 '内税消費税
    Const X_CON_HASUU_NEBIKI = 11           '端数値引金額
    Const X_CON_TANPIIN_NEBIKI = 12         '単品値引金額
    Const X_CON_SHOUKEI_NEBIKI = 13         '小計値引金額
    Const X_CON_GOUKEI_NEBIKI = 14          '合計後値引金額
    Const X_CON_TORIKESHI_KINGAKU = 15      '取消金額
    Const X_CON_AFTER_TORIHIKI_KINGAKU = 16 '取引後金額
    Const X_CON_TORIKESHI_KBN = 17          '取消区分

%>
            <table class="tbl_TabHead " id="tbl_ReceiptInfo">
                <tr>
                    <td class="common_search_cell_header cell_left" width="145px">
                        元レシートNo
                    </td>
                    <td class="cell_field cell_right" width="225px" nowrap>
<% 
                    '取消区分が「会計後一括取消」、「一括取消復旧」、「売上区分変更」の場合のみ取消レシートNo.を表示
                    If CLng(agReceiptInfoDataList.RecordTbl(X_CON_TORIKESHI_KBN, 0)) = P_CON_AFTER_KAIKEI       Or _
                       CLng(agReceiptInfoDataList.RecordTbl(X_CON_TORIKESHI_KBN, 0)) = P_CON_ALL_TORIKESHI      Or _
                       CLng(agReceiptInfoDataList.RecordTbl(X_CON_TORIKESHI_KBN, 0)) = P_CON_CHANGE_URIAGE_KBN     _
                    Then
                        cwStr(agReceiptInfoDataList.RecordTbl(X_CON_ORIGIN_RECEIPT_NO, 0)) 
                    End If
%>
                    </td>
                </tr>
                <tr>
                    <td class="common_search_cell_header cell_left" width="145px">
                        会計日時
                    </td>
                    <td class="cell_field cell_right" width="225px" nowrap>
                        <% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_KAIKEI_DATE, 0)) %>
                    </td>
                </tr>
                <tr>
                    <td class="common_search_cell_header cell_left" width="145px">
                        レジ担当者
                    </td>
                    <td class="cell_field cell_right" width="225px" nowrap>
                        <%
                        If agReceiptInfoDataList.RecordTbl(X_CON_TANTOUSHA_CD, 0) <> "" Then
                        %>
                            (<% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_TANTOUSHA_CD, 0)) %>)<% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_TANTOUSHA_NAME, 0)) %>
                        <%
                        End If
                        %>
                    </td>
                </tr>
                <tr>
                    <td class="common_search_cell_header cell_left" width="145px">
                        伝票No
                    </td>
                    <td class="cell_field cell_right" width="225px" nowrap>
                        <% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_DENPYOU_NO, 0)) %>
                    </td>
                </tr>
                <% If Not(IsNULL(agReceiptInfoDataList.RecordTbl(X_CON_TABLE_NO, 0))) Then %>
                    <tr>
                        <td class="common_search_cell_header cell_left" width="145px">
                            テーブルNo
                        </td>
                        <td class="cell_field cell_right" width="225px" nowrap>
                            <% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_TABLE_NO, 0)) %>
                        </td>
                    </tr>
                <% End If %>
                <% If Not(IsNULL(agReceiptInfoDataList.RecordTbl(X_CON_NUMBER_OF_GUEST, 0))) Then %>
                    <tr>
                        <td class="common_search_cell_header" width="145px">
                            客数
                        </td>
                        <td class="cell_field cell_right <%cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_NUMBER_OF_GUEST, 0)))%>" width="225px" nowrap>
                            <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_NUMBER_OF_GUEST, 0), 0)) %>
                        </td>
                    </tr>
                <% End If %>
                <% If Not(IsNULL(agReceiptInfoDataList.RecordTbl(X_CON_FEE_FOR_TABLE, 0))) Then %>
                    <tr>
                        <td class="common_search_cell_header" width="145px">
                            席料
                        </td>
                        <td class="cell_field cell_right <%cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_FEE_FOR_TABLE, 0)))%>" width="225px" nowrap>
                            <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_FEE_FOR_TABLE, 0), 0)) %>
                        </td>
                    </tr>
                <% End If %>
                <% If Not(IsNULL(agReceiptInfoDataList.RecordTbl(X_CON_SERVICE, 0))) Then %>
                    <tr>
                        <td class="common_search_cell_header cell_left" width="145px">
                            サービス料
                        </td>
                        <td class="cell_field cell_right <%cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_SERVICE, 0)))%>" width="225px" nowrap>
                            <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_SERVICE, 0), 0)) %>
                        </td>
                    </tr>
                <% End If %>
                <% If Not(IsNULL(agReceiptInfoDataList.RecordTbl(X_CON_OUT_TAX, 0))) Then %>
                    <tr>
                        <td class="common_search_cell_header cell_left" width="145px">
                            外税消費税
                        </td>
                        <td class="cell_field cell_right <%cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_OUT_TAX, 0)))%>" width="225px" nowrap>
                            <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_OUT_TAX, 0), 0)) %>
                        </td>
                    </tr>
                <% End If %>
                <% If Not(IsNULL(agReceiptInfoDataList.RecordTbl(X_CON_IN_TAX, 0))) Then %>
                    <tr>
                        <td class="common_search_cell_header cell_left" width="145px">
                            内税消費税
                        </td>
                        <td class="cell_field cell_right <%cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_IN_TAX, 0)))%>" width="225px" nowrap>
                            <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_IN_TAX, 0), 0)) %>
                        </td>
                    </tr>
                <% End If %>
                <% If Not(IsNULL(agReceiptInfoDataList.RecordTbl(X_CON_HASUU_NEBIKI, 0))) Then %>
                    <tr>
                        <td class="common_search_cell_header cell_left" width="145px">
                            端数値引金額
                        </td>
                        <td class="cell_field cell_right <%cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_HASUU_NEBIKI, 0)))%>" width="225px" nowrap>
                            <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_HASUU_NEBIKI, 0), 0)) %>
                        </td>
                    </tr>
                <% End If %>
                <% If Not(agReceiptInfoDataList.RecordTbl(X_CON_TANPIIN_NEBIKI, 0)) Then %>
                    <tr>
                        <td class="common_search_cell_header cell_left" width="145px">
                            単品値引金額
                        </td>
                        <td class="cell_field cell_right <%cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_TANPIIN_NEBIKI, 0)))%>" width="225px" nowrap>
                            <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_TANPIIN_NEBIKI, 0), 0)) %>
                        </td>
                    </tr>
                <% End If %>
                <% If Not(agReceiptInfoDataList.RecordTbl(X_CON_SHOUKEI_NEBIKI, 0)) Then %>
                    <tr>
                        <td class="common_search_cell_header cell_left" width="145px">
                            小計値引金額
                        </td>
                        <td class="cell_field cell_right <%cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_SHOUKEI_NEBIKI, 0)))%>" width="225px" nowrap>
                            <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_SHOUKEI_NEBIKI, 0), 0)) %>
                        </td>
                    </tr>
                <% End If %>
                <% If Not(agReceiptInfoDataList.RecordTbl(X_CON_GOUKEI_NEBIKI, 0)) Then %>
                    <tr>
                        <td class="common_search_cell_header cell_left" width="145px">
                            合計後値引金額
                        </td>
                        <td class="cell_field cell_right <%cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_GOUKEI_NEBIKI, 0)))%>" width="225px" nowrap>
                            <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_GOUKEI_NEBIKI, 0), 0)) %>
                        </td>
                    </tr>
                <% End If %>
                <tr>
                    <td class="common_search_cell_header cell_left" width="145px">
                        取消金額
                    </td>
                    <td class="cell_field cell_right <%cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_TORIKESHI_KINGAKU, 0)))%>" width="225px" nowrap>
                        <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_TORIKESHI_KINGAKU, 0), 0)) %>
                    </td>
                </tr>
                <tr>
                    <td class="common_search_cell_header cell_left" width="145px">
                        取消後合計金額
                    </td>
                    <td class="cell_field cell_right <% cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_AFTER_TORIHIKI_KINGAKU, 0)))%>" width="225px" nowrap>
                        <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_AFTER_TORIHIKI_KINGAKU, 0), 0)) %>
                    </td>
                </tr>
            </table>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Meisai()
'*  機能概要    : 明細部のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'*              : Rev 19.8.23  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
%>
            <table class="tbl_TabHead nodisp" id="tbl_Meisai">
                <tr>
                    <td class="common_search_cell_header cell_center" width="20px">
                        No
                    </td>
                    <td class="common_search_cell_header cell_center" width="120px">
                        メニューCD
                    </td>
                    <td class="common_search_cell_header cell_center" width="150px">
                        メニュー名称
                    </td>
                    <td class="common_search_cell_header cell_center" width="100px">
                        数量
                    </td>
                    <td class="common_search_cell_header cell_center" width="100px">
                        金額
                    </td>
                    <td class="common_search_cell_header cell_center" width="130px">
                        消費税区分
                    </td>
                    <% If agReducedTaxRateFlg Then %>
                        <td class="common_search_cell_header cell_center" width="130px">
                            消費税率区分
                        </td>
                    <% End If %>
                    <td class="common_search_cell_header cell_center" width="130px">
                        取消方法
                    </td>
                </tr>
                <% Call asCreateHtml_MeisaiSearch_Meisai_Main() %>
                
            </table>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Meisai_Main()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Meisai_Main()
'*  機能概要    : 明細部のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'*              : Rev 19.8.23  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
    Dim xIdx

    Const X_CON_ROW_NUMBER = 0                  '行番号
    Const X_CON_MENU_CODE = 1                   'ﾒﾆｭｰCD
    Const X_CON_MENU_NAME = 2                   'ﾒﾆｭｰ名称
    Const X_CON_AMOUNT = 3                      '数量
    Const X_CON_KINGAKU = 4                     '金額
    Const X_CON_TAX_KBN = 5                     '消費税区分
    Const X_CON_TAX_RATE_KBN = 6                '消費税率区分
    Const X_CON_MENU_TORIKESHI_KBN = 7          'ﾒﾆｭｰ取消区分
%>
                <% For xIdx = 0 To UBound(agReceiptInfoDataList.RecordTbl, 2) %>
                <tr>
                    <td class="cell_field cell_right">
                        <% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_ROW_NUMBER, xIdx)) %>
                    </td>
                    <td class="cell_field cell_left">
                        <% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_MENU_CODE, xIdx)) %>
                    </td>
                    <td class="cell_field cell_left">
                        <% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_MENU_NAME, xIdx)) %>
                    </td>
                    <td class="cell_field cell_right <% cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_AMOUNT, xIdx))) %>">
                        <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_AMOUNT, xIdx), 0)) %>
                    </td>
                    <td class="cell_field cell_right <% cwStr(afMinusValueCheck(agReceiptInfoDataList.RecordTbl(X_CON_KINGAKU, xIdx))) %>">
                        <% cwStr(cfFormatCommaNumber(agReceiptInfoDataList.RecordTbl(X_CON_KINGAKU, xIdx), 0)) %>
                    </td>
                    <td class="cell_field cell_center">
                        <% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_TAX_KBN, xIdx)) %>
                    </td>
                    <% If agReducedTaxRateFlg Then %>
                        <td class="cell_field cell_center">
                            <% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_TAX_RATE_KBN, xIdx)) %>
                        </td>
                    <% End If %>
                    <td class="cell_field cell_center">
                        <% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_MENU_TORIKESHI_KBN, xIdx)) %>
                    </td>
                </tr>
                <% Next %>


<%
End Sub

Sub asCreateHtml_MeisaiSearch_Reason()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Reason()
'*  機能概要    : 理由部のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'*              : Rev 19.8.23  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
    Const X_CON_REASON = 0          '理由
%>
            <table class="tbl_TabHead nodisp " id="tbl_Reason">
                <tr>
                    <td class="common_search_cell_header cell_left" style="width:135px;height:80px;" >
                        理由
                    </td>
                    <td class="cell_field cell_left" style="width:525px;height:80px;">
                        <textarea cols="77" rows="5" name="TextAreaReason" id="idTextAreaReason" ><% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_REASON, 0)) %></textarea>
                        <input type="hidden" name="TextAreaReasonTemp" id="idTextAreaReasonTemp" value="<% cwStr(agReceiptInfoDataList.RecordTbl(X_CON_REASON, 0)) %>"/>
                    </td>
                </tr>
            </table>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Hidden()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Hidden()
'*  機能概要    : hidden値を出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>

<input type="hidden" id="hidMeisaiSearchResult_registLayer" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden"    id="strSourceId"            value="'ReDisplay'"/>
<% 
'検索ボタン押下時の条件    
 %>
<input type="hidden"    id="hidDateType_Second"            value="<% cwStr(apstrDateType) %>" />
<input type="hidden"    id="hidDateKikan_Second"           value="<% cwStr(apstrDateKikan) %>" />
<input type="hidden"    id="hidTenpoDispNo_Second"         value="<% cwStr(apstrTenpoDispNo) %>" />
<input type="hidden"    id="hidTantoushaCodeFrom_Second"   value="<% cwStr(apstrTantoushaCodeFrom) %>"/>
<input type="hidden"    id="hidTantoushaCodeTo_Second"     value="<% cwStr(apstrTantoushaCodeTo) %>" />
<input type="hidden"    id="hidTantoushaCode_Second"       value="<% cwStr(apstrTantoushaCode) %>" />
<input type="hidden"    id="hidTantoushaCodeMethod_Second" value="<% cwStr(aplngTantoushaCodeMethod) %>" />
<input type="hidden"    id="hidTantoushaName_Second"       value="<% cwStr(apstrTantoushaName) %>"/>
<input type="hidden"    id="hidDateFrom_Second"            value="<% cwStr(apdateUpdateDateFrom) %>" />
<input type="hidden"    id="hidDateTo_Second"              value="<% cwStr(apdateUpdateDateTo) %>" />
<input type="hidden"    id="hidDispOrder_Second"           value="<% cwStr(aplngDispOrder) %>" />
<input type="hidden"    id="hidReasonKensaku_Second"       value="<% cwStr(aplngReason) %>"/>
<input type="hidden"    id="hidSelTenpo_Second"            value="<% cwStr(agSelTenpo) %>"/>
<input type="hidden"    id="hidCurrentPage_Second"         value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden"    id="hidDisplayCount_Second"        value="<% cwStr(aplngDisplayCount) %>"/>
<input type="hidden"    id="hidKbn_Before_Kaikei_Second"   value="<% cwStr(apchkKbn_Before_Kaikei) %>" />
<input type="hidden"    id="hidKbn_After_Kaikei_Second"    value="<% cwStr(apchkKbn_After_Kaikei) %>"/>
<input type="hidden"    id="hidKbn_Handy_Menu_Second"      value="<% cwStr(apchkKbn_Handy_Menu) %>"/>
<input type="hidden"    id="hidKbn_POS_Menu_Second"        value="<% cwStr(apchkKbn_POS_Menu) %>"/>

<%  
'タブ移動時値引き継ぎ    
%>
<input type="hidden" id="hidKigyoCD_Second"     value="<% cwStr(aglngKigyoCD) %>" />
<input type="hidden" id="hidTenpoCD_Second"     value="<% cwStr(aglngTenpoCD) %>" />
<input type="hidden" id="hidUriagebi_Second"    value="<% cwStr(agstrUriagebi) %>" />
<input type="hidden" id="hidReceiptNo_Second"   value="<% cwStr(agstrReceiptNo) %>" />
<input type="hidden" id="hidReceiptPage_Second" value="<% cwStr(agReceiptPage) %>" /> 
<input type="hidden" id="hidKaikeiDate_Second"  value="<% cwStr(agKaikeiDate) %>" />
<input type="hidden" id="hidRegisterNo_Second"  value="<% cwStr(agRegisterNo) %>" />
<input type="hidden" id="hidTorikeshiKbn_Second" value="<% cwStr(aglngTorikeshiKbn) %>" />
<input type="hidden" id="hidTabMode_Second"     value="<% cwStr(agTabMode) %>"/>
<%  


End Sub

Function afMinusValueCheck(vValue)
'************************************************************************
'*  関数名      : Function afMinusValueCheck()
'*  機能概要    : 値がマイナスかチェックし、クラス名を返す
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    afMinusValueCheck = ""
    If Not IsNull(vValue) Then
        If CLng(vValue) < 0 Then
            afMinusValueCheck = "MinusValue"
        End If
    End If
End Function

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
        <div class="messageBlock" style="margin-top:20px; margin-bottom:20px;">
            <div class="forMessage" id="spanJyokenMessage" style="width:810px; text-align:center;"><% Response.Write afGetMessage(aplngResultCode) %></div>
        </div>
        <input type="hidden" id="hidMeisaiSearchResult_registLayer" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub

%>
