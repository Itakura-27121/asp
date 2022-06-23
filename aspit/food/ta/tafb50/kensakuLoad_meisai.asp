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
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'*              : Rev 22.6.22  V2A9-392【保守対応】取消レシート照会で検索実行時エラーとなる不具合（help-7690） by 大隈
'************************************************************************
    
    '---------------------------------------------------
    '       変数宣言
    '---------------------------------------------------
    Dim agSearchTenpo
    Dim agSearchTenpoCD
    Dim agstrHeader
    Dim agReceiptDataList
    Dim agMaxPage
    Dim agKigyoName
    Dim agSearchDateFrom
    Dim agSearchDateTo
    Dim agKigyoCD
    Dim agGetsudoFrom
    Dim agGetsudoTo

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
    apstrDateType               = apRequestDataMap.GetStr("rdoDateType")
    apstrDateKikan              = apRequestDataMap.GetStr("rdoDateKikan")
    apstrTenpoDispNo            = apRequestDataMap.GetStr("lngTenpo")
    apstrTantoushaCodeFrom      = apRequestDataMap.GetStr("strTantoushaCodeFrom")
    apstrTantoushaCodeTo        = apRequestDataMap.GetStr("strTantoushaCodeTo")
    apstrTantoushaCode          = apRequestDataMap.GetStr("strTantoushaCode")
    aplngTantoushaCodeMethod    = apRequestDataMap.GetLng("lngTantoushaCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrTantoushaName          = apRequestDataMap.GetStr("strTantoushaName")
    apdateUpdateDateFrom        = apRequestDataMap.GetStr("dateUpdateDateFrom")
    apdateUpdateDateTo          = apRequestDataMap.GetStr("dateUpdateDateTo")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngDispOrder              = apRequestDataMap.GetLng("rdoDispOrder", P_CON_DISP_ORDER_URIAGE)
    aplngReason                 = apRequestDataMap.GetLng("rdoReason", P_CON_REASON_ALL)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    aplngGatsudoFlg             = apRequestDataMap.GetStr("idSelect_Common_GatsudoFlg")
    aplngKessanDay              = apRequestDataMap.GetStr("idSelect_Common_KessanDay")
    apchkKbn_Handy_Menu         = apRequestDataMap.GetStr("chkTaishouTorikeshi_1")
    apchkKbn_POS_Menu           = apRequestDataMap.GetStr("chkTaishouTorikeshi_2")
    apchkKbn_Before_Kaikei      = apRequestDataMap.GetStr("chkTaishouTorikeshi_3")
    apchkKbn_After_Kaikei       = apRequestDataMap.GetStr("chkTaishouTorikeshi_4")
    agSearchTenpo               = apRequestDataMap.GetLng("hidSearchTenpo", 0)
    agKigyoCD                   = apRequestDataMap.GetStr("lngKigyo")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
        aplngCurrentPage = 1
    Else
        aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    End If
    aplngFcMode = CLng(Right(SESSION("PROCID"),1))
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
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Or aplngResultCode = G_CON_RESULT_CODE_NO_DATA Then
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
    Dim xTargetDateFrom
    Dim xTargetDateTo
    Dim xDummyDate
    Dim xArray
    Dim xIdx

    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    '検索日付を取得
    If apstrDateType = P_CON_DATE_TYPE_NENDO Then
        xTargetDateFrom = Left(apdateUpdateDateFrom,7)
        xTargetDateTo = Left(apdateUpdateDateTo,7)
        Call csGetGetudoDate(xTargetDateFrom,aplngKessanDay,aplngGatsudoFlg,agSearchDateFrom,xDummyDate)
        Call csGetGetudoDate(xTargetDateTo,aplngKessanDay,aplngGatsudoFlg,xDummyDate,agSearchDateTo)
    ElseIf apstrDateType = P_CON_DATE_TYPE_GATSUDO Then
        xTargetDateFrom = Left(apdateUpdateDateFrom,7)
        xTargetDateTo = Left(apdateUpdateDateTo,7)
        If apstrDateKikan = P_CON_DATE_KIKAN_SINGLE Then
            Call csGetGetudoDate(xTargetDateFrom,aplngKessanDay,aplngGatsudoFlg,agSearchDateFrom,agSearchDateTo)
        Else
            Call csGetGetudoDate(xTargetDateFrom,aplngKessanDay,aplngGatsudoFlg,agSearchDateFrom,xDummyDate)
            Call csGetGetudoDate(xTargetDateTo,aplngKessanDay,aplngGatsudoFlg,xDummyDate,agSearchDateTo)
        End If
    Else
        If apstrDateKikan = P_CON_DATE_KIKAN_SINGLE Then
            agSearchDateFrom = apdateUpdateDateFrom
            agSearchDateTo = apdateUpdateDateFrom
        Else
            agSearchDateFrom = apdateUpdateDateFrom
            agSearchDateTo = apdateUpdateDateTo
        End If
    End If

    '店舗セレクト取得
    If Not afGetTenpoName(apstrTenpoDispNo, agSearchDateFrom, agSearchDateTo) Then
        Exit Sub
    End If

    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        If Not afGetKigyoName()  Then
            Exit Sub
        End If
    End If
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetReceiptDataList(agSearchDateFrom, agSearchDateTo) Then
        Exit Sub
    End If

    If agReceiptDataList.RecordCnt = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Function afGetTenpoName(ByVal vstrTenpoIndex, ByVal vstrDateFrom, ByVal vstrDateTo)
'************************************************************************
'*	関数名			: Function afGetTenpoName
'*	機能概要		: 店舗名リストの取得処理
'*	引数			: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vstrDateFrom        :検索日時From(IN)
'*					: ByVal vstrDateTo          :検索日時To(IN)
'*					: ByRef rListTbl            ：リストデータ(OUT)
'*					: ByRef rListCnt            ：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 16.2.4 新規作成 by 力久
'************************************************************************
	Dim xSql
    Dim xDBResult
    Dim xParameterList
    Dim xArray
    Dim xIdx
    Dim xWhereFirstFlg
    Dim xSqlTargetTableHF
    Dim xTorikeshiKbnWhereFirstFlg

	afGetTenpoName = False

    xWhereFirstFlg = True
    xTorikeshiKbnWhereFirstFlg = True

    xSqlTargetTableHF = cfGetJissekiDataSubQuery("A_取消レシートHF", vstrDateFrom, vstrDateTo, aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, aplngLogonKigyoCd, agSearchTenpo,"",agblnDebugMode )

	'SQL文
    Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " TMP_店舗.表示順"
	xSql = xSql & ",TMP_店舗.店舗名称"
	xSql = xSql & ",TMP_店舗.企業CD"
	xSql = xSql & " FROM ("

    xSql = xSql & "  SELECT "
    xSql = xSql & "   表示企業CD AS 企業CD "
    xSql = xSql & "   , 表示店舗CD AS 店舗CD "
    xSql = xSql & "   , 表示順 "
    xSql = xSql & "   , 表示名称 AS 店舗名称 "
    xSql = xSql & "   , 表示店舗区分 AS 店舗区分 "
    Select Case CStr(aplngFcMode)
		Case "0"
			xSql = xSql & "  FROM MT_店舗選択表示 AS TMP_店舗選択表示"
		Case "1"
			xSql = xSql & "  FROM MT_店舗選択表示_See AS TMP_店舗選択表示"
		Case "2"
			xSql = xSql & "  FROM MT_店舗選択表示_Sor AS TMP_店舗選択表示"
		Case "3"
			xSql = xSql & "  FROM MT_店舗選択表示_Svr AS TMP_店舗選択表示"
	End Select

    xSql = xSql & "  WHERE "
    xSql = xSql & "   TMP_店舗選択表示.ﾛｸﾞｵﾝ企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) 'ログオン企業CD
    xSql = xSql & "   AND TMP_店舗選択表示.表示店舗区分 = 0 "
    xSql = xSql & "   AND ( "
    xSql = xSql & "    表示切替日 >= ? "
    Call xParameterList.AddVarchar(apstrKitenDay, 19) '基点日
    xSql = xSql & "    OR EXISTS ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "     FROM "
    xSql = xSql & "      A_取消ﾚｼｰﾄHF "
    xSql = xSql & "     INNER JOIN A_取消ﾚｼｰﾄMF "
    xSql = xSql & "      ON A_取消ﾚｼｰﾄHF.企業CD = A_取消ﾚｼｰﾄMF.企業CD "
    xSql = xSql & "      AND A_取消ﾚｼｰﾄHF.店舗CD = A_取消ﾚｼｰﾄMF.店舗CD "
    xSql = xSql & "      AND A_取消ﾚｼｰﾄHF.売上日 = A_取消ﾚｼｰﾄMF.売上日 "
    xSql = xSql & "      AND A_取消ﾚｼｰﾄHF.ﾚｼﾞNo = A_取消ﾚｼｰﾄMF.ﾚｼﾞNo "
    xSql = xSql & "      AND A_取消ﾚｼｰﾄHF.会計日時 = A_取消ﾚｼｰﾄMF.会計日時 "
    xSql = xSql & "     WHERE "
    xSql = xSql & "      A_取消ﾚｼｰﾄHF.企業CD = TMP_店舗選択表示.表示企業CD "
    xSql = xSql & "      AND A_取消ﾚｼｰﾄHF.店舗CD = TMP_店舗選択表示.表示店舗CD "
    
    xSql = xSql & "     AND A_取消レシートHF.売上日 BETWEEN ? AND ? "
    Call xParameterList.AddVarchar(vstrDateFrom, 19) '検索日付From, varchar(19)
    Call xParameterList.AddVarchar(vstrDateTo, 19) '検索日付To, varchar(19)
    Select Case aplngTantoushaCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrTantoushaCodeFrom <> "" Then
            xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞ担当者CD = ? "
            Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrTantoushaCode <> "" Then
            xArray = Split(apstrTantoushaCode, vbLf)
            xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞ担当者CD IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 8)
            Next
            xSql = xSql & ")"
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrTantoushaCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, A_取消レシートHF.ﾚｼﾞ担当者CD) LIKE ?"
            Call xParameterList.AddVarchar(apstrTantoushaCodeFrom & "%", 9) 'numeric(8, 0)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrTantoushaCodeFrom <> "" Then
            xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者CD >= ?"
            Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
        End If
        If apstrTantoushaCodeTo <> "" Then
            xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者CD <= ?"
            Call xParameterList.AddVarchar(apstrTantoushaCodeTo, 8)      '担当者CD, numeric(8, 0)
        End If        
    End Select
    If apstrTantoushaName <> "" Then
        xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者名 LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrTantoushaName & "%", 20) '担当者名, varchar(20)
    End If
    If aplngReason = P_CON_REASON_EXIST Then
        xSql = xSql & " AND ( A_取消レシートHF.理由 IS NOT NULL"
        xSql = xSql & " AND A_取消レシートHF.理由 <> '' ) "
    ElseIf aplngReason = P_CON_REASON_NOT_EXIST Then
        xSql = xSql & " AND ( A_取消レシートHF.理由 IS NULL"
        xSql = xSql & " OR A_取消レシートHF.理由 = '' ) "
    End If
    xSql = xSql & "         AND ( "
    If apchkKbn_Before_Kaikei = "1" Then
        xSql = xSql & "         A_取消レシートHF.取消区分 = " & P_CON_BEFORE_KAIKEI
        xTorikeshiKbnWhereFirstFlg = False
    End If
    If apchkKbn_After_Kaikei = "1" Then
        If Not (xTorikeshiKbnWhereFirstFlg) Then
            xSql = xSql & " OR "
        End If
        xSql = xSql & "             A_取消レシートHF.取消区分 = " & P_CON_AFTER_KAIKEI    
        xTorikeshiKbnWhereFirstFlg = False
    End If
    If apchkKbn_Handy_Menu = "1" Then  
        If Not (xTorikeshiKbnWhereFirstFlg) Then
            xSql = xSql & " OR "
        End If
        xSql = xSql & "             A_取消レシートMF.ﾒﾆｭｰ取消区分 = " & P_CON_MENU_TORIKESHI_HANDY  
        xTorikeshiKbnWhereFirstFlg = False
    End If
    If apchkKbn_POS_Menu = "1" Then
        If Not (xTorikeshiKbnWhereFirstFlg) Then
            xSql = xSql & " OR "
        End If
        xSql = xSql & "             A_取消レシートMF.ﾒﾆｭｰ取消区分 = " & P_CON_MENU_TORIKESHI_POS
    End If    
    xSql = xSql & "         ) "

    xSql = xSql & "    ) "
    xSql = xSql & "   ) "
	xSql = xSql & ") AS TMP_店舗"
	If (aplngFcMode = 0 And (apstrWkComType = CON_TENPO)) Then
		xSql = xSql & " WHERE TMP_店舗.店舗CD = ?"
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)
        xWhereFirstFlg = False
	Else
		If InStr(vstrTenpoIndex,"0") = 0 Then
            If vstrTenpoIndex <> "" Then
                xArray = Split(vstrTenpoIndex, ",")
                xSql = xSql & " WHERE TMP_店舗.表示順 IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)
                Next
                xSql = xSql & ")"
                xWhereFirstFlg = False
            End If
		End IF
	End If
    If agKigyoCD <> "0" And agKigyoCD <> "" Then
        If Not (xWhereFirstFlg) Then
		    xSql = xSql & " And "
        Else
		    xSql = xSql & " WHERE "
        End If
		xSql = xSql & " TMP_店舗.企業CD = ?"
        Call xParameterList.AddNumeric(agKigyoCD, 8, 0)
    End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " TMP_店舗.表示順"

    Set apArrSelTenpo = cfSelectArrayData(xSql, xParameterList, "afGetTenpoName(kensakuLoad_meisai.asp)")

    Select Case apArrSelTenpo.Code
    Case SQL_SUCCESS
        If agSearchTenpo = 0 Then
            agSearchTenpo = apArrSelTenpo.RecordTbl(0,0)
            apstrSelectKigyoCD = apArrSelTenpo.RecordTbl(2,0)
        Else
            For xIdx = 0 To UBound(apArrSelTenpo.RecordTbl, 2)
                If CLng(agSearchTenpo) = CLng(apArrSelTenpo.RecordTbl(0,xIdx)) Then
                    apstrSelectKigyoCD = apArrSelTenpo.RecordTbl(2,xIdx)
                    Exit For
                End If
            Next
        End If
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Call csOutputSqlLogError_Param("afGetTenpoName(kensakuLoad_meisai.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        If apArrSelTenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
    Set xParameterList = Nothing
	afGetTenpoName = True
	
End Function

Function afGetKigyoName()
'************************************************************************
'*	関数名			: Function afGetKigyoName
'*	機能概要		: 企業名称取得
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 16.2.4 新規作成 by 力久
'************************************************************************
	Dim xSql
    Dim xDBResult
    Dim xParameterList

	afGetKigyoName = False

	'SQL文
    Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " 企業略称"
	xSql = xSql & " FROM M_企業"
	xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(apstrSelectKigyoCD, 8, 0) '企業CD

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetKigyoName(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        agKigyoName = cfTryCStr(xDBResult.FirstData)
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Call csWriteErrorLog("afGetMenuWorkDataCount(kensakuLoad_menu_meisai.asp)", "DATA_NONE")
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
	afGetKigyoName = True
	
End Function

Function afGetReceiptDataList(ByVal vstrDateFrom, ByVal vstrDateTo)
'************************************************************************
'*	関数名			: Function afGetReceiptDataList
'*	機能概要		: 店舗名リストの取得処理
'*	引数			: ByRef rListTbl        :リストデータ(OUT)
'*					: ByRef rListCnt        :検索結果レコード数(OUT)
'*					: ByVal vstrDateFrom    ：検索日時From
'*					: ByVal vstrDateTo      ：検索日時To
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 16.2.4 新規作成 by 力久
'************************************************************************
	Dim xSql
    Dim xResultCode
    Dim xParameterList
    Dim xArray
    Dim xIdx
    Dim xSqlDispOrder
    Dim xSqlTargetTableHF
    Dim xSqlTargetTableMF

	afGetReceiptDataList = False

    agSearchTenpoCD = cfGetTenpoCd_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", apstrSelectKigyoCD, agSearchTenpo, agblnDebugMode)

    Select Case aplngDispOrder
    Case P_CON_DISP_ORDER_URIAGE
        xSqlDispOrder = "   抽出取消レシートHF.売上日"
        xSqlDispOrder = xSqlDispOrder & "   , 抽出取消レシートHF.会計日時"
    Case P_CON_DISP_ORDER_TANTOUSHA
        xSqlDispOrder = "   抽出取消レシートHF.ﾚｼﾞ担当者CD"
        xSqlDispOrder = xSqlDispOrder & "   , 抽出取消レシートHF.会計日時"
    Case P_CON_DISP_ORDER_RECEIPT_NO
        xSqlDispOrder = "   抽出取消レシートHF.ﾚｼｰﾄNo"
    End Select

    xSqlTargetTableHF = cfGetJissekiDataSubQuery("A_取消レシートHF", vstrDateFrom, vstrDateTo, aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrSelectKigyoCD, agSearchTenpo,"",False )
    xSqlTargetTableMF = cfGetJissekiDataSubQuery("A_取消レシートMF", vstrDateFrom, vstrDateTo, aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrSelectKigyoCD, agSearchTenpo,"",False )

	'SQL文
    Set xParameterList = New ParameterList
    xSql = " SELECT"
    xSql = xSql & " *"
    xSql = xSql & " FROM ("
    xSql = xSql & "    SELECT"
    xSql = xSql & "   ROW_NUMBER() OVER "
    xSql = xSql & "   (ORDER BY"
    xSql = xSql & xSqlDispOrder
    xSql = xSql & "   ) AS 行番号"
    xSql = xSql & "   ,抽出取消レシートHF.企業CD"
    xSql = xSql & "   , 抽出取消レシートHF.店舗CD"
    xSql = xSql & "   , 抽出取消レシートHF.売上日"
    xSql = xSql & "   , 抽出取消レシートHF.ﾚｼﾞNo"
    xSql = xSql & "   , 抽出取消レシートHF.会計日時"

    xSql = xSql & "   , 抽出取消レシートHF.ﾚｼｰﾄNo"
    xSql = xSql & "   , M_企業.企業名称"
    xSql = xSql & "   , M_店舗.店舗名称"
    xSql = xSql & "   , 抽出取消レシートHF.取消元ﾚｼｰﾄNo"
    xSql = xSql & "   , CASE 抽出取消レシートHF.取消区分"
    xSql = xSql & "     WHEN 1 THEN 'ﾒﾆｭｰ取消'"
    xSql = xSql & "     WHEN 2 THEN '会計前一括取消'"
    xSql = xSql & "     WHEN 3 THEN '会計後一括取消'"
    xSql = xSql & "     WHEN 4 THEN '一括取消復旧'"
    xSql = xSql & "     ELSE '売上区分変更'"
    xSql = xSql & "     END AS 取消項目"
    xSql = xSql & "   , 抽出取消レシートHF.ﾚｼﾞ担当者CD"
    xSql = xSql & "   , 抽出取消レシートHF.ﾚｼﾞ担当者名"
    xSql = xSql & "   , 抽出取消レシートHF.取消金額"
    xSql = xSql & "   , 抽出取消レシートHF.理由"
    xSql = xSql & "   , 抽出取消レシートHF.取消区分"
    '--------------------------------------------------------
    ' 対象テーブル
    '--------------------------------------------------------
    xSql = xSql & " FROM"
    xSql = xSql & "   ("
    '--------------------------------------------------------
    ' 会計前一括取消
    '--------------------------------------------------------
    If apchkKbn_Before_Kaikei = "1" Then
        xSql = xSql & "     ("
        xSql = xSql & "       SELECT"
        xSql = xSql & "         *"
        xSql = xSql & "       FROM " & xSqlTargetTableHF
        xSql = xSql & "   WHERE"
        xSql = xSql & "     A_取消レシートHF.企業CD = ?"
        Call xParameterList.AddNumeric(apstrSelectKigyoCD, 8, 0) '企業CD
        xSql = xSql & "     AND A_取消レシートHF.店舗CD = ?"
        Call xParameterList.AddNumeric(agSearchTenpoCD, 4, 0) '店舗CD
        xSql = xSql & "     AND A_取消レシートHF.売上日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(vstrDateFrom, 19) '検索日付From, varchar(19)
        Call xParameterList.AddVarchar(vstrDateTo, 19) '検索日付To, varchar(19)
        Select Case aplngTantoushaCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞ担当者CD = ? "
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrTantoushaCode <> "" Then
                xArray = Split(apstrTantoushaCode, vbLf)
                xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞ担当者CD IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 8)
                Next
                xSql = xSql & ")"
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND CONVERT(Varchar, A_取消レシートHF.ﾚｼﾞ担当者CD) LIKE ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom & "%", 9) 'numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者CD >= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
            End If
            If apstrTantoushaCodeTo <> "" Then
                xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者CD <= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeTo, 8)      '担当者CD, numeric(8, 0)
            End If        
        End Select
        If apstrTantoushaName <> "" Then
            xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者名 LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrTantoushaName & "%", 20) '担当者名, varchar(20)
        End If
    If aplngReason = P_CON_REASON_EXIST Then
        xSql = xSql & " AND ( A_取消レシートHF.理由 IS NOT NULL"
        xSql = xSql & " AND A_取消レシートHF.理由 <> '' ) "
    ElseIf aplngReason = P_CON_REASON_NOT_EXIST Then
        xSql = xSql & " AND ( A_取消レシートHF.理由 IS NULL"
        xSql = xSql & " OR A_取消レシートHF.理由 = '' ) "
    End If
        xSql = xSql & "         AND A_取消レシートHF.取消区分 = " & P_CON_BEFORE_KAIKEI
        xSql = xSql & "     )"
    End If
    If ((apchkKbn_After_Kaikei & apchkKbn_Handy_Menu & apchkKbn_POS_Menu) <> "000") And (apchkKbn_Before_Kaikei = "1") Then
        xSql = xSql & "     UNION "
    End If
    '--------------------------------------------------------
    ' 会計後一括取消
    '--------------------------------------------------------
    If apchkKbn_After_Kaikei = "1" Then
        xSql = xSql & "       (SELECT"
        xSql = xSql & "         *"
        xSql = xSql & "       FROM " & xSqlTargetTableHF
        xSql = xSql & "   WHERE"
        xSql = xSql & "     A_取消レシートHF.企業CD = ?"
        Call xParameterList.AddNumeric(apstrSelectKigyoCD, 8, 0) '企業CD
        xSql = xSql & "     AND A_取消レシートHF.店舗CD = ?"
        Call xParameterList.AddNumeric(agSearchTenpoCD, 4, 0) '店舗CD
        xSql = xSql & "     AND A_取消レシートHF.売上日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(vstrDateFrom, 19) '検索日付From, varchar(19)
        Call xParameterList.AddVarchar(vstrDateTo, 19) '検索日付To, varchar(19)

        Select Case aplngTantoushaCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞ担当者CD LIKE ? "
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrTantoushaCode <> "" Then
                xArray = Split(apstrTantoushaCode, vbLf)
                xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞ担当者CD IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 8)
                Next
                xSql = xSql & ")"
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND CONVERT(Varchar, A_取消レシートHF.ﾚｼﾞ担当者CD) LIKE ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom & "%", 9) 'numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者CD >= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
            End If
            If apstrTantoushaCodeTo <> "" Then
                xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者CD <= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeTo, 8)      '担当者CD, numeric(8, 0)
            End If        
        End Select
        If apstrTantoushaName <> "" Then
            xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者名 LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrTantoushaName & "%", 20) '担当者名, varchar(20)
        End If
        If aplngReason = P_CON_REASON_EXIST Then
            xSql = xSql & " AND ( A_取消レシートHF.理由 IS NOT NULL"
            xSql = xSql & " AND A_取消レシートHF.理由 <> '' ) "
        ElseIf aplngReason = P_CON_REASON_NOT_EXIST Then
            xSql = xSql & " AND ( A_取消レシートHF.理由 IS NULL"
            xSql = xSql & " OR A_取消レシートHF.理由 = '' ) "
        End If
        xSql = xSql & "         AND A_取消レシートHF.取消区分 = " & P_CON_AFTER_KAIKEI
        xSql = xSql & "     )"
        xSql = xSql & "     UNION ("
        xSql = xSql & "       SELECT"
        xSql = xSql & "         *"
        xSql = xSql & "       FROM " & xSqlTargetTableHF
        xSql = xSql & "       WHERE"
        xSql = xSql & "         ( A_取消レシートHF.取消区分 = " & P_CON_ALL_TORIKESHI
        xSql = xSql & "         AND EXISTS ("
        xSql = xSql & "           SELECT"
        xSql = xSql & "             'X'"
        xSql = xSql & "           FROM " & Trim(xSqlTargetTableHF) &"_取消元" '同ﾃｰﾌﾞﾙでの比較を行う際に、共通関数では同じエイリアスがつくため
        xSql = xSql & "   WHERE"
        xSql = xSql & "     A_取消レシートHF.企業CD = A_取消レシートHF_取消元.企業CD"  
        xSql = xSql & "     AND A_取消レシートHF.店舗CD = A_取消レシートHF_取消元.店舗CD"
        xSql = xSql & "     AND A_取消レシートHF.売上日 = A_取消レシートHF_取消元.売上日"
        xSql = xSql & "     AND A_取消レシートHF.ﾚｼﾞNo = A_取消レシートHF_取消元.ﾚｼﾞNo"
        xSql = xSql & "     AND A_取消レシートHF.取消元ﾚｼｰﾄNo = A_取消レシートHF_取消元.ﾚｼｰﾄNo"
        xSql = xSql & "     AND A_取消レシートHF_取消元.企業CD = ?"
        Call xParameterList.AddNumeric(apstrSelectKigyoCD, 8, 0) '企業CD
        xSql = xSql & "     AND A_取消レシートHF_取消元.店舗CD = ?"
        Call xParameterList.AddNumeric(agSearchTenpoCD, 4, 0) '店舗CD
        xSql = xSql & "     AND A_取消レシートHF_取消元.売上日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(vstrDateFrom, 19) '検索日付From, varchar(19)
        Call xParameterList.AddVarchar(vstrDateTo, 19) '検索日付To, varchar(19)

        Select Case aplngTantoushaCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & "	  AND A_取消レシートHF_取消元.ﾚｼﾞ担当者CD = ? "
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrTantoushaCode <> "" Then
                xArray = Split(apstrTantoushaCode, vbLf)
                xSql = xSql & "	  AND A_取消レシートHF_取消元.ﾚｼﾞ担当者CD IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 8)
                Next
                xSql = xSql & ")"
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND CONVERT(Varchar, A_取消レシートHF_取消元.ﾚｼﾞ担当者CD) LIKE ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom & "%", 9) 'numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND A_取消レシートHF_取消元.ﾚｼﾞ担当者CD >= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
            End If
            If apstrTantoushaCodeTo <> "" Then
                xSql = xSql & " AND A_取消レシートHF_取消元.ﾚｼﾞ担当者CD <= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeTo, 8)      '担当者CD, numeric(8, 0)
            End If        
        End Select
        If apstrTantoushaName <> "" Then
            xSql = xSql & " AND A_取消レシートHF_取消元.ﾚｼﾞ担当者名 LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrTantoushaName & "%", 20) '担当者名, varchar(20)
        End If
        If aplngReason = P_CON_REASON_EXIST Then
            xSql = xSql & " AND ( A_取消レシートHF_取消元.理由 IS NOT NULL"
            xSql = xSql & " AND A_取消レシートHF_取消元.理由 <> '' ) "
        ElseIf aplngReason = P_CON_REASON_NOT_EXIST Then
            xSql = xSql & " AND ( A_取消レシートHF_取消元.理由 IS NULL"
            xSql = xSql & " OR A_取消レシートHF_取消元.理由 = '' ) "
        End If
        xSql = xSql & "             AND A_取消レシートHF_取消元.取消区分 = " & P_CON_AFTER_KAIKEI
        xSql = xSql & "         )"
        xSql = xSql & "     )"
        xSql = xSql & "     OR "
        xSql = xSql & "         ( A_取消レシートHF.取消区分 = " & P_CON_CHANGE_URIAGE_KBN
        xSql = xSql & "         AND EXISTS ("
        xSql = xSql & "           SELECT"
        xSql = xSql & "             'X'"
        xSql = xSql & "           FROM " & Trim(xSqlTargetTableHF) &"_取消元" '同ﾃｰﾌﾞﾙでの比較を行う際に、共通関数では同じエイリアスがつくため
        xSql = xSql & "   WHERE"
        xSql = xSql & "     A_取消レシートHF.企業CD = A_取消レシートHF_取消元.企業CD"  
        xSql = xSql & "     AND A_取消レシートHF.店舗CD = A_取消レシートHF_取消元.店舗CD"
        xSql = xSql & "     AND A_取消レシートHF.売上日 = A_取消レシートHF_取消元.売上日"
        xSql = xSql & "     AND A_取消レシートHF.ﾚｼﾞNo = A_取消レシートHF_取消元.ﾚｼﾞNo"
        xSql = xSql & "     AND A_取消レシートHF.取消元ﾚｼｰﾄNo = A_取消レシートHF_取消元.取消元ﾚｼｰﾄNo"
        xSql = xSql & "     AND A_取消レシートHF_取消元.企業CD = ?"
        Call xParameterList.AddNumeric(apstrSelectKigyoCD, 8, 0) '企業CD
        xSql = xSql & "     AND A_取消レシートHF_取消元.店舗CD = ?"
        Call xParameterList.AddNumeric(agSearchTenpoCD, 4, 0) '店舗CD
        xSql = xSql & "     AND A_取消レシートHF_取消元.売上日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(vstrDateFrom, 19) '検索日付From, varchar(19)
        Call xParameterList.AddVarchar(vstrDateTo, 19) '検索日付To, varchar(19)

        Select Case aplngTantoushaCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & "	  AND A_取消レシートHF_取消元.ﾚｼﾞ担当者CD = ? "
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrTantoushaCode <> "" Then
                xArray = Split(apstrTantoushaCode, vbLf)
                xSql = xSql & "	  AND A_取消レシートHF_取消元.ﾚｼﾞ担当者CD IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 8)
                Next
                xSql = xSql & ")"
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND CONVERT(Varchar, A_取消レシートHF_取消元.ﾚｼﾞ担当者CD) LIKE ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom & "%", 9) 'numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND A_取消レシートHF_取消元.ﾚｼﾞ担当者CD >= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
            End If
            If apstrTantoushaCodeTo <> "" Then
                xSql = xSql & " AND A_取消レシートHF_取消元.ﾚｼﾞ担当者CD <= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeTo, 8)      '担当者CD, numeric(8, 0)
            End If        
        End Select
        If apstrTantoushaName <> "" Then
            xSql = xSql & " AND A_取消レシートHF_取消元.ﾚｼﾞ担当者名 LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrTantoushaName & "%", 20) '担当者名, varchar(20)
        End If
        If aplngReason = P_CON_REASON_EXIST Then
            xSql = xSql & " AND ( A_取消レシートHF_取消元.理由 IS NOT NULL"
            xSql = xSql & " AND A_取消レシートHF_取消元.理由 <> '' ) "
        ElseIf aplngReason = P_CON_REASON_NOT_EXIST Then
            xSql = xSql & " AND ( A_取消レシートHF_取消元.理由 IS NULL"
            xSql = xSql & " OR A_取消レシートHF_取消元.理由 = '' ) "
        End If
        xSql = xSql & "             AND A_取消レシートHF_取消元.取消区分 = " & P_CON_AFTER_KAIKEI
        xSql = xSql & "         )"
        xSql = xSql & "     )"

        xSql = xSql & "   )"

    End If
    If (apchkKbn_Handy_Menu & apchkKbn_POS_Menu) <> "00" And (apchkKbn_After_Kaikei = "1")  Then
        xSql = xSql & "     UNION "
    End If
    '--------------------------------------------------------
    ' ﾊﾝﾃﾞｨﾒﾆｭｰ取消
    '--------------------------------------------------------
    If apchkKbn_Handy_Menu = "1" Then
        xSql = xSql & "       (SELECT"
        xSql = xSql & "         *"
        xSql = xSql & "       FROM " & xSqlTargetTableHF
        xSql = xSql & "   WHERE"
        xSql = xSql & "     A_取消レシートHF.企業CD = ?"
        Call xParameterList.AddNumeric(apstrSelectKigyoCD, 8, 0) '企業CD
        xSql = xSql & "     AND A_取消レシートHF.店舗CD = ?"
        Call xParameterList.AddNumeric(agSearchTenpoCD, 4, 0) '店舗CD
        xSql = xSql & "     AND A_取消レシートHF.売上日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(vstrDateFrom, 19) '検索日付From, varchar(19)
        Call xParameterList.AddVarchar(vstrDateTo, 19) '検索日付To, varchar(19)

        Select Case aplngTantoushaCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞ担当者CD = ? "
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrTantoushaCode <> "" Then
                xArray = Split(apstrTantoushaCode, vbLf)
                xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞ担当者CD IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 8)
                Next
                xSql = xSql & ")"
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND CONVERT(Varchar, A_取消レシートHF.ﾚｼﾞ担当者CD) LIKE ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom & "%", 9) 'numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者CD >= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    '担当者CD, numeric(8, 0)
            End If
            If apstrTantoushaCodeTo <> "" Then
                xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者CD <= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeTo, 8)      '担当者CD, numeric(8, 0)
            End If        
        End Select
        If apstrTantoushaName <> "" Then
            xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者名 LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrTantoushaName & "%", 20) '担当者名, varchar(20)
        End If
        If aplngReason = P_CON_REASON_EXIST Then
            xSql = xSql & " AND ( A_取消レシートHF.理由 IS NOT NULL"
            xSql = xSql & " AND A_取消レシートHF.理由 <> '' ) "
        ElseIf aplngReason = P_CON_REASON_NOT_EXIST Then
            xSql = xSql & " AND ( A_取消レシートHF.理由 IS NULL"
            xSql = xSql & " OR A_取消レシートHF.理由 = '' ) "
        End If
        xSql = xSql & "         AND A_取消レシートHF.取消区分 IN (" & P_CON_MENU_TORIKESHI & ", " & P_CON_CHANGE_URIAGE_KBN & ")"
        xSql = xSql & "         AND EXISTS ("
        xSql = xSql & "           SELECT"
        xSql = xSql & "             'X'"
        xSql = xSql & "           FROM " & xSqlTargetTableMF
        xSql = xSql & "           WHERE"
        xSql = xSql & "             A_取消レシートMF.企業CD = A_取消レシートHF.企業CD"
        xSql = xSql & "             AND A_取消レシートMF.店舗CD = A_取消レシートHF.店舗CD"
        xSql = xSql & "             AND A_取消レシートMF.売上日 = A_取消レシートHF.売上日"
        xSql = xSql & "             AND A_取消レシートMF.ﾚｼﾞNo = A_取消レシートHF.ﾚｼﾞNo"
        xSql = xSql & "             AND A_取消レシートMF.会計日時 = A_取消レシートHF.会計日時"
        xSql = xSql & "             AND A_取消レシートMF.ﾚｼｰﾄNo = A_取消レシートHF.ﾚｼｰﾄNo"
        xSql = xSql & "             AND A_取消レシートMF.ﾒﾆｭｰ取消区分 = " & P_CON_MENU_TORIKESHI_HANDY
        xSql = xSql & "         ) "
        xSql = xSql & "     )"
    End If
    If (apchkKbn_POS_Menu) <> "0" And (apchkKbn_Handy_Menu = "1") Then
        xSql = xSql & "     UNION "
    End If
    '--------------------------------------------------------
    ' POSﾒﾆｭｰ取消
    '--------------------------------------------------------
    If apchkKbn_POS_Menu = "1" Then
        xSql = xSql & "       (SELECT"
        xSql = xSql & "         *"
        xSql = xSql & "       FROM " & xSqlTargetTableHF
        xSql = xSql & "   WHERE"
        xSql = xSql & "     A_取消レシートHF.企業CD = ?"
        Call xParameterList.AddNumeric(apstrSelectKigyoCD, 8, 0) '企業CD
        xSql = xSql & "     AND A_取消レシートHF.店舗CD = ?"
        Call xParameterList.AddNumeric(agSearchTenpoCD, 4, 0) '店舗CD
        xSql = xSql & "     AND A_取消レシートHF.売上日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(vstrDateFrom, 19) '検索日付From, varchar(19)
        Call xParameterList.AddVarchar(vstrDateTo, 19) '検索日付To, varchar(19)

        Select Case aplngTantoushaCodeMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞ担当者CD = ? "
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    'プロトタイプCD, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrTantoushaCode <> "" Then
                xArray = Split(apstrTantoushaCode, vbLf)
                xSql = xSql & "	  AND A_取消レシートHF.ﾚｼﾞ担当者CD IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 8)
                Next
                xSql = xSql & ")"
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND CONVERT(Varchar, A_取消レシートHF.ﾚｼﾞ担当者CD) LIKE ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom & "%", 9) 'numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrTantoushaCodeFrom <> "" Then
                xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者CD >= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeFrom, 8)    'プロトタイプCD, numeric(8, 0)
            End If
            If apstrTantoushaCodeTo <> "" Then
                xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者CD <= ?"
                Call xParameterList.AddVarchar(apstrTantoushaCodeTo, 8)      'プロトタイプCD, numeric(8, 0)
            End If        
        End Select
        If apstrTantoushaName <> "" Then
            xSql = xSql & " AND A_取消レシートHF.ﾚｼﾞ担当者名 LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrTantoushaName & "%", 20) '担当者名, varchar(20)
        End If
        If aplngReason = P_CON_REASON_EXIST Then
            xSql = xSql & " AND ( A_取消レシートHF.理由 IS NOT NULL"
            xSql = xSql & " AND A_取消レシートHF.理由 <> '' ) "
        ElseIf aplngReason = P_CON_REASON_NOT_EXIST Then
            xSql = xSql & " AND ( A_取消レシートHF.理由 IS NULL"
            xSql = xSql & " OR A_取消レシートHF.理由 = '' ) "
        End If
        xSql = xSql & "         AND A_取消レシートHF.取消区分 IN (" & P_CON_MENU_TORIKESHI & ", " & P_CON_CHANGE_URIAGE_KBN & ")"
        xSql = xSql & "         AND EXISTS ("
        xSql = xSql & "           SELECT"
        xSql = xSql & "             'X'"
        xSql = xSql & "           FROM " & xSqlTargetTableMF
        xSql = xSql & "           WHERE"
        xSql = xSql & "             A_取消レシートMF.企業CD = A_取消レシートHF.企業CD"
        xSql = xSql & "             AND A_取消レシートMF.店舗CD = A_取消レシートHF.店舗CD"
        xSql = xSql & "             AND A_取消レシートMF.売上日 = A_取消レシートHF.売上日"
        xSql = xSql & "             AND A_取消レシートMF.ﾚｼﾞNo = A_取消レシートHF.ﾚｼﾞNo"
        xSql = xSql & "             AND A_取消レシートMF.会計日時 = A_取消レシートHF.会計日時"
        xSql = xSql & "             AND A_取消レシートMF.ﾚｼｰﾄNo = A_取消レシートHF.ﾚｼｰﾄNo"
        xSql = xSql & "             AND A_取消レシートMF.ﾒﾆｭｰ取消区分 = " & P_CON_MENU_TORIKESHI_POS
        xSql = xSql & "         )"
        xSql = xSql & "     )"
    End If
    xSql = xSql & "   ) 抽出取消レシートHF"

    xSql = xSql & "   INNER JOIN M_企業"
    xSql = xSql & "     ON 抽出取消レシートHF.企業CD = M_企業.企業CD"
    xSql = xSql & "   INNER JOIN M_店舗"
    xSql = xSql & "     ON 抽出取消レシートHF.企業CD = M_店舗.企業CD"
    xSql = xSql & "     AND 抽出取消レシートHF.店舗CD = M_店舗.店舗CD"
    xSql = xSql & "   LEFT JOIN " & xSqlTargetTableMF
    xSql = xSql & "     ON 抽出取消レシートHF.企業CD = A_取消レシートMF.企業CD"
    xSql = xSql & "     AND 抽出取消レシートHF.店舗CD = A_取消レシートMF.店舗CD"
    xSql = xSql & "     AND 抽出取消レシートHF.売上日 = A_取消レシートMF.売上日"
    xSql = xSql & "     AND 抽出取消レシートHF.ﾚｼﾞNo = A_取消レシートMF.ﾚｼﾞNo"
    xSql = xSql & "     AND 抽出取消レシートHF.会計日時 = A_取消レシートMF.会計日時"
    xSql = xSql & "     AND 抽出取消レシートHF.ﾚｼｰﾄNo = A_取消レシートMF.ﾚｼｰﾄNo"
    '--------------------------------------------------------
    ' 集約項目
    '--------------------------------------------------------
    xSql = xSql & " GROUP BY"
    xSql = xSql & "   抽出取消レシートHF.企業CD"
    xSql = xSql & "   , 抽出取消レシートHF.店舗CD"
    xSql = xSql & "   , 抽出取消レシートHF.売上日"
    xSql = xSql & "   , 抽出取消レシートHF.ﾚｼﾞNo"
    xSql = xSql & "   , 抽出取消レシートHF.会計日時"
    xSql = xSql & "   , 抽出取消レシートHF.ﾚｼｰﾄNo"
    xSql = xSql & "   , M_企業.企業名称"
    xSql = xSql & "   , M_店舗.店舗名称"
    xSql = xSql & "   , 抽出取消レシートHF.取消元ﾚｼｰﾄNo"
    xSql = xSql & "   , 抽出取消レシートHF.取消区分"
    xSql = xSql & "   , 抽出取消レシートHF.ﾚｼﾞ担当者CD"
    xSql = xSql & "   , 抽出取消レシートHF.ﾚｼﾞ担当者名"
    xSql = xSql & "   , 抽出取消レシートHF.取消金額"
    xSql = xSql & "   , 抽出取消レシートHF.理由"
    '--------------------------------------------------------
    ' 出力順
    '--------------------------------------------------------
    xSql = xSql & " ) TBL_抽出取消レシート"
    xSql = xSql & " ORDER BY"
    xSql = xSql & "   行番号"

    Set agReceiptDataList = cfSelectArrayData(xSql, xParameterList, "afGetReceiptDataList(kensakuLoad_meisai.asp)")
    Select Case agReceiptDataList.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If agReceiptDataList.IsSystemRetryPossible()  Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
    Set xParameterList = Nothing
	afGetReceiptDataList = True
	
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
        '検索ボタン押下時
%>
        <div style="padding-top:15px;">
            <% Call asCreateHtml_MeisaiSearch_KensakuJouken() %>
        </div> 
<%
        If aplngResultCode = G_CON_RESULT_CODE_NO_DATA Then %>
            <div class="messageBlock" style="margin-top:20px; margin-bottom:20px;">
                <div class="forMessage" id="spanJyokenMessage" style="width:810px; text-align:center;">検索データはありませんでした。<br><br><% cwStr(P_CON_MSG_WARNING_POS_MODEL) %></div>
            </div>
            <input type="hidden"    id="lngMeisaiDisplayCount"  value="<% cwStr(aplngDisplayCount) %>"/>
        <% Else %>
            <div id="divResult_MeisaiSearch">
            <% Call asCreateHtml_MeisaiSearch_Result() %>
            </div>
            <%
        End If
%>
        <% Call asCreateHtml_MeisaiSearch_Hidden() %>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_KensakuJouken()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_KensakuJouken()
'*  機能概要    : 検索条件HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    Dim xblnBackBtn
    Dim xblnNextBtn
    Dim xKigyoLabel

    If apstrDateType = P_CON_DATE_TYPE_NENDO Then
        agstrHeader = Left(cfFormatDateNengappi(apdateUpdateDateFrom), 8) & "度 ～ " & Left(cfFormatDateNengappi(apdateUpdateDateTo), 8) & "度　　"
        agstrHeader = agstrHeader & cfFormatDateNengappi(agSearchDateFrom) & afGetWeekDay(agSearchDateFrom) & " ～ " & cfFormatDateNengappi(agSearchDateTo) & afGetWeekDay(agSearchDateTo)
    ElseIf apstrDateType = P_CON_DATE_TYPE_GATSUDO Then
        If apstrDateKikan = P_CON_DATE_KIKAN_SINGLE or Left(apdateUpdateDateFrom,7) = Left(apdateUpdateDateTo,7) Then
            agGetsudoFrom = Left(apdateUpdateDateFrom,8)&"01"
            agstrHeader = Left(cfFormatDateNengappi(agGetsudoFrom), 8) & "度　　"
        Else
            agGetsudoFrom = Left(apdateUpdateDateFrom,8)&"01"
            agGetsudoTo = Left(apdateUpdateDateTo, 8)&"01"
            agstrHeader = Left(cfFormatDateNengappi(agGetsudoFrom), 8) & "度 ～ " & Left(cfFormatDateNengappi(agGetsudoTo), 8) & "度　　"
        End If
        agstrHeader = agstrHeader & cfFormatDateNengappi(agSearchDateFrom) & afGetWeekDay(agSearchDateFrom) & " ～ " & cfFormatDateNengappi(agSearchDateTo) & afGetWeekDay(agSearchDateTo)
    Else
        If apstrDateKikan = P_CON_DATE_KIKAN_SINGLE or apdateUpdateDateFrom = apdateUpdateDateTo Then
            agstrHeader = cfFormatDateNengappi(agSearchDateFrom) & afGetWeekDay(agSearchDateFrom)
        Else
            agstrHeader = cfFormatDateNengappi(agSearchDateFrom) & afGetWeekDay(agSearchDateFrom) & " ～ " & cfFormatDateNengappi(agSearchDateTo) & afGetWeekDay(agSearchDateTo)
        End If
    End If
        
    xblnBackBtn = "visible"
    xblnNextBtn = "visible"
    If CLng(agSearchTenpo) = CLng(apArrSelTenpo.RecordTbl(0,0)) Then
        xblnBackBtn = "hidden"
    End If
    If CLng(agSearchTenpo) = CLng(apArrSelTenpo.RecordTbl(0,apArrSelTenpo.RecordCnt-1)) Then
        xblnNextBtn = "hidden"
    End If

    If aplngFcMode = G_CON_FC_MODE_SEE Then
        xKigyoLabel = "企業名(R)"
    ElseIf aplngFcMode = G_CON_FC_MODE_SER Then
        xKigyoLabel = "企業名(E)"
    Else
        xKigyoLabel = ""
    End If

%>
<table>
	  <tr>
	<%If Request("hidShuturyoku") <> "1" And Cstr(Session("Wk_ComType")) <> CON_TENPO Then %>
	    <td align="left" width="10px">
	      <img src="<%cwStr(G_CON_IMG_BTN_SUB_PREV_DATA)%>" align="left" id="imgPrevPage" alt="前のデータ"
	           onclick="asReDisplay_Meisai_ChangeTenpo_PreProcess(2);" align="left" style="visibility:<% cwStr(xblnBackBtn) %>;cursor:pointer;" />
	    </td>
	    <td width="155px">&nbsp;</td>
	    <td align="left">
	      <img src="<%cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA)%>"  align="left" id="imgNextPage" alt="次のデータ"
	           onclick="asReDisplay_Meisai_ChangeTenpo_PreProcess(3);" align="left" style="visibility:<% cwStr(xblnNextBtn) %>;cursor:pointer;" />
	    </td>
	<% End If %>
	 </tr>	
</table>
<div class="clearfix" style="padding-bottom:10px;padding-top:10px;">
    <div class="divKensakuJyoken left" style="width:805px;margin : 5px;">
		<table>
			<tr>
				<td width="60px">対象日</td>
				<td>：&nbsp;&nbsp;</td>
				<td><%cwStr(agstrHeader)%></td>
			</tr>
			<% If Cstr(aplngFcMode) = "1" or Cstr(aplngFcMode) = "2" Then %>
			<tr>
				<td width="60px"><%cwStr(xKigyoLabel)%></td>
				<td>：&nbsp;&nbsp;</td>
				<td><%cwStr(agKigyoName)%></td>
				</td>
			</tr>
			<%end if%>
		<% If Cstr(Session("Wk_ComType")) <> CON_TENPO Then %>
			<tr>
				<td width="60px">店舗名</td>
				<td>：&nbsp;&nbsp;</td>
                <td>
			    <%	If apArrSelTenpo.RecordCnt > 1 Then %>
				    <select size="1" id="selMeisaiTenpo" name="selMeisaiTenpo" style="WIDTH:250px" onchange="asReDisplay_Meisai_ChangeTenpo_PreProcess(1)">
					    <% Call csMakeTblList(apArrSelTenpo.RecordTbl, apArrSelTenpo.RecordCnt, 0, 1, agSearchTenpo) %>
				    </select>
			    <%	Else %>
				    <%cwStr(apArrSelTenpo.RecordTbl(1, 0)) %>
				    <input type="hidden" id="selMeisaiTenpo" value="<% cwStr(agSearchTenpo) %>" />
			    <%	End If %>
			    </td>
			</tr>
		<%End If%>

		</table>
    </div>
</div>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xIdx
    
    ' 総ページ数
    agMaxPage = (agReceiptDataList.RecordCnt + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If agReceiptDataList.RecordCnt > 0 And aplngCurrentPage < agMaxPage Then
        xVisibleBtnNext = "visible"
    End If

    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
%>
    <table id="tblPageButtons">
    <tr>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
             onclick="asReDisplay_Meisai_ChangePage_PreProcess(this);" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
             onclick="asReDisplay_Meisai_ChangePage_PreProcess(this);" />
        </td>
        <td width="140px" class="cell_right">
            <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_Meisai_ChangePage_PreProcess(this);">
            <% If agReceiptDataList.RecordCnt > 0 Then %>
            <%  For xIdx = 1 To agMaxPage %>
              <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
            <%  Next %>
            <% Else %>
                <option value="0" selected>0</option>
            <% End If %>
            </select>
            /<% cwStr(agMaxPage) %>ページ
        </td>
        <td width="60px" class="cell_left">
            （<% cwStr(agReceiptDataList.RecordCnt) %>件）
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
             onclick="asReDisplay_Meisai_ChangePage_PreProcess(this);" />
        </td>
        <td width="45px">
            <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
             onclick="asReDisplay_Meisai_ChangePage_PreProcess(this);" />
        </td>
        <td width="140px" class="cell_right" style="padding-right: 10px">
            表示件数
            <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_Meisai_ChangePage_PreProcess(this);">
            <% For xIdx = 0 To UBound(aparrMaxCount) %>
                <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
            <% Next %>
            </select>
            件
        </td>
    </tr>
    </table>
    <div style="padding-top:10px;padding-bottom:5px;"><span class="forMessage"><% cwStr(P_CON_MSG_WARNING_POS_MODEL) %></span></div>
    <table class="tbl_radius tbl_shadow tbl_border">

<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If agReceiptDataList.RecordCnt > 0 Then
    For xIdx = xlngRecordFrom - 1 To xlngRecordTo - 1
        If xIdx < agReceiptDataList.RecordCnt Then
            Call asCreateHtml_MeisaiSearch_TableField(xIdx)
        Else
            Exit For
        End If
    Next
End If
%>
</table>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
<tr>

    <td class="common_search_cell_header cell_center" width="90px" nowrap>売上日</td>
    <td class="common_search_cell_header cell_center" width="90px" nowrap>レシートNo</td>
    <td class="common_search_cell_header cell_center" width="90px" nowrap>元レシートNo</td>
    <td class="common_search_cell_header cell_center" width="150px" nowrap>会計日時</td>
    <td class="common_search_cell_header cell_center" width="90px" nowrap>操作内容</td>
    <td class="common_search_cell_header cell_center" width="90px" nowrap>レジ担当者</td>
    <td class="common_search_cell_header cell_center" width="90px" nowrap>取消金額</td>
    <td class="common_search_cell_header cell_center" width="170px" nowrap>理由</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************

        'レシート明細データリスト
    Const X_CON_ROW_NUM                   = 0   '行番号
    Const X_CON_KIGYO_CD                  = 1   '企業CD
    Const X_CON_TENPO_CD                  = 2   '店舗CD
    Const X_CON_URIAGEBI                  = 3   '売上日
    Const X_CON_REGISTER_NO               = 4   'ﾚｼﾞNo
    Const X_CON_KAIKEI_DATE               = 5   '会計日時
    Const X_CON_RECEIPT_NO                = 6   'ﾚｼｰﾄNo
    Const X_CON_BEFORE_RECEIPT_NO         = 9   '元ﾚｼｰﾄNo
    Const X_CON_CONTROL                   = 10  '取消区分
    Const X_CON_REGISTER_TANTOUSHA_CODE   = 11  'ﾚｼﾞ担当者CD
    Const X_CON_REGISTER_TANTOUSHA_NAME   = 12  'ﾚｼﾞ担当者名
    Const X_CON_TORIKESHI_KINGAKU         = 13  '取消金額
    Const X_CON_REASON                    = 14  '理由
    Const X_CON_TORIKESHI_KBN             = 15  '取消区分

    Dim xKingakuMinusClass
    Dim xstrReason
    If  CLng(agReceiptDataList.RecordTbl(X_CON_TORIKESHI_KINGAKU, vIdx)) < 0 Then
        xKingakuMinusClass = "MinusValue"
    Else
        xKingakuMinusClass = ""
    End If
    If LenB(agReceiptDataList.RecordTbl(X_CON_REASON, vIdx)) > 20 Then
        xstrReason = LeftB(agReceiptDataList.RecordTbl(X_CON_REASON, vIdx), 20) & "..."
    Else
        xstrReason = agReceiptDataList.RecordTbl(X_CON_REASON, vIdx)
    End If
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(agReceiptDataList.RecordTbl(X_CON_URIAGEBI, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" 
            onclick="asOpenPopupReceiptLayer('<% cwStr(apstrSelectKigyoCD)%>', '<% cwStr(agSearchTenpoCD)%>', 
            '<% cwStr(agReceiptDataList.RecordTbl(X_CON_URIAGEBI, vIdx))%>', '<% cwStr(agReceiptDataList.RecordTbl(X_CON_RECEIPT_NO, vIdx))%>', '<% cwStr(agReceiptDataList.RecordTbl(X_CON_TORIKESHI_KBN, vIdx)) %>', 
            '<% cwStr(aplngCurrentPage) %>', '<% cwStr(agReceiptDataList.RecordTbl(X_CON_KAIKEI_DATE, vIdx)) %>', '<% cwStr(agReceiptDataList.RecordTbl(X_CON_REGISTER_NO, vIdx)) %>')">
            <% cwStr(agReceiptDataList.RecordTbl(X_CON_RECEIPT_NO, vIdx)) %>
        </span>
    </td>
    <td class="cell_field cell_left" nowrap>
        <%
        '取消区分が「会計後一括取消」、「一括取消復旧」、「売上区分変更」の場合のみ取消レシートNo.を表示
        If CLng(agReceiptDataList.RecordTbl(X_CON_TORIKESHI_KBN, vIdx)) = P_CON_AFTER_KAIKEI       Or _
           CLng(agReceiptDataList.RecordTbl(X_CON_TORIKESHI_KBN, vIdx)) = P_CON_ALL_TORIKESHI      Or _
           CLng(agReceiptDataList.RecordTbl(X_CON_TORIKESHI_KBN, vIdx)) = P_CON_CHANGE_URIAGE_KBN     _
        Then
        %>
            <% cwStr(agReceiptDataList.RecordTbl(X_CON_BEFORE_RECEIPT_NO, vIdx)) %>
        <%
        End If 
        %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(agReceiptDataList.RecordTbl(X_CON_KAIKEI_DATE, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(agReceiptDataList.RecordTbl(X_CON_CONTROL, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <%
        If agReceiptDataList.RecordTbl(X_CON_REGISTER_TANTOUSHA_CODE, vIdx) <> "" Then
        %>
            （<% cwStr(agReceiptDataList.RecordTbl(X_CON_REGISTER_TANTOUSHA_CODE, vIdx)) %>）<% cwStr(agReceiptDataList.RecordTbl(X_CON_REGISTER_TANTOUSHA_NAME, vIdx)) %>
        <%
        End If
        %>
    </td>
    <td class="cell_field cell_right <% cwStr(xKingakuMinusClass) %>" nowrap>
        <% cwStr(cfFormatCommaNumber(agReceiptDataList.RecordTbl(X_CON_TORIKESHI_KINGAKU, vIdx), 0)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(xstrReason) %>
    </td>
</tr>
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

<input type="hidden"    id="hidMeisaiSearchResult"  value="0" />
<input type="hidden"    id="strWorkCreateDate"      value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden"    id="strSourceId"            value="'ReDisplay'"/>
<input type="hidden"    id="hidSearchTenpo"/>

<%
'ページ遷移時
%>
<input type="hidden"    id="hidCurrentPage"         value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden"    id="hidMaxPage"             value="<% cwStr(agMaxPage) %>" />

<% 
'検索ボタン押下時の条件    
 %>
<input type="hidden"    id="hidDateType"            value="<% cwStr(apstrDateType) %>" />
<input type="hidden"    id="hidDateKikan"           value="<% cwStr(apstrDateKikan) %>" />
<input type="hidden"    id="hidTenpoDispNo"         value="<% cwStr(apstrTenpoDispNo) %>" />
<input type="hidden"    id="hidTantoushaCodeFrom"   value="<% cwStr(apstrTantoushaCodeFrom) %>"/>
<input type="hidden"    id="hidTantoushaCodeTo"     value="<% cwStr(apstrTantoushaCodeTo) %>" />
<input type="hidden"    id="hidTantoushaCode"       value="<% cwStr(apstrTantoushaCode) %>" />
<input type="hidden"    id="hidTantoushaCodeMethod" value="<% cwStr(aplngTantoushaCodeMethod) %>" />
<input type="hidden"    id="hidTantoushaName"       value="<% cwStr(apstrTantoushaName) %>"/>
<input type="hidden"    id="hidDateFrom"            value="<% cwStr(apdateUpdateDateFrom) %>" />
<input type="hidden"    id="hidDateTo"              value="<% cwStr(apdateUpdateDateTo) %>" />
<input type="hidden"    id="hidDispOrder"           value="<% cwStr(aplngDispOrder) %>" />
<input type="hidden"    id="hidReasonKensaku"       value="<% cwStr(aplngReason) %>"/>
<input type="hidden"    id="hidDisplayCount"        value="<% cwStr(aplngDisplayCount) %>"/>
<input type="hidden"    id="hidSelTenpo"            value="<% cwStr(agSearchTenpo) %>"/>
<input type="hidden"    id="hidKbn_Before_Kaikei"   value="<% cwStr(apchkKbn_Before_Kaikei) %>" />
<input type="hidden"    id="hidKbn_After_Kaikei"    value="<% cwStr(apchkKbn_After_Kaikei) %>"/>
<input type="hidden"    id="hidKbn_Handy_Menu"      value="<% cwStr(apchkKbn_Handy_Menu) %>"/>
<input type="hidden"    id="hidKbn_POS_Menu"        value="<% cwStr(apchkKbn_POS_Menu) %>"/>

<%
'レシート情報レイヤ値引き継ぎ    
%>
<input type="hidden"    id="hidKigyoCD"/>
<input type="hidden"    id="hidTenpoCD"/>
<input type="hidden"    id="hidUriagebi"/>
<input type="hidden"    id="hidReceiptNo"/>
<input type="hidden"    id="hidKaikeiDate"/>
<input type="hidden"    id="hidRegisterNo"/>
<input type="hidden"    id="hidTorikeshiKbn"/>
<input type="hidden"    id="hidReceiptPage"/>
<input type="hidden"    id="hidTabMode"/>
<%  
End Sub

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
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub




%>
