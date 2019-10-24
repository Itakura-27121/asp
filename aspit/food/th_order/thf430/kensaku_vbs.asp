<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xObjVbsOrder
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
    '--------------------------------------------------
    '画面の使用可否判定
    '--------------------------------------------------
    If Not afValidateUseTHF430() Then
        Exit Sub
    End If
    
    
    '--------------------------------------------------
    'マスタ情報の取得
    '--------------------------------------------------
    '発注想定日の取得（M_ｺﾝﾄﾛｰﾙ）
    Set xObjVbsOrder = New vbs_order_cpt
    Call xObjVbsOrder.SetRequiredItem(agstrLogName, agblnDebugMode)
    apstrReqHatchuSoteibi = xObjVbsOrder.cfGetHatchuSoteibi()
    Set xObjVbsOrder = Nothing
    If apstrReqHatchuSoteibi = "" Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    apstrKitenDay = apstrReqHatchuSoteibi
    
    '表示順リストの取得
    If Not afGetSortOrderList(apSortOrderDBResult) Then
        Exit Sub
    End If
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngResultCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngResultCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '発注分類リストの存在チェック
    If Not cfIsExistHacchuBunruiHacchuList_Param(cfIIf(apblnIsTenpo, aplngLogonTenpoCd, ""), "0", "1", "0", "0", agblnDebugMode) Then
        aplngResultCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    '仕入先リストの存在チェック
    If Not cfIsExistShiiresaki_thf020_TenpoShitei_List_Param(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI, apstrReqWorkCreateDateTime_THF100, apintReqTenpoCD, apstrKitenDay, agblnDebugMode) Then
        aplngResultCode = P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE
        Exit Sub
    End If
    
    '大分類リストの存在チェック
    If Not cfIsExistShokuzaiDaiBunruiList_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngResultCode = P_CON_RESULT_CODE_DAIBUNRUI_MASTER_NONE
        Exit Sub
    End If
    
    '--------------------------------------------------
    '現在時刻の取得（DBサーバの時刻）
    '--------------------------------------------------
    If Not afGetServerDateTime(apstrServerDateTime) Then
        Exit Sub
    End If
    
End Sub

Function afValidateUseTHF430()
'************************************************************************
'*  関数名      : Function afValidateUseTHF430
'*  機能概要    : 画面の使用可否判定
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidateUseTHF430 = False
    
    Set xParameterList = New ParameterList
    'SQL文(使用可否判定)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [ｿﾌﾒﾘ使用ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afValidateUseTHF430(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If CLng(xDBResult.FirstData) = 1 Then
            'OK
        Else
            aplngResultCode = P_CON_RESULT_CODE_NOT_USE_SOFT_MERIT
        End If
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afValidateUseTHF430(kensaku_vbs.asp)", "DATA_NONE:" & xSql)
        aplngResultCode = P_CON_RESULT_CODE_HACCCHU_CONTROL_MASTER_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    xParameterList.Clear()
    
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        'SQL文(部門有無判定)
        xSql = ""
        xSql = xSql & "SELECT * FROM [M_部門] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
        
        Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidateUseTHF430(kensaku_vbs.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            'NG
            aplngResultCode = P_CON_RESULT_CODE_EXISTS_BUMON
        Case SQL_DATA_NONE
            'OK
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
        End Select
    End If
    xParameterList.Clear()
    
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        'SQL文(発注書兼納品書番号管理有無判定)
        xSql = ""
        xSql = xSql & "SELECT * FROM [M_発注書兼納品書番号管理] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
        
        Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidateUseTHF430(kensaku_vbs.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            'OK
            afValidateUseTHF430 = True
        Case SQL_DATA_NONE
            'NG
            aplngResultCode = P_CON_RESULT_CODE_HN_NUMBER_KANRI_NONE
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
        End Select
    End If
    Set xParameterList = Nothing
    
End Function

Function afGetSortOrderList(ByRef rDBResult)
'************************************************************************
'*  関数名      : Function afGetSortOrderList
'*  機能概要    : 表示順リストの取得
'*  引数        : ByRef rDBResult : 表示順リストのDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetSortOrderList = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [表示順CD]"
    xSql = xSql & ",[表示順名称]"
    xSql = xSql & " FROM [MNT_発注入力表示順] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] IN (0, ?)"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [企業CD] DESC"
    xSql = xSql & ",[表示順CD]"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
    
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afGetSortOrderList(kensaku_vbs.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS
        afGetSortOrderList = True
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetSortOrderList(kensaku_vbs.asp)", "DATA_NONE")
        aplngResultCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        If rDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetServerDateTime(ByRef rstrServerDateTime)
'************************************************************************
'*  関数名      : Function afGetServerDateTime
'*  機能概要    : 現在時刻の取得（DBサーバの時刻）
'*  引数        : ByRef rstrServerDateTime : 現在時刻(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetServerDateTime = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT Replace(CONVERT(VARCHAR, GETDATE(), 120),'-','/') AS 現在時刻"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetServerDateTime(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrServerDateTime = CStr(xDBResult.FirstData)
        afGetServerDateTime = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function
%>
