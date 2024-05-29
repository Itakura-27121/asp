<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************


    '--------------------------------------------------
    ' 初期表示制御処理
    '--------------------------------------------------
    Call asInitialize_IsDisplayCommandButton()

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apstrKigyoCodeFrom          = ""
    apstrKigyoCodeTo            = ""
    aplngKigyoCodeShiteiMethod  = G_CON_SHITEI_METHOD_VALUE
    apstrKigyoName              = ""
    aplngKigyoNameShiteiMethod  = G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
    aplngSettingMethod          = P_CON_SETTING_ALLSETTING
    apblnPrecedence             = false

    aplngResultCode         = G_CON_RESULT_CODE_SUCCESSFUL
    
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '起点日を取得
    If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, agblnDebugMode)) Then
        aplngResultCode = P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE
        Exit Sub
    End If
    
    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Shiiresaki(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, aplngTenpoKbn, apstrKitenDay, agblnDebugMode) Then
        aplngResultCode = P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        Exit sub
    End If

    
End Sub

Sub asInitialize_IsDisplayCommandButton()
'************************************************************************
'*  関数名      : Sub asInitialize_IsDisplayCommandButton()
'*  機能概要    : コマンドボタン表示判断処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************

    'DB接続
    If Not cfConnectDatabase Then
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If

    If Not afCheckExistJishaKanriCodeUseFlg() Then
        Call cfCloseDatabase
        Exit Sub
    End If

    If Not afSelectJishaKanriCodeRecordCount() Then
        Call cfCloseDatabase
        Exit Sub
    End If   
        
    'DB接続解除
    Call cfCloseDatabase

End Sub
    
Function afCheckExistJishaKanriCodeUseFlg()
'************************************************************************
'*  関数名      : Function afCheckExistJishaKanriCodeUseFlg
'*  機能概要    : 自社管理コードを使用する企業設定の存在可否を判断
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afCheckExistJishaKanriCodeUseFlg = False
    apblnExistJishaKanriCodeUseKbn = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & "FROM [M_取引設定] WITH (NOLOCK) "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "AND [自社管理コード使用フラグ] = 1"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   '仕入先CD, numeric(8, 0)

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afCheckExistJishaKanriCodeUseFlg(kensaku_vbs.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apblnExistJishaKanriCodeUseKbn = True
    Case SQL_DATA_NONE
        apblnExistJishaKanriCodeUseKbn = False
    Case Else
        'SQL_NG
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    afCheckExistJishaKanriCodeUseFlg = True

    Set xParameterList = Nothing

End Function

Function afSelectJishaKanriCodeRecordCount()
'************************************************************************
'*  関数名      : Function afSelectJishaKanriCodeRecordCount
'*  機能概要    : 自社管理コードのレコード数を確認
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    apintJishaKanriCodeRecordCount = 0
    afSelectJishaKanriCodeRecordCount = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT COUNT(*) "
    xSql = xSql & "FROM [M_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   '仕入先CD, numeric(8, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apintJishaKanriCodeRecordCount, "afGetShiiresakiEigyousyoCount(kensakuAjax_registLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apintJishaKanriCodeRecordCount = CLng(apintJishaKanriCodeRecordCount) 
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    afSelectJishaKanriCodeRecordCount = True

    Set xParameterList = Nothing

End Function

%>
