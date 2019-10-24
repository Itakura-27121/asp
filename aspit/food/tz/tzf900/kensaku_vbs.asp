<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrAnkenNum_NenFrom       = ""
    apstrAnkenNum_BangoFrom     = ""
    apstrAnkenNum_NenTo         = ""
    apstrAnkenNum_BangoTo       = "" 
    aplngAnkenKanriCodeMethod   = G_CON_SHITEI_METHOD_VALUE
    apstrKintoneID              = ""
    apstrAnkenName              = ""
    apstrTantoName              = ""
    apblnKaihatuOnly            = True
    apblnKetugouOnly            = ""
    apblnTestOnly               = ""
    apblnHonbanOnly             = ""
    aplngPageHoukou             = 0
    aplngRcdNumber              = 0
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = False
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '管理_案件マスタの存在チェック
    If Not asIsExistKanriAnken_Param() Then
        Exit Sub
    End If  
End Sub

Function asIsExistKanriAnken_Param()
'************************************************************************
'*  関数名      : Function asIsExistKanriAnken_Param
'*  機能概要    : 管理_案件マスタの存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    asIsExistKanriAnken_Param = False
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "if object_id('管理_案件マスタ') is not null"
    xSql = xSql & " select 1 "
    xSql = xSql & "else "
    xSql = xSql & "	select 0 "

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, ("asIsExistKanriAnken_Param.asp(kensaku_vbs.asp)"))
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If CLng(xDBResult.FirstData) = 0 Then
            aplngResultCode = P_CON_RESULT_CODE_ANKEN_MASTER_NONE
        End If
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    asIsExistKanriAnken_Param = True    

End Function 
%>
