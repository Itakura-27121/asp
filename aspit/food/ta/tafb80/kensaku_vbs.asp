<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apstrCodeFrom               = ""
    apstrCodeTo                 = ""
    apstrCode                   = ""
    aplngCodeMethod             = G_CON_SHITEI_METHOD_VALUE
    apdateErrorDateFrom         = cfFormatDateYMD(Now)
    apdateErrorDateTo           = cfFormatDateYMD(Now)
    aplngProcessStatus          = P_CON_PROCESS_STATUS_NOT_PROCESS
    aplngOutputOrder            = P_CON_OUTPUT_ORDER_ERROR_DATE
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apPrevMonthDate             = Left(cfFormatDateTime_YYYYMMDDHHMMSS(DateAdd("m", -1, Now)),8)
    apblnIsError                = False
    
    
End Sub
%>
