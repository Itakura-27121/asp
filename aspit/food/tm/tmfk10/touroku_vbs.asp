<!-- touroku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : touroku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

Sub asInitialize_Touroku()
'************************************************************************
'*  関数名      : Function asInitialize_Touroku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apdateUpdateDateFrom        = ""
    apdateUpdateDateTo          = cfFormatDateYMD(Now)
    apdateRangeDateFrom         = cfFormatDateYMD(Now)
    aplngRangeDateDays          = cfGetDaysInMonth(Now) 'システム日の月末日付'
    aplngDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    apblnIsError                = False
    
    
    
End Sub
%>
