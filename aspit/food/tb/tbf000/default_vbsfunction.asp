<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : ※meisai_Ajax_WorkerList.aspとmeisai_Ajax_Calendar.aspのみ使用可能です(Rev 18.7.5時点)
'*              : 必要であれば追加してください
'*  更新履歴    : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************

Function afGetKintaiUseKubun(ByVal vlngKigyoCd, ByRef rlngKintaiUseKubun)
'************************************************************************
'*  関数名      : Function afGetKintaiUseKubun
'*  機能概要    : 勤怠使用区分を取得
'*  引数        : ByVal vlngKigyoCd         : 企業CD(IN)
'*              : ByRef rlngKintaiUseKubun  : 勤怠使用区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xResultCode
    
    afGetKintaiUseKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 勤怠使用区分"
    xSql = xSql & " FROM M_勤怠基本 WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD, Numeric(8, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rlngKintaiUseKubun, "afGetKintaiUseKubun(default_vbsfunction.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetKintaiUseKubun = True
    Case SQL_DATA_NONE
        afGetKintaiUseKubun = True
    Case Else
        'SQL_NG
        Call csOutputLogTxt(err.number, "afGetTenpoCdFromIndex(meisai_Ajax_WorkerList.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
    End Select
    Set xParameterList = Nothing

End Function
%>
