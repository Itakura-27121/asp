<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : ※下記のみ使用可能です(Rev 20.5.28時点)※
'*              : meisai_Ajax_WorkerList.asp
'*              : meisai_Ajax_Calendar.asp
'*              : meisai_Ajax_Nippou.asp
'*              : 
'*              : ※必要であれば追加してください※
'*  更新履歴    : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'*              : Rev 20.5.28  No.112  テストデータ作成自動化 by 力久
'*              : Rev 22.2.2 【保守対応】 No.327 新勤怠2018利用で勤怠ポータルから旧勤怠の勤怠入力に遷移制御追加(help-7454) by tamura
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

Function afSelectKintaiMaster(ByVal vlngKigyoCd, ByVal vlngTenpoCd, ByRef rKintaiMaster())
'************************************************************************
'*  関数名      : Function afSelectKintaiMaster
'*  機能概要    : 勤怠マスタ情報取得処理
'*  引数        : ByVal vlngKigyoCd         : 企業CD(IN)
'*              : ByVal vlngTenpoCd         : 店舗CD(IN)
'*              : ByRef rKintaiMaster       : 勤怠情報(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.5.28  No.112  テストデータ作成自動化 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    
    afSelectKintaiMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT 勤怠.企業CD "
    xSql = xSql & "      , 勤怠.時間表示方法 "
    xSql = xSql & " FROM M_店舗 AS 店舗 WITH (NOLOCK) "
    xSql = xSql & "   LEFT JOIN M_企業修正 AS 企業修正 WITH (NOLOCK) "
    xSql = xSql & "     ON 企業修正.企業CD = 店舗.FCｵｰﾅｰ企業CD "
    xSql = xSql & "    AND 企業修正.FC店舗設定 = 1 "
    xSql = xSql & "  INNER JOIN M_勤怠基本 AS 勤怠 WITH (NOLOCK) "
    xSql = xSql & "     ON 勤怠.企業CD = ISNULL(企業修正.企業CD, 店舗.企業CD)  "
    xSql = xSql & "  WHERE 店舗.企業CD = ?  "
    xSql = xSql & "    AND 店舗.店舗CD = ?  "
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD, Numeric(8, 0)
    Call xParameterList.AddNumeric(vlngTenpoCd, 4, 0)   '店舗CD, Numeric(4, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rKintaiMaster, "afSelectKintaiMaster(default_vbsfunction.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        afSelectKintaiMaster = True
    Case Else
        'SQL_NG
        Call csOutputLogTxt(err.number, "afSelectKintaiMaster(default_vbsfunction.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
    End Select
    Set xParameterList = Nothing

End Function
    
Function afGetKigyoCdFromTenpoIndex(rKigyoCD, rTenpoCD)
'************************************************************************
'*  関数名　　: Function afGetKigyoCdFromTenpoIndex()
'*  機能概要　: 店舗INDEXから企業CDの取得
'*  引数　　　: rKigyoCD	: 取得の企業CD
'*		　　　: rTenpoCD	: 取得の店舗CD
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 「meisai_Ajax_Calendar.asp」から移植
'*  更新履歴  : Rev 12.9.4 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx

	afGetKigyoCdFromTenpoIndex = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "", apstrSelKigyoCd, apstrTenpoIndexCsv)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
	Case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afGetKigyoCdFromTenpoIndex(default_vbsfunction.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	End Select
		
	rKigyoCD = xData(0,0)
	rTenpoCD = xData(1,0)
	
	afGetKigyoCdFromTenpoIndex = True

End Function

Function afGetKintaiUseKubunMax(ByRef rlngKintaiUseKubun)
'************************************************************************
'*  関数名      : Function afGetKintaiUseKubunMax
'*  機能概要    : 対象全企業店舗 最大勤怠使用区分を取得
'*  引数        : ByRef rlngKintaiUseKubun  : 勤怠使用区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*              : Rev 22.2.2 【保守対応】 No.327 新勤怠2018利用で勤怠ポータルから旧勤怠の勤怠入力に遷移制御追加(help-7454) by tamura
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xResultCode
    
    afGetKintaiUseKubunMax = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " MAX(勤怠使用区分)"
    xSql = xSql & " FROM M_勤怠基本 WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS("
	xSql = xSql & " SELECT 企業CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "", apstrSelKigyoCd, apstrTenpoIndexCsv)
	xSql = xSql & "       ) WK_選択店舗"
	xSql = xSql & "  WHERE WK_選択店舗.企業CD=M_勤怠基本.企業CD "
    xSql = xSql & " )"

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rlngKintaiUseKubun, "afGetKintaiUseKubunMax(default_vbsfunction.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetKintaiUseKubunMax = True
    Case SQL_DATA_NONE
        afGetKintaiUseKubunMax = True
    Case Else
        'SQL_NG
        Call csOutputLogTxt(err.number, "afGetKintaiUseKubunMax(default_vbsfunction.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
    End Select
    Set xParameterList = Nothing

End Function
%>
