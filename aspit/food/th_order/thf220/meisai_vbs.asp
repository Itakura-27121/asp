<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintDisplayCount			'表示件数
    Dim apintSort	                '表示順(1:実行日時降順,2:実行日時昇順)
	Dim apdateTaishoKikanFrom		'対象期間(From)
	Dim apdateTaishoKikanTo			'対象期間(To)

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
	
	'--------------------------------------------------
	'【prototype】変数初期化処理
	'--------------------------------------------------
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT   '表示件数
	apintSort	                = P_CON_SORT_DESC           '表示順
	apdateTaishoKikanFrom		= cfSetDatetime()           '対象期間(From)
	apdateTaishoKikanTo			= cfSetDatetime()           '対象期間(To)
    Call csCollectOperationLog("初期表示")
	'--------------------------------------------------
	'発注基本マスタ情報を取得
	'--------------------------------------------------
    If Not afGetM_HatchuControl() Then
        Exit Sub
    End If

End Sub

Function afGetM_HatchuControl()
'************************************************************************
'*  関数名      : afGetM_HatchuControl
'*  機能概要    : 発注基本マスタ情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.7.2  No.18_027 「使用日」項目の追加対応 by 松尾
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xTempTable()
	Dim xResultCode

    afGetM_HatchuControl = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    使用日利用区分 "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_発注ｺﾝﾄﾛｰﾙ AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apintUseDateUseKubun, "afGetM_HatchuControl(meisai_vbs.asp)",apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetM_HatchuControl = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = P_CON_DEFAULT_ERRCD_M_HATCHUCONTROL_NODATA
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function
%>
