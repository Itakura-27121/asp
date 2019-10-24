<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Control.asp
'*	機能概要		: 勤怠データダウンロード：初期画面
'*	備考			:
'*  更新履歴		: Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.10.24 No.16_018 アマノタイムプロ連携(表示モードの定数化) by 藤本
'************************************************************************
Dim xDispMode
Dim xIsExist

'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfValidateSessionConnection() Then
	Response.End()
End If

'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
If Not(apblnDegugMode) Then
	Call csCheckUseFunction(SESSION("PROCID"))
End If
    
'--------------------------------------------------
' 処理モード設定
'--------------------------------------------------
xDispMode = P_CON_DISP_MODE_INITIAL
'前画面からの引継値が存在する場合は取得
If Trim(CStr(Request("hidDispMode"))) <> "" Then
    xDispMode = CLng(Trim(CStr(Request("hidDispMode"))))
End If

'データ存在有無取得
xIsExist = afIsExistKyuyoRenkeiDLPattern()

Call asOutputDebugModeLogMessage("afIsExistKyuyoRenkeiDLPattern(default_Control.asp):xDispMode=" & xDispMode & ", xIsExist=" & xIsExist)

If xDispMode = P_CON_DISP_MODE_DL_JOKEN Or (xDispMode = P_CON_DISP_MODE_INITIAL And xIsExist) Then
	'勤怠データダウンロード
	apstrTitle = "勤怠データダウンロード"
	%>
	<!--#INCLUDE FILE="../tbf200/download_default.asp"-->
	<%
ElseIf xDispMode = P_CON_DISP_MODE_PATTERN_SETTING Or (xDispMode = P_CON_DISP_MODE_INITIAL And Not(xIsExist)) Then
	'勤怠データパターン設定
	apstrTitle = "勤怠データパターン設定"
	%>
	<!--#INCLUDE FILE="../tbf200/pattern_default.asp"-->
	<%
Else
	'勤怠データ変換表設定
	apstrTitle = "勤怠データ変換表設定"
	%>
	<!--#INCLUDE FILE="../tbf200/convert_default.asp"-->
	<%
End If


Function afIsExistKyuyoRenkeiDLPattern()
'************************************************************************
'*	関数名			: Function afIsExistKyuyoRenkeiDLPattern
'*	機能概要		: パターン設定有無の取得
'*	引数			: なし
'*	戻り値			: True:パターン設定有、False:それ以外（異常時含む）
'*	備考			:
'*  更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xValue
Dim xSql
Dim xResultCode
	
	afIsExistKyuyoRenkeiDLPattern = False
	
	'SQL文
	xSql = "SELECT * FROM MT_給与連携DLﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = 0"
	xSql = xSql & " OR (MT_給与連携DLﾊﾟﾀｰﾝ.企業CD = " & Session("WK_ComCd")
	If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
		xSql = xSql & " AND ("
		xSql = xSql &    " (MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 0)"
		xSql = xSql & " OR (MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 1 AND MT_給与連携DLﾊﾟﾀｰﾝ.店舗CD = " & Session("WK_BrcCd") & ")"
		xSql = xSql & " OR (MT_給与連携DLﾊﾟﾀｰﾝ.DL対象 = 2 AND MT_給与連携DLﾊﾟﾀｰﾝ.特定ﾕｰｻﾞID = '" & Session("LogonID") & "')"
		xSql = xSql & ")"
	End If
	xSql = xSql & ")"
	
	xStr = "SELECT"
	xStr = xStr & " 'X'"
	xStr = xStr & " WHERE EXISTS ("
	xStr = xStr & xSql
	xStr = xStr & " )"
	
    'データベース接続
	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		Exit Function
	End If

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xValue, "afIsExistKyuyoRenkeiDLPattern(default_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

    Call cfCloseDatabase
	
	afIsExistKyuyoRenkeiDLPattern = True
	
End Function
%>
