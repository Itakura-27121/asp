<!-- convert_vbs.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名	: convert_html.asp
'*	機能概要	: 仕入データアップロード変換表設定
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************


Sub asInitialize_Convert()
'************************************************************************
'*	関数名		: Sub asPatternMain
'*	機能概要	: 変換表画面主処理
'*	引数		: 無し
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	
    Call csMonitorLog("convert_vbs.asp", "asInitialize_Convert:START")

    apIsDefaultPattern = Request("hidDefaultPattern")

	Select Case CStr(Request("hidConvertShoriMode"))
	Case CStr(P_CON_SHORI_TYPE_UPDATE)
		'更新
		Call asMainLogic_ConvertUpdate()
	Case CStr(P_CON_SHORI_TYPE_DELETE)
		'削除
		Call asMainLogic_ConvertDelete()
	Case Else
		'初期表示
		Call asMainLogic_ConvertInitialize()
	End Select
	
    Call csMonitorLog("convert_vbs.asp", "asInitialize_Convert:END" & vbCrLf)

End Sub


Sub asMainLogic_ConvertInitialize()
'************************************************************************
'*	関数名		: Sub asMainLogic_ConvertInitialize
'*	機能概要	: 初期表示時の処理
'*	引数		: 無し
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    Call csCollectOperationLog("変換表初期表示")
	If Not(afGetConvertData()) Then
		Exit Sub
	End If

End Sub

Sub asMainLogic_ConvertUpdate()
'************************************************************************
'*	関数名		: Sub asMainLogic_ConvertUpdate
'*	機能概要	: 更新時の処理
'*	引数		: 無し
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
    Call csCollectOperationLog("変換表更新")	
	objConn.BeginTrans
	
	If Not(afDeleteConvertData(1)) Then
		objConn.RollbackTrans
		Exit Sub
	End If	
	If Not(afInsertConvertData(1)) Then
		objConn.RollbackTrans
		Exit Sub
	End If
	If Not(afInsertConvertData(2)) Then
		objConn.RollbackTrans
		Exit Sub
	End If	
	objConn.CommitTrans
	
	'更新が終了しました。
	apstrMessage = MSG_INF003
	
End Sub

Sub asMainLogic_ConvertDelete()
'************************************************************************
'*	関数名		: Sub asMainLogic_ConvertDelete
'*	機能概要	: 削除時の処理
'*	引数		: 無し
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Call csCollectOperationLog("変換表削除")	
	objConn.BeginTrans
	
	If Not(afDeleteConvertData(1)) Then
		objConn.RollbackTrans
		Exit Sub
	End If
	If Not(afDeleteConvertData(2)) Then
		objConn.RollbackTrans
		Exit Sub
	End If
	
	objConn.CommitTrans

	'削除が終了しました。
	apstrMessage = MSG_INF002
	
End Sub



Function afGetConvertData()
'************************************************************************
'*	関数名	    : Function afGetConvertData
'*	機能概要    : 仕入ﾃﾞｰﾀUL変換区分データの取得処理
'*	引数	    : なし
'*	戻り値	    : True:正常時、False:異常時
'*	備考	    :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	Dim xParameterList
    Dim xSql
    Dim xDBResult
	
	afGetConvertData = False
	
	Set xParameterList = New ParameterList
	'SQL文

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " '99999' AS 変換区分"
	xSql = xSql & ",'店舗CD-自社店舗CD変換' AS 変換区分名"
	xSql = xSql & ",(SELECT COUNT(*) FROM ("
    xSql = xSql & "     SELECT 企業CD, MIN(店舗CD) AS 店舗CD"
    xSql = xSql & "     FROM [M_店舗詳細] WITH(NOLOCK)"
	xSql = xSql & "     WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    xSql = xSql & "     AND [自社管理店舗CD] <> 0"
    xSql = xSql & "     GROUP BY [企業CD], [自社管理店舗CD]"
    xSql = xSql & "     ) AS WK_店舗詳細"
	xSql = xSql & ") AS 変換設定件数"
    xSql = xSql & " WHERE EXISTS ("
    xSql = xSql & " SELECT * FROM [M_店舗詳細] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ? AND [自社管理店舗CD] <> 0"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    xSql = xSql & ")"
    xSql = xSql & " UNION ALL"
	xSql = xSql & " SELECT"
	xSql = xSql & " [変換区分]"
	xSql = xSql & ",[変換区分名]"
	xSql = xSql & ",(SELECT COUNT(*) FROM [M_仕入ﾃﾞｰﾀUL変換表]"
	xSql = xSql & " WHERE [M_仕入ﾃﾞｰﾀUL変換表].[企業CD]=[M_仕入ﾃﾞｰﾀUL変換区分表].[企業CD]"
	xSql = xSql & " AND [M_仕入ﾃﾞｰﾀUL変換表].[変換区分]=[M_仕入ﾃﾞｰﾀUL変換区分表].[変換区分]"
	xSql = xSql & ") AS 変換設定件数"
	xSql = xSql & " FROM [M_仕入ﾃﾞｰﾀUL変換区分表]"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    

    Set apConvertDBResult = cfSelectArrayData(xSql, xParameterList, "afGetConvertData(convert_vbs.asp)")
    Select Case apConvertDBResult.Code
    Case SQL_SUCCESS
        afGetConvertData = True
    Case SQL_DATA_NONE
        afGetConvertData = True        
    Case Else
        'SQL_NG
        afGetConvertData = False
        If apConvertDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing


	
End Function


Function afInsertConvertData(ByVal vMode)
'************************************************************************
'*	関数名		: Function afInsertConvertData
'*	機能概要	: 仕入実績データ変換区分データの追加処理
'*	引数		: vMode : 登録モード 1:更新 2:登録
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim xConvertCnt
Dim xConvertKbn
Dim xConvertKbnName
Dim xSql
Dim xIdx
Dim xDBResult
	
Dim xParameterList


	afInsertConvertData = False
	If vMode = 1 Then
		xConvertCnt = CLng(Request("hidSelectCount"))
	Else
		xConvertCnt = CLng(Request("hidAddCount"))
	End If
	Set xParameterList = New ParameterList
	
	For xIdx = 0 To xConvertCnt - 1
		If vMode = 1 Then
			xConvertKbn = CStr(Request("hidConvertKbn_" & xIdx))
			xConvertKbnName = CStr(Request("txtConvertKbnName_" & xIdx))		
		Else
			xConvertKbn = CStr(Request("txtAddConvertKbn_" & xIdx))
			xConvertKbnName = CStr(Request("txtAddConvertKbnName_" & xIdx))
		End If
		If xConvertKbn <> "" And xConvertKbn <> "99999" And Not(IsNull(xConvertKbn)) Then
			
			xParameterList.Clear()
			
			'存在チェック
			'SQL文
			xSql = "SELECT"
			xSql = xSql & " 'X'"
			xSql = xSql & " WHERE EXISTS "
			xSql = xSql & "(SELECT * FROM [M_仕入ﾃﾞｰﾀUL変換区分表]"
			xSql = xSql & " WHERE [企業CD]= ? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
			
			xSql = xSql & "   AND [変換区分] = ? "		
			Call xParameterList.AddVarchar(xConvertKbn, 4)
			
			xSql = xSql & ")"
			
            Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertConvertData(convert_vbs.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
				'変換区分「xConvertKbn」は既に登録済みです
				apstrMessage = Replace(MSG_INF014, "{0}", xConvertKbn)
				Call asOutputDebugModeLogMessage(apstrMessage)
				Set xParameterList = Nothing 
				Exit Function
            Case SQL_DATA_NONE
				xParameterList.Clear()
				
				'SQL文
				xSql = "INSERT INTO [M_仕入ﾃﾞｰﾀUL変換区分表]"
				xSql = xSql & "([企業CD]"
				xSql = xSql & ",[変換区分]"
				xSql = xSql & ",[変換区分名]"
				xSql = xSql & ",[ﾕｰｻﾞID]"
				xSql = xSql & ",[更新日付])"
				xSql = xSql & " VALUES "
				
				xSql = xSql & "( ? "
				Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
				
				xSql = xSql & ", ? "
				Call xParameterList.AddVarchar(xConvertKbn, 4)
				
				xSql = xSql & ", ? "
				Call xParameterList.AddVarchar(xConvertKbnName, 30)
				
				xSql = xSql & ", ? "
				Call xParameterList.AddVarchar(apstrLogonUserId, 8)
				
				xSql = xSql & ", ? ) "
				Call xParameterList.AddVarchar(cfSetDateTime(), 19)

	            'DELETE実行
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertConvertData(convert_vbs.asp)")
                Select Case xDBResult.Code
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    If xDBResult.IsSystemRetryPossible() Then
                        aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        aplngErrorCode = G_CON_RESULT_CODE_NG
                    End If
		            Set xParameterList = Nothing
		            Exit Function
                End Select
            Case Else
                'SQL_NG
                If xDBResult.IsSystemRetryPossible() Then
                    aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    aplngErrorCode = G_CON_RESULT_CODE_NG
                End If
		        Set xParameterList = Nothing
		        Exit Function
            End Select

		End If
	Next
	
	Set xParameterList = Nothing 
	
	afInsertConvertData = True
	
End Function

Function afDeleteConvertData(vMode)
'************************************************************************
'*	関数名		: Function afDeleteConvertData
'*	機能概要	: 仕入実績データ変換データの削除処理
'*	引数		: vMode : 1:M_仕入実績データ変換区分表削除 2:M_仕入実績データ変換表削除
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
Dim xSql
Dim xDBResult
Dim xParameterList

Dim xPara
Dim xIdx
Dim xValues

	afDeleteConvertData = False
		
	Set xParameterList = New ParameterList
	
	'SQL文
	Select Case vMode
	Case 1
		xSql = "DELETE FROM [M_仕入ﾃﾞｰﾀUL変換区分表]"
	Case 2
		xSql = "DELETE FROM [M_仕入ﾃﾞｰﾀUL変換表]"
	End Select
	xSql = xSql & " WHERE [企業CD]= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	If Request("hidConvertShoriMode") = 2 Then
		xValues = Replace(Request("chkDelete"),"'","")
		xValues = Split(xValues, ",")
		For xIdx = 0 To UBound(xValues)
			If (xIdx = 0) Then
				xPara = "?"
			Else
				xPara = xPara & ",?"
			End If
			Call xParameterList.AddVarchar(Trim(xValues(xIdx)), 4)
		Next
	    	
		xSql = xSql & " AND [変換区分] IN (" & xPara & ")"	
	End If
	
	'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteConvertData(convert_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Exit Function
    End Select
	
	Set xParameterList = Nothing 
	afDeleteConvertData = True
	
End Function

%>
