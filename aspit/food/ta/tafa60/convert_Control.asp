<!-- convert_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_Control.asp
'*	機能概要		: 売上ﾃﾞｰﾀダウンロード：売上ﾃﾞｰﾀ変換表設定のコントロール
'*	備考			: 
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************


Function afInsertConvertData()
'************************************************************************
'*	関数名			: Function afInsertConvertData
'*	機能概要		: 売上ﾃﾞｰﾀ変換区分データの追加処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xConvertKbn
Dim xConvertKbnName
Dim xValue
Dim xRecCnt
Dim xIdx
Dim xResultCode
	
Dim xParameterList


	afInsertConvertData = False

	Set xParameterList = New ParameterList
	
	For xIdx = 0 To CLng(Request("hidAddCount")) - 1
		xConvertKbn = CStr(Request("txtAddConvertKbn_" & xIdx))
		xConvertKbnName = CStr(Request("txtAddConvertKbnName_" & xIdx))
		
		If xConvertKbn <> "" And Not(IsNull(xConvertKbn)) Then
			
			xParameterList.Clear()
			
			'存在チェック
			'SQL文
			xStr = "SELECT"
			xStr = xStr & " 'X'"
			xStr = xStr & " WHERE EXISTS "
			xStr = xStr & "(SELECT * FROM [M_売上ﾃﾞｰﾀ変換区分表]"
			xStr = xStr & " WHERE [企業CD]= ? "
			Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
			
			xStr = xStr & "   AND [変換区分] = ? "		
			Call xParameterList.AddVarchar(xConvertKbn, 4)
			
			xStr = xStr & ")"
			
		    xResultCode = cfSelectFirstData_CPT(xStr, xParameterList, xValue, "afInsertConvertData(convert_Control.asp)", apstrPGID, apblnDebugMode)
		    Select Case xResultCode
		    Case SQL_SUCCESS
				'変換区分「xConvertKbn」は既に登録済みです
				apstrMessage = Replace(MSG_INF014, "{0}", xConvertKbn)
				Call asOutputDebugModeLogMessage(apstrMessage)
				Set xParameterList = Nothing 
				Exit Function
		    Case SQL_DATA_NONE
				xParameterList.Clear()
				
				'SQL文
				xStr = "INSERT INTO [M_売上ﾃﾞｰﾀ変換区分表]"
				xStr = xStr & "([企業CD]"
				xStr = xStr & ",[変換区分]"
				xStr = xStr & ",[変換区分名]"
				xStr = xStr & ",[ﾕｰｻﾞID]"
				xStr = xStr & ",[更新日付])"
				xStr = xStr & " VALUES "
				
				xStr = xStr & "( ? "
				Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
				
				xStr = xStr & ", ? "
				Call xParameterList.AddVarchar(xConvertKbn, 4)
				
				xStr = xStr & ", ? "
				Call xParameterList.AddVarchar(xConvertKbnName, 30)
				
				xStr = xStr & ", ? "
				Call xParameterList.AddVarchar(apstrLogonUserId, 8)
				
				xStr = xStr & ", ? ) "
				Call xParameterList.AddVarchar(cfSetDateTime(), 19)
				
				'INSERT実行
			    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afInsertConvertData(convert_Control.asp)", apstrPGID, apblnDebugMode)
			    Select Case xResultCode
			    Case SQL_SUCCESS
					Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
			    Case Else
			        'SQL_NG
			        If cfSystemRetryPossible(xResultCode) Then
			        Else
			        End If
					Set xParameterList = Nothing 
					Call csInsLog(1, xStr, 0, err.number, err.Description, False)
					apstrMessage = MSG_ERR001
					Exit Function
			    End Select

		    Case Else
		        'SQL_NG
			    If cfSystemRetryPossible(xResultCode) Then
			    Else
			    End If
				apstrMessage = MSG_ERR001
				Set xParameterList = Nothing
				Exit Function
		    End Select
		
		End If
	Next
	
	Set xParameterList = Nothing 
	
	afInsertConvertData = True
	
End Function


Function afUpdateConvertData()
'************************************************************************
'*	関数名			: Function afUpdateConvertData
'*	機能概要		: 売上ﾃﾞｰﾀ変換区分データの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xConvertKbn
Dim xConvertKbnName
Dim xRecCnt
Dim xIdx
Dim xParameterList
Dim xResultCode

	
	afUpdateConvertData = False
	
	Set xParameterList = New ParameterList
	
	For xIdx = 0 To CLng(Request("hidSelectCount")) - 1
		xConvertKbn = CStr(Request("hidConvertKbn_" & xIdx))
		xConvertKbnName = CStr(Request("txtConvertKbnName_" & xIdx))
		
		If xConvertKbn <> "" And Not(IsNull(xConvertKbn)) Then
		
			xParameterList.Clear()
			
			'SQL文
			xStr = "DELETE FROM [M_売上ﾃﾞｰﾀ変換区分表]"
			
			xStr = xStr & " WHERE [企業CD]= ? "
			Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
			
			xStr = xStr & "   AND [変換区分] = ? "
			Call xParameterList.AddVarchar(xConvertKbn, 4)
			

			'DELETE実行
		    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afUpdateConvertData(convert_Control.asp)", apstrPGID, apblnDebugMode)
		    Select Case xResultCode
		    Case SQL_SUCCESS
				Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
		    Case Else
		        'SQL_NG
		        If cfSystemRetryPossible(xResultCode) Then
		        Else
		        End If
				Set xParameterList = Nothing 
				Call csInsLog(1, xStr, 0, err.number, err.Description, False)
				apstrMessage = MSG_ERR001
				Exit Function
		    End Select


			xParameterList.Clear()
				
			'SQL文
			xStr = "INSERT INTO [M_売上ﾃﾞｰﾀ変換区分表]"
			xStr = xStr & "([企業CD]"
			xStr = xStr & ",[変換区分]"
			xStr = xStr & ",[変換区分名]"
			xStr = xStr & ",[ﾕｰｻﾞID]"
			xStr = xStr & ",[更新日付])"
			xStr = xStr & " VALUES "
				
			xStr = xStr & "( ? "
			Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
				
			xStr = xStr & ", ? "
			Call xParameterList.AddVarchar(xConvertKbn, 4)
				
			xStr = xStr & ", ? "
			Call xParameterList.AddVarchar(xConvertKbnName, 30)
				
			xStr = xStr & ", ? "
			Call xParameterList.AddVarchar(apstrLogonUserId, 8)
				
			xStr = xStr & ", ? ) "
			Call xParameterList.AddVarchar(cfSetDateTime(), 19)
				
			'INSERT実行
		    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afUpdateConvertData(convert_Control.asp)", apstrPGID, apblnDebugMode)
		    Select Case xResultCode
		    Case SQL_SUCCESS
				Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
		    Case Else
		        'SQL_NG
		        If cfSystemRetryPossible(xResultCode) Then
		        Else
		        End If
				Set xParameterList = Nothing 
				Call csInsLog(1, xStr, 0, err.number, err.Description, False)
				apstrMessage = MSG_ERR001
				Exit Function
		    End Select

		End If
	Next
	
	Set xParameterList = Nothing 
	afUpdateConvertData = True
	
End Function

Function afDeleteConvertData()
'************************************************************************
'*	関数名			: Function afDeleteConvertData
'*	機能概要		: 売上ﾃﾞｰﾀ変換区分データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xParameterList

Dim xPara
Dim xIdx
Dim xValues
Dim xResultCode

	afDeleteConvertData = False
	
	If Request("chkDelete") = "" Then
		afDeleteConvertData = True
		Exit Function
	End If
	
	Set xParameterList = New ParameterList

	xValues = Replace(Request("chkDelete"),"'","")
	xValues = Split(xValues, ",")

	
	'SQL文
	xStr = "DELETE FROM [M_売上ﾃﾞｰﾀ変換区分表]"
	xStr = xStr & " WHERE [企業CD]= ? "
	Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
	
    For xIdx = 0 To UBound(xValues)
        If (xIdx = 0) Then
            xPara = "?"
        Else
            xPara = xPara & ",?"
        End If
        Call xParameterList.AddVarchar(Trim(xValues(xIdx)), 4)
    Next
    	
    xStr = xStr & " AND [変換区分] in (" & xPara & ")"	
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afDeleteConvertData(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing  
		Call csInsLog(1, xStr, 0, err.number, err.Description, False) 
        apstrMessage = MSG_ERR001
		Exit Function
    End Select


	xParameterList.Clear()
	
	'SQL文
	xStr = "DELETE FROM [M_売上ﾃﾞｰﾀ変換表]"
	xStr = xStr & " WHERE [企業CD]= ? "
	Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)


    For xIdx = 0 To UBound(xValues)
        If (xIdx = 0) Then
            xPara = "?"
        Else
            xPara = xPara & ",?"
        End If
        Call xParameterList.AddVarchar(Trim(xValues(xIdx)), 4)
    Next
    	
    xStr = xStr & " AND [変換区分] in (" & xPara & ")"	
	
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afDeleteConvertData(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing  
		Call csInsLog(1, xStr, 0, err.number, err.Description, False) 
        apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	Set xParameterList = Nothing 
	afDeleteConvertData = True
	
End Function


%>
