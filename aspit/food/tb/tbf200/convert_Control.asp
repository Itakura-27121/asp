<!-- convert_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_Control.asp
'*	機能概要		: 勤怠データダウンロード：勤怠データ変換表設定のコントロール
'*	備考			: 
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************


Function afGetConvertData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetConvertData
'*	機能概要		: 勤怠データ変換区分データの取得処理
'*	引数			: ByRef rListTbl：ユーザリストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	
    Dim xResultCode

	afGetConvertData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [変換区分]"
	xStr = xStr & ",[変換区分名]"
	xStr = xStr & ",(SELECT COUNT(*) FROM [M_勤怠データ変換表]"
	xStr = xStr & " WHERE [M_勤怠データ変換表].[企業CD]=[M_勤怠データ変換区分表].[企業CD]"
	xStr = xStr & " AND [M_勤怠データ変換表].[変換区分]=[M_勤怠データ変換区分表].[変換区分]"
	xStr = xStr & ") AS 変換設定件数"
	xStr = xStr & " FROM [M_勤怠データ変換区分表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")	
        
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetConvertData(convert_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        'SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select


	afGetConvertData = True
	
End Function

Function afInsertConvertData()
'************************************************************************
'*	関数名			: Function afInsertConvertData
'*	機能概要		: 勤怠データ変換区分データの追加処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xConvertKbn
Dim xConvertKbnName
Dim xValue
Dim xRecCnt
Dim xIdx
Dim xResultCode
	
	afInsertConvertData = False
	
	
	For xIdx = 0 To CLng(Request("hidAddCount")) - 1
		xConvertKbn = CStr(Request("txtAddConvertKbn_" & xIdx))
		xConvertKbnName = CStr(Request("txtAddConvertKbnName_" & xIdx))
		
		If xConvertKbn <> "" And Not(IsNull(xConvertKbn)) Then
			'存在チェック
			'SQL文
			xStr = "SELECT"
			xStr = xStr & " 'X'"
			xStr = xStr & " WHERE EXISTS "
			xStr = xStr & "(SELECT * FROM [M_勤怠データ変換区分表]"
			xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
			xStr = xStr & "   AND [変換区分] = '" & xConvertKbn & "'"
			xStr = xStr & ")"
			
                
            xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xValue, "afInsertConvertData(convert_Control.asp)", SESSION("PROCID"), apblnDegugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				'変換区分「xConvertKbn」は既に登録済みです
				apstrMessage = Replace(MSG_INF014, "{0}", xConvertKbn)
				Call asOutputDebugModeLogMessage(apstrMessage)
				Exit Function
            Case SQL_DATA_NONE
				'SQL文
				xStr = "INSERT INTO [M_勤怠データ変換区分表]"
				xStr = xStr & "([企業CD]"
				xStr = xStr & ",[変換区分]"
				xStr = xStr & ",[変換区分名]"
				xStr = xStr & ",[ﾕｰｻﾞID]"
				xStr = xStr & ",[更新日付])"
				xStr = xStr & " VALUES "
				xStr = xStr & "(" & Session("WK_ComCd")
				xStr = xStr & ",'" & xConvertKbn & "'"
				xStr = xStr & ",'" & xConvertKbnName & "'"
				xStr = xStr & ",'" & SESSION("LogonID") & "'"
				xStr = xStr & ",'" & cfSetDateTime() & "')"
				
                'INSERT実行
                xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsertConvertData(convert_Control.asp)", SESSION("PROCID"), apblnDegugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
					Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
                Case Else
                    'SQL_NG
                    If cfSystemRetryPossible(xResultCode) Then
					    'DBエラー発生時
					    apstrMessage = MSG_ERR001
                    Else
					    'DBエラー発生時
					    apstrMessage = MSG_ERR057
                    End If
					Call csInsLog(1, xStr, 0, err.number, err.Description, False)
					Exit Function
                End Select

            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
				    apstrMessage = MSG_ERR001
                Else
				    apstrMessage = MSG_ERR057
                End If
				Exit Function
            End Select		
		End If
	Next
	
	afInsertConvertData = True
	
End Function

Function afUpdateConvertData()
'************************************************************************
'*	関数名			: Function afUpdateConvertData
'*	機能概要		: 勤怠データ変換区分データの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xConvertKbn
Dim xConvertKbnName
Dim xRecCnt
Dim xIdx
Dim xResultCode

	
	afUpdateConvertData = False
	
	
	For xIdx = 0 To CLng(Request("hidSelectCount")) - 1
		xConvertKbn = CStr(Request("hidConvertKbn_" & xIdx))
		xConvertKbnName = CStr(Request("txtConvertKbnName_" & xIdx))
		
		If xConvertKbn <> "" And Not(IsNull(xConvertKbn)) Then
			'SQL文
			xStr = "DELETE FROM [M_勤怠データ変換区分表]"
			xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
			xStr = xStr & "   AND [変換区分] = '" & xConvertKbn & "'"
			
            'DELETE実行
            xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdateConvertData(convert_Control.asp)", SESSION("PROCID"), apblnDegugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
                Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
				    'DBエラー発生時
				    apstrMessage = MSG_ERR001
                Else
				    'DBエラー発生時
				    apstrMessage = MSG_ERR057
                End If
				Call csInsLog(1, xStr, 0, err.number, err.Description, False)
				Exit Function
            End Select
			
			'SQL文
			xStr = "INSERT INTO [M_勤怠データ変換区分表]"
			xStr = xStr & "([企業CD]"
			xStr = xStr & ",[変換区分]"
			xStr = xStr & ",[変換区分名]"
			xStr = xStr & ",[ﾕｰｻﾞID]"
			xStr = xStr & ",[更新日付])"
			xStr = xStr & " VALUES "
			xStr = xStr & "(" & Session("WK_ComCd")
			xStr = xStr & ",'" & xConvertKbn & "'"
			xStr = xStr & ",'" & xConvertKbnName & "'"
			xStr = xStr & ",'" & SESSION("LogonID") & "'"
			xStr = xStr & ",'" & cfSetDateTime() & "')"
			

            xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdateConvertData(convert_Control.asp)", SESSION("PROCID"), apblnDegugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
				    'DBエラー発生時
				    apstrMessage = MSG_ERR001
                Else
				    'DBエラー発生時
				    apstrMessage = MSG_ERR057
                End If
				Call csInsLog(1, xStr, 0, err.number, err.Description, False)
				Exit Function
            End Select
		End If
	Next
	
	afUpdateConvertData = True
	
End Function

Function afDeleteConvertData()
'************************************************************************
'*	関数名			: Function afDeleteConvertData
'*	機能概要		: 勤怠データ変換区分データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afDeleteConvertData = False
	
	If Request("chkDelete") = "" Then
		afDeleteConvertData = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "DELETE FROM [M_勤怠データ変換区分表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [変換区分] IN (" & Request("chkDelete") & ")"
	
        
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afDeleteConvertData(convert_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		Exit Function
    End Select
	
	'SQL文
	xStr = "DELETE FROM [M_勤怠データ変換表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [変換区分] IN (" & Request("chkDelete") & ")"
	
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afDeleteConvertData(convert_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    'DBエラー発生時
		    apstrMessage = MSG_ERR001
        Else
		    'DBエラー発生時
		    apstrMessage = MSG_ERR057
        End If
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		Exit Function
    End Select
	
	afDeleteConvertData = True
	
End Function
%>
