<!-- convert_vbs.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_html.asp
'*	機能概要		: 在庫データダウンロード：在庫データ変換表設定
'*	備考			: 
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************

Dim apConvertKbnTbl()		'M_在庫データ変換区分表データ
Dim apConvertKbnCnt			'M_在庫データ変換区分表データ件数


Sub asInitialize_Convert()
'************************************************************************
'*	関数名			: Sub asPatternMain
'*	機能概要		: 変換表画面主処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	
	Select Case CStr(Request("hidConvertShoriMode"))
	Case "1"
		'更新
		Call asMainLogic_ConvertUpdate()
	Case "2"
		'削除
		Call asMainLogic_ConvertDelete()
	Case Else
		'初期表示
		Call asMainLogic_ConvertInitialize()
	End Select
	
End Sub


Sub asMainLogic_ConvertInitialize()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConvertInitialize
'*	機能概要		: 初期表示時の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************

	If Not(afGetConvertData(apConvertKbnTbl, apConvertKbnCnt)) Then
		Exit Sub
	End If
	apblnShowDeleteBtn = True
	apblnShowUpdateBtn = True	
End Sub

Sub asMainLogic_ConvertUpdate()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConvertUpdate
'*	機能概要		: 更新時の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	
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
'*	関数名			: Sub asMainLogic_ConvertDelete
'*	機能概要		: 削除時の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	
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


Function afGetConvertData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetConvertData
'*	機能概要		: 在庫データ変換区分データの取得処理
'*	引数			: ByRef rListTbl：ユーザリストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xParameterList
	
	afGetConvertData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [変換区分]"
	xStr = xStr & ",[変換区分名]"
	xStr = xStr & ",(SELECT COUNT(*) FROM [M_在庫データ変換表]"
	xStr = xStr & " WHERE [M_在庫データ変換表].[企業CD]=[M_在庫データ変換区分表].[企業CD]"
	xStr = xStr & " AND [M_在庫データ変換表].[変換区分]=[M_在庫データ変換区分表].[変換区分]"
	xStr = xStr & ") AS 変換設定件数"
	xStr = xStr & " FROM [M_在庫データ変換区分表]"
	xStr = xStr & " WHERE [企業CD]= ?"
	
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetConvertData(convert_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetConvertData = True
	
End Function


Function afInsertConvertData(ByVal vMode)
'************************************************************************
'*	関数名			: Function afInsertConvertData
'*	機能概要		: 在庫データ変換区分データの追加処理
'*	引数			: vMode : 登録モード 1:更新 2:登録
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xConvertCnt
Dim xConvertKbn
Dim xConvertKbnName
Dim xValue
Dim xRecCnt
Dim xIdx
	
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
		If xConvertKbn <> "" And Not(IsNull(xConvertKbn)) Then
			
			xParameterList.Clear()
			
			'存在チェック
			'SQL文
			xStr = "SELECT"
			xStr = xStr & " 'X'"
			xStr = xStr & " WHERE EXISTS "
			xStr = xStr & "(SELECT * FROM [M_在庫データ変換区分表]"
			xStr = xStr & " WHERE [企業CD]= ? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
			
			xStr = xStr & "   AND [変換区分] = ? "		
			Call xParameterList.AddVarchar(xConvertKbn, 4)
			
			xStr = xStr & ")"
			
			Select Case cfGetSearchData_Param(xStr, xParameterList, xValue, "afInsertConvertData(convert_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				apstrMessage = MSG_ERR001
				Set xParameterList = Nothing
				Exit Function
			Case SQL_DATA_NONE
		
				xParameterList.Clear()
				
				'SQL文
				xStr = "INSERT INTO [M_在庫データ変換区分表]"
				xStr = xStr & "([企業CD]"
				xStr = xStr & ",[変換区分]"
				xStr = xStr & ",[変換区分名]"
				xStr = xStr & ",[ﾕｰｻﾞID]"
				xStr = xStr & ",[更新日付])"
				xStr = xStr & " VALUES "
				
				xStr = xStr & "( ? "
				Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
				
				xStr = xStr & ", ? "
				Call xParameterList.AddVarchar(xConvertKbn, 4)
				
				xStr = xStr & ", ? "
				Call xParameterList.AddVarchar(xConvertKbnName, 30)
				
				xStr = xStr & ", ? "
				Call xParameterList.AddVarchar(apstrLogonUserId, 8)
				
				xStr = xStr & ", ? ) "
				Call xParameterList.AddVarchar(cfSetDateTime(), 19)
				
				'INSERT実行
				If Not(cfExecSql_Param(xStr, xParameterList, xRecCnt, "afInsertConvertData(convert_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)) Then
					'DBエラー発生時
					Set xParameterList = Nothing 
					apstrMessage = MSG_ERR001
					Exit Function
				End If
			
				
			Case Else
				'変換区分「xConvertKbn」は既に登録済みです
				apstrMessage = Replace(MSG_INF014, "{0}", xConvertKbn)
				Call asOutputDebugModeLogMessage(apstrMessage)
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
'*	関数名			: Function afDeleteConvertData
'*	機能概要		: 在庫データ変換データの削除処理
'*	引数			: vMode : 1:M_在庫データ変換区分表削除 2:M_在庫データ変換表削除
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xRecCnt
Dim xParameterList

Dim xPara
Dim xIdx
Dim xValues

	afDeleteConvertData = False
		
	Set xParameterList = New ParameterList
	
	'SQL文
	Select Case vMode
	Case 1
		xStr = "DELETE FROM [M_在庫データ変換区分表]"
	Case 2
		xStr = "DELETE FROM [M_在庫データ変換表]"
	End Select
	xStr = xStr & " WHERE [企業CD]= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	If Request("hidConvertShoriMode") = 2 Then
		If Request("chkDelete") = "" Then
			afDeleteConvertData = True
			Exit Function
		End If	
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
	    	
		xStr = xStr & " AND [変換区分] in (" & xPara & ")"	
	End If
	
	'DELETE実行
	If Not(cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeleteConvertData(convert_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)) Then
		'DBアクセスエラー
		Set xParameterList = Nothing  
        apstrMessage = MSG_ERR001
		Exit Function
	End If
	
	Set xParameterList = Nothing 
	afDeleteConvertData = True
	
End Function

%>
