<!-- meisai_execute.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="meisai_workupdate.asp"-->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ﾌｧｲﾙ名		: meisai_execute.asp
'*  機能概要	: 明細画面の更新処理を実行
'*  備考		:
'*  更新履歴　　: Rev 12.11.7 新規作成　by 井上
'*  　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
'■変数宣言
Dim apstrSearchTime
Dim apintUpdateDataCnt
Dim apstrUpdateData()
Dim apstrSysTime
Dim apintHyojiPhase

Function afMain_Update
'************************************************************************
'*  関数名　　: Function afMain_Update()
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成　by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim xIdx

	afMain_Update = False

	'----------------------------------------------
	'ワークテーブル更新処理
	'----------------------------------------------
	apstrSearchTime = Trim(CStr(cfNullToDefault(Request("hidSearchTime"),"")))	'検索実行時システム日付
	apintHyojiPhase = CInt(cfNullToZero(Request("hidHyojiPhase")))				'実行フェーズ
	apstrSysTime    = cfSetDatetime()

	objConn.BeginTrans

	'■更新対象データを取得
	apintUpdateDataCnt  = CInt(cfNullToZero(Request("hidUpdCnt")))
	
	If apintUpdateDataCnt <> 0 Then

		Redim apstrUpdateData(5, apintUpdateDataCnt - 1)
		For xIdx = 0 To apintUpdateDataCnt - 1
			apstrUpdateData(0, xIdx) = Trim(CStr(cfNullToDefault(Request("hidUpdCode_" & xIdx),"")))
			apstrUpdateData(1, xIdx) = CInt(cfNullToZero(Request("hidUpdHacchuShienKbn_" & xIdx)))
			apstrUpdateData(2, xIdx) = CLng(cfNullToZero(Request("hidUpdTeiryosu_" & xIdx)))
			apstrUpdateData(3, xIdx) = CInt(cfNullToZero(Request("hidUpdTeiryoNissu_" & xIdx)))
			apstrUpdateData(4, xIdx) = CLng(cfNullToZero(Request("hidUpdHacchuTen_" & xIdx)))
			apstrUpdateData(5, xIdx) = CLng(cfNullToZero(Request("hidUpdTekiseiZaikoSu_" & xIdx)))
		Next
	
		'■ワークテーブルを更新する
		If Not(afUpdate_WorkTable()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			apintErrorCd = SQL_NG
			Exit Function
		End If

	End If

	objConn.CommitTrans

	objConn.BeginTrans

	'該当データを履歴テーブルに登録する
	If Not(afInsert_RirekiTable()) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		apintErrorCd = SQL_NG
		Exit Function
	End If

	'該当データをM_食材管理設定に登録する
	If Not(afInsertData()) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		apintErrorCd = SQL_NG
		Exit Function
	End If

	objConn.CommitTrans
	
	afMain_Update = True

End Function

Function afInsert_RirekiTable()
'************************************************************************
'*	関数名			: Function afInsert_RirekiTable
'*	機能概要		: M_履歴_食材管理設定への登録処理
'*	引数			: 
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.11.7  新規作成 by 井上
'************************************************************************
Dim xRecCnt
Dim xErrNo
Dim xErrMsg
Dim xStr

	afInsert_RirekiTable = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO M_履歴_食材管理設定"
	xStr = xStr & " (変更日付"
	xStr = xStr & ",企業CD"
	xStr = xStr & ",業態CD"
	xStr = xStr & ",店舗CD"
	xStr = xStr & ",部門CD"
	xStr = xStr & ",企業食材CD"
	xStr = xStr & ",発注支援計算方法"
	xStr = xStr & ",発注定量"
	xStr = xStr & ",定量日数"
	xStr = xStr & ",発注点"
	xStr = xStr & ",適正在庫数"
	xStr = xStr & ",ﾕｰｻﾞID"
	xStr = xStr & ",更新日付)"
	xStr = xStr & " "
	xStr = xStr & "SELECT DISTINCT"
	xStr = xStr & " '" & apstrSysTime & "'"
	xStr = xStr & "," & aplngKigyoCd
	xStr = xStr & ",M_食材管理設定.業態CD"
	xStr = xStr & ",M_食材管理設定.店舗CD"
	xStr = xStr & ",M_食材管理設定.部門CD"
	xStr = xStr & ",M_食材管理設定.企業食材CD"
	xStr = xStr & ",M_食材管理設定.発注支援計算方法"
	xStr = xStr & ",M_食材管理設定.発注定量"
	xStr = xStr & ",M_食材管理設定.定量日数"
	xStr = xStr & ",M_食材管理設定.発注点"
	xStr = xStr & ",M_食材管理設定.適正在庫数"
	xStr = xStr & ",M_食材管理設定.ﾕｰｻﾞID"
	xStr = xStr & ",M_食材管理設定.更新日付"
	xStr = xStr & "  FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & " INNER JOIN WM_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & "    ON M_食材管理設定.企業CD = WM_食材管理設定.企業CD"
	xStr = xStr & "   AND M_食材管理設定.業態CD = WM_食材管理設定.業態CD"
	xStr = xStr & "   AND M_食材管理設定.店舗CD = WM_食材管理設定.店舗CD"
	xStr = xStr & "   AND M_食材管理設定.部門CD = WM_食材管理設定.部門CD"
	xStr = xStr & " WHERE WM_食材管理設定.SESSIONID = '" & apstrSessionID & "'"
	xStr = xStr & "   AND WM_食材管理設定.作成日時 = '" & apstrSearchTime & "'"
	
	'M_履歴_食材管理設定に登録
	objConn.EXECUTE xStr, xRecCnt

	If err<>0 Then
		xErrNo  = err.number
		xErrMsg = err.Description
		'DBエラー発生時
		Call csOutputLogTxt(xErrNo, "afInsert_RirekiTable(meisai_execute.asp):" & xErrMsg & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, xErrNo, xErrMsg, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)

	afInsert_RirekiTable = True
	
End Function

Function afInsertData()
'************************************************************************
'*	関数名			: Function afInsertData
'*	機能概要		: M_食材管理設定の登録処理
'*	引数			: 
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.11.7  新規作成 by 井上
'************************************************************************
Dim xRecCnt
Dim xErrNo
Dim xErrMsg
Dim xStr

	afInsertData = False

'エラー時も次のステップへ進む
On Error Resume Next
	
	'----------------------------------------------
	'　削除処理
	'----------------------------------------------	
	'SQL文
	xStr = "DELETE M_食材管理設定"
	xStr = xStr & "  FROM M_食材管理設定"
	xStr = xStr & " INNER JOIN WM_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & "    ON M_食材管理設定.企業CD = WM_食材管理設定.企業CD"
	xStr = xStr & "   AND M_食材管理設定.業態CD = WM_食材管理設定.業態CD"
	xStr = xStr & "   AND M_食材管理設定.店舗CD = WM_食材管理設定.店舗CD"
	xStr = xStr & "   AND M_食材管理設定.部門CD = WM_食材管理設定.部門CD"
	If apintHyojiPhase = 0 Then
		xStr = xStr & " AND M_食材管理設定.企業食材CD = WM_食材管理設定.企業食材CD"
	End If
	xStr = xStr & " WHERE WM_食材管理設定.SESSIONID = '" & apstrSessionID & "'"
	xStr = xStr & "   AND WM_食材管理設定.作成日時 = '" & apstrSearchTime & "'"
	
	'M_食材管理設定から該当データを削除
	objConn.EXECUTE xStr, xRecCnt

	If err<>0 Then
		xErrNo  = err.number
		xErrMsg = err.Description
		'DBエラー発生時
		Call csOutputLogTxt(xErrNo, "afInsertData(meisai_execute.asp):" & xErrMsg & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, xErrNo, xErrMsg, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)


	'----------------------------------------------
	'　登録処理
	'----------------------------------------------	
	'SQL文
	xStr = "INSERT INTO M_食材管理設定"
	xStr = xStr & " (企業CD"
	xStr = xStr & ",業態CD"
	xStr = xStr & ",店舗CD"
	xStr = xStr & ",部門CD"
	xStr = xStr & ",企業食材CD"
	xStr = xStr & ",発注支援計算方法"
	xStr = xStr & ",発注定量"
	xStr = xStr & ",定量日数"
	xStr = xStr & ",発注点"
	xStr = xStr & ",適正在庫数"
	xStr = xStr & ",ﾕｰｻﾞID"
	xStr = xStr & ",更新日付)"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " " & aplngKigyoCd
	xStr = xStr & ",業態CD"
	xStr = xStr & ",店舗CD"
	xStr = xStr & ",部門CD"
	xStr = xStr & ",企業食材CD"
	xStr = xStr & ",発注支援計算方法"
	xStr = xStr & ",発注定量"
	xStr = xStr & ",定量日数"
	xStr = xStr & ",発注点"
	xStr = xStr & ",適正在庫数"
	xStr = xStr & ",'" & apstrLogonId & "'"
	xStr = xStr & ",'" & apstrSysTime & "'"
	xStr = xStr & "  FROM WM_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & " WHERE WM_食材管理設定.SESSIONID = '" & apstrSessionID & "'"
	xStr = xStr & "   AND WM_食材管理設定.作成日時 = '" & apstrSearchTime & "'"
	xStr = xStr & "   AND WM_食材管理設定.発注支援計算方法 <> 9"

	'M_食材管理設定に該当データを登録
	objConn.EXECUTE xStr, xRecCnt

	If err<>0 Then
		xErrNo  = err.number
		xErrMsg = err.Description
		'DBエラー発生時
		Call csOutputLogTxt(xErrNo, "afInsertData(meisai_execute.asp):" & xErrMsg & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, xErrNo, xErrMsg, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)

	afInsertData = True
	
End Function
%>