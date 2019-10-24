<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf720/const.asp"-->
<!--#INCLUDE FILE="../tmf720/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 食材情報設定レイヤの更新ajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apRegisterdCnt				'登録済件数
	Dim apRegisterdTbl()			'登録済リスト
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
	apstrLogName				= cfRequestToCStr("strLogName")
	apstrWorkCreateDate			= cfRequestToCStr("strWorkCreateDate")
	apintResultCode = 0
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' トランザクションメイン処理
	'--------------------------------------------------
	objConn.BeginTrans
	If afUpdateWork_Input() Then
		If afTransactionMain() Then
			objConn.CommitTrans
		Else
			objConn.RollbackTrans
		End If
	Else
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Call asCreateHtml_Maisai_Update()


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xintIndex					    'Index
	Dim xlngShiiresakiCd			    '仕入先CD
	Dim xstrShokuzaiCd				    '仕入先食材CD
	Dim xstrHacchusakiShiiresaki	    '発注先仕入先CD
	Dim xstrHacchusakiShiiresaki_New    '発注先仕入先CD(新)
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xArray = Split(cfRequestToCStr("arrIndex"), ",")
	
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(xArray)
		On Error Resume Next
		xintIndex					    = Trim(xArray(xIdx))
		xlngShiiresakiCd			    = cfRequestToCLng("lngShiiresakiCd_" & xintIndex, 0)
		xstrShokuzaiCd				    = cfRequestToCStr("strShokuzaiCd_" & xintIndex)
		xstrHacchusakiShiiresaki	    = cfRequestToCStr("lngHacchusakiShiiresaki_" & xintIndex)
		xstrHacchusakiShiiresaki_New	= cfRequestToCStr("lngHacchusakiShiiresaki_New_" & xintIndex)
		If xstrHacchusakiShiiresaki = "" Then
			xstrHacchusakiShiiresaki = Null
		End If
		If xstrHacchusakiShiiresaki_New = "" Then
			xstrHacchusakiShiiresaki_New = Null
		End If
		If err <> 0 Then
			Call csOutputLogTxt(Err.Number, "afUpdateWork_Input(meisai_ajax_update.asp):" & Err.Description, "Error", apstrLogName)
			apintResultCode = 9999
			Set xParameterList = Nothing
			Exit Function
		End If
		On Error GoTo 0
		
		'SQL文
		xSql = ""
		xSql = xSql & "UPDATE [WTM_業者食材] SET"
		xSql = xSql & " [旧発注先仕入先CD] = ?"
		Call xParameterList.AddNumeric(xstrHacchusakiShiiresaki, 8, 0)	    '旧発注先仕入先CD, numeric(8, 0)
		xSql = xSql & ",[新発注先仕入先CD] = ?"
		Call xParameterList.AddNumeric(xstrHacchusakiShiiresaki_New, 8, 0)	'新発注先仕入先CD, numeric(8, 0)
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [仕入先CD] = ?"
		xSql = xSql & " AND [仕入先食材CD] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
		Call xParameterList.AddNumeric(xlngShiiresakiCd, 8, 0)		'仕入先CD, numeric(8, 0)
		Call xParameterList.AddVarchar(xstrShokuzaiCd, 20)			'仕入先食材CD, varchar(20)
		
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
			apintResultCode = 9999
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
	Next
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input = True
	
End Function


Function afTransactionMain()
'************************************************************************
'*  関数名      : Function afTransactionMain()
'*  機能概要    : トランザクションメイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afTransactionMain = False
	
	'--------------------------------------------------------
	' 登録済リストの取得
	'--------------------------------------------------------
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_業者食材].[仕入先食材CD]"
	xSql = xSql & " FROM [M_業者食材]"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [WTM_業者食材]"
	xSql = xSql & " WHERE [WTM_業者食材].[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND [WTM_業者食材].[仕入先食材CD] = [M_業者食材].[仕入先食材CD]"
	xSql = xSql & " AND [WTM_業者食材].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_業者食材].[作成日時] = ?"
	xSql = xSql & " AND [WTM_業者食材].[登録対象区分] = " & P_CON_RECORD_STATUS_REGISTRABLE	'9:登録対象
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apRegisterdCnt, apRegisterdTbl, "afTransactionMain(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = 9999
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase apRegisterdTbl
		apRegisterdCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	xParameterList.Clear
	
	
	'--------------------------------------------------------
	' ワークテーブルのデータを実テーブルに登録する
	'--------------------------------------------------------
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [M_業者食材] "
	xSql = xSql & "([仕入先CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[食材名]"
	xSql = xSql & ",[食材ｶﾅ名]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[大分類CD]"
	xSql = xSql & ",[中分類CD]"
	xSql = xSql & ",[小分類CD]"
	xSql = xSql & ",[旧発注先仕入先CD]"
	xSql = xSql & ",[新発注先仕入先CD]"
	xSql = xSql & ",[新発注先仕入先開始日]"
	xSql = xSql & ",[直倉区分]"
	xSql = xSql & ",[検索用キーワード]"
	xSql = xSql & ",[発注入力時表示備考]"
	xSql = xSql & ",[取扱終了日]"
	xSql = xSql & ",[ケース発注単位CD]"
	xSql = xSql & ",[バラ発注単位CD]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [仕入先CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[食材名]"
	xSql = xSql & ",[食材ｶﾅ名]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[大分類CD]"
	xSql = xSql & ",[中分類CD]"
	xSql = xSql & ",[小分類CD]"
	xSql = xSql & ",[旧発注先仕入先CD]"
	xSql = xSql & ",[新発注先仕入先CD]"
	xSql = xSql & ",[新発注先仕入先開始日]"
	xSql = xSql & ",[直倉区分]"
	xSql = xSql & ",[検索用キーワード]"
	xSql = xSql & ",[発注入力時表示備考]"
	xSql = xSql & ",[取扱終了日]"
	xSql = xSql & ",? AS [ケース発注単位CD]"
	Call xParameterList.AddNumeric(G_CON_TANNI_CODE_CASE, 4, 0)		'ケース発注単位CD, numeric(4, 0)
	xSql = xSql & ",? AS [バラ発注単位CD]"
	Call xParameterList.AddNumeric(G_CON_TANNI_CODE_BARA, 4, 0)		'バラ発注単位CD, numeric(4, 0)
	xSql = xSql & ",? AS [ﾕｰｻﾞID]"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID, varchar(8)
	xSql = xSql & ",? AS [更新日付]"
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)				'更新日付, varchar(19)
	xSql = xSql & " FROM [WTM_業者食材]"
	xSql = xSql & " WHERE [WTM_業者食材].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_業者食材].[作成日時] = ?"
	xSql = xSql & " AND ("
	xSql = xSql & "([WTM_業者食材].[登録対象区分] = " & P_CON_RECORD_STATUS_REGISTRABLE & ")"	'9:登録対象
	xSql = xSql & " OR "
	xSql = xSql & "([WTM_業者食材].[登録対象区分] = " & P_CON_RECORD_STATUS_CHOICE_SHIIRE & " AND [旧発注先仕入先CD] > 0"
	xSql = xSql & " AND (([新発注先仕入先CD] IS NULL AND [新発注先仕入先開始日] = '9999/99/99') OR ([新発注先仕入先CD] IS NOT NULL AND [新発注先仕入先開始日] <> '9999/99/99'))"
	xSql = xSql & ")"	'8:発注先仕入先未選択
	xSql = xSql & ")"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_業者食材]"
	xSql = xSql & " WHERE [WTM_業者食材].[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND [WTM_業者食材].[仕入先食材CD] = [M_業者食材].[仕入先食材CD]"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afTransactionMain(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afTransactionMain = True
	
End Function


Sub asCreateHtml_Maisai_Update()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Maisai_Update()
'*  機能概要    : 結果返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xMessage
	Dim xIdx
	If apintResultCode = 0 Then
		xMessage = MSG_INF001
		If apRegisterdCnt > 0 Then
			xMessage = xMessage & "<br>"
			xMessage = xMessage & "以下の食材は他のユーザにより登録済みです。<br>"
			xMessage = xMessage & "<table style='color:red;font-weight:bold'>"
			For xIdx = 0 To UBound(apRegisterdTbl, 2)
				xMessage = xMessage & "<tr><td>" & apRegisterdTbl(0, xIdx) & "</td></tr>"
			Next
			xMessage = xMessage & "</table>"
		End If
	Else
		xMessage = MSG_ERR001
	End If
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	'メッセージ表示
	Call asCreateHtml_ResultMessage(xMessage)
	
End Sub
%>
