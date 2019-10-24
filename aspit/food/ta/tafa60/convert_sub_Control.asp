<%@ Language=VBScript %>
<% Option Explicit %>
<!-- convert_sub_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->	

<!--#INCLUDE FILE="default_Common.asp"-->
<!--#INCLUDE FILE="convert_sub_View.asp"-->
<%
'************************************************************************
'*	ファイル名		: convert_sub_Control.asp
'*	機能概要		: 売上データダウンロード：売上データ変換表設定画面のコントロール
'*	備考			: 
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
Dim apShoriMode					'処理モード
Dim apConvertKbn				'変換区分
Dim apConvertKbnName			'変換区分名
Dim apRowIndex
Dim apAddFlg
Dim apConvertSubDataTbl()		'M_売上データ変換表データ
Dim apConvertSubDataCnt			'M_売上データ変換表データ件数

	'セッションチェック
	If Not cfValidateSessionConnection() Then
		apstrDetail = "(convert_sub_Control.asp):" & err.Description & "SESSION ERROR"
		Call asErrorLogTxt(apstrDetail)
        Err.Raise 9999, , "Session Timeout"
	End If
	
	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: メイン処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim objBASP
Dim xTargetCountSub
Dim xAspitCode
Dim xKaikeiCode
Dim xDeleteCheck
Dim xCount
Dim xIdx
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	apShoriMode			= Trim(CStr(Request("ShoriMode")))
	apConvertKbn		= objBASP.Base64(Trim(CStr(Request("ConvertKbn"))), 5)
	apConvertKbnName	= objBASP.Base64(Trim(CStr(Request("ConvertKbnName"))), 5)
	apRowIndex			= CLng(Trim(CStr(Request("RowIndex"))))
	apAddFlg			= Trim(CStr(Request("AddFlg")))
	
	Set objBASP = Nothing
	
	If apShoriMode = "1" Then
		'保存処理
		
		Set objBASP = Server.CreateObject("BASP21")
		
		xTargetCountSub	= CLng(Trim(CStr(Request("TargetCountSub"))))
		xAspitCode		= Split(CStr(objBASP.Base64(Trim(CStr(Request("AspitCode"))), 5)), CStr(vbTab))
		xKaikeiCode		= Split(CStr(objBASP.Base64(Trim(CStr(Request("KaikeiCode"))), 5)), CStr(vbTab))
		xDeleteCheck	= Split(Trim(CStr(Request("DeleteCheck"))), vbTab)
		
		Set objBASP = Nothing
		
		'DB接続
		If Not(cfConnectDatabase) Then
			apstrMessage = MSG_ERR001
			'エラーログ
			apstrDetail = "asMain(convert_sub_Control.asp):" & err.Description
			Call asErrorLogTxt(apstrDetail)
			Call asMake_MessageHtmlSub(apstrMessage, -1)
			Exit Sub
		End If
		
		objConn.BeginTrans
		
		If Not(afDeleteConvertTable()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asMake_MessageHtmlSub(apstrMessage, -1)
			Exit Sub
		End If
		For xIdx = 0 To xTargetCountSub - 1
			If CStr(xAspitCode(xIdx)) <> "" And CStr(xDeleteCheck(xIdx)) = "0" Then
				If Not(afInsertConvertTable(xAspitCode(xIdx), xKaikeiCode(xIdx))) Then
					objConn.RollbackTrans
					Call cfCloseDatabase
					Call asMake_MessageHtmlSub(apstrMessage, -1)
					Exit Sub
				End If
			End If
		Next
		If Not(afGetConvertTableCount(xCount)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asMake_MessageHtmlSub(apstrMessage, -1)
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		Call cfCloseDatabase
		
		'保存が終了しました。
		apstrMessage = Replace(MSG_INF018, "{0}", "保存")
		Call asMake_MessageHtmlSub(apstrMessage, xCount)
	Else
	
		'DB接続
		If Not(cfConnectDatabase) Then
			apstrMessage = MSG_ERR001
			'エラーログ
			apstrDetail = "asMain(convert_sub_Control.asp):" & err.Description
			Call asErrorLogTxt(apstrDetail)
			Call asMake_MessageHtmlSub(apstrMessage, -1)
			Exit Sub
		End If
			
		If afGetConvertTableData(apConvertSubDataTbl, apConvertSubDataCnt) Then
			Call asCreateConvertSubHtml()
		Else
			Call asMake_MessageHtmlSub(apstrMessage, -1)
		End If
		
		Call cfCloseDatabase
	End If
End Sub

Function afGetConvertTableData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetConvertTableData
'*	機能概要		: 売上データ変換表データの取得処理
'*	引数			: ByRef rListTbl：ユーザリストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xParameterList
Dim xResultCode

	
	afGetConvertTableData = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [変換元ＣＤ]"
	xStr = xStr & ",[変換先ＣＤ]"
	xStr = xStr & " FROM [M_売上ﾃﾞｰﾀ変換表]"
	xStr = xStr & " WHERE [企業CD]= ? "
	Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
	
	xStr = xStr & " AND [変換区分]= ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)

    xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, rListCnt, rListTbl, "afGetConvertTableData(convert_sub_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	afGetConvertTableData = True
	
End Function

Function afGetConvertTableCount(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetConvertTableCount
'*	機能概要		: 売上データ変換表データの件数取得処理
'*	引数			: ByRef rValue：件数データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xParameterList
Dim xResultCode
	
	afGetConvertTableCount = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " COUNT(*)"
	xStr = xStr & " FROM [M_売上ﾃﾞｰﾀ変換表]"
	xStr = xStr & " WHERE [企業CD]= ? " '
	Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
	
	xStr = xStr & " AND [変換区分]= ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)

    xResultCode = cfSelectFirstData_CPT(xStr, xParameterList, rValue, "afGetConvertTableCount(convert_sub_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        rValue = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing
        apstrMessage = MSG_ERR001
        Exit Function
    End Select

	Set xParameterList = Nothing
	afGetConvertTableCount = True
	
End Function

Function afDeleteConvertTable()
'************************************************************************
'*	関数名			: Function afDeleteConvertTable
'*	機能概要		: 売上データ変換表データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xParameterList
Dim xResultCode
	
	afDeleteConvertTable = False
		
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "DELETE FROM [M_売上ﾃﾞｰﾀ変換表]"
	xStr = xStr & " WHERE [企業CD]= ? "
	Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
				
	xStr = xStr & "   AND [変換区分] = ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afDeleteConvertTable(convert_sub_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Set xParameterList = Nothing 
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
	
	afDeleteConvertTable = True
	
End Function

Function afInsertConvertTable(ByVal vAspitCode, ByVal vKaikeiCode)
'************************************************************************
'*	関数名			: Function afInsertConvertTable
'*	機能概要		: 売上データ変換区分データの追加処理
'*	引数			: ByVal vAspitCode 変換元ＣＤ(IN)
'*					: ByVal vKaikeiCode 変換先ＣＤ(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xParameterList
Dim xResultCode

	afInsertConvertTable = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "INSERT INTO [M_売上ﾃﾞｰﾀ変換表]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[変換元ＣＤ]"
	xStr = xStr & ",[変換先ＣＤ]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " VALUES "

	xStr = xStr & "( ? "
	Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
				
	xStr = xStr & ", ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)
				
	xStr = xStr & ", ? "
	Call xParameterList.AddVarchar(vAspitCode, 30)

	xStr = xStr & ", ? "
	Call xParameterList.AddVarchar(vKaikeiCode, 30)
							
	xStr = xStr & ", ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
				
	xStr = xStr & ", ? ) "
	Call xParameterList.AddVarchar(cfSetDateTime(), 19)	
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afInsertConvertTable(convert_sub_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Set xParameterList = Nothing 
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
	
	afInsertConvertTable = True
	
End Function
%>
