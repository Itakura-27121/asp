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
<!--#INCLUDE FILE="common_vbs.asp"-->
<!--#INCLUDE FILE="convert_sub_View.asp"-->
<%
'************************************************************************
'*	ファイル名		: convert_sub_Control.asp
'*	機能概要		: 勤怠データダウンロード：勤怠データ変換表設定画面のコントロール
'*	備考			: 
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim apShoriMode					'処理モード
Dim apConvertKbn				'変換区分
Dim apConvertKbnName			'変換区分名
Dim apRowIndex
Dim apAddFlg
Dim apConvertSubDataTbl()		'M_勤怠データ変換表データ
Dim apConvertSubDataCnt			'M_勤怠データ変換表データ件数
	
    'セッションチェック
	If Not cfValidateSessionConnection() Then
		apstrDetail = "(convert_sub_Control.asp):" & err.Description & "SESSION ERROR"
		Call asErrorLogTxt(apstrDetail)
		Response.End
	End If

	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: メイン処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*				　　: Rev 15.10.1  No.15_035 店舗ごとに部署作成・時間表記対応 by 江崎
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
		If afGetConvertTableData(apConvertSubDataTbl, apConvertSubDataCnt) Then
			Call asCreateConvertSubHtml()
		Else
			Call asMake_MessageHtmlSub(apstrMessage, -1)
		End If
	End If
End Sub

Function afGetConvertTableData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetConvertTableData
'*	機能概要		: 勤怠データ変換表データの取得処理
'*	引数			: ByRef rListTbl：ユーザリストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	
    Dim xResultCode

	afGetConvertTableData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [変換元ＣＤ]"
	xStr = xStr & ",[変換先ＣＤ]"
	xStr = xStr & " FROM [M_勤怠データ変換表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & " AND [変換区分]='" & apConvertKbn & "'"
	
    'データベース接続
	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		Exit Function
	End If

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetConvertTableData(convert_sub_Control.asp)", SESSION("PROCID"), apblnDegugMode)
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
        Call cfCloseDatabase
		Exit Function
    End Select
	
    Call cfCloseDatabase

	afGetConvertTableData = True
	
End Function

Function afGetConvertTableCount(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetConvertTableCount
'*	機能概要		: 勤怠データ変換表データの件数取得処理
'*	引数			: ByRef rValue：件数データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************

    Dim xResultCode
    	
	afGetConvertTableCount = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " COUNT(*)"
	xStr = xStr & " FROM [M_勤怠データ変換表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & " AND [変換区分]='" & apConvertKbn & "'"
	
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetConvertTableCount(convert_sub_Control.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		rValue = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetConvertTableCount = True
	
End Function

Function afDeleteConvertTable()
'************************************************************************
'*	関数名			: Function afDeleteConvertTable
'*	機能概要		: 勤怠データ変換表データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afDeleteConvertTable = False
	
	'SQL文
	xStr = "DELETE FROM [M_勤怠データ変換表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [変換区分] = '" & apConvertKbn & "'"
	
    'DELETE実行   
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afDeleteConvertTable(convert_sub_Control.asp)", SESSION("PROCID"), apblnDegugMode)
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
	
	afDeleteConvertTable = True
	
End Function

Function afInsertConvertTable(ByVal vAspitCode, ByVal vKaikeiCode)
'************************************************************************
'*	関数名			: Function afInsertConvertTable
'*	機能概要		: 勤怠データ変換区分データの追加処理
'*	引数			: ByVal vAspitCode 変換元ＣＤ(IN)
'*					: ByVal vKaikeiCode 変換先ＣＤ(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xRecCnt
Dim xResultCode

	afInsertConvertTable = False
	
	'SQL文
	xStr = "INSERT INTO [M_勤怠データ変換表]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[変換元ＣＤ]"
	xStr = xStr & ",[変換先ＣＤ]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " VALUES "
	xStr = xStr & "(" & Session("WK_ComCd")
	xStr = xStr & ",'" & apConvertKbn & "'"
	xStr = xStr & ",'" & vAspitCode & "'"
	xStr = xStr & ",'" & vKaikeiCode & "'"
	xStr = xStr & ",'" & SESSION("LogonID") & "'"
	xStr = xStr & ",'" & cfSetDateTime() & "')"
	
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsertConvertTable(convert_sub_Control.asp)", SESSION("PROCID"), apblnDegugMode)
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
	
	afInsertConvertTable = True
	
End Function
%>
