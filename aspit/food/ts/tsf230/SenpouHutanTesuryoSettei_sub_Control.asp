<%@ Language=VBScript %>
<% Option Explicit %>
<!-- SenpouHutanTesuryoSettei_sub_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="common_vbs.asp"-->
<!--#INCLUDE FILE="SenpouHutanTesuryoSettei_sub_View.asp"-->
<%
'************************************************************************
'*	ファイル名		: SenpouHutanTesuryoSettei_sub_Control.asp
'*	機能概要		: 会計連携ダウンロード：先方負担手数料設定画面のコントロール
'*	備考			: 
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************
Dim apShoriMode					'処理モード
Dim apSenpouHutanTesuryoSetteiKbn				'変換区分
Dim apSenpouHutanTesuryoSetteiKbnName			'変換区分名
Dim apRowIndex
Dim apAddFlg
Dim apSenpouHutanTesuryoSetteiSubDataTbl()		'M_会計連携変換表データ
Dim apSenpouHutanTesuryoSetteiSubDataCnt			'M_会計連携変換表データ件数

	'セッションチェック
	If Not cfSessionCheck_t() Then
		apstrDetail = "(SenpouHutanTesuryoSettei_sub_Control.asp):" & err.Description & "SESSION ERROR"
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
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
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
	apSenpouHutanTesuryoSetteiKbn		= objBASP.Base64(Trim(CStr(Request("SenpouHutanTesuryoSetteiKbn"))), 5)
	apSenpouHutanTesuryoSetteiKbnName	= objBASP.Base64(Trim(CStr(Request("SenpouHutanTesuryoSetteiKbnName"))), 5)
	apRowIndex			= CInt(Trim(CStr(Request("RowIndex"))))
	apAddFlg			= Trim(CStr(Request("AddFlg")))
	
	Set objBASP = Nothing
	
	If apShoriMode = "1" Then
		'保存処理
		
		Set objBASP = Server.CreateObject("BASP21")
		
		xTargetCountSub	= CInt(Trim(CStr(Request("TargetCountSub"))))
		xAspitCode		= Split(CStr(objBASP.Base64(Trim(CStr(Request("AspitCode"))), 5)), CStr(vbTab))
		xKaikeiCode		= Split(CStr(objBASP.Base64(Trim(CStr(Request("KaikeiCode"))), 5)), CStr(vbTab))
		xDeleteCheck	= Split(Trim(CStr(Request("DeleteCheck"))), vbTab)
		
		Set objBASP = Nothing
		
		'DB接続
		If Not(cfConnectDatabase) Then
			apstrMessage = MSG_ERR001
			'エラーログ
			apstrDetail = "asMain(SenpouHutanTesuryoSettei_sub_Control.asp):" & err.Description
			Call asErrorLogTxt(apstrDetail)
			Call asMake_MessageHtmlSub(apstrMessage, -1)
			Exit Sub
		End If
		
		objConn.BeginTrans
		
		If Not(afDeleteSenpouHutanTesuryoSetteiTable()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asMake_MessageHtmlSub(apstrMessage, -1)
			Exit Sub
		End If
		For xIdx = 0 To xTargetCountSub - 1
			If CStr(xAspitCode(xIdx)) <> "" And CStr(xDeleteCheck(xIdx)) = "0" Then
				If Not(afInsertSenpouHutanTesuryoSetteiTable(xAspitCode(xIdx), xKaikeiCode(xIdx))) Then
					objConn.RollbackTrans
					Call cfCloseDatabase
					Call asMake_MessageHtmlSub(apstrMessage, -1)
					Exit Sub
				End If
			End If
		Next
		If Not(afGetSenpouHutanTesuryoSetteiTableCount(xCount)) Then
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
		If afGetSenpouHutanTesuryoSetteiTableData(apSenpouHutanTesuryoSetteiSubDataTbl, apSenpouHutanTesuryoSetteiSubDataCnt) Then
			Call asCreateSenpouHutanTesuryoSetteiSubHtml()
		Else
			Call asMake_MessageHtmlSub(apstrMessage, -1)
		End If
	End If
End Sub

Function afGetSenpouHutanTesuryoSetteiTableData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetSenpouHutanTesuryoSetteiTableData
'*	機能概要		: 先方負担手数料データの取得処理
'*	引数			: ByRef rListTbl：ユーザリストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	
	afGetSenpouHutanTesuryoSetteiTableData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [変換元ＣＤ]"
	xStr = xStr & ",[変換先ＣＤ]"
	xStr = xStr & " FROM [M_会計連携変換表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & " AND [変換区分]='" & apSenpouHutanTesuryoSetteiKbn & "'"
	Call asOutputDebugModeSqlLogTxt("afGetSenpouHutanTesuryoSetteiTableData(SenpouHutanTesuryoSettei_sub_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, True)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetSenpouHutanTesuryoSetteiTableData(SenpouHutanTesuryoSettei_sub_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetSenpouHutanTesuryoSetteiTableData = True
	
End Function

Function afGetSenpouHutanTesuryoSetteiTableCount(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetSenpouHutanTesuryoSetteiTableCount
'*	機能概要		: 先方負担手数料データの件数取得処理
'*	引数			: ByRef rValue：件数データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	
	afGetSenpouHutanTesuryoSetteiTableCount = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " COUNT(*)"
	xStr = xStr & " FROM [M_会計連携変換表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & " AND [変換区分]='" & apSenpouHutanTesuryoSetteiKbn & "'"
	Call asOutputDebugModeSqlLogTxt("afGetSenpouHutanTesuryoSetteiTableCount(SenpouHutanTesuryoSettei_sub_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetSenpouHutanTesuryoSetteiTableCount(SenpouHutanTesuryoSettei_sub_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetSenpouHutanTesuryoSetteiTableCount = True
	
End Function

Function afDeleteSenpouHutanTesuryoSetteiTable()
'************************************************************************
'*	関数名			: Function afDeleteSenpouHutanTesuryoSetteiTable
'*	機能概要		: 先方負担手数料データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteSenpouHutanTesuryoSetteiTable = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [M_会計連携変換表]"
	xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
	xStr = xStr & "   AND [変換区分] = '" & apSenpouHutanTesuryoSetteiKbn & "'"
	Call asOutputDebugModeSqlLogTxt("afDeleteSenpouHutanTesuryoSetteiTable(SenpouHutanTesuryoSettei_sub_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteSenpouHutanTesuryoSetteiTable(SenpouHutanTesuryoSettei_sub_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	afDeleteSenpouHutanTesuryoSetteiTable = True
	
End Function

Function afInsertSenpouHutanTesuryoSetteiTable(ByVal vAspitCode, ByVal vKaikeiCode)
'************************************************************************
'*	関数名			: Function afInsertSenpouHutanTesuryoSetteiTable
'*	機能概要		: 会計連携変換区分データの追加処理
'*	引数			: ByVal vAspitCode 変換元ＣＤ(IN)
'*					: ByVal vKaikeiCode 変換先ＣＤ(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xRecCnt

	afInsertSenpouHutanTesuryoSetteiTable = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [M_会計連携変換表]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[変換元ＣＤ]"
	xStr = xStr & ",[変換先ＣＤ]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " VALUES "
	xStr = xStr & "(" & Session("WK_ComCd")
	xStr = xStr & ",'" & apSenpouHutanTesuryoSetteiKbn & "'"
	xStr = xStr & ",'" & vAspitCode & "'"
	xStr = xStr & ",'" & vKaikeiCode & "'"
	xStr = xStr & ",'" & SESSION("LogonID") & "'"
	xStr = xStr & ",'" & cfSetDateTime() & "')"
	Call asOutputDebugModeSqlLogTxt("afInsertSenpouHutanTesuryoSetteiTable(SenpouHutanTesuryoSettei_sub_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertSenpouHutanTesuryoSetteiTable(SenpouHutanTesuryoSettei_sub_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Else
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
	
	afInsertSenpouHutanTesuryoSetteiTable = True
	
End Function
%>
