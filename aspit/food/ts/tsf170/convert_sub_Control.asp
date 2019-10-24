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
<!--#INCLUDE FILE="../tsf170/const.asp"-->

<!--#INCLUDE FILE="../tsf170/default_html.asp"-->
<!--#INCLUDE FILE="../tsf170/default_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/convert_html.asp"-->
<!--#INCLUDE FILE="../tsf170/convert_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/convert_sub_View.asp"-->
<%
'************************************************************************
'*	ファイル名		: convert_sub_Control.asp
'*	機能概要		: 仕入実績データダウンロード：仕入実績データ変換表設定画面のコントロール
'*	備考			: 
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim apShoriMode					'処理モード
Dim apConvertKbn				'変換区分
Dim apConvertKbnName			'変換区分名
Dim apRowIndex
Dim apAddFlg
Dim apConvertSubDataTbl()		'M_仕入実績データ変換表データ
Dim apConvertSubDataCnt			'M_仕入実績データ変換表データ件数

	'セッションチェック
	If Not cfSessionCheck_t() Then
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
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim objBASP
Dim xTargetCountSub
Dim xAspitCode
Dim xShiireJissekiCode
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
		xShiireJissekiCode		= Split(CStr(objBASP.Base64(Trim(CStr(Request("ShiireJissekiCode"))), 5)), CStr(vbTab))
		xDeleteCheck	= Split(Trim(CStr(Request("DeleteCheck"))), vbTab)
		
		Set objBASP = Nothing
		
		'DB接続
		If Not(cfConnectDatabase) Then
			apstrMessage = MSG_ERR001
			'エラーログ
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
				If Not(afInsertConvertTable(xAspitCode(xIdx), xShiireJissekiCode(xIdx))) Then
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
'*	機能概要		: 仕入実績データ変換表データの取得処理
'*	引数			: ByRef rListTbl：ユーザリストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim xParameterList

	
	afGetConvertTableData = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [変換元CD]"
	xStr = xStr & ",[変換先CD]"
	xStr = xStr & " FROM [M_仕入実績データ変換表]"
	xStr = xStr & " WHERE [企業CD]= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	
	xStr = xStr & " AND [変換区分]= ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)


	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetConvertTableData(convert_sub_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		apstrMessage = MSG_ERR001
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	Set xParameterList = Nothing
	afGetConvertTableData = True
	
End Function

Function afGetConvertTableCount(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetConvertTableCount
'*	機能概要		: 仕入実績データ変換表データの件数取得処理
'*	引数			: ByRef rValue：件数データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim xParameterList
	
	afGetConvertTableCount = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " COUNT(*)"
	xStr = xStr & " FROM [M_仕入実績データ変換表]"
	xStr = xStr & " WHERE [企業CD]= ? " '
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	
	xStr = xStr & " AND [変換区分]= ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)


	Select Case cfGetSearchData_Param(xStr, xParameterList, rValue, "afGetConvertTableCount(convert_sub_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Case SQL_NG
		Set xParameterList = Nothing
        apstrMessage = MSG_ERR001
        Exit Function
    Case SQL_DATA_NONE
        rValue = 0
    Case Else
        'SQL_SUCCESS
    End Select

	Set xParameterList = Nothing
	afGetConvertTableCount = True
	
End Function

Function afDeleteConvertTable()
'************************************************************************
'*	関数名			: Function afDeleteConvertTable
'*	機能概要		: 仕入実績データ変換表データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim xRecCnt
Dim xParameterList
	
	afDeleteConvertTable = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "DELETE FROM [M_仕入実績データ変換表]"
	xStr = xStr & " WHERE [企業CD]= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
				
	xStr = xStr & "   AND [変換区分] = ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)
	
	'DELETE実行
	If Not(cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeleteConvertTable(convert_sub_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)) Then
		'DBエラー発生時
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		Exit Function
	Else
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If
				
	
	
	afDeleteConvertTable = True
	
End Function

Function afInsertConvertTable(ByVal vAspitCode, ByVal vShiireJissekiCode)
'************************************************************************
'*	関数名			: Function afInsertConvertTable
'*	機能概要		: 仕入実績データ変換区分データの追加処理
'*	引数			: ByVal vAspitCode 変換元CD(IN)
'*					: ByVal vShiireJissekiCode 変換先CD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim xRecCnt
Dim xParameterList

	afInsertConvertTable = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "INSERT INTO [M_仕入実績データ変換表]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[変換元CD]"
	xStr = xStr & ",[変換先CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " VALUES "

	xStr = xStr & "( ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
				
	xStr = xStr & ", ? "
	Call xParameterList.AddVarchar(apConvertKbn, 4)
				
	xStr = xStr & ", ? "
	Call xParameterList.AddVarchar(vAspitCode, 30)

	xStr = xStr & ", ? "
	Call xParameterList.AddVarchar(vShiireJissekiCode, 30)
							
	xStr = xStr & ", ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
				
	xStr = xStr & ", ? ) "
	Call xParameterList.AddVarchar(cfSetDateTime(), 19)	
	
	'INSERT実行
	If Not(cfExecSql_Param(xStr, xParameterList, xRecCnt, "afInsertConvertTable(convert_sub_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)) Then
		'DBエラー発生時
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		Exit Function
	Else
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
	End If

	
	afInsertConvertTable = True
	
End Function
%>
