<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tgp230/const.asp"-->
<!--#INCLUDE FILE="../tgp230/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 締実行ボタン押下処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
	Dim apstrUserId					'ユーザID

	
	'POSTされた値を取得
On Error Resume Next
	apstrLogName         = cfRequestToCStr("strLogName")
	aplngLogonKigyoCd    = cfRequestToCLng("lngKigyoCd", 0)
	apstrSimeNengetu     = cfRequestToCStr("strSimeNengetu")
	apintKessanDay       = cfRequestToCInt("intKessanDay", 0)
	apintGatsudoFlg      = cfRequestToCInt("intGatsudoFlg", 0)
On Error GoTo 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	apstrUserId = Trim(Session("LogonId"))
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------------
	' 在庫締管理ファイル更新
	'--------------------------------------------------------
	Call asExecuteZaikoKanriF

	
	'--------------------------------------------------------
	' 締処理実行
	'--------------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		Call asExecute_Run
	End If

	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	If apintDefault_ErrCd <> 0 Then
		'エラー発生
		Response.Write("err")
	End If
%>

<%
Sub asExecuteZaikoKanriF()
'************************************************************************
'*  関数名      : Sub asExecuteZaikoKanriF()
'*  機能概要    : 在庫締管理ファイル更新
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xActionRecCnt
	
	'更新データ格納用
	Dim xStatus					'処理ステータス
	Dim xMessage				'処理メッセージ
	Dim xStartDateTime			'処理開始日/更新日付
	xStatus = 1
	xMessage = "在庫締処理を開始しました"
	xStartDateTime = cfSetDatetime()

	'--------------------------
	' G_在庫締管理Fの登録
	'--------------------------

	Set xParameterList = New ParameterList
	
	'G_在庫締管理Fデータの取得
	'SQL文
	xSql = ""
	xSql = "SELECT"
	xSql = xSql & " [G_在庫締管理F].[締年月]"
	xSql = xSql & " FROM [G_在庫締管理F]"
	xSql = xSql & " WHERE [G_在庫締管理F].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	xSql = xSql & "   AND [G_在庫締管理F].[締年月] = ?"
	Call xParameterList.AddVarchar(apstrSimeNengetu, 7)			'締年月:Varchar(7)
	
	'SQL実行
	Select Case cfIsExistData_Param(xSql, xParameterList, "asExecuteSime(meisai_ajax_execute.asp)" ,apstrLogName ,apblnConst_DebugMode)
		Case SQL_SUCCESS

			'パラメータのクリア
			xParameterList.Clear

			'---------------
			' 更新処理
			'---------------
			xSql = ""
			xSql = " UPDATE [G_在庫締管理F] "
			xSql = xSql & " SET "
			xSql = xSql & "     [処理回] = [G_在庫締管理F].[処理回] + 1"
			xSql = xSql & "    ,[処理ｽﾃｰﾀｽ] = ?"
			Call xParameterList.AddNumeric(xStatus, 1, 0)				'処理ｽﾃｰﾀｽ:Numeric(1, 0)
			xSql = xSql & "    ,[処理ﾒｯｾｰｼﾞ] = ?"
			Call xParameterList.AddVarchar(xMessage, 200)				'処理ﾒｯｾｰｼﾞ:Varchar(200)
			xSql = xSql & "    ,[処理開始日] = ?"
			Call xParameterList.AddVarchar(xStartDateTime, 19)			'処理開始日:Varchar(19)
			xSql = xSql & "    ,[ﾕｰｻﾞID] = ?"
			Call xParameterList.AddVarchar(apstrUserId, 8)				'ﾕｰｻﾞID:Varchar(8)
			xSql = xSql & "    ,[更新日付] = ?"
			Call xParameterList.AddVarchar(xStartDateTime, 19)			'更新日付:Varchar(19)

			xSql = xSql & " WHERE [G_在庫締管理F].[企業CD] = ?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
			xSql = xSql & "   AND [G_在庫締管理F].[締年月] = ?"
			Call xParameterList.AddVarchar(apstrSimeNengetu, 7)			'締年月:Varchar(7)
		Case SQL_DATA_NONE

			'パラメータのクリア
			xParameterList.Clear

			'---------------
			' 登録処理
			'---------------
			xSql = ""
			xSql = " INSERT INTO [G_在庫締管理F] "
			xSql = xSql & " ( "
			xSql = xSql & "   [企業CD] "
			xSql = xSql & "  ,[締年月]"
			xSql = xSql & "  ,[処理回] "
			xSql = xSql & "  ,[処理ｽﾃｰﾀｽ] "
			xSql = xSql & "  ,[処理ﾒｯｾｰｼﾞ] "
			xSql = xSql & "  ,[処理開始日] "
			xSql = xSql & "  ,[ﾕｰｻﾞID] "
			xSql = xSql & "  ,[更新日付] "
			xSql = xSql & " ) "
			xSql = xSql & " VALUES "
			xSql = xSql & " ( "
			xSql = xSql & "   ? "
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
			xSql = xSql & "  ,? "
			Call xParameterList.AddVarchar(apstrSimeNengetu, 7)			'締年月:Varchar(7)
			xSql = xSql & "  ,1 "										'処理回:1(固定値)
			xSql = xSql & "  ,? "
			Call xParameterList.AddNumeric(xStatus, 1, 0)				'処理ｽﾃｰﾀｽ:Numeric(1, 0)
			xSql = xSql & "  ,? "
			Call xParameterList.AddVarchar(xMessage, 200)				'処理ﾒｯｾｰｼﾞ:Varchar(200)
			xSql = xSql & "  ,? "
			Call xParameterList.AddVarchar(xStartDateTime, 19)			'処理開始日:Varchar(19)
			xSql = xSql & "  ,? "
			Call xParameterList.AddVarchar(apstrUserId, 8)				'ﾕｰｻﾞID:Varchar(8)
			xSql = xSql & "  ,? "
			Call xParameterList.AddVarchar(xStartDateTime, 19)			'更新日付:Varchar(19)
			xSql = xSql & " ) "
		Case SQL_NG
			apintDefault_ErrCd = SQL_NG
			Exit Sub
	End Select

	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xActionRecCnt, "asExecuteSime(meisai_ajax_execute.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = SQL_NG
	End If
	
End Sub
%>

<%
Sub asExecute_Run()
'************************************************************************
'*  関数名      : Sub asExecute_Run()
'*  機能概要    : 締処理実行
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
	Dim wshShell		'オブジェクト
	Dim xstrCommand		'VBに渡す引数 [企業CD(8),締年月(7),締日(2),月度フラグ(1),ユーザ(8)]

	xstrCommand = RIGHT("00000000" & CStr(aplngLogonKigyoCd),8)  
	xstrCommand = xstrCommand & CStr(apstrSimeNengetu)
	xstrCommand = xstrCommand & CStr(apintKessanDay)
	xstrCommand = xstrCommand & CStr(apintGatsudoFlg)
	xstrCommand = xstrCommand & RIGHT("        " & CStr(apstrUserId),8)
	
	Set wshShell = Server.CreateObject("WScript.Shell")
	
	wshShell.Run SERVER_EXEPATH & P_CON_EXECUTE_NAME & " " & xstrCommand & ASPIT_TYPE

	Set wshShell = Nothing
	
	If err <> 0 Then
		apintDefault_ErrCd = SQL_NG
	End If

End Sub
%>
