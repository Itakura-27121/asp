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
'*  ファイル名  : meisai_ajax_dispmsg.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
	Dim apstrDispMsg				'処理メッセージ(表示用)
	Dim apstrDispColor				'処理メッセージ色(表示用)

	'POSTされた値を取得
On Error Resume Next
	apstrLogName         = cfRequestToCStr("strLogName")
	aplngLogonKigyoCd    = cfRequestToCLng("lngKigyoCd", 0)
	apstrSimeNengetu     = cfRequestToCStr("strSimeNengetu")
On Error GoTo 0


	'--------------------------------------------------
	' セッションチェック
	'--------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' 在庫締管理ファイルの処理フラグをチェック
	'--------------------------------------------------
	apintDefault_ErrCd = 0
	apstrSyoriStatus = 0
	Call asCheck_ZaikoKanriF

	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	
	'--------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------
	Response.Clear()
	If apintDefault_ErrCd <> 0 Then
		'エラー発生
		Response.Write("err")
	Else
		If CInt(apstrSyoriStatus) = P_CON_ZAIKO_PROCESS Then
			'処理中
			Response.Write("execute")
		Else
			'処理完了
			Response.Write(apstrSyoriMsg)
		End If 
	End If
%>

<%
Sub asCheck_ZaikoKanriF()
'************************************************************************
'*  関数名      : Sub asCheck_ZaikoKanriF()
'*  機能概要    : 在庫締管理ファイルの処理フラグをチェック
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()

	Set xParameterList = New ParameterList
	
	'G_在庫締管理Fデータの取得
	'SQL文
	xSql = ""
	xSql = "SELECT"
	xSql = xSql & "  [G_在庫締管理F].[処理ｽﾃｰﾀｽ]"
	xSql = xSql & " ,[G_在庫締管理F].[処理ﾒｯｾｰｼﾞ]"
	xSql = xSql & " FROM [G_在庫締管理F]"
	xSql = xSql & " WHERE [G_在庫締管理F].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	xSql = xSql & "   AND [G_在庫締管理F].[締年月] = ?"
	Call xParameterList.AddVarchar(apstrSimeNengetu, 7)			'締年月:Varchar(7)

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCheck_ZaikoKanriF(meisai_ajax_dispmsg.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_SUCCESS
			apstrSyoriStatus = xTempTbl(0, 0)
			apstrSyoriMsg = xTempTbl(1, 0)
		Case SQL_DATA_NONE
			apintDefault_ErrCd = SQL_DATA_NONE
		Case SQL_NG
			apintDefault_ErrCd = SQL_NG
	End Select

End Sub
%>

