<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<!--#INCLUDE FILE="../tmf740/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : uploadHistory_downloadFile.asp
'*  機能概要    : アップロード履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'************************************************************************
	'■変数宣言
	Dim apstrShoriId
	Dim apintFileType
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
	
	'POSTされた値を取得
	apstrLogName		= cfRequestToCStr("hidLogName")
	apstrShoriId		= cfRequestToCStr("hidShoriId")
	apintFileType		= cfRequestToCInt("hidFileType", 1)
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' ファイル情報取得処理
	'--------------------------------------------------
	If Not(afGetFile()) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' ダウンロードレスポンス作成
	'--------------------------------------------------
	Call asCreateDownloadResponse()
	
Function afGetFile()
'************************************************************************
'*  関数名      : Function afGetFile
'*  機能概要    : ファイル情報取得処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetFile = False
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Function
	End If
	
	'登録処理
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	If apintFileType = 2 Then
		xSql = xSql & " 'err_' + [処理対象ﾌｧｲﾙ名]"
		xSql = xSql & ",[ｴﾗｰﾌｧｲﾙ名]"
	Else
		xSql = xSql & " [処理対象ﾌｧｲﾙ名]"
		xSql = xSql & ",[ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名]"
	End If	
	xSql = xSql & " FROM [L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_OB] WITH(NOLOCK)"
	xSql = xSql & " WHERE [処理ID] = ?"
	Call xParameterList.AddNumeric(apstrShoriId, 32, 0)	'処理ID:Numeric(32, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFile(uploadHistory_downloadFile.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		apstrFileName = Trim(CStr(xTempTbl(0, 0)))
		apstrFilePath = Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\" & Trim(CStr(xTempTbl(1, 0)))
		afGetFile = True
	End Select
	Set xParameterList = Nothing
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
End Function

Sub asCreateDownloadResponse()
'************************************************************************
'*  関数名      : Sub asCreateDownloadResponse()
'*  機能概要    : ダウンロードレスポンス作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Dim objBASP
	Call csOutputLogDebug("asCreateDownloadResponse(uploadHistory_downloadFile.asp)", "apstrFileName＝" & apstrFileName & vbCrLf _
						& "apstrFilePath＝" & apstrFilePath, apblnConst_DebugMode)
	Set objBASP = Server.CreateObject("BASP21")
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=" & apstrFileName
	Response.BinaryWrite objBASP.BinaryRead(apstrFilePath)
	Set objBASP = Nothing
	Response.End()
End Sub
%>
