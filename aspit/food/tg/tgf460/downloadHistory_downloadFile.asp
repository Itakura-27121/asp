<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf460/const.asp"-->
<!--#INCLUDE FILE="../tgf460/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : uploadHistory_downloadFile.asp
'*  機能概要    : アップロード履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'*              : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
	'■変数宣言
	Dim apstrPatternCd
	Dim apstrDate
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
	
	'POSTされた値を取得
	apstrLogName		= cfRequestToCStr("hidLogName")
	apstrPatternCd		= cfRequestToCStr("hidPatternCd")
	apstrDate			= cfRequestToCStr("hidDate")
	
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
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xFilePath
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
	xSql = xSql & " [ﾌｧｲﾙﾊﾟｽ]"
	xSql = xSql & " FROM [L_在庫DL定期出力結果] WITH(NOLOCK)"
	xSql = xSql & " WHERE [ﾊﾟﾀｰﾝCD] = ?"
	xSql = xSql & " AND   [処理開始日時] = ?"
	Call xParameterList.AddNumeric(apstrPatternCd, 5, 0)	'ﾊﾟﾀｰﾝCD:Numeric(5, 0)
	Call xParameterList.AddVarchar(apstrDate, 19)	'開始日時:Varchar(19)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFile(uploadHistory_downloadFile.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		xFilePath = Trim(CStr(xTempTbl(0, 0)))
		apstrFilePath = Mid(xFilePath, 1, InstrRev(xFilePath, "\") - 1)
		apstrFileName = Mid(xFilePath, InstrRev(xFilePath, "\") + 1)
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
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim objBASP
	Call csOutputLogDebug("asCreateDownloadResponse(uploadHistory_downloadFile.asp)", "apstrFileName＝" & apstrFileName & vbCrLf _
						& "apstrFilePath＝" & apstrFilePath & "\" & apstrFileName, apblnConst_DebugMode)
	Set objBASP = Server.CreateObject("BASP21")
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=" & apstrFileName
	Response.BinaryWrite objBASP.BinaryRead(apstrFilePath & "\" & apstrFileName)
	Set objBASP = Nothing
	Response.End()
End Sub
%>
