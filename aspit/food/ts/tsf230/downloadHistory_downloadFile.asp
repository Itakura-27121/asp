<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->

<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->

<%
'************************************************************************
'*  ファイル名  : uploadHistory_downloadFile.asp
'*  機能概要    : アップロード履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*				: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
	'■変数宣言
	Dim apstrPatternCd
	Dim apstrDate
	Dim apstrMotoFileName	'元ファイル名
	Dim apstrExtension		'ファイル拡張子
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
	Dim apstrLogName		'ログ名称
	'POSTされた値を取得
	apstrLogName		= Request("hidLogName")
	apstrPatternCd		= Request("hidPatternCd")
	apstrDate			= Request("hidDate")
	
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
'*				: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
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
	xSql = xSql & " FROM [L_会計連携DL履歴] WITH(NOLOCK)"
	xSql = xSql & " WHERE [ﾊﾟﾀｰﾝCD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND   [処理開始日時] = ?"
	Call xParameterList.AddNumeric(apstrPatternCd, 5, 0)	'ﾊﾟﾀｰﾝCD:Numeric(5, 0)
	Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)	'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrDate, 19)	'開始日時:Varchar(19)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFile(uploadHistory_downloadFile.asp)", apstrLogName, apblnDegugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		xFilePath = cfNullToDefault(Trim(CStr(xTempTbl(0, 0))),"")
		if InstrRev(xFilePath, ".") <> 0 And InstrRev(xFilePath, "\") <> 0 Then
			apstrExtension = Mid(xFilePath, InstrRev(xFilePath, "."))
			apstrMotoFileName = Mid(xFilePath, InstrRev(xFilePath, "\") + 1) 
			xFilePath = Mid(xFilePath, 1, InstrRev(xFilePath, "_") - 1)
			apstrFilePath = Mid(xFilePath, 1, InstrRev(xFilePath, "\") - 1)
			apstrFileName = Mid(xFilePath, InstrRev(xFilePath, "\") + 1) & apstrExtension
		End If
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
'*				: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
	Dim objBASP
	Call csOutputLogDebug("asCreateDownloadResponse(uploadHistory_downloadFile.asp)", "apstrFileName＝" & apstrFileName & vbCrLf _
						& "apstrFilePath＝" & apstrFilePath & "\" & apstrFileName, apblnDegugMode)
	Set objBASP = Server.CreateObject("BASP21")
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=""" & CSV_FILENAME & """"
	Response.BinaryWrite objBASP.BinaryRead(apstrFilePath & "\" & apstrMotoFileName)
	Set objBASP = Nothing
	Response.End()
End Sub
%>
