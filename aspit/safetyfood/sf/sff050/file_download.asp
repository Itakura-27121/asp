<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev13.9.24 file_download.asp -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : file_download.asp
'*  機能概要　　　: ファイルのダウンロードダイアログを開く
'*  備考　　　　　:
'*  更新履歴　　　: Rev11.7.24 新規作成 by 鈴木
'*                : Rev12.11.1 ファイルDL時にダイアログで保存せずに開くを選択すると次のダウンロードが出来ないバグ修正 by 鈴木
'*                : Rev13.9.24 項目選択ダウンロード対応 by 成尾
'************************************************************************
	'■変数宣言
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xTemp2Cnt
	Dim xTemp2Tbl()
	Dim xFileName
	Dim xFilePath
	Dim xstrDataTime
	Dim xstrDataTime1
	Dim xstrDataTime2
	'引継値保持用変数
	Dim xstrSessionId		'セッションID
	Dim xstrWorkDateTime	'作成日時
	Dim xstrShoriMode		'処理モード (1:ダウンロード 2:カタログ)
	Dim xstrPatternID       'パターンID
	Dim xstrDLPatternID       'パターンID

	
	'引継値の取得
	xstrSessionId    = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime = Trim(CStr(Request("hidWorkDateTime")))
	xstrShoriMode    = Trim(CStr(Request("hidShoriMode")))
	xstrPatternID = Trim(CStr(Request("hidPatternID")))

	
	
	'--------------------------------------------------
	' 処理モード：ダウンロード時のリネーム処理
	'--------------------------------------------------
	If xstrShoriMode = "1" Then
	    '--------------------------------------------------
	    ' DB接続
	    '--------------------------------------------------
	    If cfConnectDatabaseSecond = False Then
		    Response.End
	    End If
	    
	    'ファイル名のリネーム処理組込箇所
		xSql = ""
		xSql = xSql & "SELECT DLﾌｧｲﾙ名"
		xSql = xSql & "  FROM MNT_DFSCSV出力パターン"
		xSql = xSql & " WHERE ﾊﾟﾀｰﾝID = " & xstrPatternID
		Select Case cfMkArraySearchData(xSql, xTemp2Cnt, xTemp2Tbl, False)
			Case SQL_NG, SQL_DATA_NONE
				Call csOutputLogTxt(err.number, "(file_download.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Call cfCloseDatabase
				Response.End()
		End Select
			
		'--------------------------------------------------------
	    ' DB接続解除
	    '--------------------------------------------------------
	    Call cfCloseDatabase

	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'処理モード別処置
	Select Case xstrShoriMode
		
		'★ ダウンロード ★
		Case "1"
		
		'--------------------------------------------------------
	    ' ファイル名作成
	    '--------------------------------------------------------

		'ファイル名取得
		xSql = ""
		xSql = xSql & "SELECT 保存先ﾊﾟｽ"
		xSql = xSql & "     , ﾌｧｲﾙ名"
		xSql = xSql & "  FROM WT_処理状況2"
		xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
		xSql = xSql & "   AND 作成日時 = '" & xstrWorkDateTime & "'"
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG, SQL_DATA_NONE
				Call csOutputLogTxt(err.number, "(file_download.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Call cfCloseDatabase
				Response.End()
		End Select
		xFileName = xTempTbl(1, 0)
		If xTemp2Tbl(0,0) <> "" Then
		    xFileName = xTemp2Tbl(0, 0)
		    xstrDataTime = Trim(CStr(Request("hidWorkDateTime")))
		    '【__TIME_YYYYMMDD__】
		    xstrDataTime1 =  left(xstrDataTime,10)
		    xstrDataTime1 =  Replace(xstrDataTime1,"/","")
		    xFileName = Replace(xFileName,"__TIME_YYYYMMDD__",xstrDataTime1)
		    '【__TIME_YYYYMMDDHHMMSS__】
		    xstrDataTime2 = Replace(xstrDataTime,"/","")
		    xstrDataTime2 = Replace(xstrDataTime2,":","")
		    xstrDataTime2 = Replace(xstrDataTime2," ","")
		    xFileName = Replace(xFileName,"__TIME_YYYYMMDDHHMMSS__",xstrDataTime2)
		    '【__ID_LOGONID__】
		    xFileName = Replace(xFileName,"__ID_LOGONID__",Session("LogonID"))
		    '【__ID_SSOLOGONID__】
		    xFileName = Replace(xFileName,"__ID_SSOLOGONID__",Session("SSOLogonID"))  
	    End If
	    
	    If Right(xTempTbl(1, 0), 1) = "\" Then
			    xFilePath = xTempTbl(0, 0) & xTempTbl(1, 0)
		    Else
			    xFilePath = xTempTbl(0, 0) & "\" & xTempTbl(1, 0)
		    End If

			
		'★ カタログ出力 ★
		Case "2"
			xFileName = Trim(CStr(Request("hidPatternId"))) & "_" & Trim(CStr(Request("hidKickDateTime"))) & "_" & Session("LogonID") & ".xls"
			xFilePath = RPT_OUTPUT_PATH & "\" & xFileName
			
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
			
	'--------------------------------------------------
	' レスポンス生成
	'--------------------------------------------------
	Call asFileDownloadResponse(xFileName, xFilePath)
	
	
%>


<%
Sub asFileDownloadResponse(xFileName, xFilePath)
'************************************************************************
'*  関数名		: Sub asFileDownloadResponse() 
'*  機能概要	: ファイルダウンロードのHTMLレスポンスを生成する
'*  引数		: xFileName：ファイル名
'*				: xFilePath：ファイルパス
'*  備考		: 
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
	Dim objBASP
	Set objBASP = Server.CreateObject("BASP21")
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=""" & xFileName & """"
	Response.BinaryWrite objBASP.BinaryRead(xFilePath)
	Set objBASP = Nothing
	Response.End()
End Sub
%>

