<%@ Language=VBScript %>
<% Option Explicit %>
<!-- uploadhistory_fileDL.asp -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->		<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tmf480/const.asp"-->

<%
'************************************************************************
'*  ファイル名  : uploadhistory_fileDL.asp
'*  機能概要    : アップロード履歴用のファイルのダウンロード処理
'*  備考        :
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
	'■変数宣言
	Dim xParameterList
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xFileName
	Dim xFilePath
    Dim xResultCode
    Dim xDownloadResultCode
	'引継値保持用変数
	Dim xstrShoriID		'処理ID
	Dim xstrFileKubun	'ファイル区分(1:バックアップファイル、2:エラーファイル)
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'--------------------------------------------------------
	'引継値の取得
	'--------------------------------------------------------
	xstrShoriID   = Trim(CStr(Request("hidShoriID")))
	xstrFileKubun = Trim(CStr(Request("hidFileKubun")))
	apstrLogName  = cfRequestToCStr("hidLogName")
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' ファイル情報取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList	
	
	xSql = ""
	xSql = xSql & "SELECT 処理対象ﾌｧｲﾙ名"
	If xstrFileKubun = "1" Then
		xSql = xSql & "     , ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名"
	Else
		xSql = xSql & "     , ｴﾗｰﾌｧｲﾙ名"
	End If
	xSql = xSql & "  FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材"
	xSql = xSql & " WHERE 処理ID = ?"
	Call xParameterList.AddNumeric(xstrShoriID, 32, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql,xParameterList,xTempCnt, xTempTbl,"afGetWkTanituData(uploadhistory_fileDL.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_DATA_NONE,SQL_NG
		Call cfCloseDatabase
		Response.Clear()
        If cfSystemRetryPossible(xResultCode) Then
            xDownloadResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            xDownloadResultCode = 99
        End If
	    'エラーメッセージ表示
        Response.Redirect "default.asp?hidShoriMode=" & P_CON_SHORI_MODE_DOWNLOAD_ERROR _
                        & "&hidDownloadResult=" & xDownloadResultCode
		Response.End()
    End Select
	
	'取得ﾌｧｲﾙﾊﾟｽ
	xFileName = Trim(CStr(xTempTbl(0, 0)))
	If xstrFileKubun = "2" Then
		xFileName = "err_" & xFileName
	End If
	xFilePath = Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\" & Trim(CStr(xTempTbl(1, 0)))
	'xFilePath = "\\Aspitfsq\AspFileBackup_Kaihatsu" & "\" & Trim(CStr(xTempTbl(1, 0)))
	
	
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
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

