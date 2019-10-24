<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf040/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_downloadFile.asp
'*  機能概要    : ダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	'■変数宣言
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngRecordNumber           '行番号
	Dim apstrFilePath				'ファイルパス
	Dim apstrFileName				'ファイル名
	
	
	'POSTされた値を取得
	apstrLogName				= cfRequestToCStr("hidLogName")
	apstrWorkCreateDate			= cfRequestToCStr("hidCreateDate")
	aplngRecordNumber           = cfRequestToCLng("hidRecordNumber",0)
	apstrFilePath               = cfRequestToCStr("hidFilePath")
	apstrFileName				= cfRequestToCStr("hidFileName")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' ダウンロードレスポンス作成
	'--------------------------------------------------
	Call asCreateDownloadResponse()



Sub asCreateDownloadResponse()
'************************************************************************
'*  関数名      : Sub asCreateDownloadResponse()
'*  機能概要    : ダウンロードレスポンス作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim objBASP
    
    
    Call csOutputLogDebug("asCreateDownloadResponse(meisai_downloadFile.asp)", "apstrFileName＝" & apstrFileName & " " _
						& "apstrFilePath＝" & apstrFilePath, apblnConst_DebugMode)
	Set objBASP = Server.CreateObject("BASP21")
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=""" & apstrFileName & """"
	Response.BinaryWrite objBASP.BinaryRead(apstrFilePath)
	Set objBASP = Nothing
	Response.End()
    
    
    
    
End Sub
%>
