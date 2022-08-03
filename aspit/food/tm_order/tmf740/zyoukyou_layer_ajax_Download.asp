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
'*  ファイル名  : zyoukyou_layer_ajax_Download.asp
'*  機能概要    : 登録状況のファイルダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'************************************************************************
	'■変数宣言
	Dim apstrShoriId	
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
	
	'POSTされた値を取得	
	apstrFileName		= cfRequestToCStr("hidFileName")
	apstrFilePath       = cfRequestToCStr("hidFilePath")		
      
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
%>

<%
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
	Response.BinaryWrite objBASP.BinaryRead(apstrFilePath & "\" & apstrFileName)
	Set objBASP = Nothing
	Response.End()
End Sub
%>