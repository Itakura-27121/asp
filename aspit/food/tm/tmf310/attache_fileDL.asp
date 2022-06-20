<%@ Language=VBScript %>
<% Option Explicit %>
<!-- attache_fileDL.asp -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmf310/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<!--#INCLUDE FILE="../tmf310/common_js.asp"-->

<%
'************************************************************************
'*  ファイル名　  : attache_fileDL.asp
'*  機能概要　　　: 添付ファイルのダウンロード処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev13.5.30 新規作成 by tamura
'*                : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
	'■変数宣言
	Dim xSql
	Dim xParameterList
	Dim xFileName
	Dim xFilePath
	Dim strFile					'添付ファイル名
	Dim xKakutyosiIka			'添付ファイル拡張子以下
	'引継値保持用変数
	Dim apstrMenuCd				'選択ﾒﾆｭｰCD
		
'リリース時にコメント解除
On Error Resume Next

	'引継値の取得
	aplngKigyoCd  = Session("wk_ComCd")
	aplngGyotaiCd = cfRequestToCStr("hidSelGyotaiCd")
	aplngTenpoCd  = cfRequestToCStr("hidSelTenpoCd")
	apstrMenuCd   = cfRequestToCStr("hidSelMenuCd")
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	Set xParameterList = New ParameterList
	'--------------------------------------------------
	' 表示用ファイル情報取得
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 添付ﾌｧｲﾙ名"
	xSql = xSql & "  FROM M_ﾒﾆｭｰﾚｼﾋﾟ添付"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD
	if aplngTenpoCd <> "0" then
		xSql = xSql & "   AND 業態CD = 0"
	else
		xSql = xSql & "   AND 業態CD = ?"
		Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)	'業態CD
	end if
	xSql = xSql & "   AND 店舗CD = ?"
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)	'店舗CD
	xSql = xSql & "   AND ﾒﾆｭｰCD = ?"
	Call xParameterList.AddVarchar(apstrMenuCd, 20)		'ﾒﾆｭｰCD
	'SQL実行
	Select Case cfGetSearchData_Param(xSql, xParameterList, strFile,"attache_fileDL.asp", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG, SQL_DATA_NONE
			Call cfCloseDatabase
			Response.Clear()
			Response.End()
	End Select
	
	
	'--------------------------------------------------
	' 取得ﾌｧｲﾙﾊﾟｽ情報取得
	'--------------------------------------------------
	'マスタよりの拡張子以下取得	
	xKakutyosiIka = strFile
	If InstrRev(xKakutyosiIka, ".") <> 0 Then
		If xKakutyosiIka <> Mid(xKakutyosiIka, InstrRev(xKakutyosiIka, ".")) Then
			xKakutyosiIka = Mid(xKakutyosiIka, InstrRev(xKakutyosiIka, ".") + 1)
		End If
	End If
	If xKakutyosiIka <> "" Then
		xKakutyosiIka = "." & xKakutyosiIka
	End If
	
	
	xFileName = Session("PROCID") & "_" & Right("00000000" & CStr(session("wk_comcd")),8)
	xFileName = xFileName & Right("0000" & CStr(aplngGyotaiCd),4) & Right("0000" & CStr(aplngTenpoCd),4) & Right("00000000000000" & CStr(apstrMenuCd),14) 
	xFileName = xFileName & xKakutyosiIka
	
	xFilePath = Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\" & xFileName
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------
	' レスポンス生成
	'--------------------------------------------------
	Call asFileDownloadResponse(strFile, xFilePath)
	
%>
<%
Sub asFileDownloadResponse(xFileName, xFilePath)
'************************************************************************
'*  関数名		: Sub asFileDownloadResponse() 
'*  機能概要	: ファイルダウンロードのHTMLレスポンスを生成する
'*  引数		: xFileName：ファイル名
'*				: xFilePath：ファイルパス
'*  備考		: 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim objBASP
	Set objBASP = Server.CreateObject("BASP21")
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=" & CSV_FILENAME
	Response.BinaryWrite objBASP.BinaryRead(xFilePath)
	Set objBASP = Nothing
End Sub
%>
