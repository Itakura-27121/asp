<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf170/const.asp"-->
<!--#INCLUDE FILE="../tsf170/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : downloadHistory_downloadFile.asp
'*  機能概要    : アップロード履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) バグ修正 by 吉村
'*              : Rev 22.6.20　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
	'■変数宣言
	Dim apstrPatternCd  'ﾊﾟﾀｰﾝCD
	Dim apstrBeginDate  '処理開始日時
	Dim apstrTenpoCd    '店舗CD
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
	
	'POSTされた値を取得
	apstrLogName		= cfRequestToCStr("hidLogName")
    apstrPatternCd      = cfRequestToCStr("hidPatternCd")
    apstrBeginDate      = cfRequestToCStr("hidBeginDate")
    apstrTenpoCd        = cfRequestToCStr("hidTenpoCd")
	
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
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) バグ修正 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xBaseFileName
	Dim xExtension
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
	xSql = xSql & " FROM [L_仕入実績DL定期出力結果] WITH(NOLOCK)"
	xSql = xSql & " WHERE [ﾊﾟﾀｰﾝCD] = ?"
	xSql = xSql & " AND   [処理開始日時] = ?"
	xSql = xSql & " AND   [店舗CD] = ?"
	Call xParameterList.AddNumeric(apstrPatternCd, 5, 0)    'ﾊﾟﾀｰﾝCD:Numeric(5, 0)
	Call xParameterList.AddVarchar(apstrBeginDate, 19)      '処理開始日時:Varchar(19)
	Call xParameterList.AddNumeric(apstrTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFile(downloadHistory_downloadFile.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		apstrFilePath = Trim(CStr(xTempTbl(0, 0)))
		xBaseFileName = Mid(apstrFilePath, InstrRev(apstrFilePath, "\") + 1)
		xBaseFileName = Mid(xBaseFileName, 1, InstrRev(xBaseFileName, "_") - 1)
		xExtension    = Mid(apstrFilePath, InstrRev(apstrFilePath, "."))
		apstrFileName = xBaseFileName + xExtension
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
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) バグ修正 by 吉村
'************************************************************************
	Dim objBASP
    If apblnConst_DebugMode Then
        Call csOutputLogTxt(err.number, "asCreateDownloadResponse(downloadHistory_downloadFile.asp):apstrFileName＝" & apstrFileName & vbCrLf & "apstrFilePath＝" & apstrFilePath, "Debug", apstrLogName)
    End If
    Set objBASP = Server.CreateObject("BASP21")
    'HTTPレスポンスの生成
    Response.Clear()
    Response.ContentType = "application/octet-stream"
    Response.AddHeader "Content-disposition", "attachment; filename=""" & CSV_FILENAME & """"
    Response.BinaryWrite objBASP.BinaryRead(apstrFilePath)
    Set objBASP = Nothing
    Response.End()
End Sub
%>
