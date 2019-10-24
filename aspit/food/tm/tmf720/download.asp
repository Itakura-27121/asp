<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf720/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim apstrWorkCreateDate		'ワーク作成日時
	Dim apstrFileName			'ファイル名
	Dim aplngDataCnt			'ダウンロードデータ件数
	Dim aparrDataTbl()			'ダウンロードデータ配列
	
	'POSTされた値を取得
	apstrLogName		= cfRequestToCStr("hidLogName")
	apstrWorkCreateDate	= cfRequestToCStr("hidWorkCreateDate")
	apstrFileName		= "登録不可食材リスト_" & cfFormatDateTime_YYYYMMDDHHMMSS(Now) & ".txt"
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' ダウンロードデータ取得処理
	'--------------------------------------------------
	Call afGetDownloadData(aparrDataTbl, aplngDataCnt)
	
	'--------------------------------------------------
	' ダウンロードレスポンス作成
	'--------------------------------------------------
	Call asCreateDownloadResponse()
	
Function afGetDownloadData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetDownloadData
'*  機能概要    : ダウンロードデータ取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetDownloadData = False
	
	rListCnt = 0
	If cfConnectDatabase Then
		Set xParameterList = New ParameterList
		'SQL文
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " [仕入先食材CD]"
		xSql = xSql & " FROM [WTM_業者食材]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [仕入先CD] = ?"
		xSql = xSql & " AND [登録対象区分] IN"
		xSql = xSql & " (" & P_CON_RECORD_STATUS_NO_SHOHIN		'2:商品情報無し
		xSql = xSql & ", " & P_CON_RECORD_STATUS_NO_MASTER		'3:マスタ無し
		xSql = xSql & ", " & P_CON_RECORD_STATUS_OTHER_SHIIRE	'7:指定仕入先以外
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY"
		xSql = xSql & " [仕入先食材CD]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD, numeric(8,0)
		
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetDownloadData(download.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
		Case SQL_DATA_NONE
			Call csOutputSqlLogError_Param("afGetDownloadData(download.asp):SQL_DATA_NONE", xSql, xParameterList)
		Case Else
			'SQL_SUCCESS
			afGetDownloadData = True
		End Select
		Set xParameterList = Nothing
		Call cfCloseDatabase
	End If
	
End Function

Sub asCreateDownloadResponse()
'************************************************************************
'*  関数名      : Sub asCreateDownloadResponse()
'*  機能概要    : ダウンロードレスポンス作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xIdx
	
	Call csOutputLogDebug("asCreateDownloadResponse(download.asp)", "apstrFileName＝" & apstrFileName, apblnConst_DebugMode)
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=""" & apstrFileName & """"
	If aplngDataCnt > 0 Then
		For xIdx = 0 To UBound(aparrDataTbl, 2)
			Response.Write aparrDataTbl(0, xIdx) & vbCrLf
		Next
	End If
	Response.End()
End Sub
%>
