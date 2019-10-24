<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf730/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_downloadFile.asp
'*  機能概要    : ダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim aplngKigyoCd				'企業CD
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngDisplayShiiresakiCode	'表示仕入先CD
	Dim apintDisplaySelectionFlag	'表示選択状態
	Dim apstrKijunDate				'基準日
	Dim apstrFileName				'ファイル名
	Dim aplngDataCnt				'ダウンロードデータ件数
	Dim aparrDataTbl()				'ダウンロードデータ配列
	
	'POSTされた値を取得
	apstrLogName				= cfRequestToCStr("hidLogName")
	aplngKigyoCd				= cfRequestToCLng("hidKigyoCd", 0)
	apstrWorkCreateDate			= cfRequestToCStr("hidWorkCreateDate")
	aplngDisplayShiiresakiCode	= cfRequestToCLng("hidDisplayShiiresakiCode", 0)
	apintDisplaySelectionFlag	= cfRequestToCInt("hidDisplaySelectionFlag", P_CON_DISPLAY_SELECTION_FLAG_ALL)
	apstrKijunDate				= cfRequestToCStr("hidKijunDate")
	apstrFileName				= "仕入先オーダーブック_" & cfFormatDateTime_YYYYMMDDHHMMSS(Now) & ".csv"
	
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
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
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
		xSql = xSql & " [M_業者食材].[仕入先CD] AS 自社仕入先CD"
		xSql = xSql & ",ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[企業自社管理CD], [M_企業].[企業CD]) AS 企業CD"
		xSql = xSql & ",[M_企業].[企業名称] AS 企業名称"
		xSql = xSql & ",[M_業者食材].[仕入先食材CD] AS 食材CD"
		xSql = xSql & ",[M_業者食材].[食材名] AS 食材名称"
		xSql = xSql & ",[M_業者食材].[規格]"
		xSql = xSql & ",[M_業者食材].[入数]"
		xSql = xSql & ",[M_仕入先].[仕入先名称] AS 仕入先名"
		xSql = xSql & ",ISNULL([M_仕入先発注_オーダーブック].[選択フラグ], 0) AS 選択"
		xSql = xSql & ",[M_仕入先発注_オーダーブック].[出力順]"
		xSql = xSql & ",ISNULL([M_仕入先発注_オーダーブック].[企業食材CD], '') AS 企業食材CD"
		xSql = xSql & ",ISNULL([M_仕入先発注_オーダーブック].[オーダーブック表示備考], '') AS オーダーブック表示備考"
		xSql = xSql & ",[M_業者食材].[直倉区分]"
		xSql = xSql & ",ISNULL([M_仕入先発注_オーダーブック].[個別直倉区分], 0) AS 個別直倉区分"
		xSql = xSql & ",[M_業者食材].[発注入力時表示備考]"
		xSql = xSql & " FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_業者食材] WITH(NOLOCK)"
		xSql = xSql & " ON [M_業者食材].[仕入先CD] = [M_仕入先発注_オーダーブック].[仕入先CD]"
		xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = [M_仕入先発注_オーダーブック].[仕入先食材CD]"
		xSql = xSql & " INNER JOIN [WTM_仕入先発注_オーダーブック] WITH(NOLOCK)"
		xSql = xSql & " ON [WTM_仕入先発注_オーダーブック].[SESSIONID] = ?"
		xSql = xSql & " AND [WTM_仕入先発注_オーダーブック].[作成日時] = ?"
		xSql = xSql & " AND [WTM_仕入先発注_オーダーブック].[発注先仕入先CD] = (CASE WHEN [新発注先仕入先開始日] <= ? THEN [新発注先仕入先CD] ELSE [旧発注先仕入先CD] END)"
		xSql = xSql & " AND [WTM_仕入先発注_オーダーブック].[仕入先食材CD] = [M_仕入先発注_オーダーブック].[仕入先食材CD]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)				'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)				'作成日時, varchar(19)
		Call xParameterList.AddVarchar(apstrKijunDate, 10)		'新発注先仕入先開始日, varchar(10)
		xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_企業] WITH(NOLOCK)"
		xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[仕入先CD] = [M_業者食材].[仕入先CD]"
		xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_企業].[企業CD] = [M_仕入先発注_オーダーブック].[企業CD]"
		xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK)"
		xSql = xSql & " ON [M_企業].[企業CD] = [M_仕入先発注_オーダーブック].[企業CD]"
		xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
		xSql = xSql & " ON [M_仕入先].[仕入先CD] = [WTM_仕入先発注_オーダーブック].[発注先仕入先CD]"
		xSql = xSql & " WHERE [M_仕入先発注_オーダーブック].[仕入先CD] = ?"
		xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD, numeric(8,0)
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)					'企業CD…Varchar(8, 0)
		If aplngDisplayShiiresakiCode > 0 Then
			xSql = xSql & " AND [WTM_仕入先発注_オーダーブック].[発注先仕入先CD] = ?"
			Call xParameterList.AddNumeric(aplngDisplayShiiresakiCode, 8, 0)	'発注先仕入先CD, numeric(8, 0)
		End If
		If apintDisplaySelectionFlag <> P_CON_DISPLAY_SELECTION_FLAG_ALL Then
			xSql = xSql & " AND [WTM_仕入先発注_オーダーブック].[選択フラグ] = ?"
			Call xParameterList.AddNumeric(apintDisplaySelectionFlag, 1, 0)	'選択フラグ, numeric(1, 0)
		End If
		
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetDownloadData(meisai_downloadFile.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
		Case SQL_DATA_NONE
			Call csOutputSqlLogError_Param("afGetDownloadData(meisai_downloadFile.asp):SQL_DATA_NONE", xSql, xParameterList)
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
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xIdx
	
	Call csOutputLogDebug("asCreateDownloadResponse(meisai_downloadFile.asp)", "apstrFileName＝" & apstrFileName, apblnConst_DebugMode)
	'HTTPレスポンスの生成
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=""" & apstrFileName & """"
	Response.Write "自社仕入先CD,企業CD,企業名称,食材CD,食材名称,規格,入数,仕入先名,選択,出力順,企業食材CD,オーダーブック表示備考,直倉区分,個別直倉区分,発注入力時表示備考"
	Response.Write vbCrLf
	If aplngDataCnt > 0 Then
		For xIdx = 0 To UBound(aparrDataTbl, 2)
			Response.Write afFormatColumn(aparrDataTbl(0, xIdx),  False, False, True)	'自社仕入先CD
			Response.Write afFormatColumn(aparrDataTbl(1, xIdx),  True,  True, True)	'企業CD
			Response.Write afFormatColumn(aparrDataTbl(2, xIdx),  True,  False, True)	'企業名称
			Response.Write afFormatColumn(aparrDataTbl(3, xIdx),  True,  True,  True)	'食材CD
			Response.Write afFormatColumn(aparrDataTbl(4, xIdx),  True,  False, True)	'食材名称
			Response.Write afFormatColumn(aparrDataTbl(5, xIdx),  True,  False, True)	'規格
			Response.Write afFormatColumn(aparrDataTbl(6, xIdx),  False, False, True)	'入数
			Response.Write afFormatColumn(aparrDataTbl(7, xIdx),  True,  False, True)	'仕入先名
			Response.Write afFormatColumn(aparrDataTbl(8, xIdx),  False, False, True)	'選択
			Response.Write afFormatColumn(aparrDataTbl(9, xIdx),  False, False, True)	'出力順
			Response.Write afFormatColumn(aparrDataTbl(10, xIdx), True,  True,  True)	'企業食材CD
			Response.Write afFormatColumn(aparrDataTbl(11, xIdx), True,  False, True)	'オーダーブック表示備考
			Response.Write afFormatColumn(aparrDataTbl(12, xIdx), False, False, True)	'直倉区分
			Response.Write afFormatColumn(aparrDataTbl(13, xIdx), False, False, True)	'個別直倉区分
			Response.Write afFormatColumn(aparrDataTbl(14, xIdx), True,  False, False)	'発注入力時表示備考
			Response.Write vbCrLf
		Next
	End If
	Response.End()
End Sub

Function afFormatColumn(ByVal vValue, ByVal vblnQuote, ByVal vblnBlacket, ByVal vblnComma)
	Dim xTemp
	xTemp = ""
	If vblnQuote Then
		xTemp = xTemp & """"
	End If
	If vblnBlacket Then
		xTemp = xTemp & "["
	End If
	xTemp = xTemp & vValue
	If vblnBlacket Then
		xTemp = xTemp & "]"
	End If
	If vblnQuote Then
		xTemp = xTemp & """"
	End If
	If vblnComma Then
		xTemp = xTemp & ","
	End If
	afFormatColumn = xTemp
End Function
%>
