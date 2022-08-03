<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmfe00/const.asp"-->
<%
'************************************************************************
'*  ファイル名	: hacchuBunruiMeisai_csvDownload.asp
'*  機能概要	: 発注分類明細画面のCSVダウンロード処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'************************************************************************
	Dim xintHacchuBunruiTani	'発注分類設定単位
	Dim xstrShoriId				'処理ID
	Dim xstrLogName
	Dim xintDownloadType
	Dim xSql
	Dim xParameterList
	Dim objCommand
	Dim xColCount
	
	xintHacchuBunruiTani	= cfRequestToCInt("hidHacchuBunruiTani", P_CON_HACCHU_BUNRUI_TANI_GYOTAI)
	xstrShoriId				= cfRequestToCStr("hidShoriId")
	xintDownloadType		= cfRequestToCInt("hidDownloadType", P_CON_DOWNLOAD_TYPE_CURRENT)
	xstrLogName				= cfRequestToCStr("hidLogName")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 発注分類単位＝0時、ダミー返却して終了する
	'--------------------------------------------------------
	If xintHacchuBunruiTani = 0 Then
		'HTTPレスポンスの生成
		Response.Clear()
		Response.ContentType = "application/octet-stream"
		Response.AddHeader "Content-disposition", "attachment; filename=" & P_CON_CSV_FILENAME
		Response.Write "企業CD,業態CD,業態名称,発注分類CD,発注分類名称,企業食材CD,企業食材名称,規格,優先順位,更新ﾌﾗｸﾞ,更新ﾌﾗｸﾞ名称" & vbCrLf
		
		Response.End()
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' CSVデータ取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " 発注分類.[企業CD]"
	If xintHacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & ",発注分類.[業態CD]"
		xSql = xSql & ",[M_業態].[業態名称]"
	Else
		xSql = xSql & ",発注分類.[店舗CD]"
		xSql = xSql & ",[M_店舗].[店舗名称]"
	End If
	xSql = xSql & ",発注分類.[発注分類CD]"
	xSql = xSql & ",発注分類.[発注分類名称]"
	xSql = xSql & ",'[' + 反映食材.[食材CD] + ']' AS 企業食材CD"
	xSql = xSql & ",企業食材.[企業食材名称]"
	xSql = xSql & ",企業食材.[規格]"
	xSql = xSql & ",CASE WHEN 反映食材.[優先順位] < 9999 THEN CAST(反映食材.[優先順位] AS VARCHAR) ELSE '' END AS 優先順位"
	xSql = xSql & ",反映食材.[食材登録方法区分] AS 更新フラグ"
	xSql = xSql & ",CASE 反映食材.[食材登録方法区分] WHEN 1 THEN '追加' WHEN 2 THEN '削除' END AS 更新フラグ名称"
	xSql = xSql & " FROM [TMP_OB作成支援_発注分類] AS 発注分類 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [TMP_OB作成支援_反映食材] AS 反映食材 WITH(NOLOCK)"
	xSql = xSql & " ON 反映食材.[処理ID] = 発注分類.[処理ID]"
	xSql = xSql & " AND 反映食材.[企業CD] = 発注分類.[企業CD]"
	xSql = xSql & " AND 反映食材.[業態CD] = 発注分類.[業態CD]"
	xSql = xSql & " AND 反映食材.[店舗CD] = 発注分類.[店舗CD]"
	xSql = xSql & " AND 反映食材.[発注分類CD] = 発注分類.[発注分類CD]"
	If xintHacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		xSql = xSql & " INNER JOIN [M_業態] WITH(NOLOCK)"
		xSql = xSql & " ON [M_業態].[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND [M_業態].[業態CD] = 発注分類.[業態CD]"
		xSql = xSql & " INNER JOIN [VM_企業業態食材] AS 企業食材 WITH(NOLOCK)"
		xSql = xSql & " ON 企業食材.[企業CD] = 反映食材.[企業CD]"
		xSql = xSql & " AND 企業食材.[業態CD] = 反映食材.[業態CD]"
		xSql = xSql & " AND 企業食材.[企業食材CD] = 反映食材.[食材CD]"
	Else
		xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗].[企業CD] = 発注分類.[企業CD]"
		xSql = xSql & " AND [M_店舗].[店舗CD] = 発注分類.[店舗CD]"
		xSql = xSql & " INNER JOIN [VM_企業店舗食材] AS 企業食材 WITH(NOLOCK)"
		xSql = xSql & " ON 企業食材.[企業CD] = 反映食材.[企業CD]"
		xSql = xSql & " AND 企業食材.[店舗CD] = 反映食材.[店舗CD]"
		xSql = xSql & " AND 企業食材.[企業食材CD] = 反映食材.[食材CD]"
	End If
	xSql = xSql & " WHERE 発注分類.[処理ID] = ?"
	Call xParameterList.AddNumeric(xstrShoriId, 32, 0)	'処理ID…Numeric(32, 0)
	Select Case xintDownloadType
	Case P_CON_DOWNLOAD_TYPE_CURRENT
		'現在の選択分
		xSql = xSql & " AND 発注分類.[選択ﾌﾗｸﾞ] = 1"
		xSql = xSql & " AND ((反映食材.[食材登録方法区分] = 1 AND 反映食材.[更新ﾌﾗｸﾞ] = 1) OR (反映食材.[食材登録方法区分] = 2 AND 反映食材.[更新ﾌﾗｸﾞ] = 0))"
	Case P_CON_DOWNLOAD_TYPE_SUPPORT_RESULT
		'作成支援結果全部
	Case P_CON_DOWNLOAD_TYPE_OBREGIST_RESULT
		'ＯＢ反映結果
		xSql = xSql & " AND 発注分類.[反映日付] > ''"
		xSql = xSql & " AND ((反映食材.[食材登録方法区分] = 1 AND 反映食材.[更新ﾌﾗｸﾞ] = 1) OR (反映食材.[食材登録方法区分] = 2 AND 反映食材.[更新ﾌﾗｸﾞ] = 0))"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & " 発注分類.[業態CD]"
	xSql = xSql & ",発注分類.[店舗CD]"
	xSql = xSql & ",発注分類.[発注分類CD]"
	xSql = xSql & ",反映食材.[食材登録方法区分] DESC"
	xSql = xSql & ",反映食材.[優先順位]"
	xSql = xSql & ",反映食材.[食材CD]"
	'コマンドオブジェクト取得
On Error Resume Next
	Set objCommand = cfGetADODBCommand_Param(xSql, xParameterList, "(hacchuBunruiMeisai_csvDownload.asp)", xstrLogName, apblnConst_DebugMode)
	'SQL発行
	Set objRS = objCommand.Execute
	
	If err<>0 Then
		'DBアクセスエラー
		Call csOutputSqlLog_Param(err.number, err.Description, "(hacchuBunruiMeisai_csvDownload.asp)", xSql, xParameterList, "Error", xstrLogName, True)
		Response.End()
	End If
	
	
	'--------------------------------------------------------
	' HTTPレスポンスの生成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=" & P_CON_CSV_FILENAME
	If xintHacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then
		Response.Write "企業CD,業態CD,業態名称,発注分類CD,発注分類名称,企業食材CD,企業食材名称,規格,優先順位,更新ﾌﾗｸﾞ,更新ﾌﾗｸﾞ名称" & vbCrLf
	Else
		Response.Write "企業CD,店舗CD,店舗名称,発注分類CD,発注分類名称,企業食材CD,企業食材名称,規格,優先順位,更新ﾌﾗｸﾞ,更新ﾌﾗｸﾞ名称" & vbCrLf
	End If
	If objRS.EOF Then
		'データ無し
	Else
		xColCount = objRS.Fields.Count
		Do Until objRS.EOF
			Response.Write afReaLine(xColCount, vbCrLf)
			objRS.MoveNext
		Loop
	End If
	objRS.Close
	Set objCommand = Nothing
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	Response.End()


Function afReaLine(ByVal vColCount, ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : Sub afReaLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : グローバル変数objRSを利用
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xCol
	Dim xBuf
	xBuf = ""
	For xCol = 0 To vColCount - 1
		If xCol > 0 Then
			xBuf = xBuf & ","
		End If
		xBuf = xBuf & objRS(xCol)
	Next
	afReaLine = xBuf & vstrLineEnd
End Function
%>
