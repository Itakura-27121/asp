<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tbf320/include_default.asp"-->

<%
'************************************************************************
'*  ファイル名  : downloadFile_ReCalcRireki.asp
'*  機能概要    : 再計算実行履歴レイヤのファイルダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
	'■変数宣言
	Dim aplngID
	Dim apstrDate
	Dim apstrMotoFileName	'元ファイル名
	Dim apstrExtension		'ファイル拡張子
	Dim apstrFileName		'ファイル名
	Dim apstrFilePath		'ファイルパス
    Dim apstrCsv            'CSV
    Dim apstrHeader         'ヘッダ行
	Dim apstrMeisai         '明細行
	'POSTされた値を取得
	agstrLogName		= Request("hidLogName")
	aplngID     		= Request("hidlngID")
    aplngResultCode     = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
	
	'--------------------------------------------------
	' ファイル情報取得処理
	'--------------------------------------------------
	If Not(afGetFile()) Then
        Call asInitialize_Default()
		Response.End
	End If
	
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
    	'--------------------------------------------------
	    ' ダウンロードレスポンス作成
	    '--------------------------------------------------
	    Call asCreateDownloadResponse()
    Else
        
    End If
	
Function afGetFile()
'************************************************************************
'*  関数名      : Function afGetFile
'*  機能概要    : CSV生成処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx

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
	xSql = xSql & " [対象月度]"
    xSql = xSql & ",[M_企業].[企業名称]"
    xSql = xSql & ",CASE [L_違算人件費再計算].[再計算実行対象] WHEN 1 THEN '人件費'"
    xSql = xSql & " WHEN 2 THEN '交通費'"
    xSql = xSql & " WHEN 4 THEN '所属'"
    xSql = xSql & " ELSE '全て' END"
    xSql = xSql & ",[M_店舗].[店舗名称]"
    xSql = xSql & ",[M_部署].[部署名称]"
    xSql = xSql & ",[L_違算人件費再計算_社員].[対象社員CD]"
    xSql = xSql & ",[M_社員].[氏名]"
    xSql = xSql & ",CASE [L_違算人件費再計算_社員].[対象社員区分] WHEN 0 THEN '社員'"
    xSql = xSql & " WHEN 1 THEN 'パート'"
    xSql = xSql & " WHEN 2 THEN 'アルバイト' END"
    xSql = xSql & ",CASE [L_違算人件費再計算_社員].[社員別処理ｽﾃｰﾀｽ] WHEN 0 THEN '未処理'"
    xSql = xSql & " WHEN 1 THEN '処理中'"
    xSql = xSql & " WHEN 2 THEN '正常終了'"
    xSql = xSql & " WHEN 3 THEN '処理対象なし'"
    xSql = xSql & " WHEN 8 THEN 'エラーデータあり'"
    xSql = xSql & " WHEN 9 THEN '異常終了' END"
    xSql = xSql & ",[L_違算人件費再計算_社員].[エラーメッセージ]"
	xSql = xSql & " FROM [L_違算人件費再計算] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [L_違算人件費再計算_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [L_違算人件費再計算].[ID] = [L_違算人件費再計算_社員].[ID]"
    xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK)"
    xSql = xSql & " ON [L_違算人件費再計算].[対象企業CD] = [M_企業].[企業CD]"
    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [L_違算人件費再計算].[対象企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [L_違算人件費再計算_社員].[対象店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_部署] WITH(NOLOCK)"
    xSql = xSql & " ON [L_違算人件費再計算].[対象企業CD] = [M_部署].[企業CD]"
    xSql = xSql & " AND [L_違算人件費再計算_社員].[対象部署CD] = [M_部署].[部署CD]"

    xSql = xSql & " LEFT JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = [L_違算人件費再計算].[対象企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = [L_違算人件費再計算_社員].[対象社員CD]"
	xSql = xSql & " WHERE [L_違算人件費再計算].[ID] = ?"
	Call xParameterList.AddNumeric(aplngID, 32, 0)	'画面選択ID:Numeric(32, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetFile(downloadFile_ReCalcRireki.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apstrHeader = "対象月度,対象企業,処理対象,店舗,部署,社員コード,氏名,従業員区分,再計算結果,エラーメッセージ"
        apstrMeisai = ""
        For xIdx = 0 To xTempCnt - 1
            apstrMeisai = apstrMeisai & cfYear(xTempTbl(0, xIdx)) & "年" & cfMonth(xTempTbl(0, xIdx)) & "月度,"
            apstrMeisai = apstrMeisai & xTempTbl(1, xIdx) & ","
            apstrMeisai = apstrMeisai & xTempTbl(2, xIdx) & ","
            apstrMeisai = apstrMeisai & xTempTbl(3, xIdx) & ","
            apstrMeisai = apstrMeisai & xTempTbl(4, xIdx) & ","
            apstrMeisai = apstrMeisai & xTempTbl(5, xIdx) & ","
            apstrMeisai = apstrMeisai & xTempTbl(6, xIdx) & ","
            apstrMeisai = apstrMeisai & xTempTbl(7, xIdx) & ","
            apstrMeisai = apstrMeisai & xTempTbl(8, xIdx) & ","
            apstrMeisai = apstrMeisai & xTempTbl(9, xIdx)
            apstrMeisai = apstrMeisai & VbNewLine
        Next
    Case SQL_DATA_NONE
        aplngErrorCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        aplngErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

	Set xParameterList = Nothing
	
    afGetFile = True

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
'************************************************************************
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear

	Response.AddHeader "Content-Disposition","attachment;filename=再実行履歴.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
    apstrCsv = apstrHeader & VbNewLine & apstrMeisai

	Response.Write apstrCsv
	Response.flush
    Response.End
End Sub
%>
