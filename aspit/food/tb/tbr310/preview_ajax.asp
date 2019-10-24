<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tbr310/const.asp"-->
<!--#INCLUDE FILE="../tbr310/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tbr310/common_ajax.asp"-->
<%
'************************************************************************
'*  ファイル名  : preview_ajax.asp
'*  機能概要    : 帳票出力処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'*              : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	'■変数宣言
	Dim bHeaderAdded		'SendHTMLHeader内で使用するグローバル変数・
	Dim apstrPdfType		'"tbr310
	Dim apstrPdfName		'PDFファイル名
	Dim apstrMessage		'結果メッセージ（正常時は空文字）
	Dim xRequestDataMap
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrTenpoCD				= apRequestDataMap.GetStr("idTenpoSelector")
	apstrTenpoName				= apRequestDataMap.GetStr("idTenpoSelect_Name")
	apintTenpoNum				= apRequestDataMap.GetInt("idTenpoSelect_Num", 0)
	apintKigyoCD				= apRequestDataMap.GetStr("idKigyoSelector")
	aplngJugyoinCD				= apRequestDataMap.GetStr("txtJyugyoin")
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apFinishDateFrom			= apRequestDataMap.GetStr("FinishDateFrom")
	apFinishDateTo				= apRequestDataMap.GetStr("FinishDateTo")
	apDateHyojiKbn				= apRequestDataMap.GetInt("intDateHyojiKbn", 1)
	apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode", 0)
	
	If apstrSourceId = "Preview_KensyuEnd" Then
	'研修完了処理対象者のみ
		apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate_Dummy", cfSetDatetime())	'←引数になければ、現在時刻をセット
	Else
		apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())	'←引数になければ、現在時刻をセット
	End If
	'帳票関係
	apstrPdfType			= apRequestDataMap.GetStr("strPdfType")
	apstrPdfName			= ""
	apstrMessage			= MSG_ERR001
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    If apstrSourceId <> "Preview_KensyuEnd" Then
	'ﾌﾟﾚﾋﾞｭｰボタン押下時
    	'--------------------------------------------------------
		' データ取得時アクセスログの出力
		'--------------------------------------------------------
        Call csWriteAccessLog("研修者一覧（帳票）")
    End If

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_Preview()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_Preview()
	
Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'*              : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	Dim xstrWorkCreateDate			'ワーク作成日時
	Dim xSql
	Dim xWhichRpt
	Dim objSvfAccessor
	
	xstrWorkCreateDate = cfSetDatetime()
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, xstrWorkCreateDate)
	End If
	
	'--------------------------------------------------------
	' ワーク作成
	'--------------------------------------------------------
	If apstrSourceId <> "Preview_KensyuEnd" Then
	'ﾌﾟﾚﾋﾞｭｰボタン押下時
		'--------------------------------------------------------
		' 研修者の枠組み・在籍期間の研修者データを登録
		'--------------------------------------------------------
		If Not afInsertWork_MeisaiSearch() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 勤務日数の研修者データの更新
		'--------------------------------------------------------
		If Not afUpdateWork_KinmuNissu() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 勤務時間の研修者データの更新
		'--------------------------------------------------------
		If Not afUpdateWork_KinmuTime() Then
			Exit Sub
		End If
		
		'研修完了日が設定されている場合
		If apDateHyojiKbn = "2" Then
			'--------------------------------------------------------
			' 研修者データを再度ワークに登録
			'--------------------------------------------------------
			If Not afInsertWork_MeisaiSearch_Second() Then
				Exit Sub
			End If
		End If
		
		'--------------------------------------------------------
		' 前回出勤日のデータを更新
		'--------------------------------------------------------
		If Not afUpdateWork_ZenkaiSyukkin() Then
			Exit Sub
		End If
		
	End If
	
	'--------------------------------------------------------
	' ワーク抽出ＳＱＬ構築
	' 【注意】
	'   ワーク抽出SQLはSVFに渡すため、パラメータクエリを使わない。
	'   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
	'--------------------------------------------------------
	If Not afGetWorkDataList_PDF() Then
		Exit Sub
	End If
	
		'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " * "
	xSql = xSql & "  ,RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8)"
    xSql = xSql & "+ RIGHT('0000' + CONVERT(VARCHAR,[店舗CD]), 4)"
    xSql = xSql & " AS 店舗変更キー "
    If apstrSourceId = "Preview_KensyuEnd" Then
      xSql = xSql & "  ,'研修者一覧(完了者のみ)' AS ﾀｲﾄﾙ "
    Else
      xSql = xSql & "  ,'研修者一覧' AS ﾀｲﾄﾙ "
    End If
    xSql = xSql & "  ,CASE WHEN IsNull([企業名称R],'') = '' THEN '' ELSE '企業(R)　：　' + ltrim(rtrim(CONVERT(char,[企業CD]))) + '　' + [企業名称R] END 企業名称Rﾗﾍﾞﾙ  "
	xSql = xSql & " FROM [SVB_研修者一覧] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
	xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
	xSql = xSql & " AND [ｻｰﾊﾞｰ名] = '" & cfGetServerName() & "'"
	xSql = xSql & " AND [表示区分] = " & 	apDateHyojiKbn & ""
	If apstrSourceId = "Preview_KensyuEnd" Then
		xSql = xSql & " AND [研修完了ﾌﾗｸﾞ] = 1 "
	End If
	xSql = xSql & " ORDER BY [行番号]"

	Select Case cfIsExistData_Param(xSql, Nothing, "asMain_Preview(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Exit Sub
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		Exit Sub
	End Select
	
	'--------------------------------------------------------
	' 帳票出力処理実行
	'--------------------------------------------------------
	Set objSvfAccessor = New SvfAccessor
	objSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
	objSvfAccessor.pSql = xSql
	objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	apstrPdfName = objSvfAccessor.Execute()
	xWhichRpt = CInt(Request.QueryString("cboReport"))
	Call csOutputLogDebug("asMain_Preview(preview_ajax.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
	Set objSvfAccessor = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, xstrWorkCreateDate)
	End If
	
	If apstrPdfName = "" Then
		'出力エラー
		apstrMessage = MSG_ERR055
		Call csInsErrRepLog(err.Description,err.number)
		Call csInsErrLog(1,err.Description)
	Else
		'正常終了
		apstrMessage = ""
        If apstrSourceId <> "Preview_KensyuEnd" Then
	    'ﾌﾟﾚﾋﾞｭｰボタン押下時
    	    '--------------------------------------------------------
	        ' データ取得成功時アクセスログの出力
	        '--------------------------------------------------------
            Call csWriteAccessLogSuccess("研修者一覧（帳票）")
        End If
	End If
	
End Sub



Function afGetWorkDataList_PDF()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_PDF
'*  機能概要    : 明細表示用データを取得(帳票用)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList_PDF = False
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [SVB_研修者一覧] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ? "
	xSql = xSql & " AND [行番号] > 0"
	xSql = xSql & " AND [表示区分] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20) 'ｻｰﾊﾞｰ名, varchar(20)
	Call xParameterList.AddNumeric(apDateHyojiKbn, 1, 0)	'表示区分, numeric(1, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList_PDF(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	
	Set xParameterList = Nothing	
	afGetWorkDataList_PDF = True
	
End Function


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strMessage" : "<% = apstrMessage %>",
"strPdfName" : "<% = apstrPdfName %>",
"strPdfType" : "<% = apstrPdfType %>"
}
<%
End Sub
%>
