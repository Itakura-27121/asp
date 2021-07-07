<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf050/const.asp"-->
<!--#INCLUDE FILE="../tnf050/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tnf050/default_html.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_check.asp
'*  機能概要    : 確認処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'*              : Rev 21.7.7 No.158 仕入先間発注の利用エリア拡大対応（s-889） by 鈴木
'************************************************************************
	'■変数宣言
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apintDefault_ErrCd			'エラーコード
	Dim apblnExplanationDispFlg     '登録不可説明div表示ﾌﾗｸﾞ
	Dim apintChangeDataExistFlg     '変更データ存在フラグ
	Dim apRequestDataMap
	'Dim xTimer1
	'Dim xTimer2
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	'xTimer1 = CDbl(Timer())
	Set apRequestDataMap = New RequestDataMap
	'xTimer2 = CDbl(Timer())
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apblnExplanationDispFlg     = apRequestDataMap.GetBool("blnExplanationDispFlg")
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	'Call csOutputLogDebug("(meisai_ajax_check.asp)", err.Description & ":リクエストパラメータ処理秒数=" & (xTimer2 - xTimer1), True)
	
	apintChangeDataExistFlg = 0
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiCheck()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		Call asCreateHtml_MeisaiKakunin()
	Else
		Response.Clear()
		Call asCreateHtml_MeisaiAjax_Error(P_CON_MEISAI_TYPE_CHECK)
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiCheck()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiCheck()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    
		
	
	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映
	'--------------------------------------------------------
    
    If apstrSourceId = "" Then
    '--*確認ボタン押下時
        If Not afUpdateWork_Search_Input() Then
	        Exit Sub
	    End If
    Else
    '--*ページ遷移時
        If Not afUpdateWork_Check_Input() Then
	        Exit Sub
	    End If
    End If
    	
	
	
	
	If apstrSourceId = "" Then
	    '--------------------------------------------------------
	    ' ワークテーブルの更新
	    '--------------------------------------------------------
		If Not afUpdateWork() Then
			Exit Sub
		End If
		
		
		'--------------------------------------------------------
	    ' 登録不可明細の有無を判定
	    '--------------------------------------------------------
	    If Not afIsExist_DisableData(apblnExplanationDispFlg) Then
	        Exit Sub
	    End If
	End If
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If apstrSourceId <> "" Then
	    '変更データ存在フラグ
	    If Not afGetChangeDataExistFlg_Kakunin(apintChangeDataExistFlg) Then
	        Exit Sub
	    End If
	End If
	'明細データ
	If Not afGetWorkDataList_Kakunin() Then
		Exit Sub
	End If
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_TARGETDATA_NONE
	End If
	
End Sub

Function afUpdateWork()
'************************************************************************
'*  関数名      : Function afUpdateWork
'*  機能概要    : ワークテーブルの更新(表示順,マスタ情報のセット)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'*              : Rev 21.7.7 No.158 仕入先間発注の利用エリア拡大対応（s-889）元バグ修正 by 鈴木
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork = False

	'更新対象フラグ、マスタ情報項目を初期化
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "UPDATE [WTN_コード無し発注照会]"
	xSql = xSql & "   SET [更新対象フラグ]          = 0"
	xSql = xSql & "     , [表示順_確定]             = NULL"
	xSql = xSql & "     , [企業食材CD_マスタ]       = NULL"
	xSql = xSql & "     , [仕入先食材CD_マスタ]     = NULL"
	xSql = xSql & "     , [食材名称_マスタ]         = NULL"
	xSql = xSql & "     , [規格_マスタ]             = NULL"
	xSql = xSql & "     , [入数_マスタ]             = NULL"
	xSql = xSql & "     , [発注先仕入先CD_マスタ]   = NULL"
	xSql = xSql & "     , [発注先仕入先名称_マスタ] = NULL"
	xSql = xSql & "     , [単位CD_マスタ]           = NULL"
	xSql = xSql & "  FROM [WTN_コード無し発注照会]"
	xSql = xSql & " WHERE [WTN_コード無し発注照会].[SESSIONID] = ?"
	xSql = xSql & "   AND [WTN_コード無し発注照会].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork(meisai_ajax_check.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	
	'マスタ情報項目をセット
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "UPDATE [WTN_コード無し発注照会] SET"
	xSql = xSql & " [表示順_確定] = TMP.行番号"
	xSql = xSql & ",[企業食材CD_マスタ] = [M_仕入先発注_オーダーブック].[企業食材CD]"
	xSql = xSql & ",[仕入先食材CD_マスタ] = [M_業者食材].[仕入先食材CD]"
	xSql = xSql & ",[食材名称_マスタ] = [M_業者食材].[食材名]"
	xSql = xSql & ",[規格_マスタ] = [M_業者食材].[規格]"
	xSql = xSql & ",[入数_マスタ] = [M_業者食材].[入数]"
	xSql = xSql & ",[発注先仕入先CD_マスタ] = [M_仕入先].[仕入先CD]"
	xSql = xSql & ",[発注先仕入先名称_マスタ] = [M_仕入先].[仕入先名称]"
	xSql = xSql & ",[単位CD_マスタ] = (CASE WHEN [WTN_コード無し発注照会].[単位区分] = 1 "
	xSql = xSql & "                         THEN [M_業者食材].[ケース発注単位CD]"
	xSql = xSql & "                         ELSE [M_業者食材].[バラ発注単位CD] END )"
    xSql = xSql & " FROM [WTN_コード無し発注照会]"
    '====Join====
    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & " SELECT"
	xSql = xSql & " [WTN_コード無し発注照会].[SESSIONID]"
	xSql = xSql & ",[WTN_コード無し発注照会].[作成日時]"
	xSql = xSql & ",[WTN_コード無し発注照会].[表示順_明細]"
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	xSql = xSql & " [WTN_コード無し発注照会].[表示順_明細]"
	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WTN_コード無し発注照会]"
	xSql = xSql & " WHERE [WTN_コード無し発注照会].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " AND IsNull([WTN_コード無し発注照会].[食材CD],'') <> '' "
	xSql = xSql & ") AS TMP"
	xSql = xSql & " ON TMP.[表示順_明細] = [WTN_コード無し発注照会].[表示順_明細] "
    
    xSql = xSql & " LEFT JOIN [M_仕入先発注_オーダーブック]"
    xSql = xSql & " ON [M_仕入先発注_オーダーブック].[仕入先CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = [WTN_コード無し発注照会].[納品先企業CD]"
    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[仕入先食材CD] = [WTN_コード無し発注照会].[食材CD]"
    
    xSql = xSql & " LEFT JOIN [M_業者食材]"
    xSql = xSql & " ON [M_業者食材].[仕入先CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
    xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = [WTN_コード無し発注照会].[食材CD]"
    
    xSql = xSql & " LEFT JOIN [M_仕入先]"
    xSql = xSql & " ON [M_仕入先].[仕入先CD] = (CASE WHEN [M_業者食材].[新発注先仕入先開始日] <= [WTN_コード無し発注照会].[納品日] "
	xSql = xSql & "                                 THEN [M_業者食材].[新発注先仕入先CD]"
	xSql = xSql & "                                 ELSE [M_業者食材].[旧発注先仕入先CD] END )"
    '====Where====
    xSql = xSql & " WHERE [WTN_コード無し発注照会].[SESSIONID] = ?"
    xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
    xSql = xSql & " AND IsNull([WTN_コード無し発注照会].[食材CD],'') <> '' "
    
    
    'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork(meisai_ajax_check.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
    
    Set xParameterList = Nothing
    
    afUpdateWork = True
    
End Function

Function afIsExist_DisableData(ByRef rblnDisableDataFlg)
'************************************************************************
'*  関数名      : Function afIsExist_DisableData
'*  機能概要    : 登録不可行の有無を判定
'*  引数        : ByRef rblnDisableDataFlg : 登録不可行存在ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afIsExist_DisableData = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
	xSql = xSql & "SELECT [表示順_確定] "
	xSql = xSql & "FROM [WTN_コード無し発注照会] "
	xSql = xSql & "WHERE ( [WTN_コード無し発注照会].[仕入先食材CD_マスタ] IS NULL "
	xSql = xSql & "OR [WTN_コード無し発注照会].[発注先仕入先CD] <> [WTN_コード無し発注照会].[発注先仕入先CD_マスタ] ) "
	xSql = xSql & "AND [WTN_コード無し発注照会].[SESSIONID] = ?"
    xSql = xSql & " AND [WTN_コード無し発注照会].[作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
    xSql = xSql & " AND IsNull([WTN_コード無し発注照会].[食材CD],'') <> '' "
    
    'SQL実行
    Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExist_DisableData(meisai_ajax_check.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
    Case SQL_DATA_NONE
        rblnDisableDataFlg = False
    Case Else
		'SQL_SUCCESS
		rblnDisableDataFlg = True
    End Select
    
    Set xParameterList = Nothing
    
    afIsExist_DisableData = True
    
End Function

Function afGetChangeDataExistFlg_Kakunin(ByRef rintChangeDataExistFlg)
'************************************************************************
'*  関数名      : Function afGetChangeDataExistFlg_Kakunin
'*  機能概要    : 変更データ存在フラグを取得
'*  引数        : ByVal vintFlg : 変更データ存在フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 更新対象チェック済行が存在する場合は検索ボタン押下時に確認のアラートを表示
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetChangeDataExistFlg_Kakunin = False
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [表示順_明細]"
	xSql = xSql & " FROM [WTN_コード無し発注照会] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND IsNull([食材CD],'') <> ''"
	xSql = xSql & " AND [更新対象フラグ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'SQL実行
    Select Case cfIsExistData_Param(xSql, xParameterList, "afGetChangeDataExistFlg_Kakunin(meisai_ajax_check.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Function
	Case SQL_DATA_NONE
		'変更済みデータ無し
		rintChangeDataExistFlg = 0
	Case Else
		'変更済みデータ有り
		rintChangeDataExistFlg = 1
	End Select
    
    Set xParameterList = Nothing
	
	afGetChangeDataExistFlg_Kakunin = True
	
End Function

Function afGetWorkDataList_Kakunin()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_Kakunin
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号終了
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList_Kakunin = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WTN_コード無し発注照会] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND IsNull([WTN_コード無し発注照会].[食材CD],'') <> '' "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList_Kakunin(meisai_ajax_check.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [表示順_確定]"		            '0
	xSql = xSql & ",[更新対象フラグ]"			    '1
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"		'2
	xSql = xSql & ",[発注元受信伝票番号]"		    '3
	xSql = xSql & ",[企業食材CD]"			        '4
	xSql = xSql & ",[食材名称]"			            '5
	xSql = xSql & ",[規格]"			                '6
	xSql = xSql & ",[入数]"	                        '7
	xSql = xSql & ",[発注先仕入先名称]"	            '8
	xSql = xSql & ",[食材CD]"	                    '9
	xSql = xSql & ",[企業食材CD_マスタ]"	        '10
	xSql = xSql & ",[食材名称_マスタ]"	            '11
	xSql = xSql & ",[規格_マスタ]"	                '12
	xSql = xSql & ",[入数_マスタ]"	                '13
	xSql = xSql & ",[発注先仕入先名称_マスタ]"	    '14
	xSql = xSql & ",[発注先仕入先CD]"	            '15
	xSql = xSql & ",[発注先仕入先CD_マスタ]"	    '16
	xSql = xSql & ",[仕入先食材CD_マスタ]"	        '17
	
	
	xSql = xSql & " FROM [WTN_コード無し発注照会] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [表示順_確定] BETWEEN ? AND ?"
	xSql = xSql & " AND IsNull([WTN_コード無し発注照会].[食材CD],'') <> '' "
	xSql = xSql & " ORDER BY [表示順_確定]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 8, 0)	'表示順_確定, numeric(8, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 8, 0)		'表示順_確定, numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList_Kakunin(meisai_ajax_check.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList_Kakunin = True
	
End Function


Sub asCreateHtml_MeisaiKakunin()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiKakunin()
'*  機能概要    : 確認処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xIdx
	Dim xMaxPage

	'検索条件部・ページボタン部HTMLを出力
	Call asCreateHtml_MeisaiPageDiv(P_CON_MEISAI_TYPE_CHECK,xMaxPage)
%>
<%'確認結果明細を出力 %>
<div id="divResult_MeisaiKakunin">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiKakunin_TableHeader()
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			Call asCreateHtml_MeisaiKakunin_TableField(xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiAjaxResult"	value="0" />
<input type="hidden" id="hidMeisaiType"	        value="<% = P_CON_MEISAI_TYPE_CHECK %>" />
<input type="hidden" id="blnExplanationDispFlg"	value="<% = CfIIf(apblnExplanationDispFlg,1,0) %>" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="intChangeDataExistFlg"	value="<% = apintChangeDataExistFlg %>" />
<input type="hidden" id="intUpdateDataExistFlg"	value="<% = apintChangeDataExistFlg %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiKakunin_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiKakunin_TableHeader()
'*  機能概要    : 確認処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>

<tr>
    <td class="cell_header cell_center" rowspan="2" nowrap>更新<br>対象</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>伝票番号</td>
    <td class="cell_header cell_center" colspan="4" nowrap>発注入力</td>
    <td class="cell_header cell_center" rowspan="2" nowrap>入力食材CD</td>
    <td class="cell_header_MasterInfo cell_center" colspan="4" nowrap>マスタ</td>
</tr>
<tr>
    <td class="cell_header cell_center" nowrap>食材名</td>
    <td class="cell_header cell_center" nowrap>規格</td>
    <td class="cell_header cell_center" nowrap>入数</td>
    <td class="cell_header cell_center" nowrap>仕入先名</td>
    <td class="cell_header cell_header_MasterInfo cell_center" nowrap>食材名</td>
    <td class="cell_header cell_header_MasterInfo cell_center" nowrap>規格</td>
    <td class="cell_header cell_header_MasterInfo cell_center" nowrap>入数</td>
    <td class="cell_header cell_header_MasterInfo cell_center" nowrap>仕入先名</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiKakunin_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiKakunin_TableField()
'*  機能概要    : 確認処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	'【インデックス】
	Const IDX_RECORD_KAKUTEI		        = 0
	Const IDX_UPDATE_FLG    		        = 1
	Const IDX_DENPYO_NUMBER			        = 2
	'Const IDX_RECEIVED_DENPYO_NUMBER		= 3     '*[発注元受信伝票番号]は非表示となったため使用しない
	'Const IDX_KIGYO_SHOKUZAICD		        = 4     '*[企業食材コード]は非表示となったため使用しない
	Const IDX_SHOKUZAI_NAME			        = 5
	Const IDX_KIKAKU			            = 6
	Const IDX_IRISU		                    = 7
	Const IDX_SHIIRESAKI_NAME			    = 8
	Const IDX_SHOKUZAICD	                = 9
	'Const IDX_KIGYO_SHOKUZAICD_MASTER	    = 10    '*[企業食材コード]は非表示となったため使用しない
	Const IDX_SHOKUZAI_NAME_MASTER 			= 11
	Const IDX_KIKAKU_MASTER		            = 12
	Const IDX_IRISU_MASTER                  = 13
	Const IDX_SHIIRESAKI_NAME_MASTER	    = 14
	Const IDX_SHIIRESAKI_CD	                = 15
	Const IDX_SHIIRESAKI_CD_MASTER          = 16
	Const IDX_SHIIRESAKI_SHOKUZAICD_MASTER  = 17
	
	
	Dim xClass
	
	xClass = ""
	If IsNull(aparrRecordTbl(IDX_SHIIRESAKI_SHOKUZAICD_MASTER, vIdx)) Then
	'--マスタにデータがあるか
	    xClass = "cell_field_Disabled"
	End If
	If cfTryCLng(aparrRecordTbl(IDX_SHIIRESAKI_CD, vIdx),0) <> cfTryCLng(aparrRecordTbl(IDX_SHIIRESAKI_CD_MASTER, vIdx),0) Then
	'--仕入先CDがマスタ情報と一致しているか
	    xClass = "cell_field_Disabled"
	End If
	       
	
	
%>    
<tr>
    <%'更新対象 %>
    <td class="cell_field <%=xClass %> cell_center" nowrap>
	    <input type="checkbox" id="blnUpdateFlg_<% = vIdx %>" value="1" class="blnUpdateFlg <%=CfIIf(xClass = "","","nodisp") %>"
	     onchange = "asOnChange_MeisaiInput(<%=vIdx%>);" <% = cfCompareToChecked(CInt(aparrRecordTbl(IDX_UPDATE_FLG, vIdx)), "1") %> />
    </td>
    <%'▼発注入力情報▼ %>
    <%'伝票番号 %>
    <td class="cell_field <%=xClass %> cell_left" nowrap>
	    <%=aparrRecordTbl(IDX_DENPYO_NUMBER, vIdx) %>
    </td>
    <%'食材名 %>
    <td class="cell_field <%=xClass %> cell_left" nowrap>
	    <% = aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx) %>		 
    </td>
    <%'規格%>
    <td class="cell_field <%=xClass %> cell_left" nowrap>
	    <% = aparrRecordTbl(IDX_KIKAKU, vIdx) %>		 
    </td>
    <%'入数%>
    <td class="cell_field <%=xClass %> cell_right" nowrap>
	    <% = aparrRecordTbl(IDX_IRISU, vIdx) %>		 
    </td>
    <%'仕入先名 %>
    <td class="cell_field <%=xClass %> cell_left" nowrap>
	    <% = aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx) %>		 
    </td>
    <%'入力食材ｺｰﾄﾞ %>
    <td class="cell_field <%=CfIIf(xClass = "","cell_field_MasterInfo",xClass) %> cell_left" nowrap>
	    <% = aparrRecordTbl(IDX_SHOKUZAICD, vIdx) %>		 
    </td>
    <%'▼マスタ情報▼ %>
    <%If IsNull(aparrRecordTbl(IDX_SHIIRESAKI_SHOKUZAICD_MASTER, vIdx)) = False Then
    '--*マスタ情報がある場合
        If xClass = "" Then
            'マスタ情報用の背景色に変更
            xClass = "cell_field_MasterInfo"
        End If
    %>
        <%'食材名 %>
        <td class="cell_field <%=xClass %> cell_left" nowrap>
	        <% = aparrRecordTbl(IDX_SHOKUZAI_NAME_MASTER, vIdx) %>		 
        </td>
        <%'規格%>
        <td class="cell_field <%=xClass %> cell_left" nowrap>
	        <% = aparrRecordTbl(IDX_KIKAKU_MASTER, vIdx) %>		 
        </td>
        <%'入数%>
        <td class="cell_field <%=xClass %> cell_right" nowrap>
	        <% = aparrRecordTbl(IDX_IRISU_MASTER, vIdx) %>		 
        </td>
        <%'仕入先名 
        '文字色の設定
        If cfTryCLng(aparrRecordTbl(IDX_SHIIRESAKI_CD, vIdx),0) <> cfTryCLng(aparrRecordTbl(IDX_SHIIRESAKI_CD_MASTER, vIdx),0) Then
            xClass = "cell_field_Disabled cell_RedCharacter"
        End If
        %>
        <td class="cell_field <%=xClass %> cell_left" nowrap>
	        <% = aparrRecordTbl(IDX_SHIIRESAKI_NAME_MASTER, vIdx) %>		 
        </td>
    <%Else
    '--*マスタ情報がない場合%>
        <td class="cell_field <%=xClass %> cell_left" colspan = "5">
	        マスタが存在していません。
        </td> 
    <%End If %>
	<%'明細_インデックス %>
    <input type="hidden" id="intRecordMeisai_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_RECORD_KAKUTEI, vIdx) %>" />
    <%'明細_変更ﾌﾗｸﾞ %>
	<input type="hidden" id="intChangeFlg_<% = vIdx %>" class="Meisai_ChangeFlg" value="0" />
	
</tr>
<%
End Sub


%>
