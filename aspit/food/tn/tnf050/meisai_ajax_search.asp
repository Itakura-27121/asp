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
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	'■変数宣言
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apintDefault_ErrCd			'エラーコード
	Dim apintChangeDataExistFlg   '変更データ存在フラグ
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
	aplngHacchumotoShiiresakiCd = apRequestDataMap.GetLng("lngHacchuMotoShiiresaki", 0)
	aplngKigyoCd				= apRequestDataMap.GetLng("lngShiiresakiHacchuKigyo", 0)
	aplngTenpoCd                = apRequestDataMap.GetLng("lngShiiresakiHacchuTenpo", 0)
    apdateShiteiDateFrom		= apRequestDataMap.GetStr("dateShiteiDateFrom")
    apdateShiteiDateTo		    = apRequestDataMap.GetStr("dateShiteiDateTo")
    apintShiteiDateKubun        = apRequestDataMap.GetInt("intShiteiDateKubun", P_CON_SHITEI_DATE_HACCHU)
    apstrShiiresakiCodeFrom	    = apRequestDataMap.GetStr("strShiiresakiCodeFrom")
    apstrShiiresakiCodeTo	    = apRequestDataMap.GetStr("strShiiresakiCodeTo")
    apstrShiiresakiCode		    = apRequestDataMap.GetStr("strShiiresakiCode")
    apintShiiresakiCodeMethod   = apRequestDataMap.GetInt("intShiiresakiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShiiresakiName         = apRequestDataMap.GetStr("strShiiresakiName")
	apstrDenpyoNumberFrom		= apRequestDataMap.GetStr("strDenpyoNumberFrom")
	apstrDenpyoNumberTo		    = apRequestDataMap.GetStr("strDenpyoNumberTo")
	apstrDenpyoNumber			= apRequestDataMap.GetStr("strDenpyoNumber")
	apintDenpyoNumberMethod	    = apRequestDataMap.GetInt("intDenpyoNumberShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	apstrShokuzaiName			= apRequestDataMap.GetStr("strShokuzaiName")
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintDisplayOrder           = apRequestDataMap.GetInt("intDisplayOrder", P_CON_DISPLAY_ORDER_DENPYONUMBER)
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	'Call csOutputLogDebug("(meisai_ajax_search.asp)", err.Description & ":リクエストパラメータ処理秒数=" & (xTimer2 - xTimer1), True)
	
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
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		Call asCreateHtml_MeisaiSearch()
	Else
		Response.Clear()
		Call asCreateHtml_MeisaiAjax_Error(P_CON_MEISAI_TYPE_SEARCH)
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	
	
	
	If apstrSourceId = "" Then
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録
		'--------------------------------------------------------
		If Not afInsertWork_MeisaiSearch() Then
			Exit Sub
		End If
	Else
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If apstrSourceId <> "imgCmdBack" Then
		    If Not afUpdateWork_Search_Input() Then
			    Exit Sub
		    End If
		End If
	End If
	
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If apstrSourceId <> "" Then
	    '変更データ存在フラグ
	    If Not afGetChangeDataExistFlg_Search(apintChangeDataExistFlg) Then
	        Exit Sub
	    End If
	End If
	'明細データ
	If Not afGetWorkDataList_Search() Then
		Exit Sub
	End If
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_TARGETDATA_NONE
	End If
	
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WTN_コード無し発注照会] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	Dim xShimemaeDataGetFlg     '締前データ取得ﾌﾗｸﾞ
	
	
	afInsertWork_MeisaiSearch = False
	
	'締前データ取得ﾌﾗｸﾞの設定
	xShimemaeDataGetFlg = (apstrDenpyoNumberFrom = "" And apstrDenpyoNumberTo = "" And apstrDenpyoNumber = "" _
	                      And ((apdateShiteiDateFrom = "" And apdateShiteiDateTo = "") Or apintShiteiDateKubun = P_CON_SHITEI_DATE_NOUHIN ))
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTN_コード無し発注照会] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[表示順_明細]"
	xSql = xSql & ",[仕入先発注ID]"
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[伝票作成時納品日]"
	xSql = xSql & ",[行番号]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[発注数量]"
	xSql = xSql & ",[単位区分]"
	xSql = xSql & ",[単位名称]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先仕入先名称]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[納品先企業CD]"
	xSql = xSql & ",[納品先表示名称]"
	xSql = xSql & ",[発注元受信伝票番号]"
	xSql = xSql & ",[更新対象フラグ]"
	xSql = xSql & ",[更新エラーフラグ]"
	xSql = xSql & ") "
	
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	Select Case apintDisplayOrder
	Case P_CON_DISPLAY_ORDER_DENPYONUMBER
	    '--*伝票番号の場合
	    xSql = xSql & " TMP.[未締ﾌﾗｸﾞ]"
	    xSql = xSql & ",TMP.[発注元仕入先買掛伝票番号]"
	    xSql = xSql & ",TMP.[発注先仕入先CD]"
	    xSql = xSql & ",TMP.[納品先企業CD]"
	    xSql = xSql & ",TMP.[納品先店舗CD]"
	Case P_CON_DISPLAY_ORDER_NOUHINSAKI
	    '--*納品先の場合
	    xSql = xSql & " TMP.[納品先企業CD]"
	    xSql = xSql & ",TMP.[納品先店舗CD]"
	    xSql = xSql & ",TMP.[発注先仕入先CD]"
	Case P_CON_DISPLAY_ORDER_HACCHUSAKI
	    '--*発注先の場合
	    xSql = xSql & " TMP.[発注先仕入先CD]"
	    xSql = xSql & ",TMP.[納品先企業CD]"
	    xSql = xSql & ",TMP.[納品先店舗CD]"
	End Select	
	xSql = xSql & ") AS [表示順_明細]"
	xSql = xSql & ",TMP.[仕入先発注ID]"
	xSql = xSql & ",TMP.[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",TMP.[伝票作成時納品日]"
	xSql = xSql & ",TMP.[行番号]"
	xSql = xSql & ",TMP.[企業食材CD]"
	xSql = xSql & ",TMP.[食材名称]"
	xSql = xSql & ",TMP.[規格]"
	xSql = xSql & ",TMP.[入数]"
	xSql = xSql & ",TMP.[発注数量]"
	xSql = xSql & ",TMP.[単位区分]"
	xSql = xSql & ",TMP.[単位名称]"
	xSql = xSql & ",TMP.[発注先仕入先CD]"
	xSql = xSql & ",TMP.[発注先仕入先名称]"
	xSql = xSql & ",TMP.[納品日]"
	xSql = xSql & ",TMP.[納品先企業CD]"
	xSql = xSql & ",TMP.[納品先表示名称]"
	xSql = xSql & ",TMP.[発注元受信伝票番号]"
	xSql = xSql & ",0 AS [更新対象フラグ]"
	xSql = xSql & ",0 AS [更新エラーフラグ]"
	
	xSql = xSql & " FROM ("
	If xShimemaeDataGetFlg = True Then
	'▼締前データの取得（発注日、伝票番号が指定されていない場合のみ取得する）
	    xSql = xSql & "SELECT"
	    xSql = xSql & " 1 AS [未締ﾌﾗｸﾞ]"
	    xSql = xSql & ",[N_発注F].[仕入先発注ID]"
	    xSql = xSql & ", '' AS [発注元仕入先買掛伝票番号]"
	    xSql = xSql & ", '' AS [伝票作成時納品日]"
	    xSql = xSql & ", 0 AS [行番号]"
	    xSql = xSql & ",[N_発注F].[企業食材CD]"
	    xSql = xSql & ",[N_発注F].[食材名称]"
	    xSql = xSql & ",[N_発注F].[規格]"
	    xSql = xSql & ",[N_発注F].[入数]"
	    xSql = xSql & ",[N_発注F].[発注数量]"
	    xSql = xSql & ",[N_発注F].[発注単位区分] AS [単位区分]"
	    xSql = xSql & ",CASE WHEN [N_発注F].[発注単位区分] = 1 THEN 'ケース'"
	    xSql = xSql & " ELSE 'バラ' END AS 単位名称 "
	    xSql = xSql & ",[N_発注F].[発注先仕入先CD]"
	    xSql = xSql & ",[M_仕入先].[仕入先名称] AS [発注先仕入先名称]"
	    xSql = xSql & ",[N_発注F].[納品日]"
	    xSql = xSql & ",[N_発注F].[納品先企業CD]"
	    xSql = xSql & ",[N_発注F].[納品先店舗CD]"
	    xSql = xSql & ",CASE WHEN IsNull(納品先自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 納品先企業マスタ.[企業名称] + ' ' + 納品先店舗マスタ.[店舗名称] "
	    xSql = xSql & " ELSE 納品先自社管理情報.[宛先表示名称] END AS [納品先表示名称]"
	    xSql = xSql & ",[N_発注F].[発注元受信伝票番号]"
	    xSql = xSql & " FROM [N_発注F] WITH(NOLOCK)"
	    '====Join====
	    xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_仕入先].[仕入先CD] = [N_発注F].[発注先仕入先CD] "
	    '--*納品先情報*--
	    '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引店舗【納品先自社管理情報】
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] AS 納品先自社管理情報 WITH(NOLOCK)"
	    xSql = xSql & " ON  納品先自社管理情報.[仕入先CD]   = [N_発注F].[発注元仕入先CD]"
	    xSql = xSql & " AND 納品先自社管理情報.[企業CD]     = [N_発注F].[納品先企業CD]"
	    xSql = xSql & " AND 納品先自社管理情報.[店舗CD]     = [N_発注F].[納品先店舗CD]"
	    '---M_企業【納品先企業マスタ】
	    xSql = xSql & " LEFT JOIN [M_企業] AS 納品先企業マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON 納品先企業マスタ.[企業CD] = [N_発注F].[納品先企業CD]"
	    '---M_店舗【納品先店舗マスタ】
	    xSql = xSql & " LEFT JOIN [M_店舗] AS 納品先店舗マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON  納品先店舗マスタ.[企業CD]       = [N_発注F].[納品先企業CD]"
	    xSql = xSql & " AND 納品先店舗マスタ.[店舗CD]       = [N_発注F].[納品先店舗CD]"
	    If apstrShiiresakiCodeFrom <> "" Or apstrShiiresakiCodeTo <> "" Or apstrShiiresakiCode <>"" Then
	    '--*仕入先コードが指定されている場合
	        xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] WITH(NOLOCK)"
	        xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[仕入先CD] = ?"
	        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	        xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先CD] = [N_発注F].[発注先仕入先CD]"
	    End If
	    '====Where====
	    xSql = xSql & " WHERE [N_発注F].[発注元仕入先CD] = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	    xSql = xSql & " AND [N_発注F].[発注元営業所CD] = ? "
	    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		            'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
	    xSql = xSql & " AND IsNull([N_発注F].[発注元仕入先食材CD],'') = '' "
	    xSql = xSql & " AND [N_発注F].[締ﾌﾗｸﾞ] = 0 "
    	If aplngHacchumotoShiiresakiCd > 0 Then
	    '--*中帳合（発注元仕入先）が選択されている場合
	        xSql = xSql & " AND EXISTS ("
	        xSql = xSql & " SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注先仕入先CD] = [N_発注F].[発注元仕入先CD] "
	        xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先営業所CD] = [N_発注F].[発注元営業所CD] "
	        xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = [N_発注F].[納品先企業CD] "
	        xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = [N_発注F].[納品先店舗CD]  "
	        xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元仕入先CD] = ? ) "
	        Call xParameterList.AddNumeric(aplngHacchumotoShiiresakiCd, 8, 0)		'発注元仕入先CD, numeric(8, 0)
	    ElseIf aplngHacchumotoShiiresakiCd = -1 Then
	     '--*「中帳合（発注元仕入先）なし」が選択されている場合
	        xSql = xSql & " AND NOT EXISTS ("
	        xSql = xSql & " SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注先仕入先CD] = [N_発注F].[発注元仕入先CD] "
	        xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先営業所CD] = [N_発注F].[発注元営業所CD] "
	        xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = [N_発注F].[納品先企業CD] "
	        xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = [N_発注F].[納品先店舗CD] ) "
	    End If
	    If aplngKigyoCd <> 0 Then
	    '--*企業が選択されている場合
	        xSql = xSql & " AND [N_発注F].[納品先企業CD] = ? "
	        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		                '納品先企業CD, numeric(8, 0)
	    End If
	    If aplngTenpoCd <> 0 Then
	    '--*店舗が選択されている場合
	        xSql = xSql & " AND [N_発注F].[納品先店舗CD] = ? "
	        Call xParameterList.AddNumeric(aplngTenpoCd, 8, 0)		                '納品先店舗CD, numeric(8, 0)
	    End If
	    If apintShiteiDateKubun = P_CON_SHITEI_DATE_NOUHIN Then
	    '--*納品日が選択されている場合
	        If apdateShiteiDateFrom <> "" Then
	            xSql = xSql & " AND [N_発注F].[納品日] >= ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateFrom, 10)		            '納品日(From), varchar(10)
	        End If
	        If apdateShiteiDateTo <> "" Then
	            xSql = xSql & " AND [N_発注F].[納品日] <= ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateTo, 10)		                '納品日(To), varchar(10)
	        End If
	    End if
	    '--*仕入先コードが指定されている場合
	    Select Case apintShiiresakiCodeMethod
	        Case G_CON_SHITEI_METHOD_VALUE
	            If apstrShiiresakiCodeFrom <> "" Then
		            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_発注F].[発注先仕入先CD])) = ?"
		            Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	            End If
	        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	            If apstrShiiresakiCodeFrom <> "" Then
		            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_発注F].[発注先仕入先CD])) LIKE ?"
		            Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
	            End If
	        Case G_CON_SHITEI_METHOD_RANGE
	            If apstrShiiresakiCodeFrom <> "" Then
		            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_発注F].[発注先仕入先CD])) >= ?"
		            Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	            End If
	            If apstrShiiresakiCodeTo <> "" Then
		            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_発注F].[発注先仕入先CD])) <= ?"
		            Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)	'取引仕入先自社管理CD, varchar(20)
	            End If
	        Case G_CON_SHITEI_METHOD_MULTIPLE
	            If apstrShiiresakiCode <> "" Then
		            xArray = Split(apstrShiiresakiCode, vbLf)
		            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_発注F].[発注先仕入先CD])) IN ("
		            For xIdx = 0 To UBound(xArray)
			            If xIdx > 0 Then
				            xSql = xSql & ", ?"
			            Else
				            xSql = xSql & "?"
			            End If
			            Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'取引仕入先自社管理CD, varchar(20)
		            Next
		            xSql = xSql & ")"
	            End If
	    End Select
	    
	    '--*仕入先名が指定されている場合
	    If apstrShiiresakiName <> "" Then
	        xSql = xSql & " AND ( [M_仕入先].[仕入先名称] LIKE ? "
	        xSql = xSql & " OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ? "
	        xSql = xSql & " OR [M_仕入先].[仕入先略称] LIKE ? ) "
	        Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	        Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	        Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	    End If
	    
	    '--*食材名が指定されている場合
	    If apstrShokuzaiName <> "" Then
	        xSql = xSql & " AND [N_発注F].[食材名称] LIKE ? "
	        Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		'食材名称, varchar(52)
	    End If
    	
	    xSql = xSql & " UNION "
	End If
	'▼締済データの取得
	    xSql = xSql & "( SELECT"
	    xSql = xSql & " 0 AS [未締ﾌﾗｸﾞ]"
	    xSql = xSql & ",0 AS [仕入先発注ID]"
	    xSql = xSql & ",[N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号]"
	    xSql = xSql & ",[N_入出荷予定伝票HF].[伝票作成時納品日]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[行番号]"
	    xSql = xSql & ",[N_入出荷予定伝票MF_コード無し].[企業食材CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF_コード無し].[食材名称]"
	    xSql = xSql & ",[N_入出荷予定伝票MF_コード無し].[規格]"
	    xSql = xSql & ",[N_入出荷予定伝票MF_コード無し].[入数]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[数量] AS [発注数量]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[単位区分] "
	    xSql = xSql & ",CASE WHEN [N_入出荷予定伝票MF].[単位区分] = 1 THEN 'ケース'"
	    xSql = xSql & " ELSE 'バラ' END AS 単位名称 "
	    xSql = xSql & ",[N_入出荷予定伝票HF].[発注先仕入先CD]"
	    xSql = xSql & ",[M_仕入先].[仕入先名称] AS [発注先仕入先名称]"
	    xSql = xSql & ",[N_入出荷予定伝票HF].[納品日]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	    xSql = xSql & ",CASE WHEN IsNull(納品先自社管理情報.[宛先表示名称],'') = ''"
	    xSql = xSql & " THEN 納品先企業マスタ.[企業名称] + ' ' + 納品先店舗マスタ.[店舗名称] "
	    xSql = xSql & " ELSE 納品先自社管理情報.[宛先表示名称] END AS [納品先表示名称]"
	    xSql = xSql & ",[N_入出荷予定伝票MF].[発注元受信伝票番号]"
	    xSql = xSql & " FROM [N_入出荷予定伝票HF] WITH(NOLOCK)"
	    '====Join====    
	    xSql = xSql & " INNER JOIN [N_入出荷予定伝票MF] WITH(NOLOCK)"
	    xSql = xSql & " ON [N_入出荷予定伝票MF].[発注元仕入先CD] = [N_入出荷予定伝票HF].[発注元仕入先CD] "
	    xSql = xSql & " AND [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] "
	    xSql = xSql & " AND [N_入出荷予定伝票MF].[伝票作成時納品日] = [N_入出荷予定伝票HF].[伝票作成時納品日] "
	    
	    xSql = xSql & " INNER JOIN [N_入出荷予定伝票MF_コード無し] WITH(NOLOCK)"
	    xSql = xSql & " ON [N_入出荷予定伝票MF_コード無し].[発注元仕入先CD] = [N_入出荷予定伝票MF].[発注元仕入先CD] "
	    xSql = xSql & " AND [N_入出荷予定伝票MF_コード無し].[発注元仕入先買掛伝票番号] = [N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号] "
	    xSql = xSql & " AND [N_入出荷予定伝票MF_コード無し].[伝票作成時納品日] = [N_入出荷予定伝票MF].[伝票作成時納品日] "
	    xSql = xSql & " AND [N_入出荷予定伝票MF_コード無し].[行番号] = [N_入出荷予定伝票MF].[行番号] "
	    
	    xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_仕入先].[仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD] "
	    '--*納品先情報*--
	    '---M_自社管理情報_仕入先ﾕｰｻﾞ_取引店舗【納品先自社管理情報】
	    xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_店舗] AS 納品先自社管理情報 WITH(NOLOCK)"
	    xSql = xSql & " ON  納品先自社管理情報.[仕入先CD]   = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	    xSql = xSql & " AND 納品先自社管理情報.[企業CD]     = [N_入出荷予定伝票MF].[納品先企業CD]"
	    xSql = xSql & " AND 納品先自社管理情報.[店舗CD]     = [N_入出荷予定伝票MF].[納品先店舗CD]"
	    '---M_企業【納品先企業マスタ】
	    xSql = xSql & " LEFT JOIN [M_企業] AS 納品先企業マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON 納品先企業マスタ.[企業CD] = [N_入出荷予定伝票MF].[納品先企業CD] "
	    '---M_店舗【納品先店舗マスタ】
	    xSql = xSql & " LEFT JOIN [M_店舗] AS 納品先店舗マスタ WITH(NOLOCK)"
	    xSql = xSql & " ON  納品先店舗マスタ.[企業CD]       = [N_入出荷予定伝票MF].[納品先企業CD]"
	    xSql = xSql & " AND 納品先店舗マスタ.[店舗CD]       = [N_入出荷予定伝票MF].[納品先店舗CD]"
	    If apstrShiiresakiCodeFrom <> "" Or apstrShiiresakiCodeTo <> "" Or apstrShiiresakiCode <>"" Then
	    '--*仕入先コードが指定されている場合
	        xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] WITH(NOLOCK)"
	        xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[仕入先CD] = ?"
	        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	        xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先CD] = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	    End If
	    '====Where====
	    xSql = xSql & " WHERE [N_入出荷予定伝票HF].[発注元仕入先CD] = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	    xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元営業所CD] = ? "
	    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		            'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
	    xSql = xSql & " AND [N_入出荷予定伝票HF].[食材コード無し明細存在ﾌﾗｸﾞ] = 1 "
	    xSql = xSql & " AND IsNull([N_入出荷予定伝票MF].[発注元仕入先食材CD],'') = '' "
	    If aplngHacchumotoShiiresakiCd <> 0 Then
	    '--*中帳合（発注元仕入先）が選択されている場合 
	        xSql = xSql & " AND [N_入出荷予定伝票MF].[帳合先仕入先CD] = ? "
	        Call xParameterList.AddNumeric(cfIIf(aplngHacchumotoShiiresakiCd=-1,0,aplngHacchumotoShiiresakiCd), 8, 0)		'発注元仕入先CD, numeric(8, 0)
	    End If
	    If aplngKigyoCd <> 0 Then
	    '--*企業が選択されている場合
	        xSql = xSql & " AND [N_入出荷予定伝票MF].[納品先企業CD] = ? "
	        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		                '納品先企業CD, numeric(8, 0)
	    End If
	    If aplngTenpoCd <> 0 Then
	    '--*店舗が選択されている場合
	        xSql = xSql & " AND [N_入出荷予定伝票MF].[納品先店舗CD] = ? "
	        Call xParameterList.AddNumeric(aplngTenpoCd, 8, 0)		                '納品先店舗CD, numeric(8, 0)
	    End If
    	If apintShiteiDateKubun = P_CON_SHITEI_DATE_HACCHU Then
	    '--*発注日が選択されている場合
	        If apdateShiteiDateFrom <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注日] >= ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateFrom, 10)		        '発注日(From), varchar(10)
	        End If
	        If apdateShiteiDateTo <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注日] <= ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateTo, 10)		            '発注日(To), varchar(10)
	        End If
	    Else
	    '--*納品日が選択されている場合
	        If apdateShiteiDateFrom <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[納品日] >= ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateFrom, 10)		        '納品日(From), varchar(10)
	        End If
	        If apdateShiteiDateTo <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[納品日] <= ? "
	            Call xParameterList.AddVarchar(apdateShiteiDateTo, 10)		            '納品日(To), varchar(10)
	        End If
	    End If
	    '--*仕入先コードが指定されている場合
	    Select Case apintShiiresakiCodeMethod
	        Case G_CON_SHITEI_METHOD_VALUE
	            If apstrShiiresakiCodeFrom <> "" Then
		            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) = ?"
		            Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	            End If
	        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	            If apstrShiiresakiCodeFrom <> "" Then
		            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) LIKE ?"
		            Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
	            End If
	        Case G_CON_SHITEI_METHOD_RANGE
	            If apstrShiiresakiCodeFrom <> "" Then
		            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) >= ?"
		            Call xParameterList.AddVarchar(apstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	            End If
	            If apstrShiiresakiCodeTo <> "" Then
		            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) <= ?"
		            Call xParameterList.AddVarchar(apstrShiiresakiCodeTo, 20)	'取引仕入先自社管理CD, varchar(20)
	            End If
	        Case G_CON_SHITEI_METHOD_MULTIPLE
	            If apstrShiiresakiCode <> "" Then
		            xArray = Split(apstrShiiresakiCode, vbLf)
		            xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [N_入出荷予定伝票HF].[発注先仕入先CD])) IN ("
		            For xIdx = 0 To UBound(xArray)
			            If xIdx > 0 Then
				            xSql = xSql & ", ?"
			            Else
				            xSql = xSql & "?"
			            End If
			            Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'取引仕入先自社管理CD, varchar(20)
		            Next
		            xSql = xSql & ")"
	            End If
	    End Select
	    
	    '--*仕入先名が指定されている場合
	    If apstrShiiresakiName <> "" Then
	        xSql = xSql & " AND ( [M_仕入先].[仕入先名称] LIKE ? "
	        xSql = xSql & " OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ? "
	        xSql = xSql & " OR [M_仕入先].[仕入先略称] LIKE ? ) "
	        Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	        Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	        Call xParameterList.AddVarchar("%" & apstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	    End If    
	    
	    '--*伝票番号が指定されている場合
	    Select Case apintDenpyoNumberMethod
	    Case G_CON_SHITEI_METHOD_VALUE
	        If apstrDenpyoNumberFrom <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] = ?"
	            Call xParameterList.AddVarchar(apstrDenpyoNumberFrom, 18)	'発注元仕入先買掛伝票番号, varchar(18)
	        End If
	    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	        If apstrDenpyoNumberFrom <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] LIKE ?"
	            Call xParameterList.AddVarchar(apstrDenpyoNumberFrom & "%", 19)	'発注元仕入先買掛伝票番号, varchar(18)
	        End If
	    Case G_CON_SHITEI_METHOD_RANGE
	        If apstrDenpyoNumberFrom <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] >= ?"
	            Call xParameterList.AddVarchar(apstrDenpyoNumberFrom, 18)	'発注元仕入先買掛伝票番号, varchar(18)
	        End If
	        If apstrDenpyoNumberTo <> "" Then
	            xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] <= ?"
	            Call xParameterList.AddVarchar(apstrDenpyoNumberTo, 18)	'発注元仕入先買掛伝票番号, varchar(18)
	        End If
	    Case G_CON_SHITEI_METHOD_MULTIPLE
	        If apstrDenpyoNumber <> "" Then
	            xArray = Split(apstrDenpyoNumber, vbLf)
		        xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] IN ("
		        For xIdx = 0 To UBound(xArray)
			        If xIdx > 0 Then
				        xSql = xSql & ", ?"
			        Else
				        xSql = xSql & "?"
			        End If
			        Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 18)	'発注元仕入先買掛伝票番号, varchar(18)
		        Next
		        xSql = xSql & ")"
	        End If
	    End Select
	    
	    '--*食材名が指定されている場合
	    If apstrShokuzaiName <> "" Then
	        xSql = xSql & " AND [N_入出荷予定伝票MF_コード無し].[食材名称] LIKE ? "
	        Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		'食材名称, varchar(52)
	    End If
	    
	    xSql = xSql & ")"
	    xSql = xSql & " ) AS TMP"
	    
	        	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch = True
	
End Function

Function afGetChangeDataExistFlg_Search(ByRef rintChangeDataExistFlg)
'************************************************************************
'*  関数名      : Function afGetChangeDataExistFlg_Search
'*  機能概要    : 変更データ存在フラグを取得
'*  引数        : ByVal vintFlg : 変更データ存在フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 食材CD入力済行が存在する場合は検索ボタン押下時に確認のアラートを表示
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetChangeDataExistFlg_Search = False
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [表示順_明細]"
	xSql = xSql & " FROM [WTN_コード無し発注照会] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND IsNull([食材CD],'') <> ''"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'SQL実行
    Select Case cfIsExistData_Param(xSql, xParameterList, "afGetChangeDataExistFlg_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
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
	
	afGetChangeDataExistFlg_Search = True
	
End Function


Function afGetWorkDataList_Search()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_Search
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
	
	afGetWorkDataList_Search = False
	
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
	xSql = xSql & " AND [表示順_明細] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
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
	xSql = xSql & " [表示順_明細]"		            '0
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"		'1
	xSql = xSql & ",[発注元受信伝票番号]"		    '2
	xSql = xSql & ",[企業食材CD]"			        '3
	xSql = xSql & ",[食材CD]"			            '4
	xSql = xSql & ",[食材名称]"			            '5
	xSql = xSql & ",[規格]"			                '6
	xSql = xSql & ",[入数]"	                        '7
	xSql = xSql & ",[発注数量]"	                    '8
	xSql = xSql & ",[単位名称]"	                    '9
	xSql = xSql & ",[納品先表示名称]"	            '10
	xSql = xSql & ",[発注先仕入先名称]"	            '11
	xSql = xSql & ",[納品日]"	                    '12
	
	xSql = xSql & " FROM [WTN_コード無し発注照会] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [表示順_明細] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [表示順_明細]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 8, 0)	'表示順_明細, numeric(8, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 8, 0)		'表示順_明細, numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList_Search(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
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
	
	afGetWorkDataList_Search = True
	
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 個別のhtml出力関数はdefault_htmlに記載
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xIdx
	Dim xMaxPage
	'検索条件部・ページボタン部HTMLを出力
	Call asCreateHtml_MeisaiPageDiv(P_CON_MEISAI_TYPE_SEARCH,xMaxPage)
%>
<%'検索結果明細を出力 %>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			Call asCreateHtml_MeisaiSearch_TableField(P_CON_MEISAI_TYPE_SEARCH, xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiAjaxResult"	value="0" />
<input type="hidden" id="hidMeisaiType"	        value="<% = P_CON_MEISAI_TYPE_SEARCH %>" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="hidMeisaiDisplayCount"	value="<% = apintDisplayCount %>" />
<input type="hidden" id="intChangeDataExistFlg"	value="<% = apintChangeDataExistFlg %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub
%>
