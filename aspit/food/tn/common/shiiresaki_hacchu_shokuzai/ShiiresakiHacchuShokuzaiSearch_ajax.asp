<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->       <%' 共通 %>
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->    <%' 共通(JavaScript) %>
<!--#INCLUDE FILE="../../../../food/tn/common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/tn/common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiText_js.asp"-->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuShokuzai_ajax.asp
'*  機能概要        : 仕入先発注食材検索レイヤー(仕入先発注用)の検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'*                  : Rev17.1.6  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrTextFieldId			    'テキスト検索のID
	Dim xlngLogonShiiresakiCd	    'ログオン仕入先CD
	Dim xintLogonEigyoshoCd	        'ログオン営業所CD
	Dim xstrKitenDay                '基点日
	Dim xlngNohinsakiKigyo		    '納品先企業CD
	Dim xblnExistLabel              '連動ラベル存在フラグ
	Dim xintDispMaxCnt			    '1ページ最大表示件数
	Dim xstrShiiresakiCodeFrom	    '検索条件 - 仕入先コード(From)
	Dim xstrShiiresakiCodeTo	    '検索条件 - 仕入先コード(To)
	Dim xstrShiiresakiCode  	    '検索条件 - 仕入先コード(複数指定)
	Dim xintShiiresakiCodeMethod    '検索条件 - 仕入先コード指定区分
	Dim xstrShiiresakiName		    '検索条件 - 仕入先名称
	Dim xintDaibunruiCode           '検索条件 - 大分類CD
	Dim xintChubunruiCode           '検索条件 - 中分類CD
	Dim xintShobunruiCode           '検索条件 - 小分類CD
	Dim xstrShokuzaiCodeFrom	    '検索条件 - 食材コード(From)
	Dim xstrShokuzaiCodeTo	        '検索条件 - 食材コード(To)
	Dim xstrShokuzaiCode  	        '検索条件 - 食材コード(複数指定)
	Dim xintShokuzaiCodeMethod      '検索条件 - 食材コード指定区分
    Dim xstrKeyWord                 '検索条件 - キーワード
    Dim xintOrderBookKubun          '検索条件 - オーダーブック【含む(=1),含まない(=2),全て(=0)】
    Dim xblnIncludeDisconFlg        '検索条件 - 取扱終了食材
	Dim xintPageHoukou			    '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber			    '検索開始レコード位置
	Dim xstrSecond				    '二番目のレイヤの場合"Second"
	Dim xintValueType			    '値の持ち方（0:仕入先発注企業CD、その他:エラー）
	Dim xblnDebugMode			    'デバッグモードフラグ
	'・その他
	Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xResult
	Dim xSql
	Dim xParameterList
	Dim xArray
	Dim xIdx
	
	Call asMain()
	
Sub asMain()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t_Select_Param()) Then
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(ShiiresakiHacchuShokuzai_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	xstrTextFieldId			    = cfRequestToCStr("strTextFieldId")
	xstrKitenDay			    = cfRequestToCStr("strKitenDay")
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
    xintLogonEigyoshoCd         = cfRequestToCLng("intLogonEigyoshoCd", 0)
	xlngNohinsakiKigyo			= cfRequestToCLng("lngNohinsakiKigyo",0)
	xblnExistLabel              = (cfRequestToCInt("intExistLabel", 1) = 1)
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
	xstrShiiresakiCodeFrom		= cfRequestToCStr("strShiiresakiCodeFrom")
	xstrShiiresakiCodeTo		= cfRequestToCStr("strShiiresakiCodeTo")
	xstrShiiresakiCode		    = cfRequestToCStr("strShiiresakiCode")
	xintShiiresakiCodeMethod    = cfRequestToCInt("intShiiresakiCodeMethod", G_CON_SHITEI_METHOD_VALUE)
	xstrShiiresakiName			= cfRequestToCStrWithBASP("strShiiresakiName", objBASP)
	xintDaibunruiCode           = cfRequestToCInt("intDaibunrui", 0)
	xintChubunruiCode           = cfRequestToCInt("intChubunrui", 0)
	xintShobunruiCode           = cfRequestToCInt("intShobunrui", 0)
	xstrShokuzaiCodeFrom		= cfRequestToCStr("strShokuzaiCodeFrom")
	xstrShokuzaiCodeTo		    = cfRequestToCStr("strShokuzaiCodeTo")
	xstrShokuzaiCode		    = cfRequestToCStr("strShokuzaiCode")
	xintShokuzaiCodeMethod      = cfRequestToCInt("intShokuzaiCodeMethod", G_CON_SHITEI_METHOD_VALUE)
	xstrKeyWord			        = cfRequestToCStrWithBASP("strKeyWord", objBASP)
	xintOrderBookKubun          = cfRequestToCInt("intOrderBookKubun", G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_INCLUDE)
	xblnIncludeDisconFlg        = (cfRequestToCInt("intIncludeDisconFlg", 0) = 1)
	xintPageHoukou				= cfRequestToCInt("intPageHoukou", 0)
	xlngRcdNumber				= cfRequestToCLng("lngRcdNumber", 0)
	xstrSecond					= cfRequestToCStr("strSecond")
	xintValueType				= cfRequestToCInt("intValueType", G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_TEXT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	Set objBASP = Nothing
	

	'--------------------------------------------------------
	' 表示仕入先発注企業リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiiresakiHacchuShokuzai_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	Set xParameterList = New ParameterList
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_業者食材].[仕入先食材CD]"
	xSql = xSql & ",[M_業者食材].[食材名]"
	xSql = xSql & " FROM [M_業者食材] WITH(NOLOCK)"
	'--*仕入先の条件が指定されている場合のみ
	If xstrShiiresakiName <> "" Or xstrShiiresakiCodeFrom <> "" Or xstrShiiresakiCodeTo <> "" Or xstrShiiresakiCode <>"" Then
	    xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_仕入先].[仕入先CD] = (CASE WHEN [M_業者食材].[新発注先仕入先開始日] <= ?"
	    Call xParameterList.AddVarchar(xstrKitenDay, 10)	'基点日, varchar(10)
	    xSql = xSql & "                                 THEN [M_業者食材].[新発注先仕入先CD]"
	    xSql = xSql & "                                 ELSE [M_業者食材].[旧発注先仕入先CD] END )"
	    If xstrShiiresakiCodeFrom <> "" Or xstrShiiresakiCodeTo <> "" Or xstrShiiresakiCode <>"" Then
	    '--*仕入先コードが指定されている場合
	        xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] WITH(NOLOCK)"
	        xSql = xSql & " ON [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[仕入先CD] = [M_業者食材].[仕入先CD]"
	        xSql = xSql & " AND [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先CD] = [M_仕入先].[仕入先CD]"
	    End If
	End If
	xSql = xSql & " WHERE [M_業者食材].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	Select Case xintShiiresakiCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
	    If xstrShiiresakiCodeFrom <> "" Then
	        xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [M_仕入先].[仕入先CD])) = ?"
		    Call xParameterList.AddVarchar(xstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	    End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	    If xstrShiiresakiCodeFrom <> "" Then
	        xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [M_仕入先].[仕入先CD])) LIKE ?"
		    Call xParameterList.AddVarchar(xstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
	    End If
	Case G_CON_SHITEI_METHOD_RANGE
	    If xstrShiiresakiCodeFrom <> "" Then
	        xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [M_仕入先].[仕入先CD])) >= ?"
		    Call xParameterList.AddVarchar(xstrShiiresakiCodeFrom, 20)	'取引仕入先自社管理CD, varchar(20)
	    End If
	    If xstrShiiresakiCodeTo <> "" Then
	        xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [M_仕入先].[仕入先CD])) <= ?"
		    Call xParameterList.AddVarchar(xstrShiiresakiCodeTo, 20)	'取引仕入先自社管理CD, varchar(20)
	    End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
	    If xstrShiiresakiCode <> "" Then
	        xArray = Split(xstrShiiresakiCode, vbLf)
		    xSql = xSql & " AND ISNULL([M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先].[取引仕入先自社管理CD], CONVERT(Varchar, [M_仕入先].[仕入先CD])) IN ("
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
	If xstrShiiresakiName <> "" Then
	    xSql = xSql & " AND ( [M_仕入先].[仕入先名称] LIKE ? "
	    xSql = xSql & " OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ? "
	    xSql = xSql & " OR [M_仕入先].[仕入先略称] LIKE ? ) "
	    Call xParameterList.AddVarchar("%" & xstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	    Call xParameterList.AddVarchar("%" & xstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	    Call xParameterList.AddVarchar("%" & xstrShiiresakiName & "%", 52)		'仕入先名称, varchar(52)
	End If
	'--*大分類が指定されている場合
	If xintDaibunruiCode > 0 Then
	    xSql = xSql & " AND [M_業者食材].[大分類CD] = ? "
	    Call xParameterList.AddNumeric(xintDaibunruiCode, 4, 0)		        '大分類CD, numeric(4, 0)
	End If
	'--*中分類が指定されている場合
	If xintChubunruiCode > 0 Then
	    xSql = xSql & " AND [M_業者食材].[中分類CD] = ? "
	    Call xParameterList.AddNumeric(xintChubunruiCode, 4, 0)		        '中分類CD, numeric(4, 0)
	End If
	'--*小分類が指定されている場合
	If xintShobunruiCode > 0 Then
	    xSql = xSql & " AND [M_業者食材].[小分類CD] = ? "
	    Call xParameterList.AddNumeric(xintShobunruiCode, 4, 0)		        '小分類CD, numeric(4, 0)
	End If
    Select Case xintShokuzaiCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
	    If xstrShokuzaiCodeFrom <> "" Then
	        xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = ? "
	        Call xParameterList.AddVarchar(xstrShokuzaiCodeFrom, 20)	    '仕入先食材CD, varchar(20)
	    End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
	    If xstrShokuzaiCodeFrom <> "" Then
	        xSql = xSql & " AND [M_業者食材].[仕入先食材CD] LIKE ? "
	        Call xParameterList.AddVarchar(xstrShokuzaiCodeFrom & "%", 21)	    '仕入先食材CD, varchar(20) 
	    End If
	Case G_CON_SHITEI_METHOD_RANGE
	    If xstrShokuzaiCodeFrom <> "" Then
	        xSql = xSql & " AND [M_業者食材].[仕入先食材CD] >= ? "
	        Call xParameterList.AddVarchar(xstrShokuzaiCodeFrom, 20)	    '仕入先食材CD, varchar(20)
	    End If
	    If xstrShokuzaiCodeTo <> "" Then
	        xSql = xSql & " AND [M_業者食材].[仕入先食材CD] <= ? "
	        Call xParameterList.AddVarchar(xstrShokuzaiCodeTo, 20)	    '仕入先食材CD, varchar(20)
	    End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
	    If xstrShokuzaiCode <> "" Then
	        xArray = Split(xstrShokuzaiCode, vbLf)
		    xSql = xSql & " AND [M_業者食材].[仕入先食材CD] IN ("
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
	'--*キーワードが指定されている場合
	If xstrKeyWord <> "" Then
	    xSql = xSql & " AND ( [M_業者食材].[食材名] LIKE ? "
	    xSql = xSql & " OR [M_業者食材].[食材ｶﾅ名] LIKE ? "
	    xSql = xSql & " OR [M_業者食材].[規格] LIKE ? "
	    xSql = xSql & " OR [M_業者食材].[検索用キーワード] LIKE ? ) "
	    Call xParameterList.AddVarchar("%" & xstrKeyWord & "%", 102)		'キーワード, varchar(102)
	    Call xParameterList.AddVarchar("%" & xstrKeyWord & "%", 102)		'キーワード, varchar(102)
	    Call xParameterList.AddVarchar("%" & xstrKeyWord & "%", 102)		'キーワード, varchar(102)
	    Call xParameterList.AddVarchar("%" & xstrKeyWord & "%", 102)		'キーワード, varchar(102)
	End If
	If xlngNohinsakiKigyo > 0 Then
	    '--*オーダーブックの指定がある場合
	    Select Case xintOrderBookKubun
	    Case G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_INCLUDE
	        xSql = xSql & " AND EXISTS ("
	        xSql = xSql & " SELECT * FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [M_仕入先発注_オーダーブック].[仕入先CD] = [M_業者食材].[仕入先CD] "
	        xSql = xSql & " AND [M_仕入先発注_オーダーブック].[仕入先食材CD] = [M_業者食材].[仕入先食材CD] "
	        xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ? "
	        Call xParameterList.AddNumeric(xlngNohinsakiKigyo, 8, 0)		        '企業CD, numeric(8, 0)
	        xSql = xSql & " AND [M_仕入先発注_オーダーブック].[選択ﾌﾗｸﾞ] = 1 )"
	    Case G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_EXCLUDE
	        xSql = xSql & " AND NOT EXISTS ("
	        xSql = xSql & " SELECT * FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [M_仕入先発注_オーダーブック].[仕入先CD] = [M_業者食材].[仕入先CD] "
	        xSql = xSql & " AND [M_仕入先発注_オーダーブック].[仕入先食材CD] = [M_業者食材].[仕入先食材CD] "
	        xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ? "
	        Call xParameterList.AddNumeric(xlngNohinsakiKigyo, 8, 0)		        '企業CD, numeric(8, 0)
	        xSql = xSql & " AND [M_仕入先発注_オーダーブック].[選択ﾌﾗｸﾞ] = 1 )"
	    End Select
	End If
	'--*取扱終了食材を含まない場合
	If Not xblnIncludeDisconFlg Then
	    xSql = xSql & " AND [M_業者食材].[取扱終了日] >= ? "
	    Call xParameterList.AddVarchar(xstrKitenDay, 10)	'基点日, varchar(10)
	End If

	If xintLogonEigyoshoCd >= 0 Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注先仕入先CD] = "
		xSql = xSql & "       (CASE WHEN [M_業者食材].[新発注先仕入先開始日] <= ?"
	    Call xParameterList.AddVarchar(xstrKitenDay, 10)	'基点日, varchar(10)
		xSql = xSql & "        THEN [M_業者食材].[新発注先仕入先CD] "
		xSql = xSql & "        ELSE [M_業者食材].[旧発注先仕入先CD] END ) "
		xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元仕入先CD] = [M_業者食材].[仕入先CD] "
		xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元営業所CD] = ?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(xintLogonEigyoshoCd, 8, 0)	'営業所CD…Numeric(8, 0)
	End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_業者食材].[仕入先食材CD]"
	
	'SQL実行
	xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(ShiiresakiHacchuShokuzai_ajax.asp)", "selectbox_param", xblnDebugMode)
	Set xParameterList = Nothing
	
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Select Case xResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call csShiiresakiHacchuShokuzai_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csShiiresakiHacchuShokuzai_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csShiiresakiHacchuShokuzai_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csShiiresakiHacchuShokuzai_CreateMeisaiHtml(xResult, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrTextFieldId, xintValueType, xstrSecond)
	End Select
	
End Sub

Sub csShiiresakiHacchuShokuzai_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csShiiresakiHacchuShokuzai_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csShiiresakiHacchuShokuzai_CreateMeisaiHtml(ByVal vResult, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vTextFieldId, ByVal vintValueType, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csShiiresakiHacchuShokuzai_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xCurrentPage	'現在ページ
	Dim xMaxPage		'総ページ数
	Dim xValue
	Dim xCode
	Dim xName
	Dim xFunc
	Dim xIdx
	xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
	xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteShiiresakiHacchuShokuzaiSearch<% = vSecond %>_TN(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteShiiresakiHacchuShokuzaiSearch<% = vSecond %>_TN(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>


<%'明細部%>
<table id="idShiiresakiHacchuShokuzaiSearchArea<% = vSecond %>_TN_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="2">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteShiiresakiHacchuShokuzaiSearch<% = vSecond %>_TN(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
			<% For xIdx = 1 To xMaxPage %>
			<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
			<% Next %>
		</select>
		 / <% = xMaxPage %>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header" width="20%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2)
	Select Case vintValueType
	Case G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_TEXT_VALUE_TYPE_CODE
		xValue = vDataListTbl(0, xIdx)
	End Select
	xCode = vDataListTbl(0, xIdx)
	xName = cfHtmlEncode(vDataListTbl(1, xIdx))
	If xblnExistLabel Then
	'--*連動するラベルがある場合
	    xFunc = "cfExecuteTextSearch_" & vTextFieldId
	Else
	'--*連動するラベルがない場合
	    xFunc = -999
	End If
%>
<tr>
	<td class="common_search_cell_field cell_right">
		<span class="forLinkText" onclick="cfOnClickLink_ShiiresakiHacchuShokuzaiSearch<% = vSecond %>_TN('<% = vTextFieldId %>', '<% = xCode %>', <% = xFunc %>, '<% = xValue %>');">
			<%= xCode %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_ShiiresakiHacchuShokuzaiSearch<% = vSecond %>_TN('<% = vTextFieldId %>', '<% = xCode %>', <% = xFunc %>, '<% = xValue %>');">
			<%= xName %>
		</span>
	</td>
</tr>
<% Next %>
<%
End Sub
%>
