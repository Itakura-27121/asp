<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->                                                          <%' 共通 %>
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->                                                       <%' 共通(JavaScript) %>

<!--#INCLUDE FILE="../../../../food/tn/tnf070/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/tn/tnf070/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch_js.asp"-->



<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuShokuzai_ajax.asp
'*  機能概要        : 仕入先発注食材検索レイヤー(仕入先発注用)の検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 14.5.29　新規作成 by森川
'*                  : Rev 15.3.19　Includeファイル対応 by 藤本
'************************************************************************
	'■定数宣言
	'画像パス
	Const P_CON_IMG_BTN_SELECT_OFF      = "../tnf070/shiiresaki_hacchu_shokuzai/images/sentaku_off.gif"	            '選択OFF
	Const P_CON_IMG_BTN_SELECT_ON       = "../tnf070/shiiresaki_hacchu_shokuzai/images/sentaku_on.gif"	            '選択ON
	'■変数宣言
	'・引継パラメータ
	Dim xstrTextFieldId			    'テキスト検索のID
	Dim xlngLogonShiiresakiCd	    'ログオン仕入先CD
	Dim xstrWorkCreateDate          'WTN_発注伝票入力作成日時
	Dim xstrKitenDay                '基点日
	Dim xlngNouhinsakiKigyo		    '納品先企業CD
	Dim xlngHacchusakiShiiresaki    '発注先仕入先CD
	Dim xintDispMaxCnt			    '1ページ最大表示件数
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
	xstrWorkCreateDate		    = cfRequestToCStr("strWorkCreateDate")
	xlngNouhinsakiKigyo			= cfRequestToCLng("lngNouhinsakiKigyo",0)
	xlngHacchusakiShiiresaki	= cfRequestToCLng("lngHacchusakiShiiresaki",0)
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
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
	' 食材リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiiresakiHacchuShokuzai_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	Set xParameterList = New ParameterList
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & " [M_業者食材].[仕入先食材CD]"
	xSql = xSql & ",[M_業者食材].[食材名]"
	xSql = xSql & ",[M_業者食材].[規格]"
	xSql = xSql & ",CASE WHEN IsNull([WTN_発注伝票入力].[仕入先食材CD],'') <> ''"
	xSql = xSql & "      THEN 1"
	xSql = xSql & "      ELSE 0"
	xSql = xSql & " END AS 選択済みフラグ"
	xSql = xSql & " FROM [M_業者食材] WITH(NOLOCK)"
	
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = (CASE WHEN [M_業者食材].[新発注先仕入先開始日] <= ?"
	Call xParameterList.AddVarchar(xstrKitenDay, 10)	'基点日, varchar(10)
	xSql = xSql & "                                 THEN [M_業者食材].[新発注先仕入先CD]"
	xSql = xSql & "                                 ELSE [M_業者食材].[旧発注先仕入先CD] END )"
	
	xSql = xSql & " LEFT JOIN [WTN_発注伝票入力] WITH(NOLOCK)"
	xSql = xSql & " ON [WTN_発注伝票入力].[仕入先食材CD] = [M_業者食材].[仕入先食材CD]"
	xSql = xSql & " AND [WTN_発注伝票入力].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注伝票入力].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(xstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	xSql = xSql & " WHERE [M_業者食材].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	    '仕入先CD…Numeric(8, 0)
	xSql = xSql & " AND [M_仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngHacchusakiShiiresaki, 8, 0)	'発注先仕入先CD…Numeric(8, 0)
	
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
			    Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'仕入先食材CD, varchar(20)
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
	'--*オーダーブックの指定がある場合
	Select Case xintOrderBookKubun
	Case G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_INCLUDE
	    xSql = xSql & " AND EXISTS ("
	    xSql = xSql & " SELECT * FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [M_仕入先発注_オーダーブック].[仕入先CD] = [M_業者食材].[仕入先CD] "
	    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[仕入先食材CD] = [M_業者食材].[仕入先食材CD] "
	    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ? "
	    Call xParameterList.AddNumeric(xlngNouhinsakiKigyo, 8, 0)		        '企業CD, numeric(8, 0)
	    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[選択ﾌﾗｸﾞ] = 1 )"
	Case G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_EXCLUDE
	    xSql = xSql & " AND NOT EXISTS ("
	    xSql = xSql & " SELECT * FROM [M_仕入先発注_オーダーブック] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [M_仕入先発注_オーダーブック].[仕入先CD] = [M_業者食材].[仕入先CD] "
	    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[仕入先食材CD] = [M_業者食材].[仕入先食材CD] "
	    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[企業CD] = ? "
	    Call xParameterList.AddNumeric(xlngNouhinsakiKigyo, 8, 0)		        '企業CD, numeric(8, 0)
	    xSql = xSql & " AND [M_仕入先発注_オーダーブック].[選択ﾌﾗｸﾞ] = 1 )"
	End Select
	'--*取扱終了食材を含まない場合
	If Not xblnIncludeDisconFlg Then
	    xSql = xSql & " AND [M_業者食材].[取扱終了日] >= ? "
	    Call xParameterList.AddVarchar(xstrKitenDay, 10)	'基点日, varchar(10)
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
		Call asShiiresakiHacchuShokuzai_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call asShiiresakiHacchuShokuzai_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call asShiiresakiHacchuShokuzai_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call asShiiresakiHacchuShokuzai_CreateMeisaiHtml(xResult, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrTextFieldId, xintValueType, xstrSecond)
	End Select
	
End Sub

Sub asShiiresakiHacchuShokuzai_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asShiiresakiHacchuShokuzai_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub asShiiresakiHacchuShokuzai_CreateMeisaiHtml(ByVal vResult, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vTextFieldId, ByVal vintValueType, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub asShiiresakiHacchuShokuzai_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	Dim xCurrentPage	'現在ページ
	Dim xMaxPage		'総ページ数
	Dim xValue
	Dim xCode
	Dim xName
	Dim xKikaku
	Dim xSelectFlg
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
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="afExecuteShiiresakiHacchuShokuzaiSearch<% = vSecond %>_TN(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="afExecuteShiiresakiHacchuShokuzaiSearch<% = vSecond %>_TN(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>


<%'明細部%>
<table id="idShiiresakiHacchuShokuzaiSearchArea<% = vSecond %>_TN_MeisaiTable" style="margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="4">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="afExecuteShiiresakiHacchuShokuzaiSearch<% = vSecond %>_TN(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
			<% For xIdx = 1 To xMaxPage %>
			<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
			<% Next %>
		</select>
		 / <% = xMaxPage %>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header" nowrap>コード</td>
	<td class="common_search_cell_header" nowrap>名称</td>
	<td class="common_search_cell_header" nowrap>規格</td>
	<td class="common_search_cell_header" nowrap>選択</td>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2)
	Select Case vintValueType
	Case G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_TEXT_VALUE_TYPE_CODE
		xValue = vDataListTbl(0, xIdx)
	End Select
	xCode = vDataListTbl(0, xIdx)
	xName = cfHtmlEncode(vDataListTbl(1, xIdx))
	xKikaku = cfHtmlEncode(vDataListTbl(2, xIdx))
	xSelectFlg = cfTryCInt(vDataListTbl(3, xIdx),0)
	
	
%>
<tr>
	<td class="common_search_cell_field cell_left" nowrap>
		<span  >
			<%= xCode %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left" nowrap>
		<span>
			<%= xName %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left" nowarap>
		<span>
			<%= xKikaku %>
		</span>
	</td>
	<td class="common_search_cell_field cell_center" nowrap>
	    <img src="<% = P_CON_IMG_BTN_SELECT_OFF %>" name="img_ShokuzaiSelect" id="idBtnShokuzaiSelect_<%=xIdx %>"
		     class="img_button <%=cfIIf(xSelectFlg = 1,"nodisp","") %>"
		     onMouseOver="this.src='<%=P_CON_IMG_BTN_SELECT_ON %>'"
		     onMouseOut="this.src='<%=P_CON_IMG_BTN_SELECT_OFF %>'"
		     alt="選択" title="選択"
		     onclick="afOnClickLink_ShiiresakiHacchuShokuzaiSearch<% = vSecond %>_TN('<% = vTextFieldId %>', '<% = xCode %>','<% = xIdx %>');" />
		<span class="<%=cfIIf(xSelectFlg = 1,"","nodisp") %>" id="idShokuzaiSearchSelectLbl_<%=xIdx %>">
			選択済
		</span>
	</td>
	
</tr>
<% Next %>
<%
End Sub
%>
