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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->   <%'マルチデバイス対応'%>
<%
'************************************************************************
'*  モジュール名    : KigyoSearch_ajax.asp
'*  機能概要        : 企業食材検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*                  : Rev 16.4.6   No.16_013 食材コードに複数指定と前方一致を追加・規格を追加 by 吉村
'*                  : Rev 16.10.12 ExcludeDaiBunruiDeletedオプションを追加 by 吉村
'*                  : Rev 17.2.6   No.16_059 レシピPJ(調理工程表) iPadでの利用に対応 by 森川
'************************************************************************
	
	Call asMain()
	
Sub asMain()
	'■変数宣言
	'・引継パラメータ
	Dim xstrLabelId				'ラベルのID
	Dim xstrValueId				'value値のID
	Dim xlngLogonKigyoCd		'ログオン企業CD
	Dim xintDispMaxCnt			'1ページ最大表示件数
	Dim xstrShiiresaki			'検索条件 - 仕入先（呼出元画面）
	Dim xintShiiresakiValueType	'検索条件 - 仕入先のValueType（呼出元画面）
	Dim xblnExcludeHanseihinHacchuDisabled	'検索条件 - 発注不可半製品を除外するか否か
	Dim xblnExcludeDaiBunruiDeleted	'検索条件 - [M_大分類]が削除された食材を除外するか否か
	Dim xintDaiBunruiCd			'検索条件 - 大分類
	Dim xintChuBunruiCd			'検索条件 - 中分類
	Dim xstrCodeFrom			'検索条件 - 食材コード From
	Dim xstrCodeTo				'検索条件 - 食材コード To
	Dim xstrCode				'検索条件 - 食材コード 複数
	Dim xintCodeShiteiMethod	'検索条件 - 食材コード 指定方法
	Dim xstrName				'検索条件 - 食材名称
	Dim xstrKikaku				'検索条件 - 規格
	Dim xstrBaseDate			'検索条件 - 基準日
	Dim xintPageHoukou			'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber			'検索開始レコード位置
	Dim xstrSecond				'二番目のレイヤの場合"Second"
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim xobjBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xResult
	Dim xSql
	Dim xParameterList
	Dim xArray
	Dim xIdx
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t_Select_Param()) Then
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(KigyoShokuzaiSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set xobjBASP = Server.CreateObject("BASP21")
	xstrLabelId					= cfRequestToCStr("strLabelId")
	xstrValueId					= cfRequestToCStr("strValueId")
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
	xstrShiiresaki				= cfRequestToCStr("strShiiresaki")
	xintShiiresakiValueType		= cfRequestToCInt("intShiiresakiValueType", G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE)
	xblnExcludeHanseihinHacchuDisabled = (cfRequestToCInt("blnExcludeHanseihinHacchuDisabled", 1) = 1)
	xblnExcludeDaiBunruiDeleted = (cfRequestToCInt("blnExcludeDaiBunruiDeleted", 1) = 1)
	xintDaiBunruiCd				= cfRequestToCInt("intDaiBunruiCd", 0)
	xintChuBunruiCd				= cfRequestToCInt("intChuBunruiCd", 0)
	xstrCodeFrom				= cfRequestToCStr("strCodeFrom")
	xstrCodeTo					= cfRequestToCStr("strCodeTo")
	xstrCode					= cfRequestToCStr("strCode")
	xintCodeShiteiMethod		= cfRequestToCInt("intCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	xstrName					= cfRequestToCStrWithBASP("strName", xobjBASP)
	xstrKikaku					= cfRequestToCStrWithBASP("strKikaku", xobjBASP)
	xstrBaseDate				= cfRequestToCStr("strBaseDate")
	xintPageHoukou				= cfRequestToCInt("intPageHoukou", 0)
	xlngRcdNumber				= cfRequestToCLng("lngRcdNumber", 0)
	xstrSecond					= cfRequestToCStr("strSecond")
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	Set xobjBASP = Nothing
	
	'--------------------------------------------------------
	' 表示企業食材リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(KigyoShokuzaiSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	Set xParameterList = New ParameterList
	xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " [M_企業食材].[企業食材CD]"
    xSql = xSql & ",[M_企業食材].[企業食材名称]"
    xSql = xSql & ",ISNULL([M_業者企業食材].[規格], '') AS 規格"
    xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH(NOLOCK)"
    xSql = xSql & " ON [M_業者企業食材].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = [M_企業食材].[企業食材CD]"
    xSql = xSql & " WHERE [M_企業食材].[企業CD] = ?"
    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
    If xstrShiiresaki <> "" And (InStr("," & xstrShiiresaki & ",", ",0,") = 0) Then
        xArray = Split(xstrShiiresaki, ",")
        xSql = xSql & " AND [M_業者企業食材].[業者CD] IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
            Select Case xintShiiresakiValueType
            Case G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE
                Call xParameterList.AddNumeric(xArray(xIdx), 8, 0)                  '業者CD…Numeric(8, 0)
            Case G_CON_SHIIRESAKI_THF020_SELECT_VALUE_TYPE_NAME, G_CON_SHIIRESAKI_THF020_SELECT_VALUE_TYPE_WITH_HAISOU
                Call xParameterList.AddNumeric(CLng(LEFT(xArray(xIdx), 8)), 8, 0)   '業者CD…Numeric(8, 0)
            End Select
        Next
        xSql = xSql & ")"
    End If
    If IsDate(xstrBaseDate) Then
        xSql = xSql & " AND ISNULL([M_業者企業食材].[取扱開始日], '0000/00/00') <= ?"
        xSql = xSql & " AND ISNULL([M_業者企業食材].[取扱終了日], '9999/99/99') >= ?"
        Call xParameterList.AddVarchar(xstrBaseDate, 10)            '取扱開始日, varchar(10)
        Call xParameterList.AddVarchar(xstrBaseDate, 10)            '取扱終了日, varchar(10)
    End If
    If xintDaiBunruiCd <> 0 Then
        xSql = xSql & " AND [M_企業食材].[大分類CD] = ?"
        Call xParameterList.AddNumeric(xintDaiBunruiCd, 4, 0)       '大分類CD…Numeric(4, 0)
    End If
    If xintChuBunruiCd <> 0 Then
        xSql = xSql & " AND [M_企業食材].[中分類CD] = ?"
        Call xParameterList.AddNumeric(xintChuBunruiCd, 4, 0)       '中分類CD…Numeric(4, 0)
    End If
    Select Case xintCodeShiteiMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If xstrCodeFrom <> "" Then
            xSql = xSql & " AND [M_企業食材].[企業食材CD] = ?"
            Call xParameterList.AddVarchar(xstrCodeFrom, 13)        '企業食材CD…Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If xstrCodeFrom <> "" Then
            xSql = xSql & " AND [M_企業食材].[企業食材CD] LIKE ?"
            Call xParameterList.AddVarchar(xstrCodeFrom & "%", 14)  '企業食材CD…Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If xstrCodeFrom <> "" Then
            xSql = xSql & " AND [M_企業食材].[企業食材CD] >= ?"
            Call xParameterList.AddVarchar(xstrCodeFrom, 13)        '企業食材CD…Varchar(13)
        End If
        If xstrCodeTo <> "" Then
            xSql = xSql & " AND [M_企業食材].[企業食材CD] <= ?"
            Call xParameterList.AddVarchar(xstrCodeTo, 13)          '企業食材CD…Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If xstrCode <> "" Then
            xSql = xSql & " AND ? LIKE '%,' + [M_企業食材].[企業食材CD] + ',%'"
            Call xParameterList.AddVarchar("," & xstrCode & ",", Len(xstrCode)+2)   '企業食材CD…Varchar(13)
        End If
    End Select
    If xstrName <> "" Then
        xSql = xSql & " AND [M_企業食材].[企業食材名称] LIKE ?"
        Call xParameterList.AddVarchar("%" & xstrName & "%", 52)    '企業食材名称…Varchar(50)
    End If
    If xstrKikaku <> "" Then
        xSql = xSql & " AND [M_業者企業食材].[規格] LIKE ?"
        Call xParameterList.AddVarchar("%" & xstrKikaku & "%", 22)  '規格…Varchar(20)
    End If
    If xblnExcludeHanseihinHacchuDisabled Then
        xSql = xSql & " AND ([M_企業食材].[半製品区分] = 0 OR [M_企業食材].[配送区分] = 1 OR [M_企業食材].[配送部門CD] > 0)"
    End If
    If xblnExcludeDaiBunruiDeleted Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_大分類] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_大分類].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & ")"
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [M_企業食材].[企業食材CD]"
    xSql = xSql & ",ISNULL([M_業者企業食材].[規格], '')"

	'SQL実行
	xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(KigyoShokuzaiSearch_ajax.asp)", "selectbox_param", xblnDebugMode)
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
		Call csKigyoShokuzaiSearch_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csKigyoShokuzaiSearch_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csKigyoShokuzaiSearch_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csKigyoShokuzaiSearch_CreateMeisaiHtml(xResult, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrLabelId, xstrValueId, xstrSecond)
	End Select
	
End Sub

Sub csKigyoShokuzaiSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csKigyoShokuzaiSearch_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csKigyoShokuzaiSearch_CreateMeisaiHtml(ByVal vResult, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vstrLabelId, ByVal vstrValueId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csKigyoShokuzaiSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*              : ByVal vstrLabelId     : ラベルのID(IN)
'*              : ByVal vstrValueId     : value値のID(IN)
'*              : ByVal vSecond         : 二番目のレイヤの場合"Second"(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
	Dim xCurrentPage	'現在ページ
	Dim xMaxPage		'総ページ数
	Dim xLabel
	Dim xValue
	Dim xIdx
	xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
	xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
	<td align="center" width="50%">
		<% If (vResult = BUTTON_BOTH) Or (vResult = BUTTON_BACK) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteKigyoShokuzaiSearch<% = vSecond %>_Param(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (vResult = BUTTON_BOTH) Or (vResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteKigyoShokuzaiSearch<% = vSecond %>_Param(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<%'明細部%>
<table id="idKigyoShokuzaiSearchArea<% = vSecond %>_Param_MeisaiTable" style="width:100%; table-layout: fixed; margin-bottom:10px;">
<tr>
	<td width="100px"></td>
	<td></td>
	<td width="180px"></td>
</tr>
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="3">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteKigyoShokuzaiSearch<% = vSecond %>_Param(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
			<% For xIdx = 1 To xMaxPage %>
			<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
			<% Next %>
		</select>
		 / <% = xMaxPage %>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header">企業食材コード</td>
	<td class="common_search_cell_header">企業食材名称</td>
	<td class="common_search_cell_header">規格</td>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2)
	xValue = vDataListTbl(0, xIdx)
	xLabel = vDataListTbl(1, xIdx)
%>
<tr>
	<td class="common_search_cell_field cell_right">
		<span class="forLinkText" onclick="cfOnClickLink_KigyoShokuzaiSearch<% = vSecond %>_Param('<% = vstrLabelId %>', '<% = vstrValueId %>', '<% = xLabel %>', '<% = xValue %>');">
			<% cwStr(xValue) %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_KigyoShokuzaiSearch<% = vSecond %>_Param('<% = vstrLabelId %>', '<% = vstrValueId %>', '<% = xLabel %>', '<% = xValue %>');">
			<% cwStr(xLabel) %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<% cwStr(vDataListTbl(2, xIdx)) %>
	</td>
</tr>
<% Next %>
<%
End Sub
%>
