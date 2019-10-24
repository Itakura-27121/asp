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
<%
'************************************************************************
'*  モジュール名    : KigyoSearch_ajax.asp
'*  機能概要        : 企業食材検索レイヤー(仕入先ログイン用)の検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*                  : Rev 16.4.6   No.16_013 食材コードに複数指定と前方一致を追加・規格を追加 by 吉村
'*                  : Rev 16.10.12 ExcludeDaiBunruiDeletedオプションを追加 by 吉村
'*                  : Rev 19.1.8   No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	
	Call asMain()
	
Sub asMain()
	'■変数宣言
	'・引継パラメータ
	Dim xstrLabelId				    'ラベルのID
	Dim xstrValueId				    'value値のID
	Dim xlngLogonShiiresakiCd	    'ログオン仕入先CD
	Dim xintDispMaxCnt			    '1ページ最大表示件数
	Dim xstrKigyo				    '検索条件 - 企業（呼出元画面）
	Dim xintKigyoValueType		    '検索条件 - 企業のValueType（呼出元画面）
	Dim xblnExcludeDaiBunruiDeleted	'検索条件 - [M_大分類]が削除された食材を除外するか否か
	Dim xintDaiBunruiCd			    '検索条件 - 大分類
	Dim xintChuBunruiCd			    '検索条件 - 中分類
    Dim xintShokuzaiSearchTarget    '検索条件 - 食材検索対象(企業食材情報 or 仕入先食材情報)
	Dim xstrCodeFrom			    '検索条件 - 食材コード From
	Dim xstrCodeTo				    '検索条件 - 食材コード To
	Dim xstrCode				    '検索条件 - 食材コード 複数
	Dim xintCodeShiteiMethod	    '検索条件 - 食材コード 指定方法
	Dim xstrName				    '検索条件 - 食材名称
	Dim xstrKikaku				    '検索条件 - 規格
	Dim xstrBaseDate			    '検索条件 - 基準日
	Dim xintPageHoukou			    '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber			    '検索開始レコード位置
	Dim xstrSecond				    '二番目のレイヤの場合"Second"
	Dim xblnDebugMode			    'デバッグモードフラグ
	'・その他
	Dim xobjBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xResult
	Dim xSql
	Dim xParameterList
	Dim xArray
	Dim xIdx
    Dim xCodeColName                '食材CDの列名（企業食材CD or 業者食材CD）
    Dim xNameColName                '食材名称の列名（企業食材名称 or 業者食材名称）
	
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
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
	xstrKigyo					= cfRequestToCStr("strKigyo")
	xintKigyoValueType			= cfRequestToCInt("intKigyoValueType", G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE)
	xblnExcludeDaiBunruiDeleted = (cfRequestToCInt("blnExcludeDaiBunruiDeleted", 1) = 1)
	xintDaiBunruiCd				= cfRequestToCInt("intDaiBunruiCd", 0)
	xintChuBunruiCd				= cfRequestToCInt("intChuBunruiCd", 0)
    xintShokuzaiSearchTarget	= cfRequestToCInt("intShokuzaiSearchTarget", 1)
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
    xCodeColName                = cfIIf(xintShokuzaiSearchTarget = "1", "[M_企業食材].[企業食材CD]", "[M_業者企業食材].[業者食材CD]")
    xNameColName                = cfIIf(xintShokuzaiSearchTarget = "1", "[M_企業食材].[企業食材名称]", "[M_業者企業食材].[業者食材名称]")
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
    xSql = xSql & " [M_企業食材].[企業食材CD] "
    xSql = xSql & ",[M_企業食材].[企業食材名称] "
    xSql = xSql & ",[M_業者企業食材].[業者食材CD] "
    xSql = xSql & ",[M_業者企業食材].[業者食材名称] "
    xSql = xSql & ",ISNULL([M_業者企業食材].[規格], '') AS 規格"
    xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_業者企業食材] WITH(NOLOCK)"
    xSql = xSql & " ON [M_業者企業食材].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = [M_企業食材].[企業食材CD]"
    xSql = xSql & " WHERE [M_業者企業食材].[業者CD] = ?"
    Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)  '業者CD…Numeric(8, 0)
    If xstrKigyo <> "" And (InStr("," & xstrKigyo & ",", ",0,") = 0) Then
        xSql = xSql & " AND ? LIKE '%,' + CONVERT(varchar, [M_企業食材].[企業CD]) + ',%'"
        Call xParameterList.AddVarchar("," & xstrKigyo & ",", Len(xstrKigyo)+2)   '企業CD…Varchar(13)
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
            xSql = xSql & " AND " & xCodeColName & " = ?"
            Call xParameterList.AddVarchar(xstrCodeFrom, 13)        '食材CD…Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If xstrCodeFrom <> "" Then
            xSql = xSql & " AND " & xCodeColName & " LIKE ?"
            Call xParameterList.AddVarchar(xstrCodeFrom & "%", 14)  '食材CD…Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If xstrCodeFrom <> "" Then
            xSql = xSql & " AND " & xCodeColName & " >= ?"
            Call xParameterList.AddVarchar(xstrCodeFrom, 13)        '食材CD…Varchar(13)
        End If
        If xstrCodeTo <> "" Then
            xSql = xSql & " AND " & xCodeColName & " <= ?"
            Call xParameterList.AddVarchar(xstrCodeTo, 13)          '食材CD…Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If xstrCode <> "" Then
            xSql = xSql & " AND ? LIKE '%,' + " & xCodeColName & " + ',%'"
            Call xParameterList.AddVarchar("," & xstrCode & ",", Len(xstrCode)+2)   '食材CD…Varchar(13)
        End If
    End Select
    If xstrName <> "" Then
        xSql = xSql & " AND " & xNameColName & " LIKE ?"
        Call xParameterList.AddVarchar("%" & xstrName & "%", 52)    '食材名称…Varchar(50)
    End If
    If xstrKikaku <> "" Then
        xSql = xSql & " AND [M_業者企業食材].[規格] LIKE ?"
        Call xParameterList.AddVarchar("%" & xstrKikaku & "%", 22)  '規格…Varchar(20)
    End If
    If xblnExcludeDaiBunruiDeleted Then
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_大分類] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_大分類].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & ")"
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " " & xCodeColName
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
		Call csKigyoSearch_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csKigyoSearch_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csKigyoSearch_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csKigyoShokuzaiSearch_CreateMeisaiHtml(xResult, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrLabelId, xstrValueId, xstrSecond, xintShokuzaiSearchTarget)
	End Select
	
End Sub

Sub csKigyoSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csKigyoSearch_CreateMessageHtml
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

Sub csKigyoShokuzaiSearch_CreateMeisaiHtml(ByVal vResult, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vstrLabelId, ByVal vstrValueId, ByVal vSecond, ByVal vShokuzaiSearchTarget)
'************************************************************************
'*  関数名      : Sub csKigyoShokuzaiSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult                 : 検索結果(IN)
'*              : ByVal vintDispMaxCnt          : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber           : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt            : データ件数(IN)
'*              : ByVal vDataListTbl            : データリスト(IN)
'*              : ByVal vstrLabelId             : ラベルのID(IN)
'*              : ByVal vstrValueId             : value値のID(IN)
'*              : ByVal vSecond                 : 二番目のレイヤの場合"Second"(IN)
'*              : ByVal vShokuzaiSearchTarget   : 食材検索対象（1:企業食材情報, 2:仕入先食材情報）(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*              : Rev 19.1.8   No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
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
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteKigyoShokuzaiSearch<% = vSecond %>_Shiiresaki(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (vResult = BUTTON_BOTH) Or (vResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteKigyoShokuzaiSearch<% = vSecond %>_Shiiresaki(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<%'明細部%>
<table id="idKigyoShokuzaiSearchArea<% = vSecond %>_Shiiresaki_MeisaiTable" style="width:100%; table-layout: fixed; margin-bottom:10px;">
<tr>
	<td width="120px"></td>
	<td></td>
	<td width="180px"></td>
</tr>
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="3">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteKigyoShokuzaiSearch<% = vSecond %>_Shiiresaki(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
			<% For xIdx = 1 To xMaxPage %>
			<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
			<% Next %>
		</select>
		 / <% = xMaxPage %>ページ）
	</td>
</tr>
<tr>
    <% If vShokuzaiSearchTarget = "1" Then %>
	    <td class="common_search_cell_header">企業食材コード</td>
	    <td class="common_search_cell_header">企業食材名称</td>
    <% Else %>
        <td class="common_search_cell_header">仕入先食材コード</td>
	    <td class="common_search_cell_header">仕入先食材名称</td>
    <% End If %>
	<td class="common_search_cell_header">規格</td>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2)
    If vShokuzaiSearchTarget = "1" Then
	    xValue = vDataListTbl(0, xIdx)
	    xLabel = vDataListTbl(1, xIdx)
    Else
        xValue = vDataListTbl(2, xIdx)
	    xLabel = vDataListTbl(3, xIdx)
    End If
%>
<tr>
	<td class="common_search_cell_field cell_right">
		<span class="forLinkText" onclick="cfOnClickLink_KigyoShokuzaiSearch<% = vSecond %>_Shiiresaki('<% = vstrLabelId %>', '<% = vstrValueId %>', '<% = xLabel %>', '<% = vDataListTbl(0, xIdx) %>');">
			<% cwStr(xValue) %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_KigyoShokuzaiSearch<% = vSecond %>_Shiiresaki('<% = vstrLabelId %>', '<% = vstrValueId %>', '<% = xLabel %>', '<% = vDataListTbl(0, xIdx) %>');">
			<% cwStr(xLabel) %>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<% cwStr(vDataListTbl(4, xIdx)) %>
	</td>
</tr>
<% Next %>
<%
End Sub
%>
