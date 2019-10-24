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
<!--#INCLUDE FILE="../tmf730/const.asp"-->
<!--#INCLUDE FILE="../tmf730/default_html.asp"-->
<!--#INCLUDE FILE="../tmf730/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf730/meisai_ajax_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
On Error Resume Next
	apstrLogName				= cfRequestToCStr("strLogName")
	aplngKigyoCd				= cfRequestToCLng("lngKigyoCd", 0)
	apintDisplayCount			= cfRequestToCInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintDisplayPattern			= cfRequestToCInt("intDisplayPattern", P_CON_DISPLAY_PATTERN_HEAD_1_LF_0)
	apintDisplayCodeType		= cfRequestToCInt("intDisplayCodeType", P_CON_DISPLAY_CODE_TYPE_JISHA_CODE)
	apstrWorkCreateDate			= cfNullToDefault(cfRequestToCStr("strWorkCreateDate"), cfSetDatetime())
	apintCurrentPage			= cfRequestToCInt("intCurrentPage", 1)
	aplngDisplayShiiresakiCode	= cfRequestToCLng("lngDisplayShiiresakiCode", 0)
	apintDisplaySelectionFlag	= cfRequestToCInt("intDisplaySelectionFlag", P_CON_DISPLAY_SELECTION_FLAG_ALL)
	apstrKijunDate				= cfRequestToCStr("strKijunDate")
	apstrSourceId				= cfRequestToCStr("strSourceId")
	Select Case apintDisplayPattern
	Case P_CON_DISPLAY_PATTERN_HEAD_0_LF_0, P_CON_DISPLAY_PATTERN_HEAD_0_LF_1
		apblnShowShiiresakiHeader = False
	Case P_CON_DISPLAY_PATTERN_HEAD_1_LF_0, P_CON_DISPLAY_PATTERN_HEAD_1_LF_1
		apblnShowShiiresakiHeader = True
	End Select
On Error GoTo 0
	
	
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
	Response.Clear()
	If apintDefault_ErrCd = 0 Then
		Call asCreateHtml_MeisaiSearch()
	Else
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	If apstrSourceId = "" Then
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork() Then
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
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 画面指定に応じて行番号を更新
	'--------------------------------------------------------
	If apstrSourceId = "" _
	Or apstrSourceId = "selDisplayShiiresakiCode_MeisaiSearch" _
	Or apstrSourceId = "imgSelectPart_MeisaiSearch" _
	Or apstrSourceId = "imgSelectPartFalse_MeisaiSearch" _
	Or apstrSourceId = "imgSelectPartAll_MeisaiSearch" Then
		If Not afUpdateWork_RowNumber() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	
End Sub


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Const IDX_SHIIRESAKI_CODE = 2
	Const IDX_SHIIRESAKI_NAME = 3
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xShiiresakiCode
	Dim xShiiresakiName
	Dim xIdx
	
	If aplngRecordCnt = 0 And apintDisplaySelectionFlag = P_CON_DISPLAY_SELECTION_FLAG_ALL Then
		apintDefault_ErrCd = 1
		Call asCreateHtml_MeisaiSearch_Error()
		Exit Sub
	End If
	' 総ページ数
	xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xVisibleBtnNext = "visible"
	End If
	
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td colspan="8">
			<div class="divKensakuJyoken" style="margin : 5px;">
				企業 ：
				<span style="margin-left: 8px"><% = apstrDisplayKigyoCode %></span>
				<span style="margin-left: 8px"><% = apstrDisplayKigyoName %></span>
			</div>
		</td>
		<td colspan="3" class="cell_right">
			表示対象仕入先
			<select id="selDisplayShiiresakiCode_MeisaiSearch" onchange="asReDisplay_MeisaiSearch(this);">
				<% Call csMakeTblList3(aparrDisplayShiiresakiCodeTbl, aplngDisplayShiiresakiCodeCnt, 0, 1, aplngDisplayShiiresakiCode, 0, "全仕入先") %>
			</select>
		</td>
	</tr>
	<tr>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
			 onclick="$('#divResult_MeisaiSearch input.chkSelectionFlag').prop('checked', true);" />
		</td>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
			 onclick="$('#divResult_MeisaiSearch input.chkSelectionFlag').prop('checked', false);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selPage_MeisaiSearch" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
			<% If aplngRecordCnt > 0 Then %>
			<%	For xIdx = 1 To xMaxPage %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xMaxPage %>ページ
		</td>
		<td class="cell_left" style="padding-right:5px;" nowrap="nowrap">
			（<% = aplngDataCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="selDisplayCount_MeisaiSearch" onchange="asReDisplay_MeisaiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
		<td width="90px">
			<% If apintDisplaySelectionFlag = P_CON_DISPLAY_SELECTION_FLAG_TRUE Then %>
			<img src="<% = G_CON_IMG_BTN_SELECTPART_FALSE %>" id="imgSelectPartFalse_MeisaiSearch" class="img_button" alt="未選択分" title="未選択分"
			 onclick="asReDisplay_MeisaiSearch(this);" />
			<% Else %>
			<img src="<% = G_CON_IMG_BTN_SELECTPART %>" id="imgSelectPart_MeisaiSearch" class="img_button" alt="選択分" title="選択分"
			 onclick="asReDisplay_MeisaiSearch(this);" />
			<% End If %>
		</td>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SELECTPART_ALL %>" id="imgSelectPartAll_MeisaiSearch" class="img_button" alt="全件" title="全件"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	If aplngRecordCnt > 0 Then
		xShiiresakiCode = ""
		xShiiresakiName = ""
		For xIdx = 0 To UBound(aparrRecordTbl, 2)
			If apblnShowShiiresakiHeader Then
				If xShiiresakiCode <> CStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE, xIdx)) Or xShiiresakiName <> CStr(aparrRecordTbl(IDX_SHIIRESAKI_NAME, xIdx)) Then
					Call asCreateHtml_MeisaiSearch_TableFieldShiiresaki(xIdx)
					xShiiresakiCode = CStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE, xIdx))
					xShiiresakiName = CStr(aparrRecordTbl(IDX_SHIIRESAKI_NAME, xIdx))
				End If
			End If
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"		value="0" />
<input type="hidden" id="hidKigyoCd"				value="<% = aplngKigyoCd %>" />
<input type="hidden" id="hidDisplayCount"			value="<% = apintDisplayCount %>" />
<input type="hidden" id="hidDisplayPattern"			value="<% = apintDisplayPattern %>" />
<input type="hidden" id="hidDisplayCodeType"		value="<% = apintDisplayCodeType %>" />
<input type="hidden" id="hidWorkCreateDate"			value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="hidCurrentPage"			value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidDisplayShiiresakiCode"	value="<% = aplngDisplayShiiresakiCode %>" />
<input type="hidden" id="hidDisplaySelectionFlag"	value="<% = apintDisplaySelectionFlag %>" />
<input type="hidden" id="hidKijunDate"				value="<% = apstrKijunDate %>" />
<input type="hidden" id="hidMaxPage"				value="<% = xMaxPage %>" />
<%'ファイルダウンロード用フォーム%>
<form name="frmMeisaiDownload" action="meisai_downloadFile.asp" method="post">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidLogName"					value="<% = apstrLogName %>" />
	<input type="hidden" name="hidKigyoCd"					value="<% = aplngKigyoCd %>" />
	<input type="hidden" name="hidWorkCreateDate"			value="<% = apstrWorkCreateDate %>" />
	<input type="hidden" name="hidDisplayShiiresakiCode"	value="<% = aplngDisplayShiiresakiCode %>" />
	<input type="hidden" name="hidDisplaySelectionFlag"		value="<% = apintDisplaySelectionFlag %>" />
	<input type="hidden" name="hidKijunDate"				value="<% = apstrKijunDate %>" />
</form>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
<colgroup>
	<col width="110px"><%'食材コード%>
	<col width="*"><%'食材名%>
	<col width="*"><%'規格%>
	<col width="60px"><%'入数%>
	<col width="45px"><%'選択%>
	<col width="60px"><%'出力順%>
	<% If Not(apblnShowShiiresakiHeader) Then %>
	<col width="*"><%'仕入先名%>
	<% End If %>
	<col width="120px"><%'企業食材コード%>
	<col width="200px"><%'オーダーブック表示備考%>
	<col width="70px"><%'直倉区分%>
	<col width="90px"><%'個別直倉区分%>
	<col width="*"><%'発注入力時表示備考%>
</colgroup>
<tr>
	<td class="sub_cell_header cell_center" nowrap>食材コード</td>
	<td class="sub_cell_header cell_center" nowrap>食材名</td>
	<td class="sub_cell_header cell_center" nowrap>規格</td>
	<td class="sub_cell_header cell_center" nowrap>入数</td>
	<td class="sub_cell_header cell_center" nowrap>選択</td>
	<td class="sub_cell_header cell_center" nowrap>出力順</td>
	<% If Not(apblnShowShiiresakiHeader) Then %>
	<td class="sub_cell_header cell_center" nowrap>仕入先名</td>
	<% End If %>
	<td class="sub_cell_header cell_center" nowrap>企業食材コード</td>
	<td class="sub_cell_header cell_center" nowrap>オーダーブック表示備考</td>
	<td class="sub_cell_header cell_center" nowrap>直倉区分</td>
	<td class="sub_cell_header cell_center" nowrap>個別直倉区分</td>
	<td class="sub_cell_header cell_center" nowrap>発注入力時表示備考</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Const IDX_KEY_ORDER			= 0
	Const IDX_SHIIRESAKI_NAME	= 3
	Const IDX_SHOKUZAI_CODE		= 4
	Const IDX_SHOKUZAI_NAME		= 5
	Const IDX_KIKAKU			= 6
	Const IDX_IRISU				= 7
	Const IDX_SELECTION_FLAG	= 8
	Const IDX_SORT_ORDER		= 9
	Const IDX_KIGYO_SHOKUZAI	= 10
	Const IDX_BIKOU				= 11
	Const IDX_CHOKU_KURA_KUBUN	= 12
	Const IDX_CHOKU_KURA_KUBUN_SP	= 13
	Const IDX_BIKOU_FOR_HACCHU	= 14
	Dim xKeyOrder
	Dim xSelectionFlag
	Dim xSortOrder
	Dim xKigyoShokuzaiCode
	Dim xBikou
	Dim xChokuKuraKubun
	Dim xChokuKuraKubun_Specific
	xKeyOrder				 = aparrRecordTbl(IDX_KEY_ORDER, vIdx)
	xSelectionFlag			 = aparrRecordTbl(IDX_SELECTION_FLAG, vIdx)
	xSortOrder				 = aparrRecordTbl(IDX_SORT_ORDER, vIdx)
	xKigyoShokuzaiCode		 = aparrRecordTbl(IDX_KIGYO_SHOKUZAI, vIdx)
	xBikou					 = aparrRecordTbl(IDX_BIKOU, vIdx)
	xChokuKuraKubun			 = aparrRecordTbl(IDX_CHOKU_KURA_KUBUN, vIdx)
	xChokuKuraKubun_Specific = aparrRecordTbl(IDX_CHOKU_KURA_KUBUN_SP, vIdx)
%>
<tr>
	<td class="cell_field cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx)) %></td>
	<td class="cell_field cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %></td>
	<td class="cell_field cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_KIKAKU, vIdx)) %></td>
	<td class="cell_field cell_right" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_IRISU, vIdx)) %></td>
	<td class="cell_field cell_center" nowrap>
		<input type="hidden" class="hidKeyOrder" value="<% = xKeyOrder %>" />
		<input type="checkbox" id="chkSelectionFlag_<% = xKeyOrder %>" class="chkSelectionFlag" value="1"
		 <% = cfCompareToChecked(xSelectionFlag, "1") %> />
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="txtSortOrder_<% = xKeyOrder %>" class="txtNum4" maxlength="4"
		 value="<% = xSortOrder %>" />
	</td>
	<% If Not(apblnShowShiiresakiHeader) Then %>
	<td class="cell_field cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)) %></td>
	<% End If %>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="txtKigyoShokuzaiCode_<% = xKeyOrder %>" class="txtAlphabet" maxlength="13"
		 value="<% = xKigyoShokuzaiCode %>" />
	</td>
	<td class="cell_field cell_center" nowrap>
		<input type="text" id="txtBikou_<% = xKeyOrder %>" class="txt_100per" maxlength="100"
		 value="<% = xBikou %>" />
	</td>
	<td class="cell_field cell_center" nowrap><% = afGetChokuKuraKubunName(xChokuKuraKubun) %></td>
	<td class="cell_field cell_center" nowrap>
		<select id="selChokuKuraKubun_<% = xKeyOrder %>">
			<option value="<% = P_CON_CHOKU_KURA_KUBUN_DEFAULT %>" <% = cfCompareToSelected(xChokuKuraKubun_Specific, P_CON_CHOKU_KURA_KUBUN_DEFAULT) %>></option>
			<option value="<% = P_CON_CHOKU_KURA_KUBUN_CHOKUSOU %>" <% = cfCompareToSelected(xChokuKuraKubun_Specific, P_CON_CHOKU_KURA_KUBUN_CHOKUSOU) %>>直送</option>
			<option value="<% = P_CON_CHOKU_KURA_KUBUN_KURADASHI %>" <% = cfCompareToSelected(xChokuKuraKubun_Specific, P_CON_CHOKU_KURA_KUBUN_KURADASHI) %>>倉出</option>
		</select>
	</td>
	<td class="cell_field cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_BIKOU_FOR_HACCHU, vIdx)) %></td>
</tr>
<%
End Sub

Function afGetChokuKuraKubunName(ByVal vKubun)
	Select Case CInt(vKubun)
	Case P_CON_CHOKU_KURA_KUBUN_CHOKUSOU
		afGetChokuKuraKubunName = "直送"
	Case P_CON_CHOKU_KURA_KUBUN_KURADASHI
		afGetChokuKuraKubunName = "倉出"
	End Select
End Function


Sub asCreateHtml_MeisaiSearch_TableFieldShiiresaki(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFieldShiiresaki()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(表示順が仕入先コードでのキーブレーク時)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Const IDX_SHIIRESAKI_CODE = 2
	Const IDX_SHIIRESAKI_NAME = 3
	Dim xText
	xText = aparrRecordTbl(IDX_SHIIRESAKI_CODE, vIdx) & "：" & aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)
%>
<tr>
	<td class="cell_field cell_field_shiiresaki cell_left" nowrap colspan="11"><% = xText %></td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintDefault_ErrCd %>" />
<%	
End Sub
%>
