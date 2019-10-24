<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tbr310/const.asp"-->
<!--#INCLUDE FILE="../tbr310/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tbr310/common_ajax.asp"-->
<!--#INCLUDE FILE="../tbr020/report_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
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
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrTenpoCD				= apRequestDataMap.GetStr("idTenpoSelector")
	apstrTenpoName				= apRequestDataMap.GetStr("idTenpoSelect_Name")
	apintTenpoNum				= apRequestDataMap.GetInt("idTenpoSelect_Num", 0)
	apintKigyoCD				= apRequestDataMap.GetStr("idKigyoSelector")
	aplngJugyoinCD				= apRequestDataMap.GetStr("txtJyugyoin")
	apFinishDateFrom			= apRequestDataMap.GetStr("FinishDateFrom")
	apFinishDateTo				= apRequestDataMap.GetStr("FinishDateTo")
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())	'←引数になければ、現在時刻をセット
	apintDisplayCount			= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apDateHyojiKbn				= apRequestDataMap.GetInt("intDateHyojiKbn", 1)
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	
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
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateHtml_MeisaiSearch()

	Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	
	If apstrSourceId = "" Then
	'検索ボタン押下時
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If
		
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
		
		'--------------------------------------------------------
		' 前回出勤日のデータを更新
		'--------------------------------------------------------
		If Not afUpdateWork_ZenkaiSyukkin() Then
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
	ElseIf apstrSourceId = "imgCmdReturn" Then
	'戻るボタン押下時
	Else
	'ページ遷移等
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
	End If

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
	
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [SVB_研修者一覧] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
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
	
	afGetWorkDataList = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [SVB_研修者一覧] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	xSql = xSql & " AND [表示区分] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(apDateHyojiKbn, 1, 0)	'表示区分, Numeric(1,0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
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
	xSql = xSql & " [企業CD]"'0
	xSql = xSql & ",[企業名称L]"
	xSql = xSql & ",[企業名称R]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[社員CD]"'5
	xSql = xSql & ",[氏名]"
	xSql = xSql & ",CASE WHEN [社員区分] = 0 "
	xSql = xSql & "      THEN '社'"
	xSql = xSql & "      WHEN [社員区分] = 1 "
	xSql = xSql & "      THEN 'P' "
	xSql = xSql & "      ELSE 'A' "
	xSql = xSql & "      END 社員区分 "
	xSql = xSql & ",[入社日]"
	xSql = xSql & ",[研修期間区分]"
	xSql = xSql & ",[研修在籍期間月日区分]"'10

	xSql = xSql & ",CASE WHEN [研修期間区分] = 0 "
	xSql = xSql & "      THEN CASE WHEN [研修在籍期間月日区分] = 0 "
	xSql = xSql & "                THEN '在籍期間' + CONVERT(varchar,[研修期間]) + 'ヶ月' "
	xSql = xSql & "                ELSE '在籍期間' + CONVERT(varchar,[研修期間]) + '日' END "
	xSql = xSql & "      WHEN [研修期間区分] = 1 "
	xSql = xSql & "      THEN '勤務日数' + CONVERT(varchar,[研修期間]) + '日' "
	xSql = xSql & "      ELSE '勤務時間' + CONVERT(varchar,[研修期間]) + '時間' "
	xSql = xSql & "      END 研修期間 "

	xSql = xSql & ",CASE WHEN [研修完了日] <> '' THEN [研修完了日] ELSE '' END [研修完了日] "
	xSql = xSql & ",CASE WHEN [研修完了日実績値] <> '' "
	xSql = xSql & "      THEN  Round([研修完了日実績値],2) "
	xSql = xSql & "      ELSE 0 END 研修完了日実績値 "
	xSql = xSql & ",CASE WHEN [前回出勤日] <> '' THEN [前回出勤日] ELSE '‐' END [前回出勤日] "
	xSql = xSql & ",CASE WHEN [前回出勤日実績値] <> '' "
	xSql = xSql & "      THEN Round([前回出勤日実績値],2) "
	xSql = xSql & "      ELSE 0 END 前回出勤日実績値 "
	xSql = xSql & ",[出力日]"
	xSql = xSql & ",Round([出力時点実績値],2)  出力時点実績値 "
	xSql = xSql & ",[研修完了ﾌﾗｸﾞ]"
	xSql = xSql & ",[選択研修完了日]"
	xSql = xSql & ",CASE WHEN [勤怠ｴﾗｰ] = 1 THEN '有' ELSE '' END " '20
	xSql = xSql & ",[行番号]"
	xSql = xSql & " FROM [SVB_研修者一覧] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [表示区分] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(apDateHyojiKbn, 1, 0)	'表示区分, numeric(1, 0)
	Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)	'行番号, numeric(4, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)		'行番号, numeric(4, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	Dim xKeepTenpoCD		'店舗CDブレイク判断用店舗CD
	Const P_CON_TENPO_CD				= 3
	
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
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divPageButtons">
	<table>
	<tr>
		<td colspan="9">
			<div id="divKensakuJyoken" class="divKensakuFrame" style="margin : 5px;">
				<table>
				<colgroup>
					<col width="80px">
					<col width="*">
					<col width="150px">
					<col width="80px">
					<col width="*">
					<col width="150px">
				</colgroup>
				<%If apintFcMode <> G_CON_FC_MODE_NORMAL Then%>
				<tr>
					<td>企業名(R)</td>
					<td>：</td>
					<td colspan="3"><%= aparrRecordTbl(2, 0)%></td>
				</tr>
				<%End If%>
				<tr>
					<%
					If apintWkComType <> CON_TENPO Then
					'本部ログイン%>
						<td>店舗名</td>
						<td>：</td>
						<td><% = apstrTenpoName %><%If apintTenpoNum <> 0 Then%>　他<% = apintTenpoNum %>店舗<%End If%></td>
					<%End If%>
					
					<%
					If aplngJugyoinCD <> "" And apintWkComType = CON_TENPO Then%>
						<td>従業員</td>
						<td>：</td>
						<td><% = cfHtmlEncode(aparrRecordTbl(6, 0)) %></td>
						<td colspan="3"></td>
					<%ElseIf aplngJugyoinCD <> "" Then%>
						<td>従業員</td>
						<td>：</td>
						<td><% = cfHtmlEncode(aparrRecordTbl(6, 0)) %></td>
					<%ElseIf apintWkComType <> CON_TENPO Then%>
						<td colspan="3"></td>
					<%End If%>
				</tr>
				<%If apDateHyojiKbn  = 2 Then%>
				<tr>
					<td>研修完了日(想定日)</td>
					<td>：</td>
					<td colspan="3">
						<%If apFinishDateFrom <> "" Then %>
							<% = apFinishDateFrom%>　～　
						<%End If%>
						
						<%If apFinishDateTo <> "" Then %>
							<%If apFinishDateFrom = "" Then %>　～　<%End If%>
							<% = apFinishDateTo%>
						<%End If%>
					</td>
				</tr>
				<%End If%>
				<tr>
					<td colspan="6">※勤怠一覧表を表示する月度　
						<select id="idLinkGatudo_Y" aspitdate="true">
							<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrWorkCreateDate), Null) %>
						</select>年
						<select id="idLinkGatudo_M" aspitdate="true">
							<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrWorkCreateDate), Null) %>
						</select>月度
					</td>
				</tr>
				<tr>
					<td colspan="6">　氏名のリンク押下で、勤怠一覧表が表示されます。
					</td>
				</tr>
				</table>
			</div>
		</td>
	</tr>
	<tr>
		<td colspan="6">
			<div class="forMessage" id="spanLinkDataNone_Message" style="text-align:left;"></div>
		</td>
	</tr>
	<tr>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
			 onclick="$('#divResult_MeisaiSearch input.blnDeleteFlg').prop('checked',true);" />
		</td>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
			 onclick="$('#divResult_MeisaiSearch input.blnDeleteFlg').prop('checked',false);" />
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
			<select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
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
		<td width="60px" class="cell_left">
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
			<select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	xKeepTenpoCD = 0
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			If xKeepTenpoCD <> CLng(aparrRecordTbl(P_CON_TENPO_CD, xIdx)) Then
				Call asCreateHtml_TenpoBreak_TableField(xIdx)
				xKeepTenpoCD = CLng(aparrRecordTbl(P_CON_TENPO_CD, xIdx))
			End If
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="strSourceId"           value="" />

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
%>
<colgroup>
	<col width="40px"><%'研修完了%>
	<col width="70px"><%'従業員CD%>
	<col width="150px"><%'氏名%>
	<col width="30px"><%'従区%>
	<col width="100px"><%'入社日%>
	<col width="120px"><%'研修完了日設定%>
	<col width="130px"><%'研修期間設定%>
	<%'研修完了想定日時点%>
	<col width="100px"><%'研修完了(想定)日%>
	<col width="70px"><%'実績値%>
	<%'研修完了想定日の前回出勤日時点%>
	<col width="100px"><%'前回出勤日%>
	<col width="70px"><%'実績値%>
	<col width="80px"><%'出力時点実績値%>
	<col width="40px"><%'勤怠ｴﾗｰ%>
</colgroup>
<tr>
	<td class="cell_header cell_center" rowspan="2" nowrap>
		<span class="spanDescriptionLink" onclick="cfShowDescription(this,'tbr310KenshuEnd')">研修<br>完了</span></td>
	<td class="cell_header cell_center" rowspan="2" nowrap>従業員<br>コード</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>氏名</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>従<br>区</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>入社日</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>研修完了日設定</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>研修期間設定</td>
	<td class="cell_header cell_center" colspan="2" nowrap>研修完了想定日時点</td>
	<td class="cell_header cell_center" colspan="2" nowrap>研修完了想定日の前回出勤日時点</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>出力時点<br>実績値</td>
	<td class="cell_header cell_center" rowspan="2" nowrap>勤怠<br>ｴﾗｰ</td>
</tr>
<tr>
	<td class="cell_header cell_center" nowrap>研修完了日<br>(想定日)</td>
	<td class="cell_header cell_center" nowrap>実績値</td>
	<td class="cell_header cell_center" nowrap>前回出勤日</td>
	<td class="cell_header cell_center" nowrap>実績値</td>
</tr>
<%
End Sub

Sub asCreateHtml_TenpoBreak_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TenpoBreak_TableField()
'*  機能概要    : 店舗ブレイク時、表示
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Const P_CON_TENPO_CD				= 3
	Const P_CON_TENPO_NAME				= 4

%>
<tr>
	<td class="cell_break_level1 cell_left" colspan="13" nowrap>
		(<% = cfHtmlEncode(aparrRecordTbl(P_CON_TENPO_CD, vIdx)) %>)　　<% = cfHtmlEncode(aparrRecordTbl(P_CON_TENPO_NAME, vIdx)) %>
	</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Const P_CON_KIGYO_CD				= 0
	Const P_CON_KIGYO_NAMEL				= 1
	Const P_CON_KIGYO_NAMER				= 2
	Const P_CON_TENPO_CD				= 3
	Const P_CON_TENPO_NAME				= 4
	Const P_CON_SYAIN_CD				= 5
	Const P_CON_SYAIN_NAME				= 6
	Const P_CON_SYAIN_KBN				= 7
	Const P_CON_NYUSYA_DATE				= 8
	Const P_CON_KENSYUKIKAN_KBN			= 9
	Const P_CON_KENSYUZAISEKI_KBN		= 10
	Const P_CON_KENSYUKIKAN				= 11
	Const P_CON_KENSYUEND_DATE			= 12
	Const P_CON_KENSYUEND_JISEKI		= 13
	Const P_CON_ZENKAISYUKIN_DATE		= 14
	Const P_CON_ZENKAISYUKIN_JISEKI		= 15
	Const P_CON_SYUTURYOKU_DATE			= 16
	Const P_CON_SYUTURYOKU_JISEKI		= 17
	Const P_CON_KENSYUEND_FLG			= 18
	Const P_CON_SELECT_KENSYUEND_DATE	= 19
	Const P_CON_KINTAI_ERROR			= 20
	Const P_CON_ROWNUM					= 21

	Dim xKensyuEndDisp
	Dim xJisekiTani			'実績値単位
	
	If Cint(aparrRecordTbl(P_CON_KENSYUKIKAN_KBN, vIdx)) = 0 Then
	'在籍期間
		If Cint(aparrRecordTbl(P_CON_KENSYUZAISEKI_KBN, vIdx)) = 0 Then
		'月
			xJisekiTani = "ヶ月"
		Else
		'日
			xJisekiTani = "日"
		End If
	ElseIf Cint(aparrRecordTbl(P_CON_KENSYUKIKAN_KBN, vIdx)) = 0 Then
	'勤怠日数
		xJisekiTani = "日"
	Else
	'勤怠時間
		xJisekiTani = "時間"
	End If


%>
<tr>
	<td class="cell_field cell_center" nowrap>
		<%'研修完了%>
		<%If CInt(aparrRecordTbl(P_CON_KENSYUEND_FLG, vIdx)) <> 9 Then%>
			<input type="checkbox" id="blnKensyuEndFlg_<% = vIdx %>" value="1" class="blnDeleteFlg" 
			 <% = cfCompareToChecked(CInt(aparrRecordTbl(P_CON_KENSYUEND_FLG, vIdx)), "1") %> />
		<%Else%>
			<input type="hidden" id="blnKensyuEndFlg_<% = vIdx %>" value="9" />
		<%End If%>
	</td>
	<td class="cell_field cell_right" nowrap>
		<%'従業員コード%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_SYAIN_CD, vIdx)) %>
		<input type="hidden" id="lngJugyoinCD_<% = vIdx %>" value="<% =aparrRecordTbl(P_CON_SYAIN_CD, vIdx) %>"/>
	</td>
	<td class="cell_field cell_left" nowrap>
		<%'氏名%>
		<span  class="forLinkText" onclick="asOutputPDF_ToTBR02('<% =aparrRecordTbl(P_CON_SYAIN_CD, vIdx) %>')">
			<% = cfHtmlEncode(aparrRecordTbl(P_CON_SYAIN_NAME, vIdx)) %></span>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'従区%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_SYAIN_KBN, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'入社日%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_NYUSYA_DATE, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'研修完了日設定%>
		<%If CInt(aparrRecordTbl(P_CON_KENSYUKIKAN_KBN, vIdx)) = 0 Or CInt(aparrRecordTbl(P_CON_KENSYUKIKAN_KBN, vIdx)) = 1 Then%>
			<% = cfHtmlEncode(aparrRecordTbl(P_CON_SELECT_KENSYUEND_DATE, vIdx)) %>
			<input type="hidden" id="strKensyuEndSetting_<% = vIdx %>" value="<% =aparrRecordTbl(P_CON_SELECT_KENSYUEND_DATE, vIdx) %>"/>
		<%ElseIf  CInt(aparrRecordTbl(P_CON_KENSYUKIKAN_KBN, vIdx)) = 2 And aparrRecordTbl(P_CON_SELECT_KENSYUEND_DATE, vIdx) <> "" Then%>
			<Select id="strKensyuEndSetting_<% = vIdx %>">
				<option <% =  cfCompareToSelected(aparrRecordTbl(P_CON_ZENKAISYUKIN_DATE, vIdx), aparrRecordTbl(P_CON_SELECT_KENSYUEND_DATE, vIdx)) %>>
				        <% = cfHtmlEncode(aparrRecordTbl(P_CON_ZENKAISYUKIN_DATE, vIdx)) %></option>
				<option <% =  cfCompareToSelected(aparrRecordTbl(P_CON_KENSYUEND_DATE, vIdx), aparrRecordTbl(P_CON_SELECT_KENSYUEND_DATE, vIdx)) %>>
				        <% = cfHtmlEncode(aparrRecordTbl(P_CON_KENSYUEND_DATE, vIdx)) %></option>
			</Select>
		<%Else%>
			<input type="hidden" id="strKensyuEndSetting_<% = vIdx %>" value="<% =aparrRecordTbl(P_CON_SELECT_KENSYUEND_DATE, vIdx) %>"/>
		<%End If%>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'研修期間設定%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_KENSYUKIKAN, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'研修完了日%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_KENSYUEND_DATE, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'実績値%>
		<%If aparrRecordTbl(P_CON_KENSYUEND_JISEKI, vIdx) <> 0 Then%>
			<%= cfHtmlEncode(aparrRecordTbl(P_CON_KENSYUEND_JISEKI, vIdx)) + xJisekiTani%>
		<%Else%>
			　
		<%End If%>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'前回出勤日%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_ZENKAISYUKIN_DATE, vIdx)) %>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'実績値%>
		<%If aparrRecordTbl(P_CON_ZENKAISYUKIN_JISEKI, vIdx) <> 0 Then%>
			<%= cfHtmlEncode(aparrRecordTbl(P_CON_ZENKAISYUKIN_JISEKI, vIdx)) + xJisekiTani%>
		<%Else%>
			　‐　
		<%End If%>
	</td>
	<td class="cell_field cell_right" nowrap>
		<%'出力時点実績値%>
		<%= cfHtmlEncode(aparrRecordTbl(P_CON_SYUTURYOKU_JISEKI, vIdx)) + xJisekiTani%>
	</td>
	<td class="cell_field cell_center" nowrap>
		<%'勤怠ｴﾗｰ%>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_KINTAI_ERROR, vIdx)) %>
	</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
