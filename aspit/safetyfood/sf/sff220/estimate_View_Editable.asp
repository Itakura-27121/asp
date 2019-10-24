<!-- estimate_View_Editable.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : estimate_View_Editable.asp
'*  機能概要    : 見積入力：編集可のHTML出力asp
'*  備考        : 
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************

Sub asCreateEstimate_Editable_Header()
'************************************************************************
'*  関数名      : Sub asCreateEstimate_Header
'*  機能概要    : 見積入力メイン部（編集可）のヘッダHTML出力
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xTeishutsuYear
Dim xTeishutsuMonth
Dim xTeishutsuDay
Dim xKijyunYear
Dim xKijyunMonth
Dim xKijyunDay
%>
<table id="tblEstimate_Caption" width="400" align="center" style="margin-top:1px;border">
<colgroup>
	<col width="15%">
	<col width="35%">
	<col width="15%">
	<col width="35%">
</colgroup>
<tbody>
	<tr>
		<td class="cell_header"></td>
		<td class="cell_left">･･･見積書出力項目 </td>
		<td class="cell_header cell_header3"></td>
		<td class="cell_left">･･･社内管理項目<% = cfIIf(apblnDebugMode, "<span style='color:white;font-size:xx-small'>(d)</span>", "") %> </td>
	</tr>
</tbody>
</table>
<div id="divEstimate_Header" class="LargeSegmentBlock FullWidth">
	<div class="LargeSegmentTitleHeader">
		<%'ヘッダ + 表示切替ボタン%>
		<table width="100%">
		<tbody>
		<tr>
			<td class="cell_left">見積ヘッダー情報</td>
			<td class="cell_right">
				<img src="<% = P_CON_IMG_LARGE_TOGGLE_CLOSE %>" name="imgToggle_H" class="img_button" alt="見積ヘッダー情報の表示切替" />
			</td>
		</tr>
		</tbody>
		</table>
	</div>
	<%'++++++++++ 表示切替領域 ++++++++++%>
	<div id="idLargeSegmentToggleBlock_H">
		<table style="margin-top: 5px" width="100%">
		<tbody>
		<tr>
			<td class="cell_right" style="vertical-align:bottom;">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" name="imgClear_H" class="img_button" alt="見積ヘッダー情報をクリア">
			</td>
		</tr>
		<tr>
			<td>
				<table class="tbl_radius tbl_shadow tbl_border" width="100%">
				<colgroup>
					<col width="17%">
					<col width="30%">
					<col width="17%">
					<col width="36%">
				</colgroup>
				<tbody>
				<tr>
					<td class="cell_header" nowrap>見積書番号</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write cfIIf(apHeaderDataListTbl(0, 0) = P_CON_NEW, "新規", apHeaderDataListTbl(0, 0)) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>会計単位</td>
					<td class="cell_field" colspan="3">
						<select id="selKaikeiTani" name="selKaikeiTani" onchange="asjOnChangeKaikeiTani()">
							<%	Call csMakeTblList(apKaikeiTaniListTbl, apKaikeiTaniListCnt, 0, 1, apHeaderDataListTbl(1, 0)) %>
						</select>
						<span id="idKaikeiTani"></span>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積先</td>
					<td class="cell_field" colspan="3">
						<label for="rdoMitsumoriSaki_1">
							<input type="radio" name="rdoMitsumoriSaki" id="rdoMitsumoriSaki_1" value="1"
							 <% = cfCompareToChecked(CInt(apHeaderDataListTbl(2, 0)), 1) %> />得意先
						</label>
						<label for="rdoMitsumoriSaki_2">
							<input type="radio" name="rdoMitsumoriSaki" id="rdoMitsumoriSaki_2" value="2"
							 <% = cfCompareToChecked(CInt(apHeaderDataListTbl(2, 0)), 2) %> />量販店
						</label>
						<input type="hidden" id="hidMitsumoriSaki" value="<% = apHeaderDataListTbl(2, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_header_Tokuisaki TokuisakiSearchAreaOpener<% = cfIIf(apHeaderDataListTbl(2, 0) = "1", "", " nodisp") %>">
						得意先
						<img src="<% = G_CON_IMG_ICON_SEARCH_GLASS %>" class="img_button MultipleSelectSearchButton" alt="検索">
						<input type="hidden" class="ValueFieldId" value="txtMitsumoriSakiCd" />
						<input type="hidden" class="NameFieldId" value="idMitsumoriSakiName" />
						<input type="hidden" class="ValidFieldId" value="hidMitsumoriSakiValid" />
					</td>
					<td class="cell_header cell_header_Ryohanten RyohantenSecondSearchAreaOpener<% = cfIIf(apHeaderDataListTbl(2, 0) = "2", "", " nodisp") %>">
						量販店
						<img src="<% = G_CON_IMG_ICON_SEARCH_GLASS %>" class="img_button MultipleSelectSearchButton" alt="検索">
						<input type="hidden" class="ValueFieldId" value="txtMitsumoriSakiCd" />
						<input type="hidden" class="NameFieldId" value="idMitsumoriSakiName" />
						<input type="hidden" class="ValidFieldId" value="hidMitsumoriSakiValid" />
					</td>
					<td class="cell_field" colspan="3">
						<input type="text" name="txtMitsumoriSakiCd" id="txtMitsumoriSakiCd" class="txtNum8" maxLength="8"
						 value="<% = apHeaderDataListTbl(3, 0) %>"
						 onfocus="apSavedMitsumoriSakiCd = this.value;"
						 onblur="asjLoadMitsumoriSakiName(this.value);" onkeypress="if (cfIsKeyPressEnter(event)) {asjLoadMitsumoriSakiName(this.value);}" />
						<span id="idMitsumoriSakiName"><% = apHeaderDataListTbl(24, 0) %></span>
						<input type="hidden" id="hidMitsumoriSakiValid" value="<% = apHeaderDataListTbl(22, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>
						<span id="idHeaderMitsumoriSakiDispName"><% = cfIIf(CInt(apHeaderDataListTbl(2, 0)) = 1, "得意先表示名", "量販店表示名") %></span>
					</td>
					<td class="cell_field" colspan="3">
						<input type="text" name="txtMitsumoriSakiDispName" id="txtMitsumoriSakiDispName" style="width: 360px" maxLength="50"
						 value="<% = apHeaderDataListTbl(4, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header TantoSelectAreaOpener">
						<span id="idHeaderMitsumoriSakiTanto"><% = cfIIf(CInt(apHeaderDataListTbl(2, 0)) = 1, "得意先担当者", "量販店担当者") %></span>
						<img src="<% = G_CON_IMG_ICON_SEARCH_GLASS %>" name="imgPopupTanto" class="img_button MultipleSelectSearchButton" alt="検索">
					</td>
					<td class="cell_field" colspan="3">
						<input type="text" name="txtTanto" id="txtTanto" style="width: 360px" maxLength="50" value="<% = apHeaderDataListTbl(5, 0) %>" />
						<div id="idLoadTantoInfo" class="nodisp"></div>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>提出日</td>
					<td class="cell_field clearfix">
						<span style="float: left">
							<%
							xTeishutsuYear	 = Left(cfNullToDefault(apHeaderDataListTbl(6, 0), apstrSysDate), 4)
							xTeishutsuMonth	 = Mid(cfNullToDefault(apHeaderDataListTbl(6, 0), apstrSysDate), 6, 2)
							xTeishutsuDay	 = Right(cfNullToDefault(apHeaderDataListTbl(6, 0), apstrSysDate), 2)
							%>
							<input type="text" id="txtTeishutsuYear" name="txtTeishutsuYear" class="txtNum4" maxlength="4" value="<% = xTeishutsuYear %>"
							 onchange="cfSetWeekdayName_ById('txtTeishutsuYear','selTeishutsuMonth','selTeishutsuDay','idTeishutsuYoubi');" />年
							<select id="selTeishutsuMonth" name="selTeishutsuMonth" onchange="cfSetWeekdayName_ById('txtTeishutsuYear','selTeishutsuMonth','selTeishutsuDay','idTeishutsuYoubi');">
								<% Call csMakeNumberList(1, 12, 2, xTeishutsuMonth, NULL) %>
							</select>
							月
							<select id="selTeishutsuDay" name="selTeishutsuDay" onchange="cfSetWeekdayName_ById('txtTeishutsuYear','selTeishutsuMonth','selTeishutsuDay','idTeishutsuYoubi');">
								<% Call csMakeNumberList(1, 31, 2, xTeishutsuDay, NULL) %>
							</select>
							日
							<font id="idTeishutsuYoubi"></font>&nbsp;
						</span>
						<img id="idCalenderTeishutsu" src="<% = G_CON_IMG_CALENDER %>" class="img_button imgCalender2" alt="カレンダーを表示します"
						 onclick="asjSetCalender('Teishutsu','提出日(発行日)')" />
					</td>
					<td class="cell_header cell_header3" nowrap>単価基準日</td>
					<td class="cell_field clearfix">
						<span style="float: left">
							<%
							xKijyunYear	 = Left(cfNullToDefault(apHeaderDataListTbl(7, 0), apstrSysDate), 4)
							xKijyunMonth	 = Mid(cfNullToDefault(apHeaderDataListTbl(7, 0), apstrSysDate), 6, 2)
							xKijyunDay	 = Right(cfNullToDefault(apHeaderDataListTbl(7, 0), apstrSysDate), 2)
							%>
							<input type="text" id="txtKijyunYear" name="txtKijyunYear" class="txtNum4" maxlength="4" value="<% = xKijyunYear %>"
							  onchange="cfSetWeekdayName_ById('txtKijyunYear','selKijyunMonth','selKijyunDay','idKijyunYoubi');" />年
							<select id="selKijyunMonth" name="selKijyunMonth" onchange="cfSetWeekdayName_ById('txtKijyunYear','selKijyunMonth','selKijyunDay','idKijyunYoubi');">
								<% Call csMakeNumberList(1, 12, 2, xKijyunMonth, NULL) %>
							</select>
							月
							<select id="selKijyunDay" name="selKijyunDay" onchange="cfSetWeekdayName_ById('txtKijyunYear','selKijyunMonth','selKijyunDay','idKijyunYoubi');">
								<% Call csMakeNumberList(1, 31, 2, xKijyunDay, NULL) %>
							</select>
							日
							<font id="idKijyunYoubi"></font>&nbsp;
						</span>
						<img id="idCalenderKijyun" src="<% = G_CON_IMG_CALENDER %>" class="img_button imgCalender2" alt="カレンダーを表示します"
						 onclick="asjSetCalender('Kijyun','単価基準日')" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積有効期限</td>
					<td class="cell_field" colspan="3">
						<input type="text" name="txtMitsumoriKigen" id="txtMitsumoriKigen" style="width: 700px" maxLength="100" value="<% = apHeaderDataListTbl(8, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>納品場所</td>
					<td class="cell_field" colspan="3">
						<input type="text" name="txtNouhinBasho" id="txtNouhinBasho" style="width: 700px" maxLength="100" value="<% = apHeaderDataListTbl(9, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>支払条件</td>
					<td class="cell_field" colspan="3">
						<input type="text" name="txtShiharaiJyoken" id="txtShiharaiJyoken" style="width: 700px" maxLength="100" value="<% = apHeaderDataListTbl(10, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積者会社名/部署名</td>
					<td class="cell_field" colspan="3">
						<%'見積者住所2→見積者会社名/部署名%>
						<input type="text" name="txtJyusho2" id="txtJyusho2" style="width: 700px" maxLength="100" value="<% = apHeaderDataListTbl(12, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積者名</td>
					<td class="cell_field" colspan="3">
						<input type="text" name="txtMitsumorishaName" id="txtMitsumorishaName" style="width: 700px" maxLength="100" value="<% = apHeaderDataListTbl(13, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積者住所</td>
					<td class="cell_field" colspan="3">
						<%'見積者住所1→見積者住所%>
						<input type="text" name="txtJyusho1" id="txtJyusho1" style="width: 700px" maxLength="100" value="<% = apHeaderDataListTbl(11, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積者TEL</td>
					<td class="cell_field">
						<input type="text" name="txtMitsumorishaTel" id="txtMitsumorishaTel" class="txtTel" style="width: 120px" maxLength="15" value="<% = apHeaderDataListTbl(14, 0) %>" />
					</td>
					<td class="cell_header" nowrap>見積者FAX</td>
					<td class="cell_field">
						<input type="text" name="txtMitsumorishaFax" id="txtMitsumorishaFax" class="txtTel" style="width: 120px" maxLength="15" value="<% = apHeaderDataListTbl(15, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積者ﾒｰﾙｱﾄﾞﾚｽ</td>
					<td class="cell_field" colspan="3">
						<input type="text" name="txtMitsumorishaMail" id="txtMitsumorishaMail" class="txtTel" style="width: 700px" maxLength="100" value="<% = apHeaderDataListTbl(16, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>摘要</td>
					<td class="cell_field" colspan="3">
						<textarea name="txtTekiyo" id="txtTekiyo" style="width: 725px" rows="4"><% = apHeaderDataListTbl(17, 0) %></textarea> 
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_header3" nowrap>キーワード</td>
					<td class="cell_field" colspan="3">
						<input type="text" name="txtKeyWord" id="txtKeyWord" style="width: 700px" maxLength="100" value="<% = apHeaderDataListTbl(18, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_header3" nowrap>発行区分</td>
					<td class="cell_field" colspan="3">
						<label for="chkHakkoKubun">
							<input type="checkbox" name="chkHakkoKubun" id="chkHakkoKubun" value="1"<% = cfCompareToChecked(apHeaderDataListTbl(19, 0), 1) %> />発行済み
						</label>
						　　※見積書発行時に自動で設定されます。
					</td>
				</tr>
				</tbody>
				</table>
				<input type="hidden" id="hidHenshuFlg" value="<% = apHeaderDataListTbl(20, 0) %>" />
				<input type="hidden" id="hidEstimateUserId" value="<% = apHeaderDataListTbl(21, 0) %>" />
			</td>
		</tr>
		</tbody>
		</table>
	</div>
	<%'++++++++++ 表示切替領域 ココマデ ++++++++++%>
</div>
<%'パラメータ%>
<input type="hidden" id="hidSessionId"    value="<% = apstrSessionId %>" />
<input type="hidden" id="hidCreateDate"   value="<% = apstrCreateDate %>" />
<input type="hidden" id="hidShiiresakiCd" value="<% = apstrShiiresakiCd %>" />
<input type="hidden" id="hidEstimateNo"   value="<% = apstrEstimateNo %>" />
<input type="hidden" id="hidIsNew"        value="<% = apblnIsNew %>" />
<input type="hidden" id="hidIsEditable"   value="<% = apblnIsEditable %>" />
<input type="hidden" id="estimate_Default_Ajax_Result" value="true" />
<input type="hidden" id="estimate_Default_Ajax_Message" value="<% = apstrMessage %>" />
<input type="hidden" id="estimate_Default_Ajax_ExistLimitedPutput" value="<% = apblnExistLimitedPutput %>" />
<div id="divMeisai">
	<%	Call asCreateEstimate_Editable_MeisaiList() %>
</div>
<%
End Sub

Sub asCreateEstimate_Editable_MeisaiList()
'************************************************************************
'*	関数名			: Sub asCreateEstimate_Editable_MeisaiList
'*	機能概要		: 見積入力メイン部（編集可）の明細リストHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xMeisaiIdx
Dim xMeisaiKey
Dim xMeisaiBlockClass
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnAddMeisai'明細行追加ボタン表示スタイル
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xVisibleSelPage		'ページセレクト表示スタイル
Dim xIdx
	' 現在ページ
	xPage = apMeisaiListRcdNumber/CInt(P_CON_PAGE_MAX)+1
	' 総ページ数
	xPageMax = (apMeisaiListRcdCount + CInt(P_CON_PAGE_MAX) - 1) \ CInt(P_CON_PAGE_MAX)
	If apMeisaiListRcdCount < P_CON_PAGE_MAX Then
		xVisibleBtnAddMeisai = "visible"
	Else
		xVisibleBtnAddMeisai = "hidden"
	End If
	If apMeisaiListSearchResult = BUTTON_BACK Or apMeisaiListSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apMeisaiListSearchResult = BUTTON_NEXT Or apMeisaiListSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
	If apMeisaiListSearchResult = BUTTON_BACK Or apMeisaiListSearchResult = BUTTON_NEXT Or apMeisaiListSearchResult = BUTTON_BOTH Then
		xVisibleSelPage = "visible"
	Else
		xVisibleSelPage = "hidden"
	End If
%>
<div id="divEstimate_Meisai" class="LargeSegmentBlock FullWidth">
	<div class="LargeSegmentTitleHeader">
		<%'ヘッダ + 表示切替ボタン%>
		<table width="100%">
		<tbody>
		<tr>
			<td class="cell_left">見積明細情報</td>
			<td class="cell_right">
				<img src="<% = P_CON_IMG_LARGE_TOGGLE_CLOSE %>" name="imgToggle_M" class="img_button" alt="見積明細情報の表示切替" />
			</td>
		</tr>
		</tbody>
		</table>
	</div>
	<%'++++++++++ 表示切替領域 ++++++++++%>
	<div id="idLargeSegmentToggleBlock_M">
		<table width="100%">
		<tbody>
		<tr>
			<td class="cell_left">
				<table width="100%">
				<colgroup>
					<col width="120px">
					<col width="160px">
					<col width="55px">
					<col width="55px">
					<col width="55px">
					<col width="55px">
					<col width="55px">
					<col width="*">
				</colgroup>
				<tbody>
				<tr>
					<td class="cell_left"></td>
					<td></td>
					<td class="cell_center">
						<img src="<% = P_CON_IMG_BUTTON_PAGE_FIRST %>" id="imgPageFirst" class="img_button"
						 alt="最初のページ" onclick="asjMovePageMeisai(1, -1 * <% = P_CON_PAGE_MAX %>)" style="visibility:<% = xVisibleBtnPrev %>;" />
					</td>
					<td class="cell_center">
						<img src="<% = P_CON_IMG_BUTTON_PAGE_PREV %>" id="imgPagePrev" class="img_button"
						 alt="前のページ" onclick="asjMovePageMeisai(2, <% = apMeisaiListRcdNumber %>)" style="visibility:<% = xVisibleBtnPrev %>;" />
					</td>
					<td class="cell_center">
						<select id="selPage" name="selPage" onchange="asjMovePageMeisai(1, (<% = P_CON_PAGE_MAX %> * (this.value - 2)))" class="selNum2" style="visibility:<% = xVisibleSelPage %>;">
							<%	For xIdx = 1 To xPageMax %>
							<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
							<%	Next %>
						</select>
					</td>
					<td class="cell_center">
						<img src="<% = P_CON_IMG_BUTTON_PAGE_NEXT %>" id="imgPageNext" class="img_button"
						 alt="次のページ" onclick="asjMovePageMeisai(1, <% = apMeisaiListRcdNumber %>)" style="visibility:<% = xVisibleBtnNext %>;" />
					</td>
					<td class="cell_center">
						<img src="<% = P_CON_IMG_BUTTON_PAGE_LAST %>" id="imgPageLast" class="img_button"
						 alt="最後のページ" onclick="asjMovePageMeisai(1, <% = (P_CON_PAGE_MAX * (xPageMax - 2)) %>)" style="visibility:<% = xVisibleBtnNext %>;" />
					</td>
					<td class="cell_right">
						明細件数：<% = apMeisaiListRcdCount %>件
					</td>
				</tr>
				</tbody>
				</table>
			</td>
		</tr>
		<%	If apMeisaiListRcdCount > 0 Then %>
		<tr>
			<td>
				<%	For xMeisaiIdx = 0 To UBound(apMeisaiListDataTbl, 2) %>
				<%		xMeisaiKey = apMeisaiListDataTbl(0, xMeisaiIdx) %>
				<%		xMeisaiBlockClass = cfIIf(xMeisaiIdx Mod 2 = 0, "ShohinMeisaiBlock_Odd", "ShohinMeisaiBlock_Even") %>
				<div class="<% = xMeisaiBlockClass %>" width="100%">
					<table width="100%">
					<colgroup>
						<col width="60px">
						<col width="20px">
						<col width="30px">
						<col width="*">
						<col width="25px">
						<col width="25px">
						<col width="40px">
					</colgroup>
					<tbody>
					<tr>
						<td class="cell_left">
							<img src="<% = G_CON_IMG_BTN_SUB_EDIT %>" id="imgMeisaiEdit_<% = xMeisaiKey %>" class="img_button"
							 alt="編集" onclick="apTmpTop = $(this).position().top;asjOpenPopupInputMeisaiLayer(<% = xMeisaiKey %>)">
						</td>
						<td class="cell_center">
							<%	Select Case cfTryCInt(apMeisaiListDataTbl(7, xMeisaiIdx), 0) %>
							<%	Case 1 %>
							<img src="<% = P_CON_IMG_ICON_SAIYOU %>" id="imgIconSaiyou" class="img_button" alt="採用" />
							<%	Case 2 %>
							<img src="<% = P_CON_IMG_ICON_FUSAIYOU %>" id="imgIconFusaiyou" class="img_button" alt="不採用" />
							<%	End Select %>
						</td>
						<td class="cell_right">
							<% = apMeisaiListDataTbl(1, xMeisaiIdx) %>. 
						</td>
						<td style="padding-left: 5px;">
							<table id="tblMeisaiH_<% = xMeisaiKey %>" width="100%">
							<tbody>
							<tr>
								<td width="55px"><% = apMeisaiListDataTbl(6, xMeisaiIdx) %></td>
								<td width="*"><% = apMeisaiListDataTbl(2, xMeisaiIdx) %></td>
								<td width="180px">規格：<% = apMeisaiListDataTbl(3, xMeisaiIdx) %></td>
								<td width="80px">入数：<%
								If cfNullToDefault(apMeisaiListDataTbl(4, xMeisaiIdx), "") <> "" Then
									Response.Write FormatNumber(apMeisaiListDataTbl(4, xMeisaiIdx), 0, -1, 0 ,-1)
								End If
								%></td>
								<td width="120px">納価：<%
								If cfNullToDefault(apMeisaiListDataTbl(5, xMeisaiIdx), "") <> "" Then
									Response.Write afFormatKingaku(apMeisaiListDataTbl(5, xMeisaiIdx), 2)
								End If
								%></td>
							</tr>
							</tbody>
							</table>
						</td>
						<td>
							<%	If CInt(apMeisaiListDataTbl(1, xMeisaiIdx)) = 1 Then %>
							<img src="<% = P_CON_IMG_BUTTON_UP_DISABLE %>" id="imgMeisaiUp_<% = xMeisaiKey %>" style="border: 0" alt="" />
							<%	Else %>
							<img src="<% = P_CON_IMG_BUTTON_UP_ENABLE %>" id="imgMeisaiUp_<% = xMeisaiKey %>" class="img_button" alt="上に移動" onclick="asjUpMeisaiRow(<% = xMeisaiKey %>)" />
							<%	End If %>
						</td>
						<td>
							<%	If CInt(apMeisaiListDataTbl(1, xMeisaiIdx)) = apMeisaiListRcdCount Then %>
							<img src="<% = P_CON_IMG_BUTTON_DOWN_DISABLE %>" id="imgMeisaiDown_<% = xMeisaiKey %>" style="border: 0" alt="" />
							<%	Else %>
							<img src="<% = P_CON_IMG_BUTTON_DOWN_ENABLE %>" id="imgMeisaiDown_<% = xMeisaiKey %>" class="img_button" alt="下に移動" onclick="asjDownMeisaiRow(<% = xMeisaiKey %>)" />
							<%	End If %>
						</td>
						<td>
							<img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" id="imgMeisaiDel_<% = xMeisaiKey %>" class="img_button" alt="削除" onclick="asjDeleteMeisaiRow(<% = xMeisaiKey %>)" />
						</td>
					</tr>
					</tbody>
					</table>
				</div>
				<%	Next %>
			</td>
		</tr>
		<%	End If %>
		<tr>
			<td class="cell_left">
				<table width="100%">
				<colgroup>
					<col width="120px">
					<col width="160px">
					<col width="55px">
					<col width="55px">
					<col width="55px">
					<col width="55px">
					<col width="55px">
					<col width="*">
				</colgroup>
				<tbody>
				<tr>
					<td class="cell_left">
						<img src="<% = G_CON_IMG_BTN_SUB_ADD_MEISAI %>" id="imgAddMeisai" class="img_button"
						 alt="明細追加" onclick="apTmpTop = $(this).position().top;asjOpenPopupInputMeisaiLayer(0)" style="visibility:<% = xVisibleBtnAddMeisai %>;" />
					</td>
					<td></td>
					<td class="cell_center">
						<img src="<% = P_CON_IMG_BUTTON_PAGE_FIRST %>" id="imgPageFirst" class="img_button"
						 alt="最初のページ" onclick="asjMovePageMeisai(1, -1 * <% = P_CON_PAGE_MAX %>)" style="visibility:<% = xVisibleBtnPrev %>;" />
					</td>
					<td class="cell_center">
						<img src="<% = P_CON_IMG_BUTTON_PAGE_PREV %>" id="imgPagePrev" class="img_button"
						 alt="前のページ" onclick="asjMovePageMeisai(2, <% = apMeisaiListRcdNumber %>)" style="visibility:<% = xVisibleBtnPrev %>;" />
					</td>
					<td class="cell_center">
						<select id="selPage" name="selPage" onchange="asjMovePageMeisai(1, (<% = P_CON_PAGE_MAX %> * (this.value - 2)))" class="selNum2" style="visibility:<% = xVisibleSelPage %>;">
							<%	For xIdx = 1 To xPageMax %>
							<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
							<%	Next %>
						</select>
					</td>
					<td class="cell_center">
						<img src="<% = P_CON_IMG_BUTTON_PAGE_NEXT %>" id="imgPageNext" class="img_button"
						 alt="次のページ" onclick="asjMovePageMeisai(1, <% = apMeisaiListRcdNumber %>)" style="visibility:<% = xVisibleBtnNext %>;" />
					</td>
					<td class="cell_center">
						<img src="<% = P_CON_IMG_BUTTON_PAGE_LAST %>" id="imgPageLast" class="img_button"
						 alt="最後のページ" onclick="asjMovePageMeisai(1, <% = (P_CON_PAGE_MAX * (xPageMax - 2)) %>)" style="visibility:<% = xVisibleBtnNext %>;" />
					</td>
					<td class="cell_right"></td>
				</tr>
				</tbody>
				</table>
			</td>
		</tr>
		</tbody>
		</table>
	</div>
	<%'++++++++++ 表示切替領域 ココマデ ++++++++++%>
</div>
<%'パラメータ%>
<input type="hidden" id="hidMeisaiListRcdNumber" value="<% = apMeisaiListRcdNumber %>" />
<input type="hidden" id="hidMeisaiListRcdCount" value="<% = apMeisaiListRcdCount %>" />
<input type="hidden" id="estimate_Meisai_Ajax_Result" value="true" />
<%
End Sub

Sub asCreateEstimate_Editable_InputMeisai()
'************************************************************************
'*	関数名			: Sub asCreateEstimate_Editable_InputMeisai
'*	機能概要		: 見積入力の明細入力レイヤー（編集可）HTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xSaiyoDateYear
Dim xSaiyoDateMonth
Dim xSaiyoDateDay
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<div id="divEstimate_Meisai_Message" class="nodisp">
	<table width="90%" height="50px">
	<tr>
		<td width="90%" height="50px" align="center" valign="middle">
			<span id="idMessage_Meisai" class="forMessage"></span>
		</td>
	</tr>
	</table>
</div>
<table id="tblEstimate_Meisai_Caption" width="400" align="center" style="margin-top:3px">
<colgroup>
	<col width="15%">
	<col width="35%">
	<col width="15%">
	<col width="35%">
</colgroup>
<tbody>
	<tr>
		<td class="cell_header"></td>
		<td class="cell_left">･･･見積書出力項目 </td>
		<td class="cell_header cell_header3"></td>
		<td class="cell_left">･･･社内管理項目 </td>
	</tr>
</tbody>
</table>
<table width="100%" height="80px;">
<tr>
	<td>
		<img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" name="imgSaveMeisai" alt="保存" class="img_button img_right" />
		<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" name="imgClear_M" class="img_button img_right" style="margin: 40px 4px 0px 0px;" alt="見積明細情報をクリア" />
	</td>
</tr>
<tr>
	<td class="cell_left">
		<table width="100%">
		<colgroup>
			<col width="22%">
			<col width="30%">
			<col width="18%">
			<col width="30%">
		</colgroup>
		<tbody>
		<tr>
			<td class="cell_header cell_left">KK商品コード</td>
			<td class="cell_field cell_left clearfix">
				<span style="float: left">
					<input type="text" name="txtKKShohinCd" id="txtKKShohinCd" style="ime-mode: disabled; width: 100px" maxLength="7"
					 value="<% = apMeisaiDataTbl(0, 0) %>"
					 onfocus="$('#hidKKShohinValid').val('');"
					 onblur="asjLoadShohinInfo()" onkeypress="if (cfIsKeyPressEnter(event)) {asjLoadShohinInfo();}"
					 onchange="$('#hidInputMeisaiModify').val('true');" />
					<div id="idShohinInfo" class="nodisp"></div>
					<input type="hidden" id="hidKKShohinValid" value="<% = apMeisaiDataTbl(50, 0) %>" />
				</span>
				<img id="imgShohinInfo" src="<% = G_CON_IMG_BTN_CHECK %>" name="imgShohinInfo" class="img_button"
				 alt="確認" onclick="asjOpenPopupShohinInfoLayer();" />
			</td>
			<td class="cell_header cell_left">見積先商品コード</td>
			<td class="cell_field cell_left">
				<input type="text" name="txtEstimateShohinCd" id="txtEstimateShohinCd" style="width: 150px; ime-mode: disabled;" maxLength="20" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(1, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">JANコード</td>
			<td class="cell_field cell_left" colSpan="3">
				<input type="text" name="txtJANCd" id="txtJANCd" style="width: 150px; ime-mode: disabled;" maxLength="13" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(2, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">商品名称</td>
			<td class="cell_field cell_left" colSpan="3">
				<input type="text" name="txtShohinName" id="txtShohinName" style="width: 250px" maxLength="40" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(3, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">規格</td>
			<td class="cell_field cell_left" colSpan="3">
				<input type="text" name="txtKikaku" id="txtKikaku" style="width: 150px" maxLength="12" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(4, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">入数</td>
			<td class="cell_field cell_left">
				<input type="text" name="txtIrisu" id="txtIrisu" class="txtNum4" maxLength="4" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(5, 0) %>" />
			</td>
			<td class="cell_header cell_left">単位</td>
			<td class="cell_field cell_left">
				<select id="selTani" name="selTani" onchange="$('#hidInputMeisaiModify').val('true');">
					<option value="0" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(6, 0), 0), 0) %>></option>
					<option value="1" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(6, 0), 0), 1) %>>バラ</option>
					<option value="2" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(6, 0), 0), 2) %>>ＰＣ</option>
					<option value="3" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(6, 0), 0), 3) %>>ＣＳ</option>
					<option value="4" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(6, 0), 0), 4) %>>甲</option>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">温度帯</td>
			<td class="cell_field cell_left">
				<select id="selOndotai" name="selOndotai" onchange="$('#hidInputMeisaiModify').val('true');">
					<option value="0" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(7, 0), 0), 0) %>></option>
					<option value="1" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(7, 0), 0), 1) %>>常温</option>
					<option value="2" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(7, 0), 0), 2) %>>冷蔵</option>
					<option value="3" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(7, 0), 0), 3) %>>冷凍</option>
					<option value="4" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(7, 0), 0), 4) %>>冷チル</option>
					<option value="5" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(7, 0), 0), 5) %>>超冷凍</option>
					<option value="9" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(7, 0), 0), 9) %>>その他</option>
				</select>
			</td>
			<td class="cell_header cell_left">賞味期間</td>
			<td class="cell_field cell_left">
				<input type="text" name="txtShomiKigen" id="txtShomiKigen" class="txtNum4" maxLength="4" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(8, 0) %>" />
				<select id="selShomiKigenTani" name="selShomiKigenTani" onchange="$('#hidInputMeisaiModify').val('true');">
					<option value="0" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(9, 0), 0), 0) %>></option>
					<option value="1" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(9, 0), 0), 1) %>>年</option>
					<option value="2" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(9, 0), 0), 2) %>>ヶ月</option>
					<option value="3" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(9, 0), 0), 3) %>>日</option>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">配送ロット数</td>
			<td class="cell_field cell_left">
				<input type="text" name="txtLot" id="txtLot" style="width: 180px" maxLength="30" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(10, 0) %>" />
				<select id="selLotTani" name="selLotTani" onchange="$('#hidInputMeisaiModify').val('true');">
					<option value="0" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(11, 0), 0), 0) %>></option>
					<option value="1" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(11, 0), 0), 1) %>>バラ</option>
					<option value="2" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(11, 0), 0), 2) %>>ＰＣ</option>
					<option value="3" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(11, 0), 0), 3) %>>ＣＳ</option>
					<option value="4" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(11, 0), 0), 4) %>>甲</option>
				</select>
			</td>
			<td class="cell_header cell_header3 cell_left">ＰＢ／ＮＢサイン</td>
			<td class="cell_field cell_left">
				<select id="selPbNb" name="selPbNb" onchange="$('#hidInputMeisaiModify').val('true');">
					<option value="0" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(12, 0), 0), 0) %>></option>
					<option value="1" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(12, 0), 0), 1) %>>ＰＢ</option>
					<option value="2" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(12, 0), 0), 2) %>>ＮＢ</option>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">配送形態</td>
			<td class="cell_field cell_left" colSpan="3" onchange="$('#hidInputMeisaiModify').val('true');">
				<select id="selHaisouKeitai" name="selHaisouKeitai">
					<option value="0" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(13, 0), 0), 0) %>></option>
					<option value="1" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(13, 0), 0), 1) %>>直送のみ</option>
					<option value="2" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(13, 0), 0), 2) %>>倉出のみ</option>
					<option value="3" <% = cfCompareToSelected(cfTryCInt(apMeisaiDataTbl(13, 0), 0), 3) %>>直送＋倉出</option>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left MakerSecondSearchAreaOpener">
				メーカー
				<img src="<% = G_CON_IMG_ICON_SEARCH_GLASS %>" name="imgPopupMaker" class="img_button MultipleSelectSearchButton" alt="検索">
				<input type="hidden" class="ValueFieldId" value="txtMakerCd" />
				<input type="hidden" class="NameFieldId" value="txtMakerNm" />
				<input type="hidden" class="ValidFieldId" value="hidMakerValid" />
			</td>
			<td class="cell_field cell_left" colSpan="3">
				<input type="text" name="txtMakerCd" id="txtMakerCd" class="txtNum5" style="width: 100px" maxLength="5" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(14, 0) %>"
				 onfocus="apSavedMakerCd = this.value;"
				 onblur="if (apSavedMakerCd != this.value) {apSavedMakerCd = this.value; asjLoadMakerName();}"
				 onkeypress="if (cfIsKeyPressEnter(event)) {if (apSavedMakerCd != this.value) {apSavedMakerCd = this.value; asjLoadMakerName();}}" />
				<input type="text" name="txtMakerNm" id="txtMakerNm" style="width: 360px" maxLength="50" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(15, 0) %>" />
				<div id="idMakerName" class="nodisp"></div>
				<input type="hidden" id="hidMakerValid" value="<% = apMeisaiDataTbl(51, 0) %>" />
				（目安：全角12文字まで）
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left ShiiresakiSecondSearchAreaOpener">
				仕入先
				<img src="<% = G_CON_IMG_ICON_SEARCH_GLASS %>" name="imgPopupShiiresaki" class="img_button MultipleSelectSearchButton" alt="検索">
				<input type="hidden" class="ValueFieldId" value="txtShiiresakiCd" />
				<input type="hidden" class="NameFieldId" value="txtShiiresakiNm" />
				<input type="hidden" class="ValidFieldId" value="hidShiiresakiValid" />
			</td>
			<td class="cell_field cell_left" colSpan="3">
				<input type="text" name="txtShiiresakiCd" id="txtShiiresakiCd" class="txtNum6" style="width: 100px" maxLength="6" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(16, 0) %>"
				 onfocus="apSavedShiiresakiCd = this.value;"
				 onblur="if (apSavedShiiresakiCd != this.value) {apSavedShiiresakiCd = this.value;asjLoadShiiresakiName();}"
				 onkeypress="if (cfIsKeyPressEnter(event)) {if (apSavedShiiresakiCd != this.value) {apSavedShiiresakiCd = this.value;asjLoadShiiresakiName();}}" />
				<input type="text" name="txtShiiresakiNm" id="txtShiiresakiNm" style="width: 360px" maxLength="50" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(17, 0) %>" />
				<div id="idShiiresakiName" class="nodisp"></div>
				<input type="hidden" id="hidShiiresakiValid" value="<% = apMeisaiDataTbl(52, 0) %>" />
				（目安：全角12文字まで）
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">生販単価</td>
			<td class="cell_field cell_left">
				<input type="text" name="txtTanka" id="txtTanka" class="txtNum10" style="width: 100px" maxLength="10"
				 value="<% = apMeisaiDataTbl(18, 0) %>"
				 onchange="asjCalculate_Layer_InputMeisai(18);" />
			</td>
			<td class="cell_header cell_left">納価</td>
			<td class="cell_field cell_left">
				<table width="100%">
				<tr>
					<td width="110px">
						<input type="text" name="txtNouka" id="txtNouka" class="txtNum10" style="width: 100px" maxLength="10"
						 value="<% = apMeisaiDataTbl(19, 0) %>"
						 onchange="asjCalculate_Layer_InputMeisai(19);" />
					</td>
					<td>
						<span id="idSankouKakakuLink" class="forLinkText" onclick="asjOpenPopupSankouKakakuLayer()">参考価格表示</span>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">仕入割戻</td>
			<td class="cell_field cell_left">
				<table>
				<tbody>
				<tr>
					<td>
						<input type="text" name="txtShiireWarimodoshi" id="txtShiireWarimodoshi" class="txtNum10" style="width: 100px" maxLength="10"
						 value="<% = apMeisaiDataTbl(21, 0) %>"
						 onchange="asjCalculate_Layer_InputMeisai(21);" />
					</td>
					<td>
						<label for="rdoShiireWarimodoshiType_1">
							<input type="radio" name="rdoShiireWarimodoshiType" id="rdoShiireWarimodoshiType_1" value="1"
							 onclick="asjCalculate_Layer_InputMeisai(21);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(20, 0), 1), 1) %> />率(%)
						</label>
						<label for="rdoShiireWarimodoshiType_2">
							<input type="radio" name="rdoShiireWarimodoshiType" id="rdoShiireWarimodoshiType_2" value="2"
							 onclick="asjCalculate_Layer_InputMeisai(21);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(20, 0), 1), 2) %> />固定額
						</label>
					</td>
				</tr>
				<tr>
					<td class="cell_right"><span id="lblShiireWarimodoshiGaku"></span>　<input type="hidden" id="hidShiireWarimodoshiGaku" /></td>
					<td></td>
				</tr>
				</tbody>
				</table>
			</td>
			<td class="cell_header cell_header3 cell_left">売上割戻</td>
			<td class="cell_field cell_left">
				<table>
				<tbody>
				<tr>
					<td>
						<input type="text" name="txtUriageWarimodoshi" id="txtUriageWarimodoshi" class="txtNum10" style="width: 100px" maxLength="10"
						 value="<% = apMeisaiDataTbl(23, 0) %>"
						 onchange="asjCalculate_Layer_InputMeisai(23);" />
					</td>
					<td>
						<label for="rdoUriageWarimodoshiType_1">
							<input type="radio" name="rdoUriageWarimodoshiType" id="rdoUriageWarimodoshiType_1" value="1"
							 onclick="asjCalculate_Layer_InputMeisai(23);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(22, 0), 1), 1) %> />率(%)
						</label>
						<label for="rdoUriageWarimodoshiType_2">
							<input type="radio" name="rdoUriageWarimodoshiType" id="rdoUriageWarimodoshiType_2" value="2"
							 onclick="asjCalculate_Layer_InputMeisai(23);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(22, 0), 1), 2) %> />固定額
						</label>
					</td>
				</tr>
				<tr>
					<td class="cell_right"><span id="lblUriageWarimodoshiGaku"></span>　<input type="hidden" id="hidUriageWarimodoshiGaku" /></td>
					<td></td>
				</tr>
				</tbody>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">仕入条件①<br />（生販単価ベース）</td>
			<td class="cell_field cell_left">
				<table>
				<tbody>
				<tr>
					<td>
						<input type="text" name="txtShiireJyoken1" id="txtShiireJyoken1" class="txtNum10" style="width: 100px" maxLength="10"
						 value="<% = apMeisaiDataTbl(25, 0) %>"
						 onchange="asjCalculate_Layer_InputMeisai(25);" />
					</td>
					<td>
						<label for="rdoShiireJyoken1Type_1">
							<input type="radio" name="rdoShiireJyoken1Type" id="rdoShiireJyoken1Type_1" value="1"
							 onclick="asjCalculate_Layer_InputMeisai(25);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(24, 0), 1), 1) %> />率(%)
						</label>
						<label for="rdoShiireJyoken1Type_2">
							<input type="radio" name="rdoShiireJyoken1Type" id="rdoShiireJyoken1Type_2" value="2"
							 onclick="asjCalculate_Layer_InputMeisai(25);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(24, 0), 1), 2) %> />固定額
						</label>
					</td>
				</tr>
				<tr>
					<td class="cell_right"><span id="lblShiireJyoken1Gaku"></span>　<input type="hidden" id="hidShiireJyoken1Gaku" /></td>
					<td></td>
				</tr>
				</tbody>
				</table>
			</td>
			<td class="cell_header cell_header3 cell_left">約定条件①<br />（納価ベース）</td>
			<td class="cell_field cell_left">
				<table>
				<tbody>
				<tr>
					<td>
						<input type="text" name="txtYakuteiJyoken1" id="txtYakuteiJyoken1" class="txtNum10" style="width: 100px" maxLength="10"
						 value="<% = apMeisaiDataTbl(27, 0) %>"
						 onchange="asjCalculate_Layer_InputMeisai(27);" />
					</td>
					<td>
						<label for="rdoYakuteiJyoken1Type_1">
							<input type="radio" name="rdoYakuteiJyoken1Type" id="rdoYakuteiJyoken1Type_1" value="1"
							 onclick="asjCalculate_Layer_InputMeisai(27);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(26, 0), 1), 1) %> />率(%)
						</label>
						<label for="rdoYakuteiJyoken1Type_2">
							<input type="radio" name="rdoYakuteiJyoken1Type" id="rdoYakuteiJyoken1Type_2" value="2"
							 onclick="asjCalculate_Layer_InputMeisai(27);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(26, 0), 1), 2) %> />固定額
						</label>
					</td>
				</tr>
				<tr>
					<td class="cell_right"><span id="lblYakuteiJyoken1Gaku"></span>　<input type="hidden" id="hidYakuteiJyoken1Gaku" /></td>
					<td></td>
				</tr>
				</tbody>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">仕入条件②<br />（生販単価ベース）</td>
			<td class="cell_field cell_left">
				<table>
				<tbody>
				<tr>
					<td>
						<input type="text" name="txtShiireJyoken2" id="txtShiireJyoken2" class="txtNum10" style="width: 100px" maxLength="10"
						 value="<% = apMeisaiDataTbl(29, 0) %>"
						 onchange="asjCalculate_Layer_InputMeisai(29);" />
					</td>
					<td>
						<label for="rdoShiireJyoken2Type_1">
							<input type="radio" name="rdoShiireJyoken2Type" id="rdoShiireJyoken2Type_1" value="1"
							 onclick="asjCalculate_Layer_InputMeisai(29);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(28, 0), 1), 1) %> />率(%)
						</label>
						<label for="rdoShiireJyoken2Type_2">
							<input type="radio" name="rdoShiireJyoken2Type" id="rdoShiireJyoken2Type_2" value="2"
							 onclick="asjCalculate_Layer_InputMeisai(29);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(28, 0), 1), 2) %> />固定額
						</label>
					</td>
				</tr>
				<tr>
					<td class="cell_right"><span id="lblShiireJyoken2Gaku"></span>　<input type="hidden" id="hidShiireJyoken2Gaku" /></td>
					<td></td>
				</tr>
				</tbody>
				</table>
			</td>
			<td class="cell_header cell_header3 cell_left">約定条件②<br />（納価ベース）</td>
			<td class="cell_field cell_left">
				<table>
				<tbody>
				<tr>
					<td>
						<input type="text" name="txtYakuteiJyoken2" id="txtYakuteiJyoken2" class="txtNum10" style="width: 100px" maxLength="10"
						 value="<% = apMeisaiDataTbl(31, 0) %>"
						 onchange="asjCalculate_Layer_InputMeisai(31);" />
					</td>
					<td>
						<label for="rdoYakuteiJyoken2Type_1">
							<input type="radio" name="rdoYakuteiJyoken2Type" id="rdoYakuteiJyoken2Type_1" value="1"
							 onclick="asjCalculate_Layer_InputMeisai(31);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(30, 0), 1), 1) %> />率(%)
						</label>
						<label for="rdoYakuteiJyoken2Type_2">
							<input type="radio" name="rdoYakuteiJyoken2Type" id="rdoYakuteiJyoken2Type_2" value="2"
							 onclick="asjCalculate_Layer_InputMeisai(31);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(30, 0), 1), 2) %> />固定額
						</label>
					</td>
				</tr>
				<tr>
					<td class="cell_right"><span id="lblYakuteiJyoken2Gaku"></span>　<input type="hidden" id="hidYakuteiJyoken2Gaku" /></td>
					<td></td>
				</tr>
				</tbody>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">役務収益</td>
			<td class="cell_field cell_left">
				<table>
				<tbody>
				<tr>
					<td>
						<input type="text" name="txtEkimuShueki" id="txtEkimuShueki" class="txtNum10" style="width: 100px" maxLength="10"
						 value="<% = apMeisaiDataTbl(33, 0) %>"
						 onchange="asjCalculate_Layer_InputMeisai(33);" />
					</td>
					<td>
						<label for="rdoEkimuShuekiType_1">
							<input type="radio" name="rdoEkimuShuekiType" id="rdoEkimuShuekiType_1" value="1"
							 onclick="asjCalculate_Layer_InputMeisai(33);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(32, 0), 1), 1) %> />率(%)
						</label>
						<label for="rdoEkimuShuekiType_2">
							<input type="radio" name="rdoEkimuShuekiType" id="rdoEkimuShuekiType_2" value="2"
							 onclick="asjCalculate_Layer_InputMeisai(33);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(32, 0), 1), 2) %> />固定額
						</label>
					</td>
				</tr>
				<tr>
					<td class="cell_right"><span id="lblEkimuShuekiGaku"></span>　<input type="hidden" id="hidEkimuShuekiGaku" /></td>
					<td></td>
				</tr>
				</tbody>
				</table>
			</td>
			<td class="cell_header cell_header3 cell_left">物流費</td>
			<td class="cell_field cell_left">
				<table>
				<tbody>
				<tr>
					<td>
						<input type="text" name="txtButsuryuHi" id="txtButsuryuHi" class="txtNum10" style="width: 100px" maxLength="10"
						 value="<% = apMeisaiDataTbl(35, 0) %>"
						 onchange="asjCalculate_Layer_InputMeisai(35);" />
					</td>
					<td>
						<label for="rdoButsuryuHiType_1">
							<input type="radio" name="rdoButsuryuHiType" id="rdoButsuryuHiType_1" value="1"
							 onclick="asjCalculate_Layer_InputMeisai(35);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(34, 0), 1), 1) %> />率(%)
						</label>
						<label for="rdoButsuryuHiType_2">
							<input type="radio" name="rdoButsuryuHiType" id="rdoButsuryuHiType_2" value="2"
							 onclick="asjCalculate_Layer_InputMeisai(35);"
							 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(34, 0), 1), 2) %> />固定額
						</label>
					</td>
				</tr>
				<tr>
					<td class="cell_right"><span id="lblButsuryuHiGaku"></span>　<input type="hidden" id="hidButsuryuHiGaku" /></td>
					<td></td>
				</tr>
				</tbody>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">売上総利益</td>
			<td class="cell_field cell_left">
				<span id="lblUriageSouRieki"></span> <span id="lblUriageSouRiekiRate"></span>
				<input type="hidden" id="hidUriageSouRieki" /><input type="hidden" id="hidUriageSouRiekiRate" />
			</td>
			<td class="cell_header cell_header3 cell_left">限界利益</td>
			<td class="cell_field cell_left">
				<span id="lblGenkaiRieki"></span> <span id="lblGenkaiRiekiRate"></span>
				<input type="hidden" id="hidGenkaiRieki" /><input type="hidden" id="hidGenkaiRiekiRate" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">備考</td>
			<td class="cell_field cell_left" colSpan="3">
				<input type="text" name="txtBikou" id="txtBikou" style="width: 700px" maxLength="100" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(36, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">キーワード</td>
			<td class="cell_field cell_left" colSpan="3">
				<input type="text" name="txtKeyword" id="txtKeyword" style="width: 700px" maxLength="100" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(37, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">初回入庫日（開始日）</td>
			<td class="cell_field cell_left">
				<input type="text" name="txtFirstNyuukoBi" id="txtFirstNyuukoBi" style="width: 220px" maxLength="30" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(38, 0) %>" />
			</td>
			<td class="cell_header cell_header3 cell_left">在庫数</td>
			<td class="cell_field cell_left">
				<input type="text" name="txtZaikoSuu" id="txtZaikoSuu" style="width: 220px" maxLength="30" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(39, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">倉入：在庫先　直送：納品先</td>
			<td class="cell_field cell_left" colSpan="3">
				<input type="text" name="txtZaikoSaki" id="txtZaikoSaki" style="width: 360px" maxLength="50" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(40, 0) %>" />
				（目安：全角22文字まで）
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">出庫単位</td>
			<td class="cell_field cell_left" colSpan="3">
				<input type="text" name="txtShukkoTani" id="txtShukkoTani" style="width: 220px" maxLength="30" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(41, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">返品可否</td>
			<td class="cell_field cell_left" colSpan="3">
				<label for="rdoHenpinKahiType_1">
					<input type="radio" name="rdoHenpinKahiType" id="rdoHenpinKahiType_1" value="1" onclick="$('#hidInputMeisaiModify').val('true');"
					 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(42, 0), 0), 1) %> />可
				</label>
				<label for="rdoHenpinKahiType_2">
					<input type="radio" name="rdoHenpinKahiType" id="rdoHenpinKahiType_2" value="2" onclick="$('#hidInputMeisaiModify').val('true');"
					 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(42, 0), 0), 2) %> />否
				</label>
				<label for="rdoHenpinKahiType_0">
					<input type="radio" name="rdoHenpinKahiType" id="rdoHenpinKahiType_0" value="0" onclick="$('#hidInputMeisaiModify').val('true');"
					 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(42, 0), 0), 0) %> />未入力
				</label>
				<br />
				<input type="text" name="txtHenpinKahi" id="txtHenpinKahi" style="width: 360px" maxLength="50" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(43, 0) %>" />
				（目安：全角18文字まで）
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">規格書取得有無</td>
			<td class="cell_field cell_left" colSpan="3">
				<label for="rdoKikakushoShutokuUmuType_1">
					<input type="radio" name="rdoKikakushoShutokuUmuType" id="rdoKikakushoShutokuUmuType_1" value="1" onclick="$('#hidInputMeisaiModify').val('true');"
					 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(44, 0), 0), 1) %> />有
				</label>
				<label for="rdoKikakushoShutokuUmuType_2">
					<input type="radio" name="rdoKikakushoShutokuUmuType" id="rdoKikakushoShutokuUmuType_2" value="2" onclick="$('#hidInputMeisaiModify').val('true');"
					 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(44, 0), 0), 2) %> />無
				</label>
				<label for="rdoKikakushoShutokuUmuType_0">
					<input type="radio" name="rdoKikakushoShutokuUmuType" id="rdoKikakushoShutokuUmuType_0" value="0" onclick="$('#hidInputMeisaiModify').val('true');"
					 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(44, 0), 0), 0) %> />未入力
				</label>
				<br />
				<input type="text" name="txtKikakushoShutokuUmu" id="txtKikakushoShutokuUmu" style="width: 360px" maxLength="50" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(45, 0) %>" />
				（目安：全角18文字まで）
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">採用情報</td>
			<td class="cell_field cell_left" colSpan="3">
				<label for="rdoSaiyoInfoType_1">
					<input type="radio" name="rdoSaiyoInfoType" id="rdoSaiyoInfoType_1" value="1" onclick="$('#hidInputMeisaiModify').val('true');"
					 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(46, 0), 0), 1) %> />採用
				</label>
				<label for="rdoSaiyoInfoType_2">
					<input type="radio" name="rdoSaiyoInfoType" id="rdoSaiyoInfoType_2" value="2" onclick="$('#hidInputMeisaiModify').val('true');"
					 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(46, 0), 0), 2) %> />不採用
				</label>
				<label for="rdoSaiyoInfoType_0">
					<input type="radio" name="rdoSaiyoInfoType" id="rdoSaiyoInfoType_0" value="0" onclick="$('#hidInputMeisaiModify').val('true');"
					 <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(46, 0), 0), 0) %> />未入力
				</label>
				<br />
				<input type="text" name="txtSaiyoInfo" id="txtSaiyoInfo" style="width: 360px" maxLength="50" onchange="$('#hidInputMeisaiModify').val('true');"
				 value="<% = apMeisaiDataTbl(47, 0) %>" />
				<br />
				<span style="float: left">
					<%
					xSaiyoDateYear	 = Left(cfNullToDefault(apMeisaiDataTbl(48, 0), apstrSysDate), 4)
					xSaiyoDateMonth	 = Mid(cfNullToDefault(apMeisaiDataTbl(48, 0), apstrSysDate), 6, 2)
					xSaiyoDateDay	 = Right(cfNullToDefault(apMeisaiDataTbl(48, 0), apstrSysDate), 2)
					%>
					<input type="text" id="txtSaiyoDateYear" name="txtSaiyoDateYear" class="txtNum4" maxlength="4" value="<% = xSaiyoDateYear %>"
					 onchange="cfSetWeekdayName_ById('txtSaiyoDateYear','selSaiyoDateMonth','selSaiyoDateDay','idSaiyoDateYoubi');$('#hidInputMeisaiModify').val('true');" />年
					<select id="selSaiyoDateMonth" name="selSaiyoDateMonth"
					 onchange="cfSetWeekdayName_ById('txtSaiyoDateYear','selSaiyoDateMonth','selSaiyoDateDay','idSaiyoDateYoubi');$('#hidInputMeisaiModify').val('true');">
						<% Call csMakeNumberList(1, 12, 2, xSaiyoDateMonth, NULL) %>
					</select>
					月
					<select id="selSaiyoDateDay" name="selSaiyoDateDay"
					 onchange="cfSetWeekdayName_ById('txtSaiyoDateYear','selSaiyoDateMonth','selSaiyoDateDay','idSaiyoDateYoubi');$('#hidInputMeisaiModify').val('true');">
						<% Call csMakeNumberList(1, 31, 2, xSaiyoDateDay, NULL) %>
					</select>
					日
					<font id="idSaiyoDateYoubi"></font>&nbsp;
				</span>
				<img id="idCalenderSaiyoDate" src="<% = G_CON_IMG_CALENDER %>" class="img_button imgCalender2" alt="カレンダーを表示します" onclick="asjSetCalender('SaiyoDate','採用日付', true)" />
				<img id="idCalenderSaiyoDateDisabled" src="<% = G_CON_IMG_CALENDER_DIS %>" class="img_button imgCalender2 img_nodisp" alt="カレンダー使用不可" />
			</td>
		</tr>
		</tbody>
		</table>
	</td>
</tr>
<tr>
	<td>
		<img src="<% = G_CON_IMG_BTN_SUB_SAVE %>" name="imgSaveMeisai" alt="保存" class="img_button img_right" />
	</td>
</tr>
</table>
<div id="idInputMeisaiSave" class="nodisp"></div>
<%'パラメータ%>
<input type="hidden" id="hidMeisaiDispNo" value="<% = apMeisaiDataTbl(49, 0) %>" />
<input type="hidden" id="hidMeisaiKey" value="<% = apintMeisaiKey %>" />
<input type="hidden" id="hidInputMeisaiModify" value="false" />
<input type="hidden" id="estimate_InputMeisai_Ajax_Result" value="true" />
<%
End Sub
%>

