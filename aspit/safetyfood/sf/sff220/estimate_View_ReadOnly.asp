<!-- estimate_View_ReadOnly.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名	: estimate_View_ReadOnly.asp
'*	機能概要	: 見積入力：メイン部（閲覧モード）HTML出力asp
'*	備考		: 
'*  更新履歴	: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************

Sub asCreateEstimate_ReadOnly_Header()
'************************************************************************
'*	関数名		: Sub asCreateEstimate_ReadOnly_Header
'*	機能概要	: 見積入力メイン部（閲覧モード）のヘッダHTML出力
'*	引数		: なし
'*	備考		:
'*  更新履歴	: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xTeishutsuYear
Dim xTeishutsuMonth
Dim xTeishutsuDay
Dim xTeishutsuWeekdayName
Dim xKijyunYear
Dim xKijyunMonth
Dim xKijyunDay
Dim xKijyunWeekdayName
Dim xTmpCd
Dim xTmpNm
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
		<td class="cell_left">･･･社内管理項目 </td>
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
			<td>
				<table class="tbl_radius tbl_shadow tbl_border" width="100%">
				<colgroup>
					<col width="17%">
					<col width="22%">
					<col width="17%">
					<col width="44%">
				</colgroup>
				<tbody>
				<tr>
					<td class="cell_header" nowrap>見積書番号</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write apHeaderDataListTbl(0, 0) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>会計単位</td>
					<td class="cell_field" colspan="3">
						<%
							xTmpCd = cfNullToDefault(apHeaderDataListTbl(1, 0), "")
							xTmpNm = cfNullToDefault(apHeaderDataListTbl(23, 0), "")
							Response.Write xTmpCd & cfIIf(xTmpCd = "" And xTmpNm = "", "", "：") & xTmpNm
						%>
						<input type="hidden" id="selKaikeiTani" value="<% = apHeaderDataListTbl(1, 0) %>" />
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積先</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write cfIIf(CInt(apHeaderDataListTbl(2, 0)) = 1, "得意先", "量販店") %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>
						<%	Response.Write cfIIf(CInt(apHeaderDataListTbl(2, 0)) = 1, "得意先", "量販店") %>
					</td>
					<td class="cell_field" colspan="3">
						<%
							xTmpCd = cfNullToDefault(apHeaderDataListTbl(3, 0), "")
							xTmpNm = cfNullToDefault(apHeaderDataListTbl(24, 0), "")
							Response.Write xTmpCd & cfIIf(xTmpCd = "" And xTmpNm = "", "", "：") & xTmpNm
						%>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>
						<%	Response.Write cfIIf(CInt(apHeaderDataListTbl(2, 0)) = 1, "得意先表示名", "量販店表示名") %>
					</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write apHeaderDataListTbl(4, 0) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>
						<%	Response.Write cfIIf(CInt(apHeaderDataListTbl(2, 0)) = 1, "得意先担当者", "量販店担当者") %>
					</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write apHeaderDataListTbl(5, 0) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>提出日</td>
					<td class="cell_field">
						<%
						xTeishutsuYear	 = Left(apHeaderDataListTbl(6, 0), 4)
						xTeishutsuMonth	 = Mid(apHeaderDataListTbl(6, 0), 6, 2)
						xTeishutsuDay	 = Right(apHeaderDataListTbl(6, 0), 2)
						xTeishutsuWeekdayName = WeekDayName(Weekday(apHeaderDataListTbl(6, 0)), True)
						Response.Write xTeishutsuYear & "年" & xTeishutsuMonth & "月" & xTeishutsuDay & "日（" & xTeishutsuWeekdayName & "）"
						%>
					</td>
					<td class="cell_header cell_header3" nowrap>単価基準日</td>
					<td class="cell_field">
						<%
						xKijyunYear	 = Left(apHeaderDataListTbl(7, 0), 4)
						xKijyunMonth	 = Mid(apHeaderDataListTbl(7, 0), 6, 2)
						xKijyunDay	 = Right(apHeaderDataListTbl(7, 0), 2)
						xKijyunWeekdayName = WeekDayName(Weekday(apHeaderDataListTbl(7, 0)), True)
						Response.Write xKijyunYear & "年" & xKijyunMonth & "月" & xKijyunDay & "日（" & xKijyunWeekdayName & "）"
						%>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積有効期限</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write apHeaderDataListTbl(8, 0) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>納品場所</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write apHeaderDataListTbl(9, 0) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>支払条件</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write apHeaderDataListTbl(10, 0) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積者会社名/部署名</td>
					<td class="cell_field" colspan="3" style="word-break: break-all;">
						<div style="width: 99.9%; margin-top: 6px; margin-bottom: 4px; word-break: break-all;">
						<%
							'見積者住所2→見積者会社名/部署名
							Response.Write apHeaderDataListTbl(12, 0)
						%>
						</div>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積者名</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write apHeaderDataListTbl(13, 0) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積者住所</td>
					<td class="cell_field" colspan="3" style="word-break: break-all;">
						<div style="width: 99.9%; margin-top: 6px; margin-bottom: 4px; word-break: break-all;">
						<%
							'見積者住所1→見積者住所
							Response.Write apHeaderDataListTbl(11, 0)
						%>
						</div>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積者TEL</td>
					<td class="cell_field">
						<%	Response.Write apHeaderDataListTbl(14, 0) %>
					</td>
					<td class="cell_header" nowrap>見積者FAX</td>
					<td class="cell_field">
						<%	Response.Write apHeaderDataListTbl(15, 0) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>見積者ﾒｰﾙｱﾄﾞﾚｽ</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write apHeaderDataListTbl(16, 0) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header" nowrap>摘要</td>
					<td class="cell_field" colspan="3" style="word-break: break-all;">
						<div style="width: 99.9%; margin-top: 6px; margin-bottom: 4px; word-break: break-all;">
						<%
							If cfNullToDefault(apHeaderDataListTbl(17, 0), "") <> "" Then
								Response.Write Replace(apHeaderDataListTbl(17, 0), vbLf, "<br />")
							End If
						%>
						</div>
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_header3" nowrap>キーワード</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write apHeaderDataListTbl(18, 0) %>
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_header3" nowrap>発行区分</td>
					<td class="cell_field" colspan="3">
						<%	Response.Write cfIIf(CInt(apHeaderDataListTbl(19, 0)) = 1, "発行済み", "未発行") %>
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
	<%	Call asCreateEstimate_ReadOnly_MeisaiList() %>
</div>
<%
End Sub

Sub asCreateEstimate_ReadOnly_MeisaiList()
'************************************************************************
'*	関数名			: Sub asCreateEstimate_ReadOnly_MeisaiList
'*	機能概要		: 見積入力メイン部（閲覧モード）の明細リストHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xMeisaiIdx
Dim xMeisaiKey
Dim xMeisaiBlockClass
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xVisibleSelPage		'ページセレクト表示スタイル
Dim xIdx
	' 現在ページ
	xPage = apMeisaiListRcdNumber/CInt(P_CON_PAGE_MAX)+1
	' 総ページ数
	xPageMax = (apMeisaiListRcdCount + CInt(P_CON_PAGE_MAX) - 1) \ CInt(P_CON_PAGE_MAX)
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
							<img src="<% = G_CON_IMG_BTN_SUB_BROWSE %>" id="imgMeisaiEdit_<% = xMeisaiKey %>" class="img_button"
							 alt="閲覧" onclick="apTmpTop = $(this).position().top;asjOpenPopupInputMeisaiLayer(<% = xMeisaiKey %>)">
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
						<td></td>
						<td></td>
						<td></td>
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
					<td></td>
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

Sub asCreateEstimate_ReadOnly_InputMeisai()
'************************************************************************
'*	関数名			: Sub asCreateEstimate_ReadOnly_InputMeisai
'*	機能概要		: 見積入力の明細入力レイヤー（閲覧モード）HTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xSaiyoDateYear
Dim xSaiyoDateMonth
Dim xSaiyoDateDay
Dim xSaiyoDateWeekdayName
Dim xTmpCd
Dim xTmpNm
	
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
	<td class="cell_left">
		<table width="100%" style="margin-top:10px">
		<colgroup>
			<col width="22%">
			<col width="30%">
			<col width="18%">
			<col width="30%">
		</colgroup>
		<tbody>
		<tr>
			<td class="cell_header cell_left">KK商品コード</td>
			<td class="cell_field cell_left">
				<%	Response.Write apMeisaiDataTbl(0, 0) %>
				<input type="hidden" id="txtKKShohinCd" value="<% = apMeisaiDataTbl(0, 0) %>" />
				<input type="hidden" id="hidKKShohinValid" value="<% = apMeisaiDataTbl(50, 0) %>" />
			</td>
			<td class="cell_header cell_left">見積先商品コード</td>
			<td class="cell_field cell_left">
				<%	Response.Write apMeisaiDataTbl(1, 0) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">JANコード</td>
			<td class="cell_field cell_left" colSpan="3">
				<%	Response.Write apMeisaiDataTbl(2, 0) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">商品名称</td>
			<td class="cell_field cell_left" colSpan="3">
				<%	Response.Write apMeisaiDataTbl(3, 0) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">規格</td>
			<td class="cell_field cell_left" colSpan="3">
				<%	Response.Write apMeisaiDataTbl(4, 0) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">入数</td>
			<td class="cell_field cell_left">
				<%	Response.Write apMeisaiDataTbl(5, 0) %>
			</td>
			<td class="cell_header cell_left">単位</td>
			<td class="cell_field cell_left">
				<%
				Select Case cfTryCInt(apMeisaiDataTbl(6, 0), 0)
				Case 1
					Response.Write "バラ"
				Case 2
					Response.Write "ＰＣ"
				Case 3
					Response.Write "ＣＳ"
				Case 4
					Response.Write "甲"
				End Select
				%>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">温度帯</td>
			<td class="cell_field cell_left">
				<%
				Select Case cfTryCInt(apMeisaiDataTbl(7, 0), 0)
				Case 1
					Response.Write "常温"
				Case 2
					Response.Write "冷蔵"
				Case 3
					Response.Write "冷凍"
				Case 4
					Response.Write "冷チル"
				Case 5
					Response.Write "超冷凍"
				Case 9
					Response.Write "その他"
				End Select
				%>
			</td>
			<td class="cell_header cell_left">賞味期間</td>
			<td class="cell_field cell_left">
				<%
				Response.Write apMeisaiDataTbl(8, 0)
				Select Case cfTryCInt(apMeisaiDataTbl(9, 0), 0)
				Case 1
					Response.Write "年"
				Case 2
					Response.Write "ヶ月"
				Case 3
					Response.Write "日"
				End Select
				%>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">配送ロット数</td>
			<td class="cell_field cell_left">
				<%
				Response.Write apMeisaiDataTbl(10, 0)
				Select Case cfTryCInt(apMeisaiDataTbl(11, 0), 0)
				Case 1
					Response.Write "バラ"
				Case 2
					Response.Write "ＰＣ"
				Case 3
					Response.Write "ＣＳ"
				Case 4
					Response.Write "甲"
				End Select
				%>
			</td>
			<td class="cell_header cell_header3 cell_left">ＰＢ／ＮＢサイン</td>
			<td class="cell_field cell_left">
				<%
				Select Case cfTryCInt(apMeisaiDataTbl(12, 0), 0)
				Case 1
					Response.Write "ＰＢ"
				Case 2
					Response.Write "ＮＢ"
				End Select
				%>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">配送形態</td>
			<td class="cell_field cell_left" colSpan="3">
				<%
				Select Case cfTryCInt(apMeisaiDataTbl(13, 0), 0)
				Case 1
					Response.Write "直送のみ"
				Case 2
					Response.Write "倉出のみ"
				Case 3
					Response.Write "直送＋倉出"
				End Select
				%>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">
				メーカー
			</td>
			<td class="cell_field cell_left" colSpan="3">
				<%
					xTmpCd = cfNullToDefault(apMeisaiDataTbl(14, 0), "")
					xTmpNm = cfNullToDefault(apMeisaiDataTbl(15, 0), "")
					Response.Write xTmpCd & cfIIf(xTmpCd = "" And xTmpNm = "", "", "：") & xTmpNm
				%>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">
				仕入先
			</td>
			<td class="cell_field cell_left" colSpan="3">
				<%
					xTmpCd = cfNullToDefault(apMeisaiDataTbl(16, 0), "")
					xTmpNm = cfNullToDefault(apMeisaiDataTbl(17, 0), "")
					Response.Write xTmpCd & cfIIf(xTmpCd = "" And xTmpNm = "", "", "：") & xTmpNm
				%>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">生販単価</td>
			<td class="cell_field cell_left">
				<input type="hidden" id="txtTanka" value="<% = apMeisaiDataTbl(18, 0) %>" />
				<%
				If cfNullToDefault(apMeisaiDataTbl(18, 0), "") <> "" Then
					Response.Write afFormatKingaku(apMeisaiDataTbl(18, 0), 2) & "円"
				End If
				%>
			</td>
			<td class="cell_header cell_left">納価</td>
			<td class="cell_field cell_left">
				<table width="100%">
				<tr>
					<td width="110px">
						<input type="hidden" id="txtNouka" value="<% = apMeisaiDataTbl(19, 0) %>" />
						<%
						If cfNullToDefault(apMeisaiDataTbl(19, 0), "") <> "" Then
							Response.Write afFormatKingaku(apMeisaiDataTbl(19, 0), 2) & "円"
						End If
						%>
					</td>
					<td>
						<% If CStr(apMeisaiDataTbl(50, 0)) = "true" Then %>
						<span id="idSankouKakakuLink" class="forLinkText" onclick="asjOpenPopupSankouKakakuLayer()">参考価格表示</span>
						<% End If %>
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">仕入割戻</td>
			<td class="cell_field cell_left">
				<span id="lblShiireWarimodoshiGaku"></span> <span id="lblShiireWarimodoshiRate"></span>　<input type="hidden" id="hidShiireWarimodoshiGaku" />
				<div class="nodisp">
					<input type="radio" name="rdoShiireWarimodoshiType" value="1" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(20, 0), 1), 1) %> />
					<input type="radio" name="rdoShiireWarimodoshiType" value="2" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(20, 0), 1), 2) %> />
				</div>
				<input type="hidden" id="txtShiireWarimodoshi" value="<% = apMeisaiDataTbl(21, 0) %>" />
			</td>
			<td class="cell_header cell_header3 cell_left">売上割戻</td>
			<td class="cell_field cell_left">
				<span id="lblUriageWarimodoshiGaku"></span> <span id="lblUriageWarimodoshiRate"></span>　<input type="hidden" id="hidUriageWarimodoshiGaku" />
				<div class="nodisp">
					<input type="radio" name="rdoUriageWarimodoshiType" value="1" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(22, 0), 1), 1) %> />
					<input type="radio" name="rdoUriageWarimodoshiType" value="2" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(22, 0), 1), 2) %> />
				</div>
				<input type="hidden" id="txtUriageWarimodoshi" value="<% = apMeisaiDataTbl(23, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">仕入条件①</td>
			<td class="cell_field cell_left">
				<span id="lblShiireJyoken1Gaku"></span> <span id="lblShiireJyoken1Rate"></span>　<input type="hidden" id="hidShiireJyoken1Gaku" />
				<div class="nodisp">
					<input type="radio" name="rdoShiireJyoken1Type" value="1" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(24, 0), 1), 1) %> />
					<input type="radio" name="rdoShiireJyoken1Type" value="2" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(24, 0), 1), 2) %> />
				</div>
				<input type="hidden" id="txtShiireJyoken1" value="<% = apMeisaiDataTbl(25, 0) %>" />
			</td>
			<td class="cell_header cell_header3 cell_left">約定条件①</td>
			<td class="cell_field cell_left">
				<span id="lblYakuteiJyoken1Gaku"></span> <span id="lblYakuteiJyoken1Rate"></span>　<input type="hidden" id="hidYakuteiJyoken1Gaku" />
				<div class="nodisp">
					<input type="radio" name="rdoYakuteiJyoken1Type" value="1" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(26, 0), 1), 1) %> />
					<input type="radio" name="rdoYakuteiJyoken1Type" value="2" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(26, 0), 1), 2) %> />
				</div>
				<input type="hidden" id="txtYakuteiJyoken1" value="<% = apMeisaiDataTbl(27, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">仕入条件②</td>
			<td class="cell_field cell_left">
				<span id="lblShiireJyoken2Gaku"></span> <span id="lblShiireJyoken2Rate"></span>　<input type="hidden" id="hidShiireJyoken2Gaku" />
				<div class="nodisp">
					<input type="radio" name="rdoShiireJyoken2Type" value="1" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(28, 0), 1), 1) %> />
					<input type="radio" name="rdoShiireJyoken2Type" value="2" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(28, 0), 1), 2) %> />
				</div>
				<input type="hidden" id="txtShiireJyoken2" value="<% = apMeisaiDataTbl(29, 0) %>" />
			</td>
			<td class="cell_header cell_header3 cell_left">約定条件②</td>
			<td class="cell_field cell_left">
				<span id="lblYakuteiJyoken2Gaku"></span> <span id="lblYakuteiJyoken2Rate"></span>　<input type="hidden" id="hidYakuteiJyoken2Gaku" />
				<div class="nodisp">
					<input type="radio" name="rdoYakuteiJyoken2Type" value="1" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(30, 0), 1), 1) %> />
					<input type="radio" name="rdoYakuteiJyoken2Type" value="2" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(30, 0), 1), 2) %> />
				</div>
				<input type="hidden" id="txtYakuteiJyoken2" value="<% = apMeisaiDataTbl(31, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">役務収益</td>
			<td class="cell_field cell_left">
				<span id="lblEkimuShuekiGaku"></span> <span id="lblEkimuShuekiRate"></span>　<input type="hidden" id="hidEkimuShuekiGaku" />
				<div class="nodisp">
					<input type="radio" name="rdoEkimuShuekiType" value="1" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(32, 0), 1), 1) %> />
					<input type="radio" name="rdoEkimuShuekiType" value="2" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(32, 0), 1), 2) %> />
				</div>
				<input type="hidden" id="txtEkimuShueki" value="<% = apMeisaiDataTbl(33, 0) %>" />
			</td>
			<td class="cell_header cell_header3 cell_left">物流費</td>
			<td class="cell_field cell_left">
				<span id="lblButsuryuHiGaku"></span> <span id="lblButsuryuHiRate"></span>　<input type="hidden" id="hidButsuryuHiGaku" />
				<div class="nodisp">
					<input type="radio" name="rdoButsuryuHiType" value="1" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(34, 0), 1), 1) %> />
					<input type="radio" name="rdoButsuryuHiType" value="2" <% = cfCompareToChecked(cfTryCInt(apMeisaiDataTbl(34, 0), 1), 2) %> />
				</div>
				<input type="hidden" id="txtButsuryuHi" value="<% = apMeisaiDataTbl(35, 0) %>" />
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">売上総利益</td>
			<td class="cell_field cell_left">
				<span id="lblUriageSouRieki"></span> <span id="lblUriageSouRiekiRate"></span>
			</td>
			<td class="cell_header cell_header3 cell_left">限界利益</td>
			<td class="cell_field cell_left">
				<span id="lblGenkaiRieki"></span> <span id="lblGenkaiRiekiRate"></span>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_left">備考</td>
			<td class="cell_field cell_left" colSpan="3">
				<%	Response.Write apMeisaiDataTbl(36, 0) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">キーワード</td>
			<td class="cell_field cell_left" colSpan="3">
				<%	Response.Write apMeisaiDataTbl(37, 0) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">初回入庫日（開始日）</td>
			<td class="cell_field cell_left">
				<%	Response.Write apMeisaiDataTbl(38, 0) %>
			</td>
			<td class="cell_header cell_header3 cell_left">在庫数</td>
			<td class="cell_field cell_left">
				<%	Response.Write apMeisaiDataTbl(39, 0) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">倉入：在庫先　直送：納品先</td>
			<td class="cell_field cell_left" colSpan="3">
				<%	Response.Write apMeisaiDataTbl(40, 0) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">出庫単位</td>
			<td class="cell_field cell_left" colSpan="3">
				<%	Response.Write apMeisaiDataTbl(41, 0) %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">返品可否</td>
			<td class="cell_field cell_left" colSpan="3">
				<div style="margin-top: 6px; margin-bottom: 4px; word-break: break-all;">
				<%
				Select Case cfTryCInt(apMeisaiDataTbl(42, 0), 0)
				Case 1
					Response.Write "可"
				Case 2
					Response.Write "否"
				Case 0
					Response.Write "未入力"
				End Select
				Response.Write "<br />"
				Response.Write apMeisaiDataTbl(43, 0)
				%>
				</div>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">規格書取得有無</td>
			<td class="cell_field cell_left" colSpan="3">
				<div style="margin-top: 6px; margin-bottom: 4px; word-break: break-all;">
				<%
				Select Case cfTryCInt(apMeisaiDataTbl(44, 0), 0)
				Case 1
					Response.Write "有"
				Case 2
					Response.Write "無"
				Case 0
					Response.Write "未入力"
				End Select
				Response.Write "<br />"
				Response.Write apMeisaiDataTbl(45, 0)
				%>
				</div>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left">採用情報</td>
			<td class="cell_field cell_left" colSpan="3">
				<div style="margin-top: 6px; margin-bottom: 4px; word-break: break-all;">
				<%
				Select Case cfTryCInt(apMeisaiDataTbl(46, 0), 0)
				Case 1
					Response.Write "採用"
				Case 2
					Response.Write "不採用"
				Case 0
					Response.Write "未入力"
				End Select
				Response.Write "<br />"
				Response.Write apMeisaiDataTbl(47, 0)
				If cfTryCInt(apMeisaiDataTbl(46, 0), 0) = 1 Then
					xSaiyoDateYear	 = Left(cfNullToDefault(apMeisaiDataTbl(48, 0), apstrSysDate), 4)
					xSaiyoDateMonth	 = Mid(cfNullToDefault(apMeisaiDataTbl(48, 0), apstrSysDate), 6, 2)
					xSaiyoDateDay	 = Right(cfNullToDefault(apMeisaiDataTbl(48, 0), apstrSysDate), 2)
					xSaiyoDateWeekdayName = WeekDayName(Weekday(apMeisaiDataTbl(48, 0)), True)
					Response.Write "<br />"
					Response.Write xSaiyoDateYear & "年" & xSaiyoDateMonth & "月" & xSaiyoDateDay & "日（" & xSaiyoDateWeekdayName & "）"
				End If
				%>
				<font id="idSaiyoDateYoubi"></font>
				</div>
			</td>
		</tr>
		</tbody>
		</table>
	</td>
</tr>
</table>
<%'パラメータ%>
<input type="hidden" id="hidMeisaiDispNo" value="<% = apMeisaiDataTbl(49, 0) %>" />
<input type="hidden" id="hidMeisaiKey" value="<% = apintMeisaiKey %>" />
<input type="hidden" id="estimate_InputMeisai_Ajax_Result" value="true" />
<%
End Sub


%>
