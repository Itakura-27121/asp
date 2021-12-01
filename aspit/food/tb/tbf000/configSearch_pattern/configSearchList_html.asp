<!-- configSearchList_html.asp -->
<%
'************************************************************************
'*  ファイル名  : configSearchList_html.asp
'*  機能概要    : 勤怠ポータル（環境設定）
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 勤怠シフト４次対応　by 安田
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'************************************************************************

'結果HTML出力前処理(**これがないとAjaxでロード時、文字化けします)
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>

<%
Sub asConfigSearchListPatternHtml()
'************************************************************************
'*  関数名		: Sub asConfigSearchListPatternHtml() 
'*  機能概要	: 設定画面の検索レイヤー（検索結果）HTMLを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************

Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル

Dim xIdx


	' 現在ページ
	xPage = apSearchPattern_RcdNumber/CInt(apSearchPattern_DispMaxCnt)+1
	' 総ページ数
	xPageMax = (apSearchPattern_PatternCnt + CInt(apSearchPattern_DispMaxCnt) - 1) \ CInt(apSearchPattern_DispMaxCnt)
	If apSearchPattern_Result = BUTTON_BACK Or apSearchPattern_Result = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apSearchPattern_Result = BUTTON_NEXT Or apSearchPattern_Result = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If	

%>
<div id="divSearchResult">
	<%'ナビゲーション %>
	<table width="610px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
		<tr>
			<td class="sub_cell_header" valign="middle">
				<table width="100%" style="color: white">
				<tr>
					<td width="20px" class="common_search_cell_title">
						&nbsp;
					</td>
					<td width="100px" class="common_search_cell_title">
						検　索　結　果
						<input type="hidden" id="hidSearchPattern_DispMaxCnt"	value="<% = apSearchPattern_DispMaxCnt %>" />
						<input type="hidden" id="hidSearchPattern_RcdNumber"	value="<% = apSearchPattern_RcdNumber %>" />
					</td>
					<td width="10px" class="common_search_cell_title">
						&nbsp;
					</td>
					<td width="97px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnSearchPatternPrev" alt="前のデータ" class="img_button"
						 onclick="asjMovePrevPage();" style="visibility:<% = xVisibleBtnPrev %>;" />
					</td>
					<td class="common_search_cell_title">
						件数：<strong><% = apSearchPattern_PatternCnt %></strong>件（
						<select size="1" id="selSearchPatternPage" onchange="asjMovePage(this.value)" style="width: 45px">
							<%	For xIdx = 1 To xPageMax %>
							<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
							<%	Next %>
						</select>
						 / <% = xPageMax %>頁 ）
					</td>
					<td width="97px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnSearchPatternNext" alt="次のデータ" class="img_button"
						 onclick="asjMoveNextPage();" style="visibility:<% = xVisibleBtnNext %>;" />
					</td>
					<td width="20px" class="common_search_cell_title">
						&nbsp;
					</td>
				</tr>
				</table>
			</td>
		</tr>
	</table>
	<%
	'明細
	Call asConfiWaningDetails_meisai()
	%>

	
</div>

<%
End Sub
%>

<%
Sub asConfiWaningDetails_meisai()
'************************************************************************
'*  関数名      : Sub asConfiWaningDetails_meisai() 
'*  機能概要    : 警告詳細設定画面の明細）HTMLを生成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.27 勤怠シフト４次対応　by 安田
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'************************************************************************

Dim xKigyoCD		'-- 企業CD
Dim xPatternCD		'-- ﾊﾟﾀｰﾝCD
Dim xName			'-- ﾊﾟﾀｰﾝ名称

Dim xNameContent	'名称部分のHTML
Dim xIdx
Dim xWidth1
Dim xWidth2

%>

	<table width="610px" class="tbl_shadow tbl_border common_search_tbl_margin">
		<tr>
			<td class="common_search_cell_header cell_center" width="100px">パターンCD</td>
			<td class="common_search_cell_header cell_center" width="*">パターン名称</td>
		</tr>
	</table>

	<div style="width: 627px; height:330px; overflow:auto; padding:0; margin:0; text-align:left;">
		<table width="610px" class="tbl_shadow tbl_border" style="margin-left:12px">
			<%
			For xIdx = 0 To UBound(apSearchPattern_PatternTbl, 2)
				xKigyoCD	= CLng(apSearchPattern_PatternTbl(0, xIdx))
				xPatternCD	= CLng(apSearchPattern_PatternTbl(1, xIdx))
				xName		= CStr(apSearchPattern_PatternTbl(2, xIdx))
				xNameContent = xName 
				
				%>
				<tr>
					<%
						xWidth1 = "100px"
						xWidth2 = "*"

					If xPatternCD = 0 Then 
					%>
						<td class="common_search_cell_header sub_cell_header3 cell_left" colspan="2" width="<%= xWidth2 %>"
							onclick="asjChoicePattern(<%= xKigyoCD %>,<%= xPatternCD %>,'<%= xName %>',<%= apintPortal_SearchMode %>,1);">
							<label class="forLinkText"><% = xNameContent %></label>
						</td>
					<%
					Else
					%>
						<td class="common_search_cell_field cell_right" width="<%= xWidth1 %>"><% = xPatternCD %></td>
						<td class="common_search_cell_field cell_left forLinkText" width="<%= xWidth2 %>"
							onclick="asjChoicePattern(<%= xKigyoCD %>,<%= xPatternCD %>,'<%= xName %>',<%= apintPortal_SearchMode %>,1);">
							<% = xNameContent %>
						</td>
					<%
					End If					
					%>
				</tr>
				<%
			Next
			%>
		</table>
	</div>

<%
End Sub
%>
