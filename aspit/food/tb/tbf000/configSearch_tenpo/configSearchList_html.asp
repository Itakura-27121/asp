<!-- configSearchList_html.asp -->
<%
'************************************************************************
'*  ファイル名  : configSearchList_html.asp
'*  機能概要    : 勤怠ポータル（環境設定）
'*  備考        : 
'*  更新履歴    : Rev 12.9.4 新規作成　by 高木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'************************************************************************

'結果HTML出力前処理(**これがないとAjaxでロード時、文字化けします)
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>

<%
Sub asConfigSearchListTenpoHtml()
'************************************************************************
'*  関数名      : Sub asConfigSearchListTenpoHtml() 
'*  機能概要    : 設定画面の検索レイヤー（検索結果）HTMLを生成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.9.4 新規作成 by 高木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'************************************************************************

Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル

Dim xIdx


	' 現在ページ
	xPage = apSearchTenpo_RcdNumber/CInt(apSearchTenpo_DispMaxCnt)+1
	' 総ページ数
	xPageMax = (apSearchTenpo_TenpoCnt + CInt(apSearchTenpo_DispMaxCnt) - 1) \ CInt(apSearchTenpo_DispMaxCnt)
	If apSearchTenpo_Result = BUTTON_BACK Or apSearchTenpo_Result = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apSearchTenpo_Result = BUTTON_NEXT Or apSearchTenpo_Result = BUTTON_BOTH Then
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
						<input type="hidden" id="hidSearchTenpo_DispMaxCnt"	value="<% = apSearchTenpo_DispMaxCnt %>" />
						<input type="hidden" id="hidSearchTenpo_RcdNumber"	value="<% = apSearchTenpo_RcdNumber %>" />
					</td>
					<td width="10px" class="common_search_cell_title">
						&nbsp;
					</td>
					<td width="97px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnSearchTenpoPrev" alt="前のデータ" class="img_button"
						 onclick="asjMovePrevPage();" style="visibility:<% = xVisibleBtnPrev %>;" />
					</td>
					<td class="common_search_cell_title">
						件数：<strong><% = apSearchTenpo_TenpoCnt %></strong>件（
						<select size="1" id="selSearchTenpoPage" onchange="asjMovePage(this.value)" style="width: 45px">
							<%	For xIdx = 1 To xPageMax %>
							<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
							<%	Next %>
						</select>
						 / <% = xPageMax %>頁 ）
					</td>
					<td width="97px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnSearchTenpoNext" alt="次のデータ" class="img_button"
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
	select case apintPortal_SearchMode
	case 3		'-- セキュリティ設定
		Call asConfiSecurity_meisai()
		
	case else	'-- 警告詳細設定
		Call asConfiWaningDetails_meisai()

	End select
	
	%>

	
</div>

<%
End Sub
%>

<%
Sub asConfiSecurity_meisai()
'************************************************************************
'*  関数名      : Sub asConfiSecurity_meisai() 
'*  機能概要    : セキュリティ設定画面の明細）HTMLを生成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.9.4 新規作成 by 高木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'************************************************************************

Dim xKigyoCD		'-- 企業CD
Dim xTenpoCd		'-- 店舗CD
Dim xName			'-- 店舗名称
Dim xConfigPW		'-- ﾊﾟｽﾜｰﾄﾞ設定有無
Dim xConfigFnc		'-- 機能設定有無
Dim xConfigFncFlg	'-- 機能設定ﾌﾗｸﾞ(リンク用)
Dim xConfigWD		'-- 警告詳細設定有無

Dim xNameContent	'名称部分のHTML
Dim xIdx
Dim xWidth1
Dim xWidth2
Dim xWidth3
Dim xWidth4

%>

	<table width="610px" class="tbl_shadow tbl_border common_search_tbl_margin">
		<tr>
			<td class="common_search_cell_header cell_center" width="100px">パスワード設定</td>
			<td class="common_search_cell_header cell_center" width="70px">機能設定</td>
			<td class="common_search_cell_header cell_center" width="70px">店舗CD</td>
			<td class="common_search_cell_header cell_center" width="*">店　舗　名　称</td>
		</tr>
	</table>

	<div style="width: 627px; height:330px; overflow:auto; padding:0; margin:0; text-align:left;">
		<table width="610px" class="tbl_shadow tbl_border" style="margin-left:12px">
			<%
			For xIdx = 0 To UBound(apSearchTenpo_TenpoTbl, 2)
				xKigyoCD	= CLng(apSearchTenpo_TenpoTbl(0, xIdx))
				xTenpoCd	= CLng(apSearchTenpo_TenpoTbl(1, xIdx))
				xName		= CStr(apSearchTenpo_TenpoTbl(2, xIdx))
				xConfigPW	= CStr(apSearchTenpo_TenpoTbl(3, xIdx))
				if xTenpoCd = 0 then
					xConfigFnc	= CStr(apSearchTenpo_TenpoTbl(4, xIdx))

					xConfigFncFlg = 1
				else
					xConfigFnc	= CStr(apSearchTenpo_TenpoTbl(5, xIdx))
					
					if xConfigFnc = "有" then
						xConfigFncFlg = 0
					else
						xConfigFncFlg = 1
					end if
				end if
				xNameContent = xName 
				
				%>
				<tr>
					<%
					If xTenpoCd = 0 Then 
						xWidth1 = "100px"
						xWidth2 = "70px"
						xWidth3 = "*"
					Else
						xWidth1 = "100px"
						xWidth2 = "70px"
						xWidth3 = "70px"
						xWidth4 = "*"
					End If	

					If xTenpoCd = 0 Then 
					%>
						<td class="common_search_cell_header sub_cell_header3 cell_center" width="<%= xWidth1 %>"><%= cfSetSpace(xConfigPW) %></td>
						<td class="common_search_cell_header sub_cell_header3 cell_center" width="<%= xWidth2 %>"><%= cfSetSpace(xConfigFnc) %></td>
						<td class="common_search_cell_header sub_cell_header3 cell_left" colspan="2" width="<%= xWidth3 %>"
							onclick="asjChoiceTenpo(<%= xKigyoCD %>,<%= xTenpoCd %>,'<%= xName %>',<%= xConfigFncFlg %>,<%= apintPortal_SearchMode %>);">
							<label class="forLinkText"><% = xNameContent %></label>
						</td>
					<%
					Else
					%>
						<td class="common_search_cell_field cell_center" width="<%= xWidth1 %>"><%= cfSetSpace(xConfigPW) %></td>
						<td class="common_search_cell_field cell_center" width="<%= xWidth2 %>"><%= cfSetSpace(xConfigFnc) %></td>
						<td class="common_search_cell_field cell_right" width="<%= xWidth3 %>"><% = xTenpoCd %></td>
						<td class="common_search_cell_field cell_left forLinkText" width="<%= xWidth4 %>"
							onclick="asjChoiceTenpo(<%= xKigyoCD %>,<%= xTenpoCd %>,'<%= xName %>',<%= xConfigFncFlg %>,<%= apintPortal_SearchMode %>);"
							style="word-break:break-all;">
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

<%
Sub asConfiWaningDetails_meisai()
'************************************************************************
'*  関数名      : Sub asConfiWaningDetails_meisai() 
'*  機能概要    : 警告詳細設定画面の明細）HTMLを生成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.9.4 新規作成 by 高木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'************************************************************************

Dim xKigyoCD		'-- 企業CD
Dim xTenpoCd		'-- 店舗CD
Dim xName			'-- 店舗名称
Dim xConfigWD		'-- 警告詳細設定有無
Dim xConfigWDFlg	'-- 設定有無ﾌﾗｸﾞ(リンク用)

Dim xNameContent	'名称部分のHTML
Dim xIdx
Dim xWidth1
Dim xWidth2
Dim xWidth3

%>

	<table width="610px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
		<tr>
			<td class="common_search_cell_header cell_center" width="100px">警告詳細設定</td>
			<td class="common_search_cell_header cell_center" width="70px">店舗CD</td>
			<td class="common_search_cell_header cell_center" width="*">店　舗　名　称</td>
		</tr>
	</table>

	<div style="width: 627px; height:330px; overflow:auto; padding:0; margin:0; text-align:left;">
		<table width="610px" class="tbl_radius tbl_shadow tbl_border" style="margin-left:12px">
			<%
			For xIdx = 0 To UBound(apSearchTenpo_TenpoTbl, 2)
				xKigyoCD	= CLng(apSearchTenpo_TenpoTbl(0, xIdx))
				xTenpoCd	= CLng(apSearchTenpo_TenpoTbl(1, xIdx))
				xName		= CStr(apSearchTenpo_TenpoTbl(2, xIdx))
				xConfigWD	= CStr(apSearchTenpo_TenpoTbl(3, xIdx))
				if xConfigWD = "有" then
					xConfigWDFlg = 1
				else
					xConfigWDFlg = 0
				end if
				xNameContent = xName 
				
				%>
				<tr>
					<%
					If xTenpoCd = 0 Then 
						xWidth1 = "100px"
						xWidth2 = "*"
					Else
						xWidth1 = "100px"
						xWidth2 = "70px"
						xWidth3 = "*"
					End If	

					If xTenpoCd = 0 Then 
					%>
						<td class="common_search_cell_header sub_cell_header3 cell_center" width="<%= xWidth1 %>"><%= cfSetSpace(xConfigWD) %></td>
						<td class="common_search_cell_header sub_cell_header3 cell_left" colspan="2" width="<%= xWidth2 %>"
							onclick="asjChoiceTenpo(<%= xKigyoCD %>,<%= xTenpoCd %>,'<%= xName %>',<%= xConfigWDFlg %>,<%= apintPortal_SearchMode %>);">
							<label class="forLinkText"><% = xNameContent %></label>
						</td>
					<%
					Else
					%>
						<td class="common_search_cell_field cell_center" width="<%= xWidth1 %>"><%= cfSetSpace(xConfigWD) %></td>
						<td class="common_search_cell_field cell_right" width="<%= xWidth2 %>"><% = xTenpoCd %></td>
						<td class="common_search_cell_field cell_left forLinkText" width="<%= xWidth3 %>"
							onclick="asjChoiceTenpo(<%= xKigyoCD %>,<%= xTenpoCd %>,'<%= xName %>',<%= xConfigWDFlg %>,<%= apintPortal_SearchMode %>);">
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
