<!-- list.asp -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*  モジュール名	: list.asp
'*  版数			: 001
'*  機能概要		: 検索結果画面を作成
'*  備考			:
'*	更新履歴		: 2012/04/06 Rev 12.4.6  新規作成 by 小川
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************

    '結果HTML出力前処理(**これがないとAjaxでロード時、文字化けします)
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	Call asSearchBusyo_MeisaiHtml()
%>

<%	
Sub asSearchBusyo_MeisaiHtml()
'************************************************************************
'*	関数名			: Sub asSearchBusyo_MeisaiHtml 
'*	版数			: 001
'*	機能概要		: 検索結果明細HTMLを出力
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2012/04/06 Rev 12.4.6  新規作成 by 小川
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xKigyoCd            '企業CD
Dim xBusyoCd	    	'部署CD
Dim xBusyoNm		    '部署名称
Dim xCodeContent	    '部署CD部分のHTML
Dim xNameContent	    '部署名称のHTML
Dim xIdx
	
	' 現在ページ
	xPage = apSearchBusyo_RcdNumber/CLng(apSearchBusyo_DispMaxCnt)+1
	' 総ページ数
	xPageMax = (apSearchBusyo_BusyoCnt + CLng(apSearchBusyo_DispMaxCnt) - 1) \ CLng(apSearchBusyo_DispMaxCnt)
	
	If apSearchBusyo_Result = BUTTON_BACK Or apSearchBusyo_Result = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apSearchBusyo_Result = BUTTON_NEXT Or apSearchBusyo_Result = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div id="divSearchResult">
	<%'ナビゲーション %>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="sub_cell_header" valign="middle">
			<table width="100%" style="color: white">
			<tr>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="100px" class="common_search_cell_title">
					検　索　結　果
					<input type="hidden" id="hidSearchBusyo_DispMaxCnt" value="<% = apSearchBusyo_DispMaxCnt %>" />
					<input type="hidden" id="hidSearchBusyo_RcdNumber" value="<% = apSearchBusyo_RcdNumber %>" />
				</td>
				<td width="10px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgSearchBusyoPrev" alt="前のデータ" class="img_button"
					 onclick="asjMovePrevPage();" style="visibility:<% = xVisibleBtnPrev %>;" />
				</td>
				<td class="common_search_cell_title">
					件数   <strong><% = apSearchBusyo_BusyoCnt %></strong>件（
					<select size="1" id="selSearchBusyoPage" onchange="asjMovePage(this.value)" style="width: 45px">
						<%	For xIdx = 1 To xPageMax %>
						<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
						<%	Next %>
					</select>
					 / <% = xPageMax %>頁 ）
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSearchBusyoNext" alt="次のデータ" class="img_button"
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
	<%'明細 %>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td width="60px" class="sub_cell_header cell_center">部署CD</td>
		<td class="sub_cell_header cell_center">部　署　名　称</td>
	</tr>
	</table>
<%
	If apSearchBusyo_BusyoCnt > 0 Then
%>
	<div style="width: 597px; height:345px; overflow:auto; padding:0px; margin-left:10px; text-align:left;">
		<table width="580px" class="tbl_radius tbl_shadow tbl_border" style="margin:0px">
<%
		For xIdx = 0 To UBound(apSearchBusyo_BusyoTbl, 2)
		    xKigyoCd = CLng(apSearchBusyo_BusyoTbl(0, xIdx))
			xBusyoCd = CLng(apSearchBusyo_BusyoTbl(2, xIdx))
			xBusyoNm = apSearchBusyo_BusyoTbl(3, xIdx)
			
			xCodeContent = "<a href=""javascript:asjChoiceBusyo(" & xKigyoCd & ", " & xBusyoCd & ");"">" & xBusyoCd & "</a>"
			xNameContent = "<a href=""javascript:asjChoiceBusyo(" & xKigyoCd & ", " & xBusyoCd & ");"">" & xBusyoNm & "</a>"			
%>
		<tr>
			<td width="60px" class="sub_cell_field cell_right"><% = xCodeContent %></td>
			<td class="sub_cell_field"><% = xNameContent %></td>
		</tr>
<%
		Next
%>
		</table>
	</div>
<%
	End If
%>
</div>
<%
End Sub


Sub asSearchBusyo_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名			: Sub asSearchBusyo_MessageHtml
'*	版数			: 001
'*	機能概要		: 検索結果メッセージHTMLを出力
'*	引数			: xstrMessage：メッセージ
'*	備考			:
'*	更新履歴		: 2012/04/06 Rev 12.4.6  新規作成 by 小川
'************************************************************************
%>
<div id="divSearchResult">
	<table width="100%">
	<tr height="200px">
		<td width="100%" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>