<!-- list.asp -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索結果画面を作成
'*  備考        :
'*  更新履歴    : Rev 12.9.5  新規作成 by 佐藤
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

    '結果HTML出力前処理(**これがないとAjaxでロード時、文字化けします)
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	Call asSearchMaster_MeisaiHtml()
%>

<%	
Sub asSearchMaster_MeisaiHtml()
'************************************************************************
'*  関数名      : Sub asSearchMaster_MeisaiHtml 
'*  機能概要    : 検索結果明細HTMLを出力
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.9.5  新規作成 by 佐藤
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xKigyoCd            '企業CD
Dim xMasterCd	    	'集計分類CD
Dim xMasterNm		    '集計分類名称
Dim xCodeContent	    '集計分類CD部分のHTML
Dim xNameContent	    '集計分類名称のHTML
Dim xIdx
	
	' 現在ページ
	xPage = apSearchMaster_RcdNumber/CInt(apSearchMaster_DispMaxCnt)+1
	' 総ページ数
	xPageMax = (apSearchMasterCnt + CInt(apSearchMaster_DispMaxCnt) - 1) \ CInt(apSearchMaster_DispMaxCnt)
	
	If apSearchMaster_Result = BUTTON_BACK Or apSearchMaster_Result = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apSearchMaster_Result = BUTTON_NEXT Or apSearchMaster_Result = BUTTON_BOTH Then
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
					<input type="hidden" id="hidSearchMaster_DispMaxCnt" value="<% = apSearchMaster_DispMaxCnt %>" />
					<input type="hidden" id="hidSearchMaster_RcdNumber" value="<% = apSearchMaster_RcdNumber %>" />
				</td>
				<td width="10px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgSearchMasterPrev" alt="前のデータ" class="img_button"
					 onclick="asjMovePrevPage();" style="visibility:<% = xVisibleBtnPrev %>;" />
				</td>
				<td class="common_search_cell_title">
					件数   <strong><% = apSearchMasterCnt %></strong>件（
					<select size="1" id="selSearchMasterPage" onchange="asjMovePage(this.value)" style="width: 45px">
						<%	For xIdx = 1 To xPageMax %>
						<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
						<%	Next %>
					</select>
					 / <% = xPageMax %>頁 ）
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSearchMasterNext" alt="次のデータ" class="img_button"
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
	<table width="580px" class="tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="85px" />
		<col />
	</colgroup>
	<tr>
		<td class="sub_cell_header cell_center">集計分類CD</td>
		<td class="sub_cell_header cell_center">集計分類名称</td>
	</tr>
	</table>
<%
	If apSearchMasterCnt > 0 Then
%>
	<div style="width: 597px; height:345px; overflow:auto; padding:0; margin-left:12px; text-align:left;">
		<table width="580px" class="tbl_shadow tbl_border" style="margin:0">
		<colgroup>
			<col width="85px" />
		</colgroup>
<%
		For xIdx = 0 To UBound(apSearchMasterTbl, 2)
		    xKigyoCd = CLng(apSearchMasterTbl(0, xIdx))
			xMasterCd = CLng(apSearchMasterTbl(1, xIdx))
			xMasterNm = apSearchMasterTbl(2, xIdx)
			
			xCodeContent = "<a href=""javascript:asjChoiceMaster(" & xKigyoCd & ", " & xMasterCd & ");"">" & xMasterCd & "</a>"
			xNameContent = "<a href=""javascript:asjChoiceMaster(" & xKigyoCd & ", " & xMasterCd & ");"">" & xMasterNm & "</a>"			
%>
		<tr>
			<td class="sub_cell_field cell_right"><% = xCodeContent %></td>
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
%>