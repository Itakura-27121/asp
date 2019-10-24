<!-- sub_last_number -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: sub_last_number.asp
'*	版数			: 001
'*	機能概要		: 最終番号検索画面の検索結果画面を作成
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xKigyoCdBreak
Dim xKigyoCd
Dim xKigyoNm
Dim xTenpoCd
Dim xTenpoNm
Dim xKigyoShainMax
Dim xKigyoPAMax
Dim xTenpoShainMax
Dim xTenpoPAMax
%>
<div style="text-align:left;">
	<div id="last_number_div_title" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div id="last_number_title" style="float: left;">最終番号検索結果</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
	</div>
	<table width="400px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_detail" style="margin: 10px 0 0 15px;">
	<tr>
		<td width="80px" class="sub_cell_header cell_center" nowrap>従業員</td>
		<td class="sub_cell_header cell_center" nowrap>最　終　Ｃ　Ｄ</td>
	</tr>
	</table>
	<div style="width: 417px; height:170px; overflow:auto; padding:0px; margin-left:15px; text-align:left;">
		<table width="400px" class="tbl_radius tbl_shadow tbl_border" style="margin:0px;">
<%
	xIdx = LBound(apLastNumberTbl, 2)
	xIdx2 = 0
	Do While xIdx <= UBound(apLastNumberTbl, 2)
		xKigyoCd = CLng(apLastNumberTbl(0, xIdx))
		xKigyoNm = CStr(apLastNumberTbl(1, xIdx))
		xKigyoShainMax = cfSetSpace(apLastNumberTbl(2, xIdx))
		xKigyoPAMax    = cfSetSpace(apLastNumberTbl(3, xIdx))
		xTenpoCd = CLng(apLastNumberTbl(4, xIdx))
		xTenpoNm = CStr(apLastNumberTbl(5, xIdx))
		xTenpoShainMax = cfSetSpace(apLastNumberTbl(6, xIdx))
		xTenpoPAMax    = cfSetSpace(apLastNumberTbl(7, xIdx))
%>
		<%	If SESSION("PROCID") = "TMF611" Then %>
		<tr>
			<td class="sub_cell_header sub_cell_header2 cell_left" nowrap>
				<label id="lblLastNumberKigyoCd<% = xIdx2 %>"><% = xKigyoCd %></label>
			</td>
			<td class="sub_cell_header sub_cell_header2 cell_left">
				<label id="lblLastNumberKigyoNm<% = xIdx2 %>"><% = xKigyoNm %></label>
			</td>
		</tr>
		<%	End If %>
		<tr>
			<td width="80px" class="sub_cell_field cell_left" nowrap>
				社員
			</td>
			<td class="sub_cell_field cell_right" nowrap>
				<label id="lblLastNumberKigyoShain<% = xIdx2 %>"><% = xKigyoShainMax %></label>
			</td>
		</tr>
		<tr>
			<td class="sub_cell_field cell_left" nowrap>
				ＰＡ
			</td>
			<td class="sub_cell_field cell_right" nowrap>
				<label id="lblLastNumberKigyoPA<% = xIdx2 %>"><% = xKigyoPAMax %></label>
			</td>
		</tr>
		<tr>
			<td class="sub_cell_header sub_cell_header3 cell_left" colspan="2" nowrap>
				<%	If apintTenpoKbn = 1 Then %>
				<select id="selLastNumberTenpo<% = xIdx2 %>" size="1" class="sel_100per"
				 onchange="asjOnchangeLastNumberTenpo(<% = xIdx2 %>)">
					<%	Do While xKigyoCd = CLng(apLastNumberTbl(0, xIdx)) %>
					<option value="<% = apLastNumberTbl(6, xIdx) %>,<% = apLastNumberTbl(7, xIdx) %>"><% = CStr(apLastNumberTbl(5, xIdx)) %></option>
					<%
						xIdx = xIdx + 1
						If xIdx > UBound(apLastNumberTbl, 2) Then
							Exit Do
						End If
						Loop
					%>
				</select>
				<%
					Else
						Response.Write xTenpoNm
						xIdx = xIdx + 1
					End If
				%>
			</td>
		</tr>
		<tr>
			<td class="sub_cell_field cell_left" nowrap>
				店舗社員
			</td>
			<td class="sub_cell_field cell_right" nowrap>
				<label id="lblLastNumberTenpoShain<% = xIdx2 %>"><% = xTenpoShainMax %></label>
			</td>
		</tr>
		<tr>
			<td class="sub_cell_field cell_left" nowrap>
				店舗ＰＡ
			</td>
			<td class="sub_cell_field cell_right" nowrap>
				<label id="lblLastNumberTenpoPA<% = xIdx2 %>"><% = xTenpoPAMax %></label>
			</td>
		</tr>
<%
		xIdx2 = xIdx2+ 1
	Loop
%>
		</table>
	</div>
</div>
