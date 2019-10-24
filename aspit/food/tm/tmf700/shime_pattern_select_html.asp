<!-- shime_pattern_select_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_ShimePattern()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ShimePattern()
'*  機能概要    : 明細検索結果画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************

	Dim xIdx
	Dim xMeisaiIdx
	
%>
	<table class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td class="common_search_cell_header cell_center">
				初期反映締設定パターン
			</td>
			<td class="cell_center" width="200px">
				<select id="idSelShimeSetteiHojoPattern" class="sel_100per">
					<option value=""></option>
					<%if apintShimeSetteiHojoPatternCount > 0 then%>
				        <% For xMeisaiIdx = 0 To UBound(aparrShimeSetteiHojoPatternData,2) %>
							<option value="<% = aparrShimeSetteiHojoPatternData(0,xMeisaiIdx) %>"><% = aparrShimeSetteiHojoPatternData(1,xMeisaiIdx) %></option>
				        <% Next %>
				    <%end if%>
				</select>
					<%if apintShimeSetteiHojoPatternCount > 0 then%>
				        <% For xMeisaiIdx = 0 To UBound(aparrShimeSetteiHojoPatternData,2) %>
					        <% For xIdx = 0 To 6 %>
					        	<input type="hidden" id="hidSelShimePatternHachubi_<%=xMeisaiIdx%>_<%=xIdx%>" value="<%=aparrShimeSetteiHojoPatternData(2 + cint(xIdx),xMeisaiIdx)%>">
				        	<% Next %>
					        <% For xIdx = 0 To 6 %>
					        	<input type="hidden" id="hidSelShimePatternShimeJikan_<%=xMeisaiIdx%>_<%=xIdx%>" value="<%=aparrShimeSetteiHojoPatternData(9 + cint(xIdx),xMeisaiIdx)%>">
				        	<% Next %>
				        	<input type="hidden" id="hidRdoShimePatternSyukujituSettei_<%=xMeisaiIdx%>" value="<%=aparrShimeSetteiHojoPatternData(16,xMeisaiIdx)%>">
				        <% Next %>
				    <%end if%>
			</td>
			<td>
				&nbsp;
			</td>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_CONFIG %>" id="imgShimePatternRegist" class="img_button"  onclick="afOpenShimeSetteiHojoPatternLayer()"/>
			</td>
		</tr>
	</table>
<%
end sub
%>