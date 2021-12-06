<!-- hatyu_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Hatyu()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Hatyu()
'*  機能概要    : 発注入力項目制御設定画面のHTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 16.7.21  No.16_026 レスポンス対応（前週実績）by 藤本
'*              : Rev 21.12.6  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No36 by 吉村
'************************************************************************
Dim xIdx
Dim xintTekiyouFlug
xintTekiyouFlug = 0
%>
<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>
<%
'--------------------------------------------------
' 明細部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto; width:950px" name="divMeisai">

	<table width="500px" style="float:left;">
	<tr><td>
		<b>■表示可能項目</b>
	</td></tr>
	<tr><td>
		<img class="img_right img_button" name="imgBtnAddAll"	alt="全て追加"		src="<% = G_CON_IMG_BTN_SUB_ADD_ALL	 %>">
	</td></tr>
	<tr><td>
		<table width="500px" class="tbl_radius tbl_shadow tbl_border">
		<colgroup>
			<col width="50px">
			<col width="200px">
			<col width="70px">
			<col width="70px">
			<col width="70px">
		</colgroup>

		<tr>
			<td class="common_search_cell_header cell_center">
				表示順
			</td>
			<td class="common_search_cell_header cell_center">
				項目
			</td>
			<td class="common_search_cell_header cell_center">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_HyojunHyoujiItem')">
					標準表示<br>
					項目
				</span>	
			</td>
			<td class="common_search_cell_header cell_center">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HK_SentakuHissuItem')">
					選択必須<br>
					項目
				</span>
			</td>
			<td class="common_search_cell_header cell_center">
				選択
			</td>
		</tr>
		<%
	for xIdx = 0 to ubound(aparrHyojiKanouList, 2)%>
	
		<tbody id = "idSentakuGyo_<%=aparrHyojiKanouList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx)%>">
		<tr>
			<td class="cell_field cell_right cell_hyoujijun" id="idinthyoujijun_<%=aparrHyojiKanouList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx)%>">
				<label><%=xIdx + 1%></label>
			</td>
			<td class="cell_field cell_left">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, '<%=aparrHyojiKanouList(P_CON_HYOJIKANOU_HYOJI_LIST,xIdx)%>')">
					<%=aparrHyojiKanouList(P_CON_HYOJIKANOU_HYOJI_NAME,xIdx)%>
					<% If CLng(aparrHyojiKanouList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx)) = P_CON_HYOJIKANOU_KOUMOKU_ID_ZENSYU_JISSEKI Then%>
						<img src="<% = G_CON_IMG_ICON_CONSTRUCTION %>" class="img_construction" />
					<% End If %>
				</span>
			</td>
			<td class="cell_field cell_center cell_sakujo">
				<%If cint(aparrHyojiKanouList(P_CON_HYOJIKANOU_HYOJUN,xIdx)) = 1 Then%>
					●
				<%End If%>
			</td>
			<td class="cell_field cell_center cell_sakujo">
				<%If cint(aparrHyojiKanouList(P_CON_HYOJIKANOU_HISSU,xIdx)) = 1 Then%>
					○
				<%End If%>
			</td>
			<td class="cell_field cell_center cell_Senteku">
				<%'apCheckFlug:0→標準発注項目(仕様書(4))、apCheckFlug:1→個別に設定した表示項目設定あり(仕様書(3))
				If (apCheckFlug = 1 and cint(aparrHyojiKanouList(P_CON_HYOJIKANOU_TUIKA,xIdx)) = 1 ) Or (apCheckFlug = 0 and cint(aparrHyojiKanouList(P_CON_HYOJIKANOU_HYOJUN,xIdx)) = 1) Then%>
					<img 	class="img_button" name="imgBtnSubAdd"	alt="追加" id="idBtnSubAdd_<% = aparrHyojiKanouList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>" 
							value="<% = aparrHyojiKanouList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>" src="<% = G_CON_IMG_BTN_SUB_ADD%>"  style="display:none;vertical-align: middle;" >
					<label  name="textBtnSubAdd" id="idTextSubAdd_<% = aparrHyojiKanouList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>">済</label>
				<%Else%>
					<img 	class="img_button" name="imgBtnSubAdd"	alt="追加" id="idBtnSubAdd_<% = aparrHyojiKanouList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>" 
							value="<% = aparrHyojiKanouList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>" src="<% = G_CON_IMG_BTN_SUB_ADD%>" style="vertical-align: middle;">
					<label  name="textBtnSubAdd" id="idTextSubAdd_<% = aparrHyojiKanouList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>" style="display:none;" >済</label>
				<%End If%>
			</td>
		</tr>
		</tbody>
			<input type="hidden" id="hidKanouCount" value="<% = ubound(aparrHyojiKanouList, 2) %>"  />
			<input type="hidden" id="hidKanouCount_<%= xIdx %>" value="<% = aparrHyojiKanouList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>"  />
			<input type="hidden" id="hidKanouHyojun_<%= xIdx %>" value="<% = aparrHyojiKanouList(P_CON_HYOJIKANOU_HYOJUN,xIdx)%>">
			<input type="hidden" id="hidKanouHissu_<%= xIdx %>" value="<% = aparrHyojiKanouList(P_CON_HYOJIKANOU_HISSU,xIdx)%>">

	<%Next%>

		</table>
	</td></tr>
	<tr><td>
		<img class="img_right img_button" name="imgBtnAddAll"	alt="全て追加"		src="<% = G_CON_IMG_BTN_SUB_ADD_ALL	 %>">
	</td></tr>
	<tr><td class="cell_left">
		<%If cint(aparrHatyuList(P_CON_FIRST_DATA,P_CON_FIRST_DATA)) = 1 Then%>
		<b style="color:red"><br>※全部門発注を行う場合は、表示項目は固定となります。</b>
		<%End If%>
	</td></tr>
	</table>


	<table width="400px" style="float:right;">
		<colgroup>
			<col width="360px">
			<col width="40px">
		</colgroup>
	<tr><td colspan="2">
		<b>■表示項目</b>
	</td></tr>
	<tr><td>
		<%If apCheckFlug = 1 Then%>
			<img class="img_left img_button" name="imgBtnHyojunKoumoku"	alt="標準表示項目に戻す"	src="<% = P_CON_IMG_CMD_STANDARD_ITEM%>">
			<img class="img_left img_button" name="imgBtnDokujiKoumoku"	alt="表示項目設定を行う"		src="<% = P_CON_IMG_CMD_ITEM_SETTING%>"  style="display:none;">
			<img class="img_right img_button" name="imgBtnRemoveAll"	alt="全て解除"		src="<% = G_CON_IMG_BTN_SUB_RELEASE_ALL	 %>">
			<b style="color:red" id="aspit_hyouji" style="display:none;">&emsp;&emsp;※ASPITでの標準項目です。</b>
		<%Else%>
			<img class="img_left img_button" name="imgBtnHyojunKoumoku"	alt="標準表示項目に戻す"	src="<% = P_CON_IMG_CMD_STANDARD_ITEM%>"  style="display:none;">
			<img class="img_left img_button" name="imgBtnDokujiKoumoku"	alt="表示項目設定を行う"		src="<% = P_CON_IMG_CMD_ITEM_SETTING%>">
			<img class="img_right img_button" name="imgBtnRemoveAll"	alt="全て解除"		src="<% = G_CON_IMG_BTN_SUB_RELEASE_ALL	 %>"   style="display:none;">
			<b style="color:red" id="aspit_hyouji">&emsp;&emsp;※ASPITでの標準項目です。</b>
		<%End If%>
	</td><td>&nbsp;</td></tr>
	<tr><td>
		<table width="360px" class="tbl_radius tbl_shadow tbl_border" name="right_table">
		<colgroup>
			<col width="50px">
			<col width="200px">
			<col width="70px">
		</colgroup>
		
		<tr>
			<td class="common_search_cell_header cell_center">
				表示順
			</td>
			<td class="common_search_cell_header cell_center">
				項目
			</td>
			<td class="common_search_cell_header cell_center">
				選択
			</td>
		</tr>
		
		<tbody  id="tbodyHyojiKoumoku">
		<%If aparrHyojiListCnt > 0 Then   'M_企業別発注表示項目設定がない AND 標準表示項目が設定されていないときは通らない
		%>
		<%
		for xIdx = 0 to ubound(aparrHyojiList, 2)%>
		<tr   id = "idSentakuRetu_<%=aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx)%>">
			<%If Not(apstrTekiyouFlug) And cint(aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx)) = P_CON_KOUMOKU_ID_TEKIYO Then
				xintTekiyouFlug = 1%>
				<td class="cell_field_gray cell_right" id="idHyoujijun_<%=aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx)%>">
				<%=xIdx + 1%>
				<input type="hidden" id="txtHyojiNum_<% = aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>" name="txtHyojiNum" value="<%=xIdx + 1%>">
			<%ElseIf apCheckFlug = 0  Then%>
				<td class="cell_field cell_right" id="idHyoujijun_<%=aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx)%>">
				<label id="txtHyojiNum_<% = aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>" name="txtHyojiNum"><%=xIdx + 1%></label>
			<%Else%>
				<td class="cell_field cell_center" id="idHyoujijun_<%=aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx)%>">
				<input type="text" id="txtHyojiNum_<% = aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>" name="txtHyojiNum" value="<%=Clng(aparrHyojiList(P_CON_HYOJIKANOU_HYOJI_NUM,xIdx)) * 10%>" maxlength="3" class="txtNum6" />
			<%End If%>
			</td>
			
			<%If Not(apstrTekiyouFlug) And cint(aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx)) = P_CON_KOUMOKU_ID_TEKIYO Then%>
				<td class="cell_field_gray cell_left">
			<%Else%>
				<td class="cell_field cell_left">
			<%End If%>
			
			<%=aparrHyojiList(P_CON_HYOJIKANOU_HYOJI_NAME,xIdx)%>
			</td>
			
			<%If Not(apstrTekiyouFlug) And cint(aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx)) = P_CON_KOUMOKU_ID_TEKIYO Then%>
				<td class="cell_field_gray cell_center">
					<input type="hidden" id="hidTekiyou_Gray" value="<% = aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>">
			<%Else%>
				<td class="cell_field cell_center">
			<%End If%>
			<img class="img_center img_button" name="imgBtnSubRemove"	alt="解除" value="<% = aparrHyojiList(P_CON_HYOJIKANOU_KOUMOKU_ID,xIdx) %>"	src="<% = G_CON_IMG_BTN_SUB_REMOVE%>"
			<%If apCheckFlug <> 1 Then%>style="display:none;" <%Else%> style="vertical-align: middle;" <%End If%>>
			
			</td>
		</tr>
		<%Next%>
		<%End If%>
		</tbody>
		</table>

	</td></tr>
	<tr><td>
		<img class="img_right img_button" name="imgBtnRemoveAll"	alt="全て解除"		src="<% = G_CON_IMG_BTN_SUB_RELEASE_ALL %>" 
		<%If apCheckFlug <> 1 Then%>style="display:none;" <%End If%>>
		<input type="hidden" id="hidHyoji_Num" value="1"  />
	</td><td>&nbsp;</td></tr>
	<tr><td class="cell_left" colspan="2">
		<%If xintTekiyouFlug = 1 Then %>
			<b style="color:red" class="cell_gray_tekiyou"><br>※グレー表記の項目は、発注入力画面では表示不可の項目です。</b>
		<%End If
		%>
	</td></tr>
	</table>
	<input type="hidden" id="hidHyojiListCnt" value="<% = aparrHyojiListCnt %>"  />
</div>
<%
End Sub
%>




