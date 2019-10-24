<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
	Dim xIdx
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
If apblnConst_DebugMode Then
%>
【prototype】▼情報表示部DIV▼<br>
<div id="divInfo" style="height:auto; width:600px; padding:10px;">
	<table>
	<colgroup>
		<col width="90px" />
		<col width="120px" />
		<col width="100px" />
		<col width="200px" />
	</colgroup>
	<tr>
		<td>利用者区分</td>
		<td>
			<% = afGetComTypeConstName() %>
		</td>
		<td>ログオン企業CD</td>
		<td>
			<% = aplngLogonKigyoCd %>
		</td>
	</tr>
	<tr>
		<td>FC区分</td>
		<td>
			<% = afGetFcModeName() %>
		</td>
		<td>ログオンユーザ</td>
		<td>
			<% = apstrLogonUserId %>
		</td>
	</tr>
	</table>
</div>
<%
End If
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:700px">
	<table width="100%" class="tbl_radius tbl_shadow">
	<colgroup>
		<col width="120px">
		<col width="200px">
		<col width="100px">
		<col width="*">
	</colgroup>
    <tr>
        <td class="cell_header cell_center" colspan="4">
            表示条件
        </td>
    </tr>
	<tr>
		<td class="cell_header">
			表示件数
		</td>
		<td class="cell_field">
			<select id="intDisplayCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
		<td class="cell_header">
			表示順
		</td>
		<td class="cell_field">
            <input type="radio" name="nameSort" id="idSort_<%=P_CON_SORT_DESC%>" value="<%=P_CON_SORT_DESC%>"<%=cfCompareToChecked(apintSort, P_CON_SORT_DESC)%>/>
            <label for="idSort_<%=P_CON_SORT_DESC%>">実行日時降順</label>
            <input type="radio" name="nameSort" id="idSort_<%=P_CON_SORT_ASC%>" value="<%=P_CON_SORT_ASC%>"<%=cfCompareToChecked(apintSort, P_CON_SORT_ASC)%>/>
            <label for="idSort_<%=P_CON_SORT_ASC%>">実行日時昇順</label>
		</td>
	</tr>
    <tr>
        <td height='10px'></td>
	</tr>
    <tr>
        <td class="cell_header cell_center" colspan="4">
            絞込条件
        </td>
    </tr>
	<tr>
		<td class="cell_header">
			対象期間
		</td>
		<td class="cell_field" colspan="3">
            <%If CStr(Session("ComType")) = CON_ASPIT Then%>
                <input type="text" id="dateTaishoKikanFrom_Y" class="txtNum4" value="<%=P_CON_MAX_YEAR%>"/>
            <%Else%>
			    <select id="dateTaishoKikanFrom_Y" class="selNum4" aspitdate="true">
				    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTaishoKikanFrom), NULL) %>
			    </select>
            <%End If%>
            年
			<select id="dateTaishoKikanFrom_M" class="selNum2" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTaishoKikanFrom), NULL) %>
			</select>月
			<select id="dateTaishoKikanFrom_D" class="selNum2" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateTaishoKikanFrom), NULL) %>
			</select>日
			<span id="dateTaishoKikanFrom_W">　</span>
			<img name="imgUpdateDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" title="カレンダーを表示します" />
			　～　
            <%If CStr(Session("ComType")) = CON_ASPIT Then%>
                <input type="text" id="dateTaishoKikanTo_Y" class="txtNum4" value="<%=P_CON_MAX_YEAR%>" />
            <%Else%>
			    <select id="dateTaishoKikanTo_Y" class="selNum4" aspitdate="true">
				    <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTaishoKikanTo), NULL) %>
			    </select>
            <%End If%>
            年
			<select id="dateTaishoKikanTo_M" class="selNum2" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTaishoKikanTo), NULL) %>
			</select>月
			<select id="dateTaishoKikanTo_D" class="selNum2" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateTaishoKikanTo), NULL) %>
			</select>日
			<span id="dateTaishoKikanTo_W">　</span>
			<img name="imgUpdateDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダーを表示します" title="カレンダーを表示します" />
		</td>
	</tr>
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button img_right" style="margin-top: 10px;" alt="入力リセット" title="入力リセット" />
	
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</div>
</form>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message

'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idMeisaiTestLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser" id="idCloseLayer">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">アップロード</div>
		</div>
	</div>
	<div id="idMeisaiTestLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<div id='divDummy'>
</div>
<%
End Sub
%>
