<!-- Rev13.10.07 layer_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<%
Sub asCreateHtml_MenuSearchLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_MenuSearchLayer()
'*  機能概要	: レイヤーのHTMLを出力する(メニュー検索)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev13.10.07 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xIdx

	Dim xSecond
%>
<div id="idMenuSearchLayer" class="PopupWrapper">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3" id="Div2">メニュー検索</div>
		</div>
	</div>
	<div id="idMenuSearchLayerMessage"></div>
<div id="divMenuSearchBox">
	<br>
	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
    <tr>
        <td class="sub_cell_header cell_center">検索条件</td>
    </tr>
</table>

<table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class="cell_header" width="20%">表示件数</td>
        <td class="cell_field"  width="*">
            <select id="idSelMenuKensu" name="selMenuKensu" class="selNum4">
				    <% For xIdx = 5 To 25 Step 5 %>
					    <option value="<%= xIdx %>" <%= cfCompareToSelected(xIdx, apintSelKensu) %>><%= xIdx %></option>
				    <% Next %>
					<option value="50"	<%= cfCompareToSelected(50, apintSelKensu) %>>50</option>
					<option value="100"	<%= cfCompareToSelected(100, apintSelKensu) %>>100</option>
			</select>&nbsp;件
		</td>
    </tr>
    <tr>
		<td class="cell_header">
			メニューコード
		</td>
		<td class="cell_field">
			<div style="width:150px;" class="left">
				<textarea name="txtMenuSearchCode" id="txtMenuSearchCode" rows="3" style="display:none;width:140px; ime-mode:disabled;"></textarea>
				<input type="text" name="txtMenuSearchCode_From" id="txtMenuSearchCode_From" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			</div>
			<div style="vertical-align: top;" class="left">
				&nbsp;～&nbsp;
				<input type="text" name="txtMenuSearchCode_To" id="txtMenuSearchCode_To" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			</div>
				
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" 		name="rdoMenuSearch" id="rdoMenuSearch_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" checked	><label for="rdoMenuSearch_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>"		>値指定</label>
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 	name="rdoMenuSearch" id="rdoMenuSearch_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		><label for="rdoMenuSearch_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		>複数指定</label>
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" name="rdoMenuSearch" id="rdoMenuSearch_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" 	><label for="rdoMenuSearch_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>"	>前方一致</label>
			<input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		name="rdoMenuSearch" id="rdoMenuSearch_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 			><label for="rdoMenuSearch_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		>範囲指定</label>
		</td>
    </tr>
    <tr>
		<td class="cell_header">
			メニュー名称
		</td>
		<td class="cell_field">
			＊&nbsp;<input type="text" id="txtMenuNm" name="txtMenuNm" value="" maxlength="50" style="width:300px;" />&nbsp;＊
		</td>
    </tr>
	<input type="hidden" id="idSearchMenuCD_From" value="" />
	<input type="hidden" id="idSearchMenuCD_To" value="" />
	<input type="hidden" id="idSearchMenuCDKubun" value="" />
	<input type="hidden" id="idSearchMenuName" value="" />
	<input type="hidden" id="idSearchMenuKensu" value="" />
</table>
<br>
<%'コマンドボタン部%>
	<div id="Div1" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="right">
				
			</td>
			<td width="50%" align="right">
			    <img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" name="MenuSearchClear" class="img_button" id="idMenuSearchClear" alt="クリア" />
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" name="MenuSearch" id="idMenuSearch" alt="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>	
	<div id="idMenuSearchLayerMeisai"></div>
</div>
<form name="frmMenuSearch" target="_self" method="POST" action="../tgf430/file_download.asp">

</form>
<%
End Sub
%>
<%
Sub asCreateHtml_SyokuzaibetuHyoujiLayer()
'************************************************************************
'*  関数名		: Sub asCreateHtml_SyokuzaibetuHyoujiLayer()
'*  機能概要	: レイヤーのHTMLを出力する(食材別表示)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev13.10.07 新規作成 by 成尾
'************************************************************************
%>
<div id="idSyokuzaibetuHyouji" class="PopupWrapper" style="width: 900px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser" style="float:right;">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3 SyokuzaibetuHyoujiTitle" id="Div3"></div>
		</div>
	</div>
	<br>
	<div id="idSyokuzaibetuHyoujiLayerMessage"></div>
	<div id="idSyokuzaibetuHyoujiLayerMeisai"></div>
	
</div>
<form name="frmSyokuzaibetuHyouji" target="_self" method="POST" action="../tgf430/file_download.asp">

</form>
<%
End Sub
%>