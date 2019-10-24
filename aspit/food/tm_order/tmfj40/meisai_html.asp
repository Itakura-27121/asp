<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
	Dim xIdx
	Dim xMaxCount			'データ表示件数
		xMaxCount = apintMaxCount
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:500px">
<form name="frmKensaku" id="idFrmKensaku">
<table width="100%">
<tr><td>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="150px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="common_search_cell_header">
			表示件数
		</td>
		<td class="cell_left cell_field">
			<select id="sel_MaxCount" name="sel_MaxCount" class="selNum4">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>

	<tr>
		<td class="common_search_cell_header">
			コード
		</td>
		<td class="cell_field">
			<span style="width:60px;">
				<input type="text" name="txtKaomokuCode_From" id="txtHaisouPatternCode_From" value="" maxlength="4" class="txtNum6" style="ime-mode:disabled;">
			</span>
			<span style="vertical-align: top;">
				&nbsp;～&nbsp;
				<input type="text" name="txtKaomokuCode_To"   id="txtHaisouPatternCode_To"   value="" maxlength="4" class="txtNum6" style="ime-mode:disabled;">
			</span>
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header">
			名称
		</td>
		<td class="cell_field">
			＊&nbsp;<input type="text" id="txtHaisouPatternName" name="txtHaisouPatternName" value="" maxlength="20" style="width:200px;" />&nbsp;＊
		</td>
	</tr>
	</table>
</td>
</tr>
<tr>
<td>
	<table align="right">
		<tr>
			<td>		
			<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="asjClearSubWin();" />
			</td>
		</tr>
	</table>
</td>
</tr>
</table>
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
</form>
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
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
<div id="idMeisaiTestLayer" class="PopupWrapper" style="width: 550px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1_ta">
		<div class="divTitleBox2 divTitleBox2_ta">
			<div class="divTitleBox3">配送パターン</div>
		</div>
	</div>
	<div id="idMeisaiTestLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%
End Sub
%>
