<!-- kensaku.asp Rev 11.6.9 -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'************************************************************************
'*	ファイル名　: kensaku.asp
'*  機能概要　　: 検索画面を表示
'*  備考　　　　:
'*  更新履歴　　: Rev11.6.9 新規作成 by oisi
'************************************************************************

Sub asMakeHtml_Kensaku()
%>
<div id="divKensaku" class="PopupWrapper divKensaku common_search_background" style="width:650px;">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">営業所検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="img_right img_button btnSubClose">
	</div>
	<div id="divKensakuJouken" class="Kensaku">
		<table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth" style="width:90%;">
			<tr>
				<td class="sub_cell_header cell_center" colspan="4">検索条件</td>
			</tr>
			<tr>
				<td class="sub_cell_header">表示件数</td>
				<td class="sub_cell_field">
					<select class="selNum2" id="selDisplayCount">
						<option value="5">5</option>
						<option value="10">10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>
				</td>
			</tr>
			<tr>
				<td class="sub_cell_header">営業所CD</td>
				<td class="sub_cell_field" colspan="3">
				    <input type="text" class="txtNum4 ClearTarget" id="txtEigyoshoCode_From" name="txtEigyoshoCode_From" value="" maxlength="3">～
				    <input type="text" class="txtNum4 ClearTarget txtDisabled" id="txtEigyoshoCode_To" name="txtEigyoshoCode_To" value="" maxlength="3" disabled>
					<input type="radio" class="Search_Condition_rdo_Code" name="rdoEigyoshoCode" id="rdoEigyoshoCode_1" value="1" checked>
					<label for="rdoEigyoshoCode_1">値指定</label>
					<input type="radio" class="Search_Condition_rdo_Code" name="rdoEigyoshoCode" id="rdoEigyoshoCode_2" value="2">
					<label for="rdoEigyoshoCode_2">範囲指定</label>
				</td>
			</tr>
			<tr>
				<td class="sub_cell_header">営業所名</td>
				<td class="sub_cell_field" colspan="3">
				    <input type="text" class="txt_left ClearTarget" id="txtEigyoshoName" name="txtEigyoshoName" value="" maxlength="50">
					<input type="radio" name="rdoEigyoshoName" id="rdoEigyoshoName_1" value="1" checked>
					<label for="rdoEigyoshoName_1">曖昧</label>
					<input type="radio" name="rdoEigyoshoName" id="rdoEigyoshoName_2" value="2">
					<label for="rdoEigyoshoName_2">完全一致</label>
					<input type="radio" name="rdoEigyoshoName" id="rdoEigyoshoName_3" value="3">
					<label for="rdoEigyoshoName_3">前方一致</label>
					<input type="radio" name="rdoEigyoshoName" id="rdoEigyoshoName_4" value="4">
					<label for="rdoEigyoshoName_4">後方一致</label>
				</td>
			</tr>
			<tr>
				<td class="sub_cell_header">メール送信設定</td>
				<td class="sub_cell_field" colspan="3">
					<input type="radio" name="rdoSendMailConfig" id="rdoSendMailConfig_1" value="1">
					<label for="rdoSendMailConfig_1">選択済</label>
					<input type="radio" name="rdoSendMailConfig" id="rdoSendMailConfig_2" value="2">
					<label for="rdoSendMailConfig_2">未選択</label>
					<input type="radio" name="rdoSendMailConfig" id="rdoSendMailConfig_3" value="3" checked>
					<label for="rdoSendMailConfig_3">全て</label>
				</td>
			</tr>
		</table>
		<table class="tbl_radius tbl_shadow common_search_tbl_margin tablewidth" width="90%">
			<tr>
				<td width="50%" align="center">
					<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button">
					<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button">
				</td>
			</tr>
		</table>
	</div>
	<div id="divKensakuKekka" class="Kensaku" style="width:90%;">
	    <div id="KensakuKekka">
	    </div>
	</div>
	<%
	'待ち画像
	Call csCommonAjaxWaitHtml()
	%>
</div>
<%
End Sub
%>
