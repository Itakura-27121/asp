<!-- commonset_view.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************

Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名	: commonset_view.asp
'*	機能概要	: 備考入力画面表示
'*	備考		: 
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Const P_CON_SUB_TITLE = "備考入力"
	
%>
<form name="frmComment" onsubmit="return false" target="_self">
  
    <div class="common_search_div_title">
    	<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
    	<div style="float:left;"><%= P_CON_SUB_TITLE%></div>
    	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="img_right img_button btnSubClose">
    </div>
	<br>
	<%
	if apstrMessage <> "" then
		Call asMake_MessageHtml(apstrMessage)
		Response.End()
	end if
	%>
	<div id="idCommentSet">
		<table class="tbl_radius" align="center">
			<tr>
				<td>
					<textarea id="txtComment" name="txtComment" class="CommentLineBreak" maxlength="400" cols="73" rows="10"><%= apstrComment %></textarea>
				</td>
			</tr>
		</table>
		<table width="100%">
			<tr>
				<td>
					<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="imgSubUpdate" alt="更新" class="img_right img_button">
					<img src="<% = G_CON_IMG_BTN_SUB_DELETE %>" id="imgSubDelete" alt="削除" class="img_right img_button">
				</td>
			</tr>
		</table>
	</div>

	<%'Ajax待ち画像%>
	<div id="idAjaxWaitGif_comment" style="position:absolute; top:100px; left:175px; display:none;">
		<table class="tbl_radius tbl_border" align="center">
		<tr><td style="padding:10px; background: white;">
			<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
		</td></tr>
		</table>
	</div>	
	
	<%'--- hidden項目作成 %>
	<input type="hidden" id="hidLinkItems"	value="<%= Request("hidLinkItems") %>">
	<input type="hidden" id="hidRowIndex"	value="<%= Request("hidRowIndex") %>">
	
	<%'--- セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
	%>	
</form>
