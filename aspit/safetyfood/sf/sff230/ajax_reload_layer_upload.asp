<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_reload_layer_upload.asp
'*  機能概要	: アップロードレイヤーの再読込み
'*  備考		:
'*  更新履歴	: Rev 12.11.6 新規作成 by 神田
'************************************************************************

	'--------------------------------------------------------
	' HTML作成http://localhost/aspit/food/common_t/images/portal/ico_ssm_prvw_on.gif
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<form name="frmUpload" target="ifraUpload" method="POST" enctype="multipart/form-data" action="../sff230/ajax_reload_upload_exe.asp" onsubmit="return false;">
	<table width="100%" style="margin-top:10px;">
	<tr>
		<td class="cell_center" width="*">
			<input type="file" id="idUploadFile" name="filUploadFile" style="width:100%" alt="参照">
		</td>
		<td class="cell_left" width="25%">
			<img id="imgUploadSend" src="<%= G_CON_IMG_BTN_SUB_TRANSMIT%>" alt="送信" class="img_button"
			 onclick="asClickUploadButton();">
		</td>
	</tr>
	<tr>
		<td colspan=2 class="cell_left">
			CSV編集ｴｸｾﾙ Ver13_12_26 対応
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase" value="1">
</form>
