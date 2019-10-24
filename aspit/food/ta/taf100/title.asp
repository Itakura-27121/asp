<!-- Rex 11.6.2 title.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名　: title.asp
'*  機能概要　　: タイトル表示
'*  備考　　　　:
'*  更新履歴　	: Rev 11.6.2 新規作成　by takaki
'************************************************************************

Dim xImgClass

%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
	    <table width="100%;">
		<tr>
			<td nowrap>
			<div class="divTitleBox3">売上入力</div>
			</td>
		    <% If apintErrCd <= 10 and apstrViewFlg <> 1 and apintKensakuBtnOn <> 1 Then %>
		        <td align="left">
			        <img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="imgSearchLayer" name="imgSearchLayer"
			        alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right"
			        onclick="asChangeKensakuDisplay();">
		        </td>
	    	<% Else %>
		        <td align="left">
			        <img src="<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>" id="imgSearchLayer" name="imgSearchLayer"
			        alt="出力条件を表示にします" style="cursor:pointer;" class="img_button img_right"
			        onclick="asChangeKensakuDisplay();">
		        </td>
	    	<% End If %>
		</tr>
		</table>
	</div>
</div>
