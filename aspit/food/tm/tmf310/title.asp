<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'表示タイトル設定
Dim apstrTitle_Title
Select Case apintRecipePhase
	Case P_CON_SHORI_MODE_MENU
		apstrTitle_Title = "メニューレシピマスタ"
	Case P_CON_SHORI_MODE_HANSEIHIN
		apstrTitle_Title = "半製品レシピマスタ"
End Select

'検索条件表示切替ボタンの有無
Dim apblnTitle_ButtonFlag

%>



<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="90%" style="min-width: 580px">
		<tr>
			<td nowrap>
				<div class="divTitleBox3"><%= apstrTitle_Title%></div>
			</td>
			<td style="padding-left: 3px;">
				<span id="idGuidanceLink" class="forLinkText"></span>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right" onclick="asChangeKensakuDisplay();">
			</td>
		</tr>
		</table>
	</div>
</div>
