<!-- title.asp -->

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.10.5 新規作成 by 高木
'************************************************************************

Dim xWidth

	if apintDispMode = 0 then
		xWidth = "820px"
	else
		xWidth = "520px"
	end if

%>
<div class="divTitleBox1 divTitleBox1_th">
	<div class="divTitleBox2 divTitleBox2_th">
		<table width="<%= xWidth %>">
		<tr>
			<td>
			<%	if apintDispMode = 0 then %>
				<div class="divTitleBox3"><%= P_CON_TITLE %></div>
			<%	else %>
				<div class="divTitleBox3"><%= P_CON_TITLE_HASU %></div>
			<%	end if %>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>" id="idSearchLayer" name="imgSearchLayer" class="img_button" 
				     alt="出力条件を非表示にします">
			</td>
		</tr>
		</table>
	</div>
</div>
