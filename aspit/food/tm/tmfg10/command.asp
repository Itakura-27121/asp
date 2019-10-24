<!-- command.asp Rev 11.6.9 -->

<%
Sub asMakeHtml_Command()
%>
<div class="divImageBox">
	<%'【左側】%>
	<!--再検索ボタン-->
	<a href="#"><img src="<%=G_CON_IMG_CMD_SEARCH_AGAIN%>" id="imgSearchAgain" name="imgSearchAgain" alt="再検索" border="0" class="img_button img_left"></a>
	<%'【右側】%>
	<%Call csCommonCommandButton(P_CON_TITLE, Trim(Cstr(Request("hidStartMode"))),0)%>
	<!--削除ボタン-->
	<a href="#"><img src="<%=G_CON_IMG_CMD_DELETE%>" id="imgDelete" name="imgDelete" alt="削除" border="0" class="img_button img_right"></a>
	<!--更新ボタン-->
	<a href="#"><img src="<%=G_CON_IMG_CMD_UPDATE%>" id="imgUpdate" name="imgUpdate" alt="更新" border="0" class="img_button img_right"></a>
</div>
<%
End Sub
%>
