<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ƒtƒ@ƒCƒ‹–¼		: command.asp
'*	‹@”\ŠT—v		: ƒRƒ}ƒ“ƒh‰æ–Ê•\Ž¦
'*	”õl			:
'*	XV—š—ð		: Rev 12.9.5  V‹Kì¬ by ²“¡
'************************************************************************
%>
<div class="divImageBox divImageBox_th">
	<%'y¶‘¤z%>
	<img src="<% = G_CON_IMG_CMD_INSERT %>" id="imgNew" alt="V‹K“o˜^" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_SEARCH_AGAIN %>" id="imgSearchAgain" alt="ÄŒŸõ" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_COPY %>" id="imgCopy" alt="•¡ŽÊ“o˜^" class="img_left img_nodisp img_button" />
	<%'y‰E‘¤z%>
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"), SYS_PORTAL_ID_KINTAI) %>
	<img src="<% = G_CON_IMG_CMD_DELETE %>" id="imgDelete" alt="íœ" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="XV" class="img_right img_nodisp img_button" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgInsert" alt="XV" class="img_right img_nodisp img_button" />
</div>
