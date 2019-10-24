<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ƒtƒ@ƒCƒ‹–¼		: command.asp
'*	‹@”\ŠT—v		: ƒRƒ}ƒ“ƒh‰æ–Ê•\Ž¦
'*	”õl			:
'*	XV—š—ð		: Rev 11.12.16 No.303 V‹Î‘ÓŠÇ— by ‹g‘º
'************************************************************************
%>
<div class="divImageBox">
	<%'y¶‘¤z%>
<%	If apblnShowActionBtn Then %>
	<img src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearchExecute" alt="ŒŸõŽÀs" class="img_left img_button" />
	<img src="<% = G_CON_IMG_CMD_INSERT %>" id="imgInsert" alt="V‹K“o˜^" class="img_left img_button" />
<%	End If %>
	<%'y‰E‘¤z%>
	<% Call csCommonCommandButton("‰ž‰‡“ü—Í", Trim(Cstr(Request("hidStartMode"))), SYS_PORTAL_ID_KINTAI) %>
</div>
