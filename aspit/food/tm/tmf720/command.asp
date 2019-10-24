<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        : 
'*  XV—š—ð    : Rev 14.2.17  No.12_012 ‘•ª(Žó”­’) V‹Kì¬ by ‹g‘º
'************************************************************************
%>
<div class="divImageBox divImageBoxRed"><%'•¡”‹@”\‚É‚Ü‚½‚ª‚é‚Ì‚Å“Á•Ê‚ÉÔ%>
	<%'y¶‘¤z%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="ŒŸõŽÀs"	title="ŒŸõŽÀs"	src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdInsert"	alt="V‹K“o˜^"	title="V‹K“o˜^"	src="<% = G_CON_IMG_CMD_INSERT %>">
	<%'y‰E‘¤z%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"	alt="XV"		title="XV"		src="<%= G_CON_IMG_CMD_UPDATE %>">
</div>
