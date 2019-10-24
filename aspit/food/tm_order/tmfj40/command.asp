<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        : 
'*  XV—š—ð    : Rev 13.12.4 V‹Kì¬ byˆÀ“c
'************************************************************************
%>
<div class="divImageBox divImageBox_ta">
	<%'y¶‘¤z%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"  alt="ŒŸõŽÀs"     src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<img class="img_left img_button CommandButton" name="imgCmdInsert"  alt="V‹K“o˜^"     src="<%= G_CON_IMG_CMD_INSERT%>">
	<%'y‰E‘¤z%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
</div>
