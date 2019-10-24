<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        : 
'*  XV—š—ð    : Rev 13.10.22 V‹Kì¬ by •ô‰i
'************************************************************************
%>
<div class="divImageBox divImageBoxRed">
	<%'y¶‘¤z%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"  alt="ŒŸõŽÀs"     src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<%'y‰E‘¤z%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
</div>
