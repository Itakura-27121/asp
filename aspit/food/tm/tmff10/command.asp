<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        : 
'*  XV—š—ð    : Rev 14.9.19 ‹Æ‘ÔE“X•Ü‚²‚Æ‚ÌÝ’è‹@”\AÝ’è€–Ú’Ç‰Ái‹Î‘ÓƒVƒtƒg‰ü‘PŽOŽŸj by ˆÀ“c
'************************************************************************
%>
<div class="divImageBox">
	<%'y¶‘¤z%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"		alt="ŒŸõŽÀs"			title="ŒŸõŽÀs"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
	<img class="img_left img_button CommandButton" name="imgCmdNew"         alt="V‹K“o˜^" 			title="V‹K“o˜^"		src="<% = G_CON_IMG_CMD_INSERT %>"  />

	<%'y‰E‘¤z%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
</div>
