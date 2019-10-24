<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        : 
'*  XV—š—ð	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'************************************************************************
%>
<div class="divImageBox">
	<%'y¶‘¤z%>
	<img class="img_left img_button CommandButton" name="imgCmdFurikaeDenpyouSearch"  alt="U‘Ö“`•[ŒŸõ"     src="<%= G_CON_IMG_CMD_FURIKAEDENPYO_SEARCH%>">
	<img class="img_left img_button CommandButton" name="imgCmdSearch"  alt="ŒŸõŽÀs"     src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<img class="img_left img_button CommandButton" name="imgCmdInsert"  alt="V‹K“o˜^"     src="<%= G_CON_IMG_CMD_INSERT%>">
	
	
	<%'y‰E‘¤z%>
	
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	
	
	<img class="img_right img_button CommandButton" name="imgCmdUptate"  alt="XV"     src="<%= G_CON_IMG_CMD_UPDATE%>">
	<img class="img_right img_button CommandButton" name="imgBackToPreUrl"     alt="–ß‚é"         src="<%= G_CON_IMG_CMD_BACK_TO_PREURL %>">
</div>
