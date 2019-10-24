<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        : 
'*  XV—š—ð    : Rev 14.5.29@V‹Kì¬ byXì
'************************************************************************
%>
<div class="divImageBox">
	<%'y¶‘¤z%>
	<img class="img_left img_button CommandButton" name="imgCmdHenpinDenpyo"   alt="•Ô•i“`•[“o˜^"	title="•Ô•i“`•[“o˜^"    src="<% = G_CON_IMG_CMD_RETURNDENPYO_INSERT %>">
	<img class="img_left img_button CommandButton" name="imgCmdTeiseiDenpyo"   alt="’ù³“`•[“o˜^"	title="’ù³“`•[“o˜^"    src="<% = G_CON_IMG_CMD_TEISEIDENPYO_INSERT %>">
	<img class="img_left img_button CommandButton" name="imgCmdNewDenpyo"      alt="V‹K“`•[“o˜^"	title="V‹K“`•[“o˜^"    src="<% = G_CON_IMG_CMD_INSERT %>">
	<%'y‰E‘¤z%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdUpdate"		    alt="XV"			title="XV"		    src="<%= G_CON_IMG_CMD_UPDATE %>">
	<img class="img_right img_button CommandButton" name="imgCmdBack"    	    alt="–ß‚é"          title="–ß‚é"	        src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">
</div>
