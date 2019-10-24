<!-- command.asp -->
<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        :
'*  XV—š—ð    : Rev 13.6.3   No.13_002 ƒAƒCƒr[Œü‚¯ŠJ”­ V‹Kì¬ by ‹g‘º
'************************************************************************
Response.Charset = "Shift_JIS"
%>
<div class="divImageBox divImageBox_ta">
	<%'y¶‘¤z%>
	<img class="img_left img_button CommandButton" name="imgCmdJyokenRegist"	alt="ðŒŽw’è“o˜^"		src="<%= P_CON_IMG_CMD_JYOKEN_REGIST %>">
	<img class="img_left img_button CommandButton" name="imgCmdPatternRegist"	alt="ÊßÀ°Ý—˜—p“o˜^"		src="<%= P_CON_IMG_CMD_PATTERN_REGIST %>">
	<img class="img_left img_button CommandButton" name="imgCmdObPattern"		alt="OB“o˜^ÊßÀ°ÝÝ’è"	src="<%= P_CON_IMG_CMD_OB_PATTERN %>">
	<%'y‰E‘¤z%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdHistory"		alt="ì¬Žx‰‡ŽÀs—š—ð"	src="<%= P_CON_IMG_CMD_HISTORY %>">
	<img class="img_right img_button CommandButton" name="imgCmdSupport"		alt="ì¬Žx‰‡ŽÀs"		src="<%= P_CON_IMG_CMD_SUPPORT %>">
	<img class="img_right img_button CommandButton" name="imgCmdObRegist"		alt="OB”½‰f"			src="<%= P_CON_IMG_CMD_OB_REGIST %>">
	<img class="img_right img_button CommandButton" name="imgCmdCsvDownload"	alt="ƒ_ƒEƒ“ƒ[ƒh"		src="<%= G_CON_IMG_CMD_DOWNLOAD %>">
</div>
