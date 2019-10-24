<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        : 
'*  XV—š—ð    : Rev 13. 2. 1 V‹Kì¬ by ˆÀ“c
'************************************************************************
%>
<div class="divImageBox">
	<%'y‰E‘¤z%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdKakutei"		alt="Šm’è"				src="<% = G_CON_IMG_CMD_KAKUTEI %>">
	<img class="img_right img_button CommandButton" name="imgCmdHenpinTouroku"	alt="•Ô•i“`•[“o˜^"		src="<% = G_CON_IMG_CMD_RETURNDENPYO_INSERT  %>">
	<img class="img_right img_button CommandButton" name="imgCmdShiireTouroku"	alt="Žd“ü“`•[“o˜^"		src="<% = G_CON_IMG_CMD_SHIIREDENPYO_INSERT%>">
	<img class="img_right img_button CommandButton" name="imgCmdShiireItiran"	alt="Žd“ü“`•[ˆê——"		src="<% = G_CON_IMG_CMD_SHIIREDENPYO_LIST  %>">
	<img class="img_right img_button CommandButton" name="imgCmdSabunTouroku"	alt="·•ª“`•[“o˜^"		src="<% = G_CON_IMG_CMD_SABUNDENPYO_INSERT  %>">
    <img class="img_right img_button CommandButton" name="imgCmdConfirm"        alt="Ý’èó‹µŠm”F"      src="<% cwStr(G_CON_IMG_CMD_SETTEI_JYOKYO) %>" title="Ý’èó‹µŠm”F" >
</div>
