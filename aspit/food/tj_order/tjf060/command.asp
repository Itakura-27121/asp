<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        : 
'*  XV—š—ð    : Rev 14. 3. 6 V‹Kì¬ byˆÀ“c
'*              : Rev 16.2.22  No.15_015 HÞƒXƒe[ƒ^ƒXŠÇ— ‰æ–Ê‘JˆÚ§Œä’Ç‰Á by ––‰i
'************************************************************************
%>
<div class="divImageBox">
	<%'y‰E‘¤z%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" name="imgCmdKakutei"		alt="Šm’è"				src="<% = G_CON_IMG_CMD_KAKUTEI %>">
	<img class="img_right img_button CommandButton" name="imgCmdHenpinTouroku"	alt="•Ô•i“`•[“o˜^"		src="<% = G_CON_IMG_CMD_RETURNDENPYO_INSERT %>">
	<img class="img_right img_button CommandButton" name="imgCmdUriageTouroku"	alt="”„ã“`•[“o˜^"		src="<% = G_CON_IMG_CMD_URIAGEDENPYO_INSERT %>">
	<img class="img_right img_button CommandButton" name="imgCmdSabunTouroku"	alt="·•ª“o˜^"			src="<% = G_CON_IMG_CMD_SABUNDENPYO_INSERT %>">
	<img class="img_right img_button CommandButton" name="imgCmdSyukkaItiran"	alt="o‰×“`•[ˆê——"		src="<% = G_CON_IMG_CMD_SYUKKADENPYO_LIST %>">
	<img class="img_right img_button CommandButton" name="imgCmdMisyukkaItiran"	alt="–¢o‰×ˆê——"		src="<% = G_CON_IMG_CMD_MISYUKKA_LIST%>">
    <img class="img_right img_button CommandButton" name="imgCmdConfirm" alt="Ý’èó‹µŠm”F" title="Ý’èó‹µŠm”F"
     src="<% cwStr(G_CON_IMG_CMD_SETTEI_JYOKYO) %>">
</div>
