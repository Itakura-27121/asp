<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        : 
'*  XV—š—ð    : Rev 14.2.12  V‹Kì¬ by “à“c
'************************************************************************
%>
<div class="divImageBox">
	<%'y¶‘¤z%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch" alt="ŒŸõŽÀs" src="<%= G_CON_IMG_CMD_SEARCHEXECUTE%>">
	<%'y‰E‘¤z%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
	<img class="img_right img_button CommandButton" id="imgBackUrl"         name="imgBackUrl" alt="–ß‚é" src="<%= G_CON_IMG_CMD_BACK_TO_PREURL%>">
	<img class="img_right img_button CommandButton" id="imgMst_Tanka"       name="imgMst_Tanka" alt="ƒ}ƒXƒ^’P‰¿”½‰f" src="<%= G_CON_IMG_CMD_MST_TANKA_HANEI%>">
	<img class="img_right img_button CommandButton" id="imgShukkaKakutei"   name="imgShukkaKakutei" alt="o‰×Šm’è" src="<%= G_CON_IMG_CMD_SHUKKA_KAKUTEI%>">
	<img class="img_right img_button CommandButton" id="imgHenpin_Ins"      name="imgHenpin_Ins" alt="•Ô•i“`•[“o˜^" src="<%= G_CON_IMG_CMD_RETURNDENPYO_INSERT%>">
	<img class="img_right img_button CommandButton" id="imgUriage_Ins"      name="imgUriage_Ins" alt="”„ã“`•[“o˜^" src="<%= G_CON_IMG_CMD_URIAGEDENPYO_INSERT%>">
	<img class="img_right img_button CommandButton" id="imgNohinMeisai"     name="imgNohinMeisai" alt="”[•i–¾×‘" src="<%= G_CON_IMG_CMD_NOHIN_MEISAISHO%>">
</div>
