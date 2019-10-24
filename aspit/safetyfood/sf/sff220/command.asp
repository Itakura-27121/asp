<!-- command -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ƒtƒ@ƒCƒ‹–¼		: command.asp
'*	‹@”\ŠT—v		: ƒRƒ}ƒ“ƒh‰æ–Ê•\Ž¦
'*	”õl			:
'*  XV—š—ð		: Rev 12.10.26 No.12_008 ‘•ª(Œ©Ïì¬Žx‰‡) V‹Kì¬ by ‹g‘º
'************************************************************************
%>
<div class="divImageBox">
	<%'y¶‘¤z%>
	<img src="<% = G_CON_IMG_CMD_ESTIMATE_INPUT %>"    id="imgCmdEstimateInput"   name="imgCmdEstimateInput"   alt="Œ©Ï“ü—Í"     class="img_left img_button img_nodisp" />
	<img src="<% = G_CON_IMG_CMD_PRINT_ESTIMATE %>"    id="imgCmdPrintEstimate"   name="imgCmdPrintEstimate"   alt="Œ©Ï‘”­s"   class="img_left img_button img_nodisp" />
	<img src="<% = G_CON_IMG_CMD_PRINT_RENRAKU_HYO %>" id="imgCmdPrintRenrakuHyo" name="imgCmdPrintRenrakuHyo" alt="˜A—•[”­s"   class="img_left img_button img_nodisp" />
	<img src="<% = G_CON_IMG_CMD_DOWNLOAD %>"          id="imgCmdDownload"        name="imgCmdDownload"        alt="ƒ_ƒEƒ“ƒ[ƒh" class="img_left img_button img_nodisp" />
	<img src="<% = G_CON_IMG_CMD_COPY %>"              id="imgCmdCopy"            name="imgCmdCopy"            alt="•¡ŽÊ“o˜^"     class="img_left img_button img_nodisp" />
	<%'y‰E‘¤z%>
	<% Call csCommonCommandButton(apstrTitle, Trim(Cstr(Request("hidStartMode"))), SYS_PORTAL_ID_ANSHIN) %>
	<img src="<% = G_CON_IMG_CMD_DELETE2 %>"           id="imgCmdDelete"          name="imgCmdDelete"          alt="íœ"         class="img_right img_button img_nodisp" />
	<img src="<% = G_CON_IMG_CMD_UPDATE %>"            id="imgCmdUpdate"          name="imgCmdUpdate"          alt="XV"         class="img_right img_button img_nodisp" />
</div>
