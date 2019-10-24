<!-- command.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : command.asp
'*  ‹@”\ŠT—v    : ƒRƒ}ƒ“ƒh•”
'*  ”õl        : 
'*  XV—š—ð@  : Rev.13.12.17 V‹Kì¬ by “à“c
'*              : Rev 15.10.14 No.15_055 “`•[§Œä‚Ì‹æ•ª’Ç‰Á by ––‰i
'************************************************************************
%>
<div class="divImageBox">
	<%'y¶‘¤z%>
	<img class="img_left img_button CommandButton" name="imgCmdSearch"	alt="ŒŸõŽÀs"		src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>">
    <% If apintShinkiBtnFlg = 1 Then %>
	<img class="img_left img_button CommandButton" name="imgCmdInsert"	alt="V‹K“o˜^"		src="<% = G_CON_IMG_CMD_INSERT %>">
    <% End If %>
	<%'y‰E‘¤z%>
	<%	
	Call csCommonCommandButton(P_CON_TITLE_BROWSER, Trim(Cstr(Request("hidStartMode"))), apintConst_SystemPortalId)
	%>
    <img class="img_right img_button CommandButton" id="idNouhinMeisaisho" name="imgNouhinMeisaisho"	alt="”[•i/•Ô•i–¾×‘"		src="<% = G_CON_IMG_CMD_NOHIN_HENPIN_MEISAISHO %>">

</div>
