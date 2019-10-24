<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞﾎﾞﾀﾝ画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'************************************************************************
%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>"  id="imgSearch"     name="imgSearch"     border="0" alt="検索実行" class="img_left img_button" style="display:none;" onclick="asCommandKensaku();">
	<img src="<%=G_CON_IMG_CMD_CHECK_BY_STORE%>" id="imgTenpoCheck" name="imgTenpoCheck" border="0" alt="店舗確認" class="img_left img_button" style="display:none;" onclick="afTenpoCheck();">

<%'【右側】%>
<%' ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示 
	Call csCommonCommandButton("勤怠入力",Request("hidStartMode"),SYS_PORTAL_ID_KINTAI) %>

<%' 強制更新ﾎﾞﾀﾝ表示%>
	<img src="<%=G_CON_IMG_CMD_ALLUPDATE%>" id="imgAllUpdate" name="imgAllUpdate" border="0" alt="強制更新" class="img_right img_button" style="display:none;" onclick="asCommandUpdate(1);">

<%' 更新ﾎﾞﾀﾝ表示%>
	<img src="<%=G_CON_IMG_CMD_UPDATE%>"    id="imgUpdate"    name="imgUpdate"    border="0" alt="更新"     class="img_right img_button" style="display:none;" onclick="asCommandUpdate(0);">

<%'戻るﾎﾞﾀﾝ表示%>
<%If apintBack >= "2" Then%>
<img src="<% = G_CON_IMG_CMD_BACK_TO_PREURL %>" id="imgBackToPreUrl" alt="戻る" class="img_right img_button" onclick="asjBackToPreUrl();"/>
<%End If %>
</div>
	

