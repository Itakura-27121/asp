<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
%>
<div class="divImageBox divImageBox_th">
<%'【左側】
%>	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button" 
		 alt="検索実行" onclick="asjPrepareExecute(1);">
<%  '--- 端数設定ﾎﾞﾀﾝ表示
	if apintDispMode = 0 then 
%>		<img src="<%=G_CON_IMG_CMD_COPY%>" id="imgCopy" name="imgCopy" class="img_left img_button" 
			 alt="複写登録" onclick="asjPrepareExecute(2);">
		<img src="<%=G_CON_IMG_CMD_HASU_SETTEI%>" id="imgFraction" name="imgFraction" alt="端数設定"
			 class="img_left img_button" onclick="asChangeMode(1);"> 
<%	'--- 価格設定ﾎﾞﾀﾝ表示
	else
%>		<img src="<%=G_CON_IMG_CMD_KAKAKU_SETTEI%>" id="imgPrice" name="imgPrice" alt="価格設定"
			 class="img_left img_button" onclick="asChangeMode(0);"> 
<%	end if

  '【右側】
	'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_URIAGE)
%>
</div>
