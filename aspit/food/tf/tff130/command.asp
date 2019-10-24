<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
%>
<div class="divImageBox">
<!--【左側】-->
<%	If CStr(Session("PROCID")) = P_CON_HONBU And Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	<img src="<%= G_CON_IMG_CMD_INSERT %>"        id="imgInsert"   class="img_left img_button img_nodisp img_tff130" alt="新規登録">
<%	End If%>
	<img src="<%= G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearch"   class="img_left img_button img_nodisp img_tff130" alt="検索実行">
<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット%>
	<img src="<%= G_CON_IMG_CMD_SEARCH_AGAIN %>"  id="imgReSearch" class="img_left img_button img_nodisp img_tff130" alt="再検索">
	<img src="<%= G_CON_IMG_CMD_PREVIEW %>"       id="imgPreview"  class="img_left img_button img_nodisp img_tff130" alt="プレビュー">
<%	End If%>

<!--【右側】-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(apstrTitle, Request("hidStartMode"),SYS_PORTAL_ID_SHIFT) %>
<%	If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'PC・タブレット%>
	<img src="<%=G_CON_IMG_CMD_PDF%>"              id="imgPdfBase" class="img_right img_button img_nodisp img_tff130" alt="帳票設定">
<%	End If%>
	<img src="<%= G_CON_IMG_CMD_BACK_TO_PREURL %>" id="imgBack"    class="img_right img_button img_nodisp img_tff130" alt="戻る">
	<img src="<%= G_CON_IMG_CMD_KAKUTEI %>"        id="imgKakutei" class="img_right img_button img_nodisp img_tff130" alt="確定">
	<img src="<%= G_CON_IMG_CMD_UPDATE %>"         id="imgUpdate"  class="img_right img_button img_nodisp img_tff130" alt="更新">
</div>