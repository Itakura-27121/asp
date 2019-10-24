<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　: gef040からの移行(ﾌﾟﾛｸﾞﾗﾑ名のみ変更。仕様書はgef040のまま)
'*  　　　　　　　: →Rev 12.8.3 より新系プログラムに変更
'*  更新履歴　　　: Rev 11.9.26 新規作成 by 神田
'*  　　　　　　　: Rev 12.8.3  新勤怠4次対応 by 神田
'************************************************************************
%>
<div class="divImageBox">
<!--【左側】-->
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button <%=xClass%>" alt="検索実行">

<!--【右側】-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_SHIFT) %>
	<img src="<%=G_CON_IMG_CMD_SHIFT_ALIGNMENT%>" id="imgShift" class="img_right img_button nodisp" alt="人員配置">
</div>