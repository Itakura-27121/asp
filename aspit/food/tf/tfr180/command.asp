<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  機能概要　　　: コマンドボタン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.3 新規作成 by 福岡
'*                : Rev 24.7.26  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************
%>
<div class="divImageBox">
<!--【左側】-->
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" class="img_left img_button img_nodisp imgSearch" alt="検索実行">

    <%	
    'iOSの場合、検索実行ボタン押下後に検索実行ボタンが正常に表示されない
    '　※おそらくOSのバグによるもので、原因は不明だが、
    '　　検索実行ボタンと同様の表示・非表示処理をするタグを用意すると
    '　　回避できるため、iOSの場合のみspanタグを表示する
	'　2024/07/26 高栁
    %>
    <%If cfEqDeviceType(G_CON_DEVICE_IOS) Then%>
	<span class="imgSearch"/>
    <%End If%>
<!--【右側】-->
	<!--共通関数で閉じる(メニューに戻る)、ヘルプボタンを表示-->
	<% Call csCommonCommandButton(P_CON_TITLE, Request("hidStartMode"),SYS_PORTAL_ID_KOGUCHI) %>
</div>
