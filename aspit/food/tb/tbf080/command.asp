<!-- command.asp Rev 11.12.22 -->

<%
'************************************************************************
'*	ファイル名　: command.asp
'*  版数　　　　: 001
'*  機能概要　　: コマンド画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　　: Rev 11.12.22 新勤怠管理対応 by 高木
'************************************************************************
%>

<%
Sub asMakeHtml_Command()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Command()
'*  版数　　　: 001
'*  機能概要　: コマンド部メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　: Rev 11.12.22 新勤怠管理対応 by 高木
'************************************************************************
%>
<div class="divImageBox">
<%'【左側】%>
	<a href="#"><img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" alt="検索実行" class="img_left img_button" onclick="afKensakuStart(0);"></a>
	<a href="#"><img src="<%=G_CON_IMG_CMD_RELEASEEXECUTE%>" id="imgSearchKaizyo" name="imgSearchKaizyo" alt="検索実行（解除）" class="img_left img_button" onclick="afKensakuStart(1);"></a>
<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton("勤怠締",Request("hidStartMode"),SYS_PORTAL_ID_KINTAI)
	'設定ﾎﾞﾀﾝ表示　%>
	<a href="#"><img src="<%=G_CON_IMG_CMD_SIMEEXECUTE%>" id="imgShimeBtn" name="imgShimeBtn" alt="締実行" class="img_right img_button" style="display:none;" onclick="afShimeExecute(2);"></a>
	<a href="#"><img src="<%=G_CON_IMG_CMD_SHIMERELEASE%>" id="imgShimeKaizyoBtn" name="imgShimeKaizyoBtn" alt="締解除" class="img_right img_button" style="display:none;" onclick="afShimeExecute(3);"></a>
</div>
<%
End Sub
%>

