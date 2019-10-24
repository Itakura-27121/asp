<!-- command.asp -->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.4.3 新勤怠管理3次フェーズ対応 by 池松
'*                : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************

	'画面表示カウントを取得
	Dim xCookieCount
	Dim xDispCount
	Call cfMoveCount(xCookieCount,xDispCount)	
	
%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%cwStr(G_CON_IMG_CMD_SEARCHEXECUTE)%>" id="imgSearch" name="imgSearch" class="img_left img_button" 
		 alt="検索実行" onclick="asjPrepareExecute(1);">
	<img src="<%cwStr(G_CON_IMG_CMD_PREVIEW)%>" id="imgPreview" name="imgPreview" class="img_left img_button" 
		 alt="プレビュー" onclick="asjPrepareExecute(2);">
<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		<img src="<%cwStr(G_CON_IMG_CMD_DOWNLOAD)%>" id="imgDownLoad" name="imgDownLoad" class="img_left img_button" 
			 alt="ダウンロード" style="display:none;" onclick="asjDownload();">
<% End If %>
<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton(P_CON_TITLE,Request("hidStartMode"),SYS_PORTAL_ID_URIAGE)
	'設定ﾎﾞﾀﾝ表示　%>
	<img src="<%cwStr(G_CON_IMG_CMD_PDF)%>" id="imgPdfBase" name="imgPdfBase" alt="帳票設定" class="img_right img_button">
	<%'戻るﾎﾞﾀﾝ表示
	Call csBackCommandButton("frmKensaku",xDispCount) %>
</div>
