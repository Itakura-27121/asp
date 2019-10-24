<!-- command.asp Rev 12.10.10 -->

<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　　: Rev 12.10.10 新勤怠4次(月給者・画面遷移対応) by 神田
'************************************************************************
	apstrProgFolder = LCase(SESSION("PROCID"))
%>
<div class="divImageBox">
<%'【左側】%>
	<img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" alt="検索実行" class="img_left img_button" onclick="if(afNengetuChk() == true){afSearch('0');}">
	<img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" name="imgPreview" alt="プレビュー" class="img_left img_button" onclick="if(afNengetuChk() == true){afPreview('0');}">
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		<img src="<%=G_CON_IMG_CMD_DOWNLOAD%>" id="imgDownLoad" name="imgDownLoad" alt="ダウンロード" class="img_nodisp img_left img_button" onclick="asjDownload();">
	<% End If %>
<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton("勤怠集計表",Request("hidStartMode"),SYS_PORTAL_ID_KINTAI)
	'設定ﾎﾞﾀﾝ表示　%>
	<img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgBase" alt="帳票設定" class="img_right img_button">
	<img src="<% = G_CON_IMG_CMD_BACK_TO_PREURL %>" id="imgBackToPreUrl" alt="戻る" class="img_right img_button img_nodisp" />
</div>
