<!-- command.asp Rev 11.6.16 -->

<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'************************************************************************
	apstrProgFolder = LCase(SESSION("PROCID"))
%>
<div class="divImageBox">
<%'【左側】%>
	<%'※今回、明細ﾎﾞﾀﾝは非表示※%>
	<a href="#"><img src="<%=G_CON_IMG_CMD_SEARCHEXECUTE%>" id="imgSearch" name="imgSearch" alt="検索実行" border="0" style="float: left;" onclick="afPreview('0');"></a>
	<a href="#"><img src="<%=G_CON_IMG_CMD_PREVIEW%>" id="imgPreview" name="imgPreview" alt="プレビュー" border="0" style="float: left;" onclick="afPreview('1');"></a>
	<a href="#"><img src="<%=G_CON_IMG_CMD_DETAILANALYZE%>" id="imgDatail" name="imgDatail" alt="詳細分析" border="0" style="float: left;" onclick="submit_link();"></a>
<%'【右側】%>
  <%'ﾒﾆｭｰに戻る・閉じる・ﾍﾙﾌﾟﾎﾞﾀﾝ表示
	Call csCommonCommandButton("売上日報",Request("hidStartMode"))
  %>
  <%'設定ﾎﾞﾀﾝ表示%>
	<a href="#"><img src="<%=G_CON_IMG_CMD_PDF%>" id="imgPdfBase" name="imgBase" border="0" alt="帳票設定" style="float: right;"></a>
  <%'戻るﾎﾞﾀﾝ表示%>
	<a href="#"><img src="<%=G_CON_IMG_CMD_BACK_TO_PREURL%>" id="imgPageBack" name="imgPageBack" border="0" alt="戻る" style="float: right;" onclick="submit_link('back');"></a>

</div>
	<input type="submit" value="売上入力画面へ" name="btnback"  onClick="submit_link('tar010');" id="btnback">
	<input type="submit" value="B画面へ" name="btnback"  onClick="submit_link('test2');" id="btnback">

	<script Language="JavaScript">
	<!--
	
	//テスト画面遷移用
	function submit_link(folder) {
		if (folder == 'back') {
			document.frmKensaku.hidBackflg.value = 1;
			var backurl = document.frmKensaku.hidSeniMot.value;
			document.frmKensaku.action = backurl;
			document.frmKensaku.submit();	
		} else {
			document.frmKensaku.action = '../' + folder + '/default.asp';
			document.frmKensaku.submit();
		}
	}
	
	//-->	
	</script>