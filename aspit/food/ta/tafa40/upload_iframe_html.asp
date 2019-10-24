<!-- upload_iframe_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_MeisaiUpload()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiUpload()
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="../tafa40/tafa40.css?20130510a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<form enctype="multipart/form-data" style="width:550px" name="frmUpLoad" method="POST" target="_self" onsubmit="return false"
		 action="../tafa40/upload_iframe_vbs.asp?hidPhase=<%= P_CON_SHORI_MODE_UPLOAD %>">
	<br>
	<table width="90%" class="tbl_radius tbl_shadow tbl_border" align="center">
		<colgroup>
			<col width="20%">
			<col width="*">
		</colgroup>
		<tr>
			<td class="common_search_cell_header">
				労働時間
			</td>
			<td class="cell_field">
				<input type="file" name="uploadFile1" id="uploadFile1" style="width:99%">
			</td>
		</tr>
	</table>
	<br>
	<table width="90%" align="center">
		<tr>
			<td class="cell_right">
				<img src="<%= G_CON_IMG_BTN_SUB_TRANSMIT %>" class="img_button" id="btnSendData" name="btnSendData"
					onclick="asCheckInputFile();" alt="送信" >
			</td>
		</tr>
	</table>

	<input type="hidden" name="hidPhase" id="hidPhase" value="<%= P_CON_SHORI_MODE_UPLOAD %>">
	<input type="hidden" name="hidReloadFlg" id="hidReloadFlg" value="0">

	<%
	'セッションチェック用hidden項目
''	Call csSessionCheck_hiddenHtml()
	%>
</form>
</body>
</html>
<%
End Sub


Sub asSubmitHtml_MeisaiUpload()
'************************************************************************
'*  関数名      : Sub asSubmitHtml_MeisaiUpload()
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
%>
<form id="idUpLoadProgress" name="frmUpLoadProgress" action="" method="post" target="_self">
	<input type="hidden" name="hidPhase"	 id="hidPhase"		value="1">
	<input type="hidden" name="intSyoriId"	 id="intSyoriId"	value="<%=apIntSyoriId%>">
	<input type="hidden" name="strSyoriTime" id="strSyoriTime"	value="<%=apStrSyoriTime%>">
	<input type="hidden" name="hidULErrCd"	 id="hidULErrCd"	value="<%=apintUpLoad_ErrCd%>">
<script Language="JavaScript">
<!--
	//-- javascript処理実行
	asUploadHistory();
-->
</script>
</form>
<%

	call asCreateHtml_MeisaiUpload()

End Sub
%>
