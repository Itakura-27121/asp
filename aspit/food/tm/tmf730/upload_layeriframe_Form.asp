<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf730/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layeriframe_Form.asp
'*  機能概要    : アップロード処理のファイルアップロードフォーム画面の処理
'*  備考        : (レイヤ内インラインフレーム)
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	'なし
	
	'POSTされた値を取得
	apstrLogName     = cfRequestToCStr("strLogName")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
'インラインフレーム内HTMLを作成
Response.Clear()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'CSS読み込み
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tmf730/program.css?20140305">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<%' ファイルアップロードなので"multipart/form-data" %>
<form enctype="multipart/form-data" name="frmUpload" action="upload_layeriframe_Start.asp" method="post">
	<table width="90%" align="center">
	<tr>
		<td>
			<table width="100%" align="center">
			<tr>
				<td class="cell_header2 cell_center" width="120px">送信ファイル</td>
				<td class="cell_field cell_left">
					<input type="file" name="uploadFile1" id="uploadFile1" style="width:340px; background-color:white;" onKeyPress="return false;">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td>
			<table align="right">
				<tr>
					<td style="height:35px; text-align:right; vertical-align:bottom;">
						<img src="<%= G_CON_IMG_BTN_SUB_TRANSMIT %>" class="img_button" alt="送信" title="送信" onclick="asUploadStart()">
					</td>
					<td width="20px;">&nbsp;</td>
					<td style="height:35px; text-align:right; vertical-align:bottom;">
						<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" class="img_button" alt="入力リセット" title="入力リセット" onclick="frmUpload.reset()">
					</td>
				</tr>
			</table>
		</td>
	</tr>
	</table>
</form>
<%
' 共通Javascript読み込み
Call csIncludeCommonJavascriptHtmlHeader()
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : asUploadStart
'*  機能概要    : 添付ファイルのチェックとアップロード処理の開始
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asUploadStart() {
	$("img.img_button").hide();
	$("#uploadFile1").prop("disabled", true);
	if ($("#uploadFile1").val() == "") {
		alert("ファイルを選択してください");
		$("img.img_button").show();
		$("#uploadFile1").prop("disabled", false);
		return;
	}
	$("#uploadFile1").prop("disabled", false);
	frmUpload.submit();
}
// -->
</script>
</body>
</html>
