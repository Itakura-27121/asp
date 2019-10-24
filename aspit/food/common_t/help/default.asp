<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 11.4.28 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : ヘルプ画面表示
'*  備考        : 
'*  更新履歴    : Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
'ファイル・フォルダ説明
'　================================================================
'　|
'　|●sf、ta、tb、…、tz
'　|　個別画面用のヘルプファイル(PDF)を配置するためのフォルダ。
'　|　バージョン管理外のため、「.tfignore」にてTFS対象外としている。
'　|　food\common_t\help\ta\3\tafb50.pdf のようにPDFを配置
'　|
'　|●pos_mapping
'　|　『POS取込マッピング仕様』のEXCELファイル配置フォルダ。
'　|　リリース対象でもあるため、TFSでバージョン管理する。
'　|
'　|●default.asp(このファイル)
'　|　PDF未配置の場合のデフォルトヘルプ画面を表示する。
'　|
'　|●help.gif
'　|　デフォルトヘルプ画面で表示する画像。
'　|
'　================================================================
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ヘルプ画面</title>
<%	Call csIncludeCommonCssHtmlHeader() %>
<%	Call csIncludeCommonJavascriptHtmlHeader() %>
<script type="text/javascript" language="JavaScript">
<!--
	
	history.forward();
	
//-->
</script>
</head>
<body>
	<table width="100%" height="100%">
	<tr>
	<td width="100%" height="100%" align="center" valign="middle">
		<img src="<%=G_CON_IMG_HELPDESK%>">
	</td>
	</tr>
	</table>
</body>
</html>
