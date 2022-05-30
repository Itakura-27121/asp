<!-- SenpouHutanTesuryoSettei_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: SenpouHutanTesuryoSettei_View.asp
'*	機能概要		: 会計連携ダウンロード：先方負担手数料設定HTML
'*	備考			: 
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************

Sub asCreateSenpouHutanTesuryoSetteiHtml()
'************************************************************************
'*	関数名			: Sub asCreateSenpouHutanTesuryoSetteiHtml
'*	機能概要		: 先方負担手数料設定の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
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
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = TS_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_PATH %>">
<title>先方負担手数料設定</title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tsf230/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
	<!--#INCLUDE FILE="../tsf230/title.asp"-->
	</div>

</div>

<div class="divMain">
	
	<%
	If apstrMessage = "" Then
		Call asCreateSenpouHutanTesuryoSetteiHtml_Main()
	Else
		Call asMake_MessageHtml(apstrMessage)
	End If
	%>

</div>

<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 650px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">定期出力実行履歴</div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>

<%'共通使用div読込み用%>
<%Call csCommonDivHtml()%>
</body>
<%  Call asCreateJavascriptHtml_Common() %>
<%	Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie() %>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
	
<%
	If apstrMessage = "" Then
		Call asCreateSenpouHutanTesuryoSetteiJavascript()
	End If
%>
//-->
</script>
</html>
<%
End Sub

Sub asCreateSenpouHutanTesuryoSetteiHtml_Main()
'************************************************************************
'*	関数名			: Sub asCreateSenpouHutanTesuryoSetteiHtml_Main
'*	機能概要		: 先方負担手数料設定のHTMLメイン部分
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
Dim xSelectCount
Dim xIdx
%>
<form action="default.asp" method="post" name="frmMain" onsubmit="return false">
	<div id="divDefineBlock" style="margin-bottom: 20px;">
		<table id="tblSenpouHutanTesuryoSetteiDefine" class="tbl_radius tbl_shadow tbl_border">
		<tbody id="tbodySenpouHutanTesuryoSetteiDefine">
		<tr>
			<td width="75px" class="cell_header cell_center">変換区分</td>
			<td width="220px" class="cell_header cell_center">変換区分名</td>
			<td width="110px" class="cell_header cell_center">明細設定</td>
			<td width="40px" class="cell_header cell_center">削除</td>
		</tr>
<%
	If apSenpouHutanTesuryoSetteiKbnCnt > 0 Then
		For xIdx = 0 To UBound(apSenpouHutanTesuryoSetteiKbnTbl, 2)
%>
		<tr>
			<td class="cell_field">
				<input type="hidden" name="hidSenpouHutanTesuryoSetteiKbn_<% = xIdx %>" id="hidSenpouHutanTesuryoSetteiKbn_<% = xIdx %>" value="<% = apSenpouHutanTesuryoSetteiKbnTbl(0, xIdx) %>" />
				<label id="txtSenpouHutanTesuryoSetteiKbn_<% = xIdx %>"><% = apSenpouHutanTesuryoSetteiKbnTbl(0, xIdx) %></label>
			</td>
			<td class="cell_field">
				<input type="text" name="txtSenpouHutanTesuryoSetteiKbnName_<% = xIdx %>" id="txtSenpouHutanTesuryoSetteiKbnName_<% = xIdx %>" value="<% = apSenpouHutanTesuryoSetteiKbnTbl(1, xIdx) %>" maxlength="30" class="txt_100per txt_left" />
			</td>
			<td class="cell_field">
				<span id="idLinkText_<% = xIdx %>" class="forLinkText" onclick="asjOpenDetail(<% = xIdx %>, false)">明細設定(<% = apSenpouHutanTesuryoSetteiKbnTbl(2, xIdx) %>件)</span>
			</td>
			<td class="cell_field cell_center">
				<input type="checkbox" name="chkDelete" value="'<% = apSenpouHutanTesuryoSetteiKbnTbl(0, xIdx) %>'" class="txt_left" />
			</td>
		</tr>
<%
		Next
		
		xSelectCount = UBound(apSenpouHutanTesuryoSetteiKbnTbl, 2) + 1
	Else
		xSelectCount = 0
	End if
%>
		</tbody>
		</table>
	</div>
	<div id="divAddUser" style="width: 240px;">
		<img src="<% = G_CON_IMG_BTN_SUB_ADD_ROW %>" id="imgAddRow" alt="行追加" class="img_button img_right"
		 onclick="asjAddRow();" />
	</div>
	<table class="tbl_radius tbl_shadow tbl_border" id="tblAddBase" style="display: none;">
	<tbody id="tbodyAddBase">
	<tr>
		<td class="cell_field">
			<input type="text" value="" maxlength="4" class="txtAlphabet txt_100per txtSenpouHutanTesuryoSetteiKbn" disabled />
		</td>
		<td class="cell_field">
			<input type="text" value="" maxlength="30" class="txt_100per txt_left txtSenpouHutanTesuryoSetteiKbnName" disabled />
		</td>
		<td class="cell_field">
			<span class="forLinkText"></span>
		</td>
		<td class="cell_field">&nbsp;</td>
	</tr>
	</tbody>
	</table>
	<input type="hidden" name="hidDispMode" value="2">
	<input type="hidden" name="hidShoriMode" value="0">
	<input type="hidden" id="hidSelectCount" name="hidSelectCount" value="<% = xSelectCount %>" />
	<input type="hidden" id="hidAddCount" name="hidAddCount" value="0" />
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<% '【POPUP】先方負担手数料設定画面 %>
<div id="divSenpouHutanTesuryoSetteiDetailArea" class="PopupWrapper divSenpouHutanTesuryoSetteiDetailArea">
</div>

<%
End Sub
%>