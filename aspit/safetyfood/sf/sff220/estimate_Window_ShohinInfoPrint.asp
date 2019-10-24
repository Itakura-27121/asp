<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_Window_ShohinInfoPrint.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../sff220/default_Common.asp"-->
<!--#INCLUDE FILE="../sff220/default_Control.asp"-->

<%
'************************************************************************
'*  ファイル名  : estimate_Window_ShohinInfoPrint.asp
'*  機能概要    : 見積入力：商品情報印刷用ウィンドウ処理のasp
'*  備考        :
'*  更新履歴    : Rev 13.9.17  No.13_017 国分(商品検索改修) 商品情報確認レイヤーに印刷用ウィンドウへのリンク追加 by 吉村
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
<link rel="StyleSheet" type="text/css" href="<% = SF_CSS %>">
<link rel="StyleSheet" type="text/css" href="sff220_ShohinInfoWindow_ForPrint.css" media="print" />
<title>見積入力</title>
</head>
<body style="padding: 10px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button" onclick="window.close();">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">商品情報確認</div>
		</div>
	</div>
	<div style="margin-top: 10px;">
		<div style="margin-top:15px;margin-bottom:3px;">
			KK商品コード：<% = Request("hidKKShohinCd") %>
		</div>
		<table width="100%" height="80px;">
		<colgroup>
			<col width="70px">
			<col width="250px">
			<col width="250px">
		</colgroup>
		<tr>
			<td></td>
			<td class="cell_header cell_header3 cell_center" nowrap>
				見積情報
			</td>
			<td class="cell_header cell_header3 cell_center" nowrap>
				マスタ情報
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left" nowrap>
				商品名称
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidShohinName") %>
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidMasterShohinName") %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left" nowrap>
				規格
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidKikaku") %>
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidMasterKikaku") %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left" nowrap>
				入数
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidIrisu") %>
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidMasterIrisu") %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left" nowrap>
				メーカー
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidMaker") %>
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidMasterMaker") %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left" nowrap>
				仕入先
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidShiiresaki") %>
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidMasterShiiresaki") %>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_header3 cell_left" nowrap>
				生販単価
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidTanka") %>
			</td>
			<td class="cell_field cell_left">
				<% = Request("hidMasterTanka") %>
			</td>
		</tr>
		</table>
		<br>
		 ＭＥＭＯ<br>
		<textarea style="width:100%" rows="8"></textarea>
	</div>
</body>
</html>
