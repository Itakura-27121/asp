<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfh30/const.asp"-->
<!--#INCLUDE FILE="../tmfh30/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layer_ajax.asp
'*  機能概要    : アップロードレイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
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
	
'レイヤ内HTMLを作成（インラインフレーム）
Response.Clear()
%>
<iframe src="upload_layeriframe_Form.asp?strLogName=<% = apstrLogName %>" name="uploadForm" scrolling="no" frameborder="0" width="100%" height="70px" marginheight="0" marginwidth="0" framespacing="0"></iframe>
