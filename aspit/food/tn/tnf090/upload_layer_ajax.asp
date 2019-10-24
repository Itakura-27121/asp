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
<!--#INCLUDE FILE="../tnf090/default_const.asp"-->

<%
'************************************************************************
'*  ファイル名  : upload_layer_ajax.asp
'*  機能概要    : アップロードレイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
	'■変数宣言
	'なし
	
	'POSTされた値を取得
	agstrLogName     = cfRequestToCStr("strLogName")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
	
'レイヤ内HTMLを作成（インラインフレーム）
Response.Clear()
%>
<iframe src="upload_layeriframe_Form.asp?strLogName=<% = agstrLogName %>" name="uploadForm" scrolling="no" frameborder="0" width="100%" height="70px" marginheight="0" marginwidth="0" framespacing="0"></iframe>
