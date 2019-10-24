<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<!--#INCLUDE FILE="../tmf740/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layer_ajax.asp
'*  機能概要    : アップロードレイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 14.7.8 仕入先ログイン時処理修正 by 福岡
'************************************************************************
	'■変数宣言
	'なし
' Add -S- Rev 14.7.8
    Dim xKigyoCd
' Add -E- Rev 14.7.8
	
	'POSTされた値を取得
	apstrLogName     = cfRequestToCStr("strLogName")
' Add -S- Rev 14.7.8
	xKigyoCd     = cfRequestToCLng("lngKigyoCd", 0)
' Add -S- Rev 14.7.8
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
'レイヤ内HTMLを作成（インラインフレーム）
Response.Clear()
%>
<iframe src="upload_layeriframe_Form.asp?strLogName=<% = apstrLogName %>&lngKigyoCd=<%=xKigyoCd%>" name="uploadForm" scrolling="no" frameborder="0" width="100%" height="100%" marginheight="0" marginwidth="0" framespacing="0"></iframe>
