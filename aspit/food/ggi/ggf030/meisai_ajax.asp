<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ajax.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名: meisai_ajax.asp
'*  機能概要　: ajaxサーバー側処理
'*  備考　　　:
'*  更新履歴　: Rev 13.6.19 新規作成 by 福岡
'************************************************************************
'************************************************************************
' 定数
'************************************************************************
'************************************************************************
' 変数
'************************************************************************
Dim xTenkaiTanka		'半製品レシピ展開単価
Dim xHuriKbn			'振替区分
Dim xDate				'振替日
Dim xMonth				'対象年月
Dim xKigyoCd			'企業CD
Dim xTenpoCd			'店舗CD
Dim xBumonCd			'部門CD
Dim xKigyoSyokuzaiCd	'企業食材CD

	On Error Resume Next
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

	'DB接続
	If Not cfConnectDatabase Then
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(meisai_ajax.asp):" & err.Description, "Error", "ggf030")
		Response.End
	End If

	'--------------------------------------------------------
	' 半製品レシピ展開単価取得取得
	'--------------------------------------------------------
	xHuriKbn			= CInt(Request("HuriKbn"))
	xDate				= CStr(Request("Date"))
	xMonth				= CStr(Request("Month"))
	xKigyoCd			= CCur(Request("KigyoCd"))
	xTenpoCd			= CInt(Request("TenpoCd"))
	xBumonCd			= CInt(Request("BumonCd"))
	xKigyoSyokuzaiCd	= CStr(Request("KigyoSyokuzaiCd"))

	If cfGetTenkaiTanka(xHuriKbn, xDate, xMonth, xKigyoCd, xTenpoCd, xBumonCd, xKigyoSyokuzaiCd, xTenkaiTanka) = False Then
		Response.Clear()
		Response.End()
	End If

	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%><%=xTenkaiTanka%><%
%>