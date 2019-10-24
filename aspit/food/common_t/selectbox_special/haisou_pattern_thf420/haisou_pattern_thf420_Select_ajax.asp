<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/haisou_pattern_thf420/haisou_pattern_thf420_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : haisou_pattern_thf420_Select_ajax.asp
'*  機能概要        : 配送パターンセレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 15.12.28 新規作成 by 田坂
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMode				'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd		'ログオン企業CD
	Dim xstrLogonUserId			'ログオンユーザID
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'基点日
	Dim xlngSelKigyoCd			'選択企業CD(選択無し時0)
	Dim xstrSelTenpoIndex		'選択店舗INDEX(選択無し時)
	Dim xlngShiiresakiCd		'選択仕入先CD(選択無し時0)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintValueType			'値の持ち方（0:配送パターンCD、1:仕入先CD8桁 + 配送パターンCD4桁、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ

	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelTenpoIndex			= cfRequestToCStr("strSelTenpoIndex")
	xlngShiiresakiCd			= cfRequestToCCur("lngShiiresakiCd", 0)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_HAISOUPATTERN_THF420_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)

	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(haisou_pattern_thf420_Select_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
    Dim xNoSelectFlg
	If xintFlgNoSelect = "1" Then
        xNoSelectFlg = True
    Else
        xNoSelectFlg = False
    End If
	'--------------------------------------------------------
	' 配送パターンリスト取得
	'--------------------------------------------------------
    Set xParameterList = New ParameterList

    'SQL生成
    Call afCreateSqlHaisou_pattern_thf420(xSql _
                                         ,xParameterList _
                                         ,xstrKitenDay _
                                         ,xNoSelectFlg _
                                         ,xintValueType _
                                         ,xlngShiiresakiCd _
                                          )

	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(haisou_pattern_thf420_Select_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Response.End()
	End If
	Set xParameterList = Nothing
	'DB接続解除
	Call cfCloseDatabase

	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

    Call csMakeTblList(xDataListTbl, xDataListCnt, 0, 1, 0)
%>
