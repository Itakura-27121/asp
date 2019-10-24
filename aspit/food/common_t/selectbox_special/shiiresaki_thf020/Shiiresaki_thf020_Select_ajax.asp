<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : Shiiresaki_thf020_Select_ajax.asp
'*  機能概要        : 仕入先セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.12.26 新規作成 by 田坂
'*                  : Rev 14.7.9   選択無し表示フラグ対応   by 安田
'*                  : Rev 16.5.11  No.16_007 ホンダ開発 無効なオプションの廃止と「(ID名)_DataType」の追加 by 吉村
'*                  : Rev 16.9.8   No.16_028 スマホ一発発注　他 「仕入先グループCD」の追加 by 吉村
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
	Dim xlngShiiresakiGroup		'選択発注用仕入先グループCD(選択無し時0)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(現在、0:"選択無し"固定)
	Dim xintDataType			'値の持ち方（1:仕入先のみ、2:配送店舗のみ、9:全て(※既定値)）
	Dim xblnDebugMode			'デバッグモードフラグ



    Dim xWorkCreateDateTime_THF100      'ワーク作成日時
    Dim xTenpoCD                        '店舗CD
    Dim xKijunbi                        '基点日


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
	xlngShiiresakiGroup			= cfRequestToCLng("lngShiiresakiGroup", 0)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
'	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintNoSelectLabelType		= G_CON_NOSELECT_LABEL_TYPE_DEFAULT
	xintDataType				= cfRequestToCLng("intDataType", G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)

    xWorkCreateDateTime_THF100    = cfRequestToCStr("strWorkCreateDateTime_THF100")
    xTenpoCD                      = cfRequestToCInt("intTenpoCD",0)
    xKijunbi                      = cfRequestToCStr("strKijunbi")
    If xintDataType <> G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI And xintDataType <> G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_HAISOU Then
        xintDataType = G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL
    End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(Shiiresaki_thf020_Select_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Dim xTempTenpoCD
	If xstrSelTenpoIndex = "0" Then
        xTempTenpoCD = xTenpoCD
    Else
        '店舗セレクトの選択店舗表示順から店舗CDを取得する
        xTempTenpoCD = cfGetTenpoCd_Param(xintMode,xlngLogonKigyoCd,xstrLogonUserId,xintTenpoKubun,xstrKitenDay,xlngLogonKigyoCd,xstrSelTenpoIndex,xblnDebugMode)
    End If
    
    Dim xNoSelectFlg
	If xintFlgNoSelect = "1" Then
        xNoSelectFlg = True
    Else
        xNoSelectFlg = False
    End If
	'--------------------------------------------------------
	' 表示仕入先リスト取得
	'--------------------------------------------------------
    Set xParameterList = New ParameterList

    'SQL生成
    Call afCreateSqlShiiresaki_thf020(xSql _
                                     ,xParameterList _
                                     ,xintDataType _
                                     ,xWorkCreateDateTime_THF100 _
                                     ,xTempTenpoCD _
                                     ,xlngShiiresakiGroup _
                                     ,xKijunbi _
                                     ,False _
                                     ,xNoSelectFlg)

	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(Shiiresaki_thf020_Select_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
