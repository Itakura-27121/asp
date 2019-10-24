<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/hacchu_bunrui_gyotai_tmfk20_shiiresaki/HacchuBunruiGyotai_tmfk20_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : HacchuBunruiGyotai_tmfk20_Select_ajax.asp
'*  機能概要        : 業態発注分類セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 16.2.4  新規作成 by 八太
'************************************************************************
    '■変数宣言
    '・引継パラメータ
	Dim xstrSelectId			    'セレクトボックスのID
	Dim xintMstReferType		    'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
	Dim xblnFlagMaintenanceOnly	    'メンテナンス企業限定フラグ
	Dim xlngLogonShiiresakiCd	    'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		    'ログオン営業所CD
	Dim xintTenpoKubun			    '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			    '基点日
	Dim xlngSelKigyoCd		    	'選択企業CD(選択無し時0)
	Dim xstrSelGyotai		    	'選択業態CD(選択無し時0)
	Dim xintFlgNoSelect		    	'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の親(企業)が選択無しの場合選択無しのみ))
	Dim xintNoSelectLabelType   	'選択なし項目のラベル区分(現在、0:"選択無し"固定)
	Dim xintFlgHacchuBunrui		    '発注分類必須フラグ(0:なし 1:発注分類必須)
	Dim xintValueType			    '値の持ち方（100:業態CD、101:企業CD8桁+業態CD4桁、その他:エラー）
	Dim xblnDebugMode			    'デバッグモードフラグ
	'・その他
    Dim objBASP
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
	xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCLng("intLogonEigyoshoCd", 0)
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelGyotai				= cStr(cfRequestToCLng("strSelGyotai", 0))
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintFlgHacchuBunrui			= cfRequestToCInt("intFlgHacchuBunrui", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    '--------------------------------------------------------
    ' 表示業態発注分類リスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And xStrSelGyotai = "0" Then
        '選択無しのみ
        xDataListCnt = 0
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuBunruiGyotai_tmfk20_Select_ajax.asp):" & err.Description, "Error", "selectbox_special")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = cfGetHacchuBunruiGyotai_tmfk20_ListQuery_Shiiresaki(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelGyotai, _
                                                                   xintValueType, "0", "9999", "", xParameterList)        
        'SQL実行
        If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HacchuBunruiGyotai_tmfk20_Select_ajax.asp)", "selectbox_special", xblnDebugMode) = SQL_NG Then
            Set xParameterList = Nothing
            Call cfCloseDatabase
            Response.End()
        End If
        Set xParameterList = Nothing
        'DB接続解除
        Call cfCloseDatabase
    End If
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    If xintFlgNoSelect > 0 Then
        '先頭の選択無し<option>を作成
            xValue = "0"
            xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
            xOptionId = "idOption0_" & xstrSelectId
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            Select Case xintValueType
            Case G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE
                xValue = xDataListTbl(0, xIdx)
                xText  = xDataListTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            Case G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE_TEXT_TYPE_2
                xValue = xDataListTbl(0, xIdx)
                xText  = "(業態)[" & xDataListTbl(0, xIdx) & "]" & xDataListTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>
