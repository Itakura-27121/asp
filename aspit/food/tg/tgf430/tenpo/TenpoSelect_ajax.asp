<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->

<!--#INCLUDE FILE="../tenpo/TenpoSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : TenpoSelect_ajax.asp
'*  機能概要        : 店舗セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.11.8  「(ID名)_AddHaisouTenpo」追加 by 吉村
'*                  : Rev 13.12.18 SVR時の動作を既存に合わせるため名称を修正 by 吉村
'*                  : Rev 14.4.9   「(ID名)_IdGyotaiSelect」追加 by 吉村
'*                  : Rev 15.3.12  企業セレクトの「DataFilterKubun」オプションに対応 by 吉村
'*                  : Rev 15.4.16  「FlagNoSelect」オプションに値2の動作を追加 by 吉村
'*                  : Rev 16.1.13  パラーメータ追加（選択無し表示ラベル変更） by 鈴木
'*                  : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 プログラム特有処理のため個別フォルダに移動 by 江崎
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId                'セレクトボックスのID
    Dim xintMode                    'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd            'ログオン企業CD
    Dim xstrLogonUserId             'ログオンユーザID
    Dim xintTenpoKubun              '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay                '基点日
    Dim xlngSelKigyoCd              '選択企業CD(選択無し時0)
    Dim xstrSelGyotai               '選択業態(選択無し時0)
    Dim xintKigyoDataFilterKubun    'データ絞込区分（0:絞込なし、1:[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み、2:[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み）
    Dim xintFlgNoSelect             '選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(企業)が選択無しの場合選択無しのみ)
    Dim xintNoSelectLabelType	    '選択無し項目のラベル区分
	Dim xstrBunsekiGroup            '分析グループ(選択無し時"0")
    Dim xintFilterTankaKubun        '絞込用店舗単価適用区分(0:店舗単価適用しない店舗のみ 1:店舗単価適用する店舗のみ 9:全て)
    Dim xintRequireHacchuBunrui     '発注分類必須フラグ(0:なし 1:発注分類必須)
    Dim xintAddHaisouTenpo          '9999:"配送部門（店舗設定）"の追加フラグ(0:追加しない 1:追加する)
    Dim xintHaisouFurikaeTenpoFlg   '配送部門振替店舗制御フラグ
    Dim xlngLogonTenpoCd            'ログオン店舗CD
    Dim xintValueType               '値の持ち方（0:店舗INDEX、その他:エラー）
    Dim xblnDebugMode               'デバッグモードフラグ
    '・その他
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xParameterList
    Dim xValue
    Dim xText
    Dim xOptionId
    Dim xIdx
    Dim xFlg
    Dim xResultCode
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xstrSelectId                = cfRequestToCStr("strSelectId")
    xintMode                    = cfRequestToCLng("intMode", 0)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCLng("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xlngSelKigyoCd              = cfRequestToCLng("lngSelKigyoCd", 0)
    xstrSelGyotai               = cfRequestToCStr("strSelGyotai")
    xintKigyoDataFilterKubun    = cfRequestToCLng("intKigyoDataFilterKubun", G_CON_KIGYO_DATA_FILTER_NONE)
    xintFlgNoSelect             = cfRequestToCLng("intFlgNoSelect", 0)
    xintNoSelectLabelType		= cfRequestToCLng("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xstrBunsekiGroup            = "0"
    xintFilterTankaKubun        = cfRequestToCLng("intFilterTankaKubun", 9)
    xintRequireHacchuBunrui     = cfRequestToCLng("intRequireHacchuBunrui", 0)
    xintAddHaisouTenpo          = cfRequestToCLng("intAddHaisouTenpo", 0)
    xintValueType               = cfRequestToCLng("intValueType", G_CON_TENPO_SELECT_VALUE_TYPE_INDEX)
    xintHaisouFurikaeTenpoFlg   = cfRequestToCLng("intHaisouFurikaeTenpoFlg", 0)
    xlngLogonTenpoCd            = cfRequestToCLng("lngLogonTenpoCd", 0)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    '--------------------------------------------------------
    ' 表示店舗リスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And xlngSelKigyoCd = 0 Then
        '選択無しのみ
        xDataListCnt = 0
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(TenpoSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Err.Raise 9999, , "Session Timeout"
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetTenpoListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, _
                                         xlngSelKigyoCd, xstrSelGyotai, xstrBunsekiGroup, xintFilterTankaKubun, xintRequireHacchuBunrui, xintKigyoDataFilterKubun, _
                                         xintValueType, "0", "9999", "", xintHaisouFurikaeTenpoFlg, xlngLogonTenpoCd, xParameterList)
        
        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(TenpoSelect_ajax.asp)", "selectbox_param", xblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
			Set xParameterList = Nothing
			Call cfCloseDatabase
            Response.Clear()
            Response.Write(cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG))
			Response.End()
        End Select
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
            xValue = xDataListTbl(2, xIdx)
            xText  = xDataListTbl(1, xIdx)
            Select Case xintValueType
            Case G_CON_TENPO_SELECT_VALUE_TYPE_INDEX
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            End Select
            '※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
    If xintAddHaisouTenpo = 1 Then
        '末尾の配送部門（店舗設定）<option>を作成
            xValue = "9999"
            xText  = "配送部門（店舗設定）"
            xOptionId = "idOption_" & xstrSelectId & "_" & xValue
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
%>
