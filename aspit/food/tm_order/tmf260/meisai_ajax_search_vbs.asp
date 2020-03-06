
<!-- meisai_ajax_search_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="default_html.asp"-->
<!--#INCLUDE FILE="default_vbs.asp"-->
<!--#INCLUDE FILE="meisai_vbs.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<!--#INCLUDE FILE="meisai_ajax_search_js.asp"-->
<!--#INCLUDE FILE="meisai_ajax_search_html.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.7.11  OBﾒﾝﾃ区分=1(可)の場合、優先順位変更可とする by 福岡
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'*              : Rev 14.10.2  表示順に「優先順位」を追加 by 森川
'*              :              ※在庫終了日が実装されるまでは、発注と在庫両方で使用する発注分類は発注の食材取扱期間のみ考慮する
'*              : Rev 14.11.14 企業未承認を含むかつセレクトの条件指定して検索時にエラーとなる不具合を修正 by 田坂
'*              : Rev 15.2.23  取扱食材の絞込み条件に取扱終了日（在庫）を追加 by 酒匂
'*              : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 20.3.4   【保守対応】No.111 オーダーブックで複数指定をするとエラーになる(help-5316) by 吉村み
'************************************************************************

    '■変数宣言
    Dim agObjArgument_Tenpo
    Dim agObjArgument_Gyotai
    Dim apintYuusen             '優先順位権限区分（0：不可、１：可）
    Dim apintOB                 'ｵｰﾀﾞｰﾌﾞｯｸ制御(店舗：0...制限無し,１...削除のみ可,２...全て不可)(仕入先:0...制限無し,１...追加のみ可)
    Dim agDaibunruiArr          '大分類CDの配列
    Dim agChubunruiArr          '中分類CDの配列
    Dim agShiiresakiArr         '仕入先CDの配列
    Dim apstrPhase              'フェーズ
    Dim agstrSessionID          'セッションID
    Dim agstrSysDate            'システム日付
    Dim agintOrder              '表示順
    Dim agblnOrder_Priority     '優先順位順に表示する
    Dim aglngKigyoCd            '企業CD
    Dim agstrKigyoNm            '企業名
    Dim agintUnit               '発注分類設定単位 (0:店舗 1:業態)
    Dim agintGyoutaiTenpoCd     '（業態選択時 = 業態CD,　店舗選択時 = 店舗CD)
    Dim agstrGyoutaiTenpoIndex  '（業態選択時 = 業態Index,　店舗選択時 = 店舗Index)
    Dim agstrGyotaiNm           '業態名
    Dim agstrTenpoNm            '店舗名
    Dim agintHacchuCd           '発注分類CD(業態、店舗で変わる)
    Dim agintHacchuGyotaiCd     '発注分類CD(業態)
    Dim agstrHacchuGyotaiNm     '発注分類名(業態)
    Dim agintHacchuTenpoCd      '発注分類CD(店舗)
    Dim agstrHacchuTenpoNm      '発注分類名(店舗)
    Dim agstrDaiBunruiCd        '大分類CD
    Dim agstrDaiBunruiNm        '大分類名（複数選択の場合、先頭のみ）
    Dim agstrChuBunruiCd        '中分類CD
    Dim agstrChuBunruiNm        '中分類名（複数選択の場合、先頭のみ）
    Dim agLngShiiresakiCd       '仕入先CD
    Dim agstrShiiresakiNm       '仕入先名（複数選択の場合、先頭のみ）
    Dim agstrLastUpdateDate     '最終更新日
    Dim agstrRecordDate         '基準日
    Dim agintFood               '取扱食材
    Dim agintFoodNm             '取扱食材（選択名)
    Dim agstrFoodCode_From      '食材Cd_From
    Dim agstrFoodCode_To        '食材Cd_To
    Dim agintFoodRange          '食材範囲
    Dim agstrFoodName           '食材名
    Dim agintStatus             '登録状況
    Dim agintStatusNm           '登録状況(選択名)
    Dim agintUnapproved         '企業承認フラグ
    Dim agintHaisoKbn           '配送区分
    Dim apstrHoukou             'ページ方向[初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
    Dim apintMode               '表示モード（１：全件、２：選択分、３：未選択分）
    Dim apintUpdate             'ワーク更新フラグ(1...更新する/ 0...更新しない)
    Dim apintUpdate_M           'マスタ更新フラグ(1...更新する/ 0...更新しない)
    Dim apblnShowFlg            '登録状況表示ﾌﾗｸﾞ
    Dim apstrUpdateFlg          '更新フラグ(0...検索ボタン/1...更新ボタン/2...以外)
    Dim objBASP
    Dim apstrServerName         'サーバー名
    Dim apUseEndDateCount()     '店舗別取扱終了日数
    
    '＜検索結果表示用＞
    Dim agListMax               '-- 表示件数
    Dim apstrRcdNumber          '-- 開始レコード位置
    
    'POSTされた値を取得
    Set objBASP = Server.CreateObject("BASP21")
    apstrLogName        = cfRequestToCStr("strLogName")
    agstrSessionID      = session.SessionID
    agintOrder          = cfRequestToCInt("intOrder", P_CON_ORDER_CD)
    agblnOrder_Priority = (cfRequestToCInt("intOrder_Priority", 0) = 1)
    agintUnit           = cfRequestToCInt("intUnit", cfIIf(apstrComType = CON_TENPO, P_CON_UNIT_TENPO, P_CON_UNIT_GYOTAI))
    agstrGyotaiNm       = cfRequestToCStrWithBASP("strGyotaiNm", objBASP)
    agstrTenpoNm        = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
    agintHacchuGyotaiCd = cfRequestToCInt("intHacchuGyotai", 0)
    agstrHacchuGyotaiNm = cfRequestToCStrWithBASP("strHacchuGyotaiNm", objBASP)
    agintHacchuTenpoCd  = cfRequestToCInt("intHacchuTenpo", 0)
    agstrHacchuTenpoNm  = cfRequestToCStrWithBASP("strHacchuTenpoNm", objBASP)
    agstrDaiBunruiCd    = cfRequestToCStr("intDaiBunrui")
    agstrDaiBunruiNm    = cfRequestToCStrWithBASP("strDaiBunruiNm", objBASP)
    agstrChuBunruiCd    = cfRequestToCStr("intChuBunrui")
    agstrChuBunruiNm    = cfRequestToCStrWithBASP("strChuBunruiNm", objBASP)
    agstrLastUpdateDate = cfRequestToCInt("intLastUpdateYear", 0) & "/" & right("00" & cstr(request("intLastUpdateMonth")),2) & "/" & right("00" & cstr(request("intLastUpdateDay")),2) & " " & "00:00:00"
    agstrRecordDate     = cfRequestToCInt("intRecordYear", 0) & "/" & right("00" & cstr(request("intRecordMonth")),2) & "/" & right("00" & cstr(request("intRecordDay")),2) & " " & "00:00:00"
    agintFood           = cfRequestToCInt("intFood", P_CON_FOOD_NOW)
    agstrFoodCode_From  = cfRequestToCStr("intFoodCode_From")
    agstrFoodCode_To    = cfRequestToCStr("intFoodCode_To")
    agintFoodRange      = cfRequestToCInt("intFoodRange", P_CON_FOODRANGE_VALUE)
    agstrFoodName       = cfRequestToCStrWithBASP("strFoodName", objBASP)
    agintStatus         = cfRequestToCInt("intStatus", P_CON_STATUS_ALL)
    agintUnapproved     = cfRequestToCInt("intUnapproved", cfIIf(apstrComType = CON_SIIRE, P_CON_UNAPPROVED_INCLUDE, P_CON_UNAPPROVED_INCLUDE_NOT))
    agListMax           = cfRequestToCInt("intList", 0)             '-- 表示件数
    apstrRcdNumber      = cfRequestToCInt("hidRcdNumber",0)         '-- 開始レコード位置
    apstrHoukou         = cfRequestToCInt("strPageHoukou",0)        '-- 検索方向
    apintMode           = cfRequestToCInt("intMode",0)              '-- 処理モード
    apintUpdate         = cfRequestToCInt("hidIntUpdate",0)         '-- ワーク更新フラグ
    apintUpdate_M       = cfRequestToCInt("hidIntUpdate_M",0)       '-- マスタ更新フラグ
    apblnShowFlg        = cfRequestToCStr("blnShowFlg")
    apstrUpdateFlg      = cfRequestToCStr("hidUpdateFlg")
    
    
    Set objBASP = Nothing
    'Call csOutputLogDebug("(meisai_ajax_search.asp)", "agintUnapproved=[" & agintUnapproved & "]", True)
    
    '値セット
    apstrServerName = cfGetServerName()
    apintYuusen = 1
    agstrLogName = apstrLogName
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)                        '仕入先セレクト利用
    
    If apstrComType <> CON_TENPO Then
        '--店舗以外ﾛｸﾞｲﾝ時
        Select Case agintUnit
        Case P_CON_UNIT_GYOTAI
            agintHacchuCd = cfRequestToCInt("intHacchuGyotai", 0)
            agintGyoutaiTenpoCd = cfRequestToCInt("intGyotai", 0)
        Case P_CON_UNIT_TENPO
            agintHacchuCd  = cfRequestToCInt("intHacchuTenpo", 0)
            agstrGyoutaiTenpoIndex = cfRequestToCStr("intTenpo")
            '店舗INDEXから店舗CD取得
            If Not apstrComType = CON_SIIRE then
                agintGyoutaiTenpoCd =  cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, aplngLogonKigyoCd, agstrGyoutaiTenpoIndex, apblnConst_DebugMode)
            ELse
                agintGyoutaiTenpoCd = agstrGyoutaiTenpoIndex
            End If
        End Select
    Else
        agintHacchuCd  = cfRequestToCInt("intHacchuTenpo", 0)
        agintGyoutaiTenpoCd = cfRequestToCStr("intTenpo")
        agstrGyoutaiTenpoIndex = cfRequestToCStr("intTenpo")
    End If
    
    Set objBASP = Server.CreateObject("BASP21")
    If apstrComType = CON_SIIRE Then
        aglngKigyoCd        = cfRequestToCLng("lngKigyo", 0)
        agstrKigyoNm        = cfRequestToCStrWithBASP("strKigyoNm", objBASP)
        agLngShiiresakiCd   = cfRequestToCLng("lngLogonKigyoCd", 0)
        agintHaisoKbn       = 0
    Else
        aglngKigyoCd        = cfRequestToCLng("lngLogonKigyoCd", 0)
        agLngShiiresakiCd   = cfRequestToCStr("intShiiresaki")
    End If
    agstrShiiresakiNm   = cfRequestToCStrWithBASP("strShiiresakiNm", objBASP)
    Set objBASP = Nothing
    
    '取扱食材、項目名セット
    Select Case agintFood
        Case P_CON_FOOD_NOW   agintFoodNm = "取引中"
        Case P_CON_FOOD_ALL   agintFoodNm = "全て"
        Case P_CON_FOOD_FIN   agintFoodNm = "取引終了"
    End Select
    
    '登録状況、項目名セット
    Select Case agintStatus
        Case P_CON_STATUS_ALL           agintStatusNm = "全て"
        Case P_CON_STATUS_CONFIGURED    agintStatusNm = "設定済み"
        Case P_CON_STATUS_ORDER_NO      agintStatusNm = "発注未設定"
        Case P_CON_STATUS_STOCK_NO      agintStatusNm = "在庫未設定"
        Case P_CON_STATUS_NONE          agintStatusNm = "未設定"
    End Select
    
    '大分類の要素セット
    agDaibunruiArr = (Split(agstrDaiBunruiCd, ","))
    
    '中分類の要素セット
    agChubunruiArr = (Split(agstrChuBunruiCd, ","))
    
    '仕入先の要素セット
    agShiiresakiArr = (Split(agLngShiiresakiCd, ","))
    
    'フェーズ決定
    apstrPhase = cfRequestToCInt("processing", 0)
    
    'ｵｰﾀﾞｰﾌﾞｯｸ制御初期値設定
    apintOB = 0
    
    '<共通SQL関数>
    Set agObjArgument_Tenpo = New Argument_TenpoShiyoShokuzai
    agObjArgument_Tenpo.Select_KigyoItem = True
    agObjArgument_Tenpo.Select_ShiiresakiItem = True
    If apstrComType = CON_SIIRE then
        If Not agObjArgument_Tenpo.IsUseTmpTable Then
            agObjArgument_Tenpo.Condition_KigyoCd = aglngKigyoCd
        End If
    End If
    
    Set agObjArgument_Gyotai = New Argument_KigyoGyotaiShokuzai
    agObjArgument_Gyotai.Select_KigyoItem = True
    agObjArgument_Gyotai.Select_ShiiresakiItem = True

    '「登録状況」が未設定の場合、表示モード=3(未選択分)に設定
    '→Rev 14.10.2 未設定で検索した場合も選択分、未選択分、全件が表示できるように変更
'   If agintStatus = P_CON_STATUS_NONE Then
'        apintMode = 3
'    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMeisai_Search_ajaxMain()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' 返却データ作成（HTML作成）
    '--------------------------------------------------------
    Response.Clear()
    Select Case apintDefault_ErrCd
        Case P_CON_MEISAI_RESULT_ERROR                      '-- エラー発生
            Response.Write("err")
        Case P_CON_MEISAI_RESULT_DATA_NONE                  '-- データ無し
            Response.Write("data_none")
        Case P_CON_MEISAI_RESULT_SUCCESS                    '-- 処理成功
            If apstrUpdateFlg = "2" Then
                '表示内容変更の場合⇒明細表示部のみロード
                Call asCreateHtml_Meisai_Search_Main()
            Else
                '検索、更新の場合⇒検索条件部+明細表示部をロード
                Call asCreateHtml_Meisai_Search()
            End If
    End Select
    Set agObjArgument_Tenpo = Nothing
    Set agObjArgument_Gyotai = Nothing
    
    
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名      : Sub asMeisai_Search_ajaxMain()
'*  機能概要    : データ取得処理を実行
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'************************************************************************
    Dim xstrUpdateDate
    
    '--------------------------------------------------
    ' ｵｰﾀﾞｰﾌﾞｯｸ制御(店舗・仕入先の場合のみ）
    '--------------------------------------------------
    If apstrComType = CON_SIIRE OR  apstrComType = CON_TENPO Then
        If Not afOrderBookCheck() Then Exit Sub
    End If
    
    '--------------------------------------------------
    ' ｵｰﾀﾞｰﾌﾞｯｸ制御_OBメンテ区分(仕入先の場合のみ）
    '--------------------------------------------------
    If apstrComType = CON_SIIRE Then
        If Not afOrderBookCheck2() Then Exit Sub
    End If
    
    '--------------------------------------------------
    ' ワークテーブル操作
    '--------------------------------------------------
    
    '作成日時＝ワークテーブル作成時間
    agstrSysDate = CStr(Trim(Request("hidCreateDate")))
    
    'ワーク更新
    If apintUpdate = 1 Then
        If Not afUpdateWkData() Then Exit Sub
    End If
    
    'Call csOutputLogDebug("asMeisai_Search_ajaxMain(meisai_ajax_search_vbs.asp)", "apstrPhase=" & apstrPhase, apblnConst_DebugMode)
    If apstrPhase = P_CON_WK_UPDATE Then
        'Call csOutputLogDebug("asMeisai_Search_ajaxMain(meisai_ajax_search_vbs.asp)", "apintUpdate_M=" & apintUpdate_M, apblnConst_DebugMode)
        'Call csOutputLogDebug("asMeisai_Search_ajaxMain(meisai_ajax_search_vbs.asp)", "apintOB=" & apintOB, apblnConst_DebugMode)
        If apintUpdate_M = 1 Then
            If apintOB = 2 Then
                'OB更新権限なし
                objconn.BeginTrans
                xstrUpdateDate = cfSetDatetime()
                If Not afUpdateEndDate(xstrUpdateDate) Then
                    objConn.RollbackTrans
                    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
                    Exit Sub
                End If
                objConn.CommitTrans
            Else
                '履歴更新
                If Not afRireki() Then Exit Sub
                'マスタ更新
                If Not afUpdate() Then Exit Sub
                '作成日時＝システム日付
                agstrSysDate = cfSetDatetime()
                
                If Not afDeleteWkData() Then Exit Sub
                If Not afCreateWkData() Then Exit Sub
            End If
        Else
            '----------------------------------------------
            '　表示データ取得
            '----------------------------------------------
            if apintDefault_ErrCd <> P_CON_MEISAI_RESULT_ERROR then
                If Not afCreateSQL() Then Exit Sub
            End If
        End If
        
    Else
        '■ワークテーブル削除,作成（検索実行時)
        'マスタ更新
        If apintUpdate = 1 AND apintOB <> 2 Then
            '履歴更新
            If Not afRireki() Then Exit Sub
            'マスタ更新
            If Not afUpdate() Then Exit Sub
        End If
        
        '作成日時＝システム日付
        agstrSysDate = cfSetDatetime()
        
        If Not afDeleteWkData() Then Exit Sub
        If Not afCreateWkData() Then Exit Sub
        
        '----------------------------------------------
        '　表示データ取得
        '----------------------------------------------
        if apintDefault_ErrCd <> P_CON_MEISAI_RESULT_ERROR then
            If Not afCreateSQL() Then Exit Sub
        End If
    End If
End Sub


Function afOrderBookCheck()
'************************************************************************
'*  関数名      : Sub afOrderBookCheck()
'*  機能概要    : ｵｰﾀﾞｰﾌﾞｯｸ制御
'*  引数        : 無し
'*  戻り値      : true:成功 false:失敗
'*  備考        : ﾛｸﾞｲﾝﾕｰｻﾞが店舗or仕入先の場合
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xTable()
Dim xControl
Dim xColumn
Dim xCode

    afOrderBookCheck = false

    '■「仕入先」ユーザ
    If apstrComType = CON_SIIRE Then
        xControl    = "M_発注分類制御_仕入先"
        xColumn     = "仕入先CD"
        xCode       = agLngShiiresakiCd
    '■「店舗」ユーザ
    Else
        xControl    = "M_発注分類制御_店舗"
        xColumn     = "店舗CD"
        xCode       = agintGyoutaiTenpoCd
    End If

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT OB制御区分 "

    '■「仕入先」ユーザ
    If apstrComType = CON_SIIRE Then
        xSql = xSql & " ,優先順位権限区分 "
    End If

    xSql = xSql & " FROM " & xControl
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & " AND " & xColumn & " = ?"
    xSql = xSql & " AND 発注分類CD = ?"
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    Call xParameterList.AddNumeric(xCode, 8, 0)                 '店舗CD,仕入先CD…Numeric(4, 0)
    Call xParameterList.AddNumeric(agintHacchuCd, 4, 0)         '発注分類CD…Numeric(4, 0)
    '■「仕入先」ユーザ
    If apstrComType = CON_SIIRE Then
        Select Case agintUnit
        Case P_CON_UNIT_GYOTAI
            xSql = xSql & " AND Key区分 = 0 "
        Case P_CON_UNIT_TENPO
            xSql = xSql & " AND Key区分 = 1 "
        End Select
        '◆key区分(0:業態　1:店舗)
        xSql = xSql & " AND KeyCD = ?"
        Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 8, 0)   '業態CDか店舗CD…Numeric(8, 0)
    End If
    
    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xTable, "afOrderBookCheck(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    Case SQL_DATA_NONE
        apintOB = 0
    Case Else
        'SQL_SUCCESS
        apintOB = cfTryCInt(xTable(0,0), 0)
        If apstrComType = CON_SIIRE Then
           apintYuusen = CInt(xTable(1,0))
        End If
    End Select
    
    Set xParameterList = Nothing
    
    afOrderBookCheck = true
    
End Function


Function afOrderBookCheck2()
'************************************************************************
'*  関数名      : Sub afOrderBookCheck2()
'*  機能概要    : ｵｰﾀﾞｰﾌﾞｯｸ制御
'*  引数        : 無し
'*  戻り値      : true:成功 false:失敗
'*  備考        : ﾛｸﾞｲﾝﾕｰｻﾞが仕入先の場合
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.7.11  OBﾒﾝﾃ区分=1(可)の場合、優先順位変更可とする by 福岡
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xTable()

    afOrderBookCheck2 = false

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT OBﾒﾝﾃ区分 "
    xSql = xSql & " FROM M_企業仕入先 "
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & " AND 仕入先CD = ?"
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    Call xParameterList.AddNumeric(agLngShiiresakiCd, 8, 0)     '仕入先CD…Numeric(4, 0)

    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xTable, "afOrderBookCheck2(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    Case SQL_DATA_NONE
        apintOB = 0
    Case Else
        'SQL_SUCCESS
        If CInt(xTable(0,0)) = 1 Then
            apintOB = 0
            apintYuusen = 1
        ElseIf CInt(xTable(0,0)) <> 1 AND CInt(xTable(0,0)) <> 2 Then
            apintOB = 2
        End IF
    End Select

    Set xParameterList = Nothing
    afOrderBookCheck2 = true
End Function


Function afDeleteWkData()
'************************************************************************
'*  関数名      : Sub afDeleteWkData()
'*  機能概要    : ワークテーブル削除
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt
    
    afDeleteWkData = false
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " DELETE FROM [WM_ｵｰﾀﾞﾌﾞｯｸ]"
    xSql = xSql & " WHERE [企業CD]  = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
    Call xParameterList.AddVarchar(agstrSessionID,20)   'SESSIONID…Varchar(20)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afDeleteWkData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    End If
    
    If apstrComType = CON_SIIRE Then
        xParameterList.Clear()
        'SQL文
        xSql = ""
        xSql = xSql & "DELETE FROM [WM_店舗別食材終了日設定] "
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(agstrSysDate, 19)        '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
        
        'DELETE実行
        If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afDeleteWkData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
            apintResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        End If
    End If
    Set xParameterList = Nothing
    
    afDeleteWkData = True
    
End Function


Function afCreateWkData()
'************************************************************************
'*  関数名      : Sub afCreateWkData()
'*  機能概要    : ワークテーブル作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'*              : Rev 14.10.2  表示順に「優先順位」を追加 by 森川
'*              : Rev 15.2.23  取扱食材の絞込み条件に取扱終了日（在庫）を追加 by 酒匂
'*              : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 20.3.4   【保守対応】No.111 オーダーブックで複数指定をするとエラーになる(help-5316) by 吉村み
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt
Dim xTable
Dim xColumn
Dim xMaster
Dim xCnt
Dim xstrArrCd
Dim xHacchuCd

Dim xKubunTbl()
Dim xKubunCnt
Dim xKubun          '発注分類の使用区分（0:在庫・発注で表示　1:発注でのみ表示　2:在庫でのみ表示）
Dim xIdx
    
    afCreateWkData = false
    
'On Error Resume Next
    
    Select Case agintUnit
    Case P_CON_UNIT_GYOTAI
        xTable  = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
        xColumn = "業態CD"
        xMaster = "M_業態発注分類"
        xHacchuCd = agintHacchuGyotaiCd
    Case P_CON_UNIT_TENPO
        xTable  = "M_ｵｰﾀﾞﾌﾞｯｸ"
        xColumn = "店舗CD"
        xMaster = "M_発注分類"
        xHacchuCd = agintHacchuTenpoCd
    End Select
    
    '選択中の発注分類の使用区分を取得
    Set xParameterList = New ParameterList
    'SQL文
     If apstrComType = CON_SIIRE Then
        xKubun = P_CON_USE_KUBUN_HACCHU_ONLY
    Else
        xSql = xSql & " SELECT 使用区分"
        xSql = xSql & " FROM  " & xMaster
        xSql = xSql & " WHERE "
        xSql = xSql & "     企業CD = ?"
        xSql = xSql & " AND 発注分類CD = ?"
        xSql = xSql & " AND " & xColumn & " = ?"
        Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
        Call xParameterList.AddNumeric(agintHacchuCd, 4, 0)         '発注分類CD…Numeric(4, 0)
        Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
        
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, xKubunCnt, xKubunTbl, "afCreateWkData(meisai_ajax_serch_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Case SQL_NG
            apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        Case SQL_DATA_NONE
            apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        Case Else
            'SQL_SUCCESS
            xKubun     = CInt(xKubunTbl(0,0))
        End Select
    End If        
    xParameterList.Clear()
    
    'SQL文
    xSql = "INSERT INTO WM_ｵｰﾀﾞﾌﾞｯｸ ("
    xSql = xSql & " SESSIONID"
    xSql = xSql & ",作成日時"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",発注分類CD"
    xSql = xSql & ",食材CD"
    xSql = xSql & ",食材名称"
    xSql = xSql & ",優先順位"
    xSql = xSql & ",新優先順位"
    xSql = xSql & ",表示色"
    xSql = xSql & ",大分類CD"
    xSql = xSql & ",大分類名称"
    xSql = xSql & ",中分類CD"
    xSql = xSql & ",中分類名称"
    xSql = xSql & ",規格"
    xSql = xSql & ",選択"
    xSql = xSql & ",仕入先CD"
    xSql = xSql & ",仕入先名称"
    xSql = xSql & ",配送区分"
    xSql = xSql & ",検索ﾌﾗｸﾞ"
    xSql = xSql & ",取扱開始日"
    xSql = xSql & ",取扱終了日"
    xSql = xSql & ",取扱終了日_在庫"
    xSql = xSql & ",登録日付"
    xSql = xSql & ",承認ﾌﾗｸﾞ"
    xSql = xSql & ",食材ｶﾅ名称"
    xSql = xSql & ")"
    'SELECT
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & " ? AS SESSIONID"
    xSql = xSql & ",? AS 作成日時"
    Call xParameterList.AddVarchar(agstrSessionID,20)   'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(agstrSysDate,19)     '作成日時…Varchar(19)
    xSql = xSql & ",WK_食材情報.企業CD"
    xSql = xSql & ",WK_食材情報." & xColumn & " AS 店舗CD"
    xSql = xSql & ",? AS 発注分類CD"
    Call xParameterList.AddNumeric(xHacchuCd, 4, 0) '発注分類CD…Numeric(4, 0)
    xSql = xSql & ",WK_食材情報.企業食材CD AS 食材CD"
    xSql = xSql & ",WK_食材情報.企業食材名称 AS 食材名称"
    xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
    xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位 AS 新優先順位"
    xSql = xSql & ",ISNULL(WK_ｵｰﾀﾞﾌﾞｯｸ.表示色,0) AS 表示色"
    xSql = xSql & ",WK_食材情報.大分類CD"
    xSql = xSql & ",M_大分類.大分類名称"
    xSql = xSql & ",WK_食材情報.中分類CD"
    xSql = xSql & ",M_中分類.中分類名称"
    Select Case agintUnit
    Case P_CON_UNIT_GYOTAI
        xSql = xSql & ",CASE WHEN WK_食材情報.新仕入先開始日 > ?"
        xSql = xSql & " THEN WK_食材情報.規格"
        xSql = xSql & " ELSE WK_食材情報.新規格"
        xSql = xSql & " END AS 規格"
        Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '新仕入先開始日…Varchar(10)
    Case P_CON_UNIT_TENPO
        xSql = xSql & ",WK_食材情報.規格"
    End Select
    xSql = xSql & ",CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL THEN 0 ELSE 1 END AS 選択"
    If apstrComType = CON_SIIRE Then
        Select Case agintUnit
        Case P_CON_UNIT_GYOTAI
            xSql = xSql & ",CASE WHEN WK_食材情報.新仕入先開始日 > ?"
            xSql = xSql & " THEN WK_食材情報.仕入先CD"
            xSql = xSql & " ELSE WK_食材情報.新仕入先CD"
            xSql = xSql & " END AS 仕入先CD"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '新仕入先開始日…Varchar(10)
            xSql = xSql & ",CASE WHEN WK_食材情報.新仕入先開始日 > ?"
            xSql = xSql & " THEN 仕入先.仕入先略称"
            xSql = xSql & " ELSE 新仕入先.仕入先略称"
            xSql = xSql & " END AS 仕入先名称"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '新仕入先開始日…Varchar(10)
        Case P_CON_UNIT_TENPO
            xSql = xSql & ",WK_食材情報.仕入先CD"
            xSql = xSql & ",仕入先.仕入先略称"
        End Select
        xSql = xSql & ",0 AS 配送区分"
    Else
        Select Case agintUnit
        Case P_CON_UNIT_GYOTAI
            xSql = xSql & ",CASE WHEN WK_食材情報.配送部門CD <> 0"
            xSql = xSql & " THEN WK_食材情報.配送部門CD"
            xSql = xSql & " ELSE CASE WHEN WK_食材情報.新仕入先開始日 > ? THEN WK_食材情報.仕入先CD ELSE WK_食材情報.新仕入先CD END"
            xSql = xSql & " END AS 仕入先CD"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '新仕入先開始日…Varchar(10)
            xSql = xSql & ",CASE WHEN WK_食材情報.配送部門CD <> 0"
            xSql = xSql & " THEN '(配送)' + WK_配送部門.店舗名称"
            xSql = xSql & " ELSE CASE WHEN WK_食材情報.新仕入先開始日 > ? THEN 仕入先.仕入先略称 ELSE 新仕入先.仕入先略称 END"
            xSql = xSql & " END AS 仕入先名称"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '新仕入先開始日…Varchar(10)
        Case P_CON_UNIT_TENPO
            xSql = xSql & ",CASE WHEN WK_食材情報.配送部門CD <> 0"
            xSql = xSql & " THEN WK_食材情報.配送部門CD"
            xSql = xSql & " ELSE WK_食材情報.仕入先CD"
            xSql = xSql & " END AS 仕入先CD"
            xSql = xSql & ",CASE WHEN WK_食材情報.配送部門CD <> 0"
            xSql = xSql & " THEN '(配送)' + WK_配送部門.店舗名称"
            xSql = xSql & " ELSE 仕入先.仕入先略称"
            xSql = xSql & " END AS 仕入先名称"
        End Select
        xSql = xSql & ",CASE WHEN WK_食材情報.配送部門CD = 0 THEN 0 ELSE 1 END AS 配送区分"
    End If
    xSql = xSql & ",1 AS 検索ﾌﾗｸﾞ"  '←※使っていない
    Select Case agintUnit
    Case P_CON_UNIT_GYOTAI
        xSql = xSql & ",CASE WHEN WK_食材情報.新仕入先開始日 > ?"
        xSql = xSql & " THEN WK_食材情報.取扱開始日"
        xSql = xSql & " ELSE WK_食材情報.新取扱開始日"
        xSql = xSql & " END AS 取扱開始日"
        Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '新仕入先開始日…Varchar(10)
    Case P_CON_UNIT_TENPO
        xSql = xSql & ",WK_食材情報.取扱開始日"
    End Select  
    If xKubun = P_CON_USE_KUBUN_ZAIKO_ONLY Then
        xSql = xSql & ",'9999/99/99' AS 取扱終了日"
    Else     
        Select Case agintUnit
        Case P_CON_UNIT_GYOTAI
            xSql = xSql & ",CASE WHEN WK_食材情報.新仕入先開始日 > ?"
            xSql = xSql & " THEN WK_食材情報.取扱終了日"
            xSql = xSql & " ELSE WK_食材情報.新取扱終了日"
            xSql = xSql & " END AS 取扱終了日"
            Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '新仕入先開始日…Varchar(10)
        Case P_CON_UNIT_TENPO
            xSql = xSql & ",WK_食材情報.取扱終了日"
        End Select
    End If        
    If xKubun = P_CON_USE_KUBUN_HACCHU_ONLY Then  
        xSql = xSql & ",'9999/99/99' AS 取扱終了日_在庫"
    Else
        xSql = xSql & ",WK_食材情報.取扱終了日_在庫"
    End If
    xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.登録日付"
    xSql = xSql & ",1 AS 承認ﾌﾗｸﾞ"
    xSql = xSql & ",WK_食材情報.企業食材ｶﾅ名称 AS 食材ｶﾅ名称"
    
    '●FROM(WK_食材情報)
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " *"
    '◎FROM(xView)
    xSql = xSql & " FROM "
    xSql = xSql & "("
    Select Case agintUnit
    Case P_CON_UNIT_GYOTAI
        xSql = xSql & cfGetSubQuery_KigyoGyotaiShokuzai(agObjArgument_Gyotai)
    Case P_CON_UNIT_TENPO
        xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(aglngKigyoCd,agintGyoutaiTenpoCd,agObjArgument_Tenpo)
    End Select
    xSql = xSql & ") AS xView "
    '◎WHERE(xView)
    xSql = xSql & " WHERE xView.企業CD= ? "
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)                      '企業CD…Numeric(8, 0)
    xSql = xSql & " AND xView." & xColumn & "= ? "
    Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)               '業態CD,店舗CD…Numeric(4, 0)
    
    '大分類CD
    If left(agstrDaiBunruiCd,1) <> "0" Then
        xstrArrCd = Split(agstrDaiBunruiCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
            If xIdx = 0 Then
                xSql = xSql & " AND ( xView.大分類CD = ?"
                Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)         '大分類CD…Numeric(4)
            Else
                xSql = xSql & " OR xView.大分類CD = ?"
                Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)         '大分類CD…Numeric(4)
            End If
        Next
        xSql = xSql + ")"
    End If
    '中分類CD
    If left(agstrChuBunruiCd,1) <> "0" Then
        xstrArrCd = Split(agstrChuBunruiCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
            If xIdx = 0 Then
                xSql = xSql & " AND ( xView.中分類CD = ?"
                Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)         '中分類CD…Numeric(4)
            Else
                xSql = xSql & " OR xView.中分類CD = ?"
                Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)         '中分類CD…Numeric(4)
            End If
        Next
        xSql = xSql + ")"
    End If
    '更新日付
    If left(agstrLastUpdateDate,1)<>"0" Then
        xSql = xSql & " AND xView.更新日付 >= ?"
        Call xParameterList.AddVarchar(agstrLastUpdateDate,19)              '更新日付…Varchar(19)
    End If
    If agintUnit = P_CON_UNIT_TENPO Then
        '新仕入先開始日による新旧が有る項目の取得
        If left(agstrRecordDate,1)<>"0" Then
            xSql = xSql & " AND xView.開始日 <= ?"
            xSql = xSql & " AND xView.終了日 > ?"
            Call xParameterList.AddVarchar(agstrRecordDate,19)                  '基準日…Varchar(19)
            Call xParameterList.AddVarchar(agstrRecordDate,19)                  '基準日…Varchar(19)
        End If
    End If
    '企業食材CD
    Select Case agintFoodRange
    Case P_CON_FOODRANGE_VALUE
        If agstrFoodCode_From<>"" Then
            xSql = xSql & " AND xView.企業食材CD = ?"
            Call xParameterList.AddVarchar(agstrFoodCode_From,13)       '企業食材CD…Varchar(13)
        End If
    Case P_CON_FOODRANGE_MULTI
        If agstrFoodCode_From<>"" Then
            xstrArrCd = Split(agstrFoodCode_From, ",")
            For xIdx = 0 To UBound(xstrArrCd)
                If xIdx = 0 Then
                    xSql = xSql & " AND ( xView.企業食材CD = ?"
                    Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)  '企業食材CD…Varchar(13)
                Else
                    xSql = xSql & " OR xView.企業食材CD = ?"
                    Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)  '企業食材CD…Varchar(13)
                End If
            Next
            xSql = xSql + ")"
        End If
    Case P_CON_FOODRANGE_FRONTMATCH
        If agstrFoodCode_From<>"" Then
            xSql = xSql & " AND xView.企業食材CD Like ? "
            Call xParameterList.AddVarchar(agstrFoodCode_From & "%",14) '企業食材CD…Varchar(14)
        End If
    Case P_CON_FOODRANGE_FANGE
        If (agstrFoodCode_From <> "") Then
           xSql = xSql & " AND xView.企業食材CD >= ? "
           Call xParameterList.AddVarchar(agstrFoodCode_From, 13)   '企業食材CD…Varchar(13)
        End If
        If (agstrFoodCode_To <> "") Then
           xSql = xSql & " AND xView.企業食材CD <= ? "
           Call xParameterList.AddVarchar(agstrFoodCode_To, 13)     '企業食材CD…Varchar(13)
        End If
    End Select
    '企業食材名称
    If agstrFoodName<>"" Then
        xSql = xSql & " AND xView.企業食材名称 Like ?"
        Call xParameterList.AddVarchar("%" & agstrFoodName & "%",52)    '企業食材名称…Varchar(52)
    End If
    '仕入先CD
    xstrArrCd = Split(agLngShiiresakiCd, ",")
    If xstrArrCd(0) <> "0" Then
        xstrArrCd = Split(agLngShiiresakiCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
            agLngShiiresakiCd = Trim(xstrArrCd(xIdx))
            If xIdx = 0 Then
                If Left(agLngShiiresakiCd,8)="00000000" then
                    '配送部門CD
                    agLngShiiresakiCd = right(agLngShiiresakiCd,4)
                    xSql = xSql & " AND (xView.配送部門CD = ?"
                    Call xParameterList.AddNumeric(agLngShiiresakiCd,4,0)       '配送部門CD…Numeric(4)
                ELSE
                    agLngShiiresakiCd = left(agLngShiiresakiCd,8)
                    '仕入先ﾛｸﾞｲﾝ時
                    If apstrComType = CON_SIIRE Then
                        xSql = xSql & " AND( "
                    Else
                        xSql = xSql & " AND(( "
                    End If
                    Select Case agintUnit
                    Case P_CON_UNIT_GYOTAI
                        xSql = xSql & " CASE WHEN xView.新仕入先開始日 > ? THEN xView.仕入先CD"
                        xSql = xSql & "     ELSE xView.新仕入先CD END = ?"
                        Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '作成日時…Varchar(10)
                        Call xParameterList.AddNumeric(agLngShiiresakiCd,8,0)       '仕入先CD…Varchar(8)
                    Case P_CON_UNIT_TENPO
                        xSql = xSql & " xView.仕入先CD = ?"
                        Call xParameterList.AddNumeric(agLngShiiresakiCd,8,0)       '仕入先CD…Varchar(8)
                    End Select
                    '仕入先ﾛｸﾞｲﾝ時以外
                    If apstrComType <> CON_SIIRE Then
                        xSql = xSql & " AND  xView.配送部門CD = 0)"
                    End If
                End If
            Else
                If Left(agLngShiiresakiCd,8)="00000000" then
                    '配送部門CD
                    agLngShiiresakiCd = right(agLngShiiresakiCd,4)
                    xSql = xSql & " OR xView.配送部門CD = ?"
                    Call xParameterList.AddNumeric(agLngShiiresakiCd,4,0)       '配送部門CD…Numeric(4)
                ELSE
                    agLngShiiresakiCd = left(agLngShiiresakiCd,8)
                    '仕入先ﾛｸﾞｲﾝ時
                    If apstrComType = CON_SIIRE Then
                        xSql = xSql & " OR "
                    Else
                        xSql = xSql & " OR( "
                    End If
                    Select Case agintUnit
                    Case P_CON_UNIT_GYOTAI
                        xSql = xSql & " CASE WHEN xView.新仕入先開始日 > ? THEN xView.仕入先CD"
                        xSql = xSql & "     ELSE xView.新仕入先CD END = ?"
                        Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '作成日時…Varchar(10)
                        Call xParameterList.AddNumeric(agLngShiiresakiCd,8,0)       '仕入先CD…Varchar(8)
                    Case P_CON_UNIT_TENPO
                        xSql = xSql & " xView.仕入先CD = ?"
                        Call xParameterList.AddNumeric(agLngShiiresakiCd,8,0)       '仕入先CD…Varchar(8)
                    End Select
                    '仕入先ﾛｸﾞｲﾝ時以外
                    If apstrComType <> CON_SIIRE Then
                        xSql = xSql & " AND  xView.配送部門CD = 0)"
                    End If
                End If
            End If
        Next
        xSql = xSql + ")"
    End If
    '取扱食材
    If agintFood <> P_CON_FOOD_ALL And Left(agstrRecordDate,1) <> "0" Then
        Select Case xKubun
        Case P_CON_USE_KUBUN_HACCHU_ONLY        '発注でのみ使用
            Select Case agintUnit
            Case P_CON_UNIT_GYOTAI
                xSql = xSql & " AND CASE WHEN xView.新仕入先開始日 > ? THEN ISNULL(xView.取扱終了日,'9999/99/99')"
                xSql = xSql & "     ELSE ISNULL(xView.取扱終了日,'9999/99/99') END"
                Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '作成日時…Varchar(10)

            Case P_CON_UNIT_TENPO
                xSql = xSql & " AND ISNULL(xView.取扱終了日,'9999/99/99')"
            End Select 
            Select Case agintFood
            Case P_CON_FOOD_NOW '取引中
                xSql = xSql & "  >= ?"
            Case P_CON_FOOD_FIN '取引終了
                xSql = xSql & "  < ?"
            End Select
            Call xParameterList.AddVarchar(LEFT(agstrRecordDate,10),10)   '基準日…Varchar(10)                        
        Case P_CON_USE_KUBUN_ZAIKO_ONLY         '在庫でのみ使用
            Select Case agintFood
            Case P_CON_FOOD_NOW '取引中
                xSql = xSql & " AND ISNULL(xView.取扱終了日_在庫,'9999/99/99') >= ?"
            Case P_CON_FOOD_FIN '取引終了
                xSql = xSql & " AND ISNULL(xView.取扱終了日_在庫,'9999/99/99') < ?"
            End Select
            Call xParameterList.AddVarchar(LEFT(agstrRecordDate,10),10)   '基準日…Varchar(10)
        Case P_CON_USE_KUBUN_ZAIKO_AND_HACCHU   '在庫・発注で使用
            xSql = xSql & " AND ("
            Select Case agintUnit
            Case P_CON_UNIT_GYOTAI
                xSql = xSql & " CASE WHEN xView.新仕入先開始日 > ? THEN ISNULL(xView.取扱終了日,'9999/99/99')"
                xSql = xSql & "     ELSE ISNULL(xView.取扱終了日,'9999/99/99') END"
                Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)   '作成日時…Varchar(10)
            Case P_CON_UNIT_TENPO
                xSql = xSql & " ISNULL(xView.取扱終了日,'9999/99/99')"
            End Select    
            Select Case agintFood
            Case P_CON_FOOD_NOW '取引中
                xSql = xSql & "  >= ?"
            Case P_CON_FOOD_FIN '取引終了
                xSql = xSql & "  < ?"
            End Select    
            Select Case agintFood
            Case P_CON_FOOD_NOW '取引中
                xSql = xSql & " OR  ISNULL(xView.取扱終了日_在庫,'9999/99/99') >= ?"
            Case P_CON_FOOD_FIN '取引終了
                xSql = xSql & " AND ISNULL(xView.取扱終了日_在庫,'9999/99/99') < ?"
            End Select
            xSql = xSql & " )"          
            Call xParameterList.AddVarchar(LEFT(agstrRecordDate,10),10)   '基準日…Varchar(10)
            Call xParameterList.AddVarchar(LEFT(agstrRecordDate,10),10)   '基準日…Varchar(10)
        End Select
    End If
    '◎WHERE(xView)ココマデ
    
    xSql = xSql & ") AS WK_食材情報"
    '●FROM(WK_食材情報)ココマデ
    
    'JOIN　大分類名称の取得
    xSql = xSql & " LEFT JOIN M_大分類"
    xSql = xSql & " ON  WK_食材情報.企業CD   = M_大分類.企業CD"
    xSql = xSql & " AND WK_食材情報.大分類CD = M_大分類.大分類CD"
    
    'JOIN　中分類名称の取得
    xSql = xSql & " LEFT JOIN M_中分類"
    xSql = xSql & " ON  WK_食材情報.企業CD   = M_中分類.企業CD"
    xSql = xSql & " AND WK_食材情報.中分類CD = M_中分類.中分類CD"
    xSql = xSql & " AND WK_食材情報.大分類CD = M_中分類.大分類CD"
    
    'JOIN ■仕入先名称の取得
    If apstrComType = CON_HONBU OR apstrComType = CON_TENPO Then
        xSql = xSql & " LEFT JOIN M_企業仕入先 仕入先"
        xSql = xSql & " ON  WK_食材情報.企業CD   = 仕入先.企業CD"
        xSql = xSql & " AND WK_食材情報.仕入先CD = 仕入先.仕入先CD"
        if agintUnit = P_CON_UNIT_GYOTAI then
            xSql = xSql & " LEFT JOIN M_企業仕入先 新仕入先"
            xSql = xSql & " ON  WK_食材情報.企業CD   = 新仕入先.企業CD"
            xSql = xSql & " AND WK_食材情報.新仕入先CD = 新仕入先.仕入先CD"
        End If
        xSql = xSql & " LEFT JOIN M_店舗 WK_配送部門"
        xSql = xSql & " ON  WK_食材情報.企業CD     = WK_配送部門.企業CD"
        xSql = xSql & " AND WK_食材情報.配送部門CD = WK_配送部門.店舗CD"
    ElseIf apstrComType = CON_SIIRE Then
        xSql = xSql & " LEFT JOIN M_仕入先 仕入先"
        xSql = xSql & " ON WK_食材情報.仕入先CD = 仕入先.仕入先CD"
        if agintUnit = P_CON_UNIT_GYOTAI then
            xSql = xSql & " LEFT JOIN M_仕入先 新仕入先"
            xSql = xSql & " ON WK_食材情報.新仕入先CD = 新仕入先.仕入先CD"
        End If
    End If
    
    'JOIN (ViewとTable)
    xSql = xSql & " LEFT JOIN " & xTable & " AS WK_ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & " ON  WK_食材情報.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
    xSql = xSql & " AND WK_食材情報." & xColumn & " = WK_ｵｰﾀﾞﾌﾞｯｸ." & xColumn
    xSql = xSql & " AND WK_食材情報.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
    xSql = xSql & " AND WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ?"
    Call xParameterList.AddNumeric(xHacchuCd, 4, 0)         '発注分類CD…Numeric(4, 0)
    
    '●WHERE(WK_食材情報)
    xSql = xSql & " WHERE WK_食材情報.企業CD= ?"
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
    
    '登録状況
    If agintStatus <> P_CON_STATUS_ALL Then
        If agintStatus = P_CON_STATUS_CONFIGURED Then
            '設定済
            xSql = xSql & " AND EXISTS "
        Else
            '＊＊未設定
            xSql = xSql & " AND NOT EXISTS "
        End If
        
        xSql = xSql & "(SELECT 'X'"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & " FROM M_ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & " LEFT JOIN M_発注分類"
        xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD "
        xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD "
        xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
        xSql = xSql & " WHERE M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
        Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
        xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材情報.企業食材CD "
        Select Case agintStatus
        Case P_CON_STATUS_ORDER_NO '発注未設定
            xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 1 ) "
        Case P_CON_STATUS_STOCK_NO '在庫未設定
            xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 2 ) "
        End Select
        If apblnShowFlg = "False" AND agintStatus = P_CON_STATUS_CONFIGURED Then
            xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 1 ) "
        End If
        xSql = xSql & " UNION ALL"
        xSql = xSql & " "
        xSql = xSql & " SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & " FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & " LEFT JOIN M_業態発注分類 "
        xSql = xSql & " ON  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD "
        xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD "
        xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
        xSql = xSql & " WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
        Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
        xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材情報.企業食材CD "
        Select Case agintStatus
        Case P_CON_STATUS_ORDER_NO '発注未設定
            xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 1 ) "
        Case P_CON_STATUS_STOCK_NO '在庫未設定
            xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 2 ) "
        End Select
        If apblnShowFlg = "False" AND agintStatus = P_CON_STATUS_CONFIGURED Then
            xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 1 ) "
        End If
        xSql = xSql & ") AS A"
        xSql = xSql & ") "
    End If
    
    
    '▼------------------------------------企業未承認食材を含む場合のみUNION------------------------------------------------
    if (agintUnapproved = P_CON_UNAPPROVED_INCLUDE) then
        xSql = xSql & " "
        xSql = xSql & "UNION"
        xSql = xSql & " "
        'SELECT
        xSql = xSql & " SELECT DISTINCT"
        xSql = xSql & " ? AS SESSIONID"
        xSql = xSql & ",? AS 作成日時"
        Call xParameterList.AddVarchar(agstrSessionID,20)   'SESSIONID…Varchar(20)
        Call xParameterList.AddVarchar(agstrSysDate,19)     '作成日時…Varchar(19)
        xSql = xSql & ",WK_食材情報.企業CD"
        xSql = xSql & ",? AS 店舗CD"
        Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '店舗CD…Numeric(4, 0)
        xSql = xSql & ",? AS 発注分類CD"
        Call xParameterList.AddNumeric(agintHacchuCd, 4, 0) '発注分類CD…Numeric(4, 0)
        xSql = xSql & ",WK_食材情報.企業食材CD AS 食材CD"
        xSql = xSql & ",WK_企業食材名称.企業食材名称 AS 食材名称"
        xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
        xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位 AS 新優先順位"
        xSql = xSql & ",ISNULL(WK_ｵｰﾀﾞﾌﾞｯｸ.表示色,0) AS 表示色"
        xSql = xSql & ",WK_企業食材名称.大分類CD"
        xSql = xSql & ",M_大分類.大分類名称"
        xSql = xSql & ",WK_企業食材名称.中分類CD"
        xSql = xSql & ",M_中分類.中分類名称"
        xSql = xSql & ",WK_企業食材名称.規格"
        xSql = xSql & ",CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL THEN 0 ELSE 1 END AS 選択"
        xSql = xSql & ",WK_食材情報.業者CD AS 仕入先CD"
        xSql = xSql & ",M_仕入先.仕入先略称 AS 仕入先名称"
        xSql = xSql & ",0 AS 配送区分"
        '検索フラグ
        select case agintStatus
        case P_CON_STATUS_ALL
            xSql = xSql & ",1 AS 検索ﾌﾗｸﾞ"
        case P_CON_STATUS_CONFIGURED
            xSql = xSql & ",(CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL THEN 0 ELSE 1 END) AS 検索ﾌﾗｸﾞ"
        case P_CON_STATUS_ORDER_NO
            xSql = xSql & ",(CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD IS NULL THEN 1 ELSE 0 END) AS 検索ﾌﾗｸﾞ"
        case P_CON_STATUS_STOCK_NO
            xSql = xSql & ",(CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD IS NULL THEN 1 ELSE 0 END) AS 検索ﾌﾗｸﾞ"
        Case P_CON_STATUS_NONE
            xSql = xSql & ",1 AS 検索ﾌﾗｸﾞ"
        end select
        xSql = xSql & ",WK_食材情報.取扱開始日"
        xSql = xSql & ",WK_食材情報.取扱終了日"
        xSql = xSql & ",'9999/99/99' AS 取扱終了日_在庫" 
        xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.登録日付 "
        xSql = xSql & ",0 AS 承認ﾌﾗｸﾞ"
        xSql = xSql & ",WK_企業食材名称.企業食材ｶﾅ名称 AS 食材ｶﾅ名称"
        
        '●FROM(WK_食材情報)
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " 企業CD"
        xSql = xSql & ",企業食材CD"
        xSql = xSql & ",業者CD"
        xSql = xSql & ",MIN(取扱開始日) 取扱開始日" '取扱開始日 (同一食材CDで複数データがある場合は、MINをとる)
        xSql = xSql & ",MAX(取扱終了日) 取扱終了日" '取扱終了日 (同一食材CDで複数データがある場合は、MAXをとる)
        xSql = xSql & ",MAX(更新日付) 最終更新日"
        '◎FROM(M_業者食材)
        xSql = xSql & " FROM "
        xSql = xSql & "( "
        '【登録日付】
        xSql = xSql & afGetGyoshaSubQuery("登録日付",xParameterList)
        '【修正日付】
        xSql = xSql & " UNION "
        xSql = xSql & afGetGyoshaSubQuery("修正日付",xParameterList)
        '【企業反映日付】
        xSql = xSql & " UNION "
        xSql = xSql & afGetGyoshaSubQuery("企業反映日付",xParameterList)
        '【新規作成日時】
        xSql = xSql & " UNION "
        xSql = xSql & afGetGyoshaSubQuery("新規作成日時",xParameterList)
        xSql = xSql & ") AS M_業者食材 "
        xSql = xSql & " GROUP BY "
        xSql = xSql & " M_業者食材.企業CD"
        xSql = xSql & ",企業食材CD"
        xSql = xSql & ",業者CD"
        xSql = xSql & ") WK_食材情報"
        '●FROM(WK_食材情報)ココマデ
        
        xSql = xSql & " "
        'JOIN(WK_企業食材名称)
        xSql = xSql & " LEFT JOIN M_業者企業食材 WK_企業食材名称 "
        xSql = xSql & "       ON  WK_食材情報.企業CD = WK_企業食材名称.企業CD "
        xSql = xSql & "       AND WK_食材情報.企業食材CD = WK_企業食材名称.企業食材CD "
        xSql = xSql & "       AND WK_食材情報.最終更新日 = CASE WHEN WK_企業食材名称.修正日付 IS NULL THEN WK_企業食材名称.登録日付 ELSE WK_企業食材名称.修正日付 END "
        'JOIN(WK_ｵｰﾀﾞﾌﾞｯｸ)
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "(SELECT * FROM " & xTable
        xSql = xSql & " WHERE 企業CD=?"
        xSql = xSql & " AND " & xColumn & "=?"
        xSql = xSql & " AND 発注分類CD =? "
        Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
        Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
        Call xParameterList.AddNumeric(agintHacchuCd, 4, 0)         '発注分類CD…Numeric(4, 0)
        xSql = xSql & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ"
        xSql = xSql & " ON WK_食材情報.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
        xSql = xSql & " AND WK_食材情報.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
        'JOIN(WK_ｵｰﾀﾞﾌﾞｯｸ設定食材)
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "(SELECT 食材CD,企業CD," & xColumn
        xSql = xSql & " FROM " & xTable & ""
        xSql = xSql & " GROUP BY 食材CD,企業CD," & xColumn
        xSql = xSql & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ設定食材"
        xSql = xSql &  " ON WK_食材情報.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ設定食材.企業CD"
        xSql = xSql & " AND WK_食材情報.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ設定食材.食材CD"
        'JOIN(M_大分類)
        xSql = xSql & " LEFT JOIN M_大分類"
        xSql = xSql &  " ON WK_食材情報.企業CD   = M_大分類.企業CD"
        xSql = xSql & " AND WK_企業食材名称.大分類CD = M_大分類.大分類CD"
        'JOIN(M_中分類)
        xSql = xSql & " LEFT JOIN M_中分類"
        xSql = xSql & " ON  WK_食材情報.企業CD   = M_中分類.企業CD"
        xSql = xSql & " AND WK_企業食材名称.中分類CD = M_中分類.中分類CD"
        xSql = xSql & " AND WK_企業食材名称.大分類CD = M_中分類.大分類CD"
        'JOIN(M_仕入先)
        xSql = xSql & " LEFT JOIN M_仕入先 "
        xSql = xSql & " ON WK_食材情報.業者CD    = M_仕入先.仕入先CD"
        'JOIN(M_店舗別食材終了日設定)
        xSql = xSql & " LEFT JOIN M_店舗別食材終了日設定 AS 店舗別食材終了日 "
        xSql = xSql & " ON WK_食材情報.企業CD = 店舗別食材終了日.企業CD "
        xSql = xSql & " AND " & agintGyoutaiTenpoCd & " = 店舗別食材終了日.店舗CD "
        xSql = xSql & " AND WK_食材情報.企業食材CD = 店舗別食材終了日.企業食材CD "
        If agintUnit = P_CON_UNIT_TENPO Then
            'JOIN(M_店舗仕入)
            xSql = xSql & " LEFT JOIN M_店舗仕入先選択 M_店舗仕入"
            xSql = xSql & " ON  WK_食材情報.企業CD = M_店舗仕入.企業CD"
            xSql = xSql & " AND WK_食材情報.業者CD = M_店舗仕入.仕入先CD"
            xSql = xSql & " AND M_店舗仕入.店舗CD = ?"
            Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
        End If
        '●WHERE(WK_食材情報)
        '業者CD
        xSql = xSql & " WHERE WK_食材情報.業者CD=?"
        Call xParameterList.AddNumeric(agLngShiiresakiCd, 8, 0)         '仕入先CD…Numeric(8, 0)
        '企業CD
        xSql = xSql & " AND WK_食材情報.企業CD=?"
        Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)              '企業CD…Numeric(8, 0)
        '企業食材CD必須
        xSql = xSql & " AND WK_食材情報.企業食材CD <> ''"
        '大分類CD
        if left(agstrDaiBunruiCd,1) <> "0" then
            xstrArrCd = Split(agstrDaiBunruiCd, ",")
            For xIdx = 0 To UBound(xstrArrCd)
                If xIdx = 0 Then
                    xSql = xSql & " AND ( WK_企業食材名称.大分類CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)     '大分類CD…Numeric(4)
                Else
                    xSql = xSql & " OR WK_企業食材名称.大分類CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)     '大分類CD…Numeric(4)
                End If
            Next
            xSql = xSql + ")"
        end if
        '中分類CD
        if left(agstrChuBunruiCd,1) <> "0" then
            xstrArrCd = Split(agstrChuBunruiCd, ",")
            For xIdx = 0 To UBound(xstrArrCd)
                If xIdx = 0 Then
                    xSql = xSql & " AND ( WK_企業食材名称.中分類CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)     '中分類CD…Numeric(4)
                Else
                    xSql = xSql & " OR WK_企業食材名称.中分類CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)     '中分類CD…Numeric(4)
                End If
            Next
            xSql = xSql + ")"
        end if
        '更新日付
        if left(agstrLastUpdateDate,1)<>"0" then
            xSql = xSql & " AND WK_食材情報.最終更新日 >=?"
            Call xParameterList.AddVarchar(agstrLastUpdateDate,19)      '更新日付…Varchar(19)
        end if
        '企業食材CD
        Select Case agintFoodRange
            Case P_CON_FOODRANGE_VALUE
                If agstrFoodCode_From<>"" Then
                    xSql = xSql & " AND WK_食材情報.企業食材CD = ?"
                    Call xParameterList.AddVarchar(agstrFoodCode_From,13)       '企業食材CD…Varchar(13)
                End If
            Case P_CON_FOODRANGE_MULTI
                If agstrFoodCode_From<>"" Then
                    xstrArrCd = Split(agstrFoodCode_From, ",")
                    For xIdx = 0 To UBound(xstrArrCd)
                        If xIdx = 0 Then
                            xSql = xSql & " AND ( WK_食材情報.企業食材CD = ?"
                            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)  '企業食材CD…Varchar(13)
                        Else
                            xSql = xSql & " OR WK_食材情報.企業食材CD = ?"
                            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)  '企業食材CD…Varchar(13)
                        End If
                    Next
                    xSql = xSql + ")"
                End If
            Case P_CON_FOODRANGE_FRONTMATCH
                If agstrFoodCode_From<>"" Then
                    xSql = xSql & " AND WK_食材情報.企業食材CD Like ? "
                    Call xParameterList.AddVarchar(agstrFoodCode_From & "%",14) '企業食材CD…Varchar(14)
                End If
            Case P_CON_FOODRANGE_FANGE
                If agstrFoodCode_To<>"" Then
                    xSql = xSql & " AND WK_食材情報.企業食材CD >= ?"
                    Call xParameterList.AddVarchar(agstrFoodCode_From,13)   '企業食材CD…Varchar(13)
                    xSql = xSql & " AND WK_食材情報.企業食材CD <= ?"
                    Call xParameterList.AddVarchar(agstrFoodCode_To,13)     '企業食材CD…Varchar(13)
                End If
        End Select
        '企業食材名称
        if agstrFoodName<>"" then
            xSql = xSql & " AND WK_企業食材名称.企業食材名称 Like ?"
            Call xParameterList.AddVarchar("%" & agstrFoodName & "%",52)    '企業食材名称…Varchar(52)
        end if
        '取扱食材
        If agintFood <> P_CON_FOOD_ALL And Left(agstrRecordDate,1) <> "0" Then
            Select Case agintFood
            Case P_CON_FOOD_NOW '--取引中
                xSql = xSql & " AND EXISTS "
            Case P_CON_FOOD_FIN '--取引終了
                xSql = xSql & " AND NOT EXISTS "
            End Select
            xSql = xSql & "(SELECT * FROM ("
            If agObjArgument_Tenpo.IsUseTmpTable Then
                '新共通（中間テーブル利用する）
                xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(aglngKigyoCd,agintGyoutaiTenpoCd,agObjArgument_Tenpo)
            Else
                '旧共通（中間テーブル利用しない）
                xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(agObjArgument_Tenpo)
            End If        
            xSql = xSql & ") AS 企業店舗食材"
            xSql = xSql & " WHERE 企業店舗食材.企業CD = WK_食材情報.企業CD"
            xSql = xSql & " AND 企業店舗食材.企業食材CD = WK_食材情報.企業食材CD"
            xSql = xSql & " AND ISNULL(企業店舗食材.取扱終了日,'9999/99/99') >= ?"
            Call xParameterList.AddVarchar(LEFT(agstrRecordDate,10),10)    '取扱終了日…Varchar(10)
            xSql = xSql & ")"
        End If
        '登録状況
        If agintStatus <> P_CON_STATUS_ALL Then
            '■ｵｰﾀﾞｰﾌﾞｯｸ：設定済み選択時
            If agintStatus = P_CON_STATUS_CONFIGURED Then
                xSql = xSql & " AND EXISTS ( "
            Else
            '■ｵｰﾀﾞｰﾌﾞｯｸ：発注未設定 or 在庫未設定選択時
                xSql = xSql & " AND NOT EXISTS ( "
            End If
            xSql = xSql & " SELECT 'X' "
            xSql = xSql & " FROM ( "
            xSql = xSql & " SELECT M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
            xSql = xSql & " FROM M_ｵｰﾀﾞﾌﾞｯｸ "
            xSql = xSql & " LEFT JOIN M_発注分類"
            xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD "
            xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD "
            xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
            xSql = xSql & " WHERE "
            xSql = xSql & "     M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
            Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
            xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材情報.企業食材CD "
            '■ｵｰﾀﾞｰﾌﾞｯｸ：発注未設定選択時
            If agintStatus = P_CON_STATUS_ORDER_NO Then
                xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 1 ) "
            ElseIf agintStatus = P_CON_STATUS_STOCK_NO Then
            '■ｵｰﾀﾞｰﾌﾞｯｸ：在庫未設定選択時
                xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 2 ) "
            End If
            If apblnShowFlg = "False" AND agintStatus = P_CON_STATUS_CONFIGURED Then
                xSql = xSql & " AND ( M_発注分類.使用区分 = 0 OR M_発注分類.使用区分 = 1 ) "
            End If
            xSql = xSql & " UNION ALL "
            xSql = xSql & " SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
            xSql = xSql & " FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
            xSql = xSql & " LEFT JOIN M_業態発注分類 "
            xSql = xSql & " ON  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD "
            xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD "
            xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
            xSql = xSql & " WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
            Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
            xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材情報.企業食材CD "
            '■ｵｰﾀﾞｰﾌﾞｯｸ：発注未設定選択時
            If agintStatus = P_CON_STATUS_ORDER_NO Then
                xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 1 ) "
            ElseIf agintStatus = P_CON_STATUS_STOCK_NO Then
            '■ｵｰﾀﾞｰﾌﾞｯｸ：在庫未設定選択時
                xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 2 ) "
            End If
            If apblnShowFlg = "False" AND agintStatus = P_CON_STATUS_CONFIGURED Then
                xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 OR M_業態発注分類.使用区分 = 1 ) "
            End If
            xSql = xSql & " ) AS A "
            xSql = xSql & " ) "
        End If
        '承認済みを除外-----------------------------------------------------------------
        xSql = xSql & " AND "
        xSql = xSql & " NOT EXISTS( "
        xSql = xSql & "     SELECT * FROM "
        Select Case agintUnit
        Case P_CON_UNIT_GYOTAI
            xSql = xSql & "(" & cfGetSubQuery_KigyoGyotaiShokuzai(agObjArgument_Gyotai)
        Case P_CON_UNIT_TENPO
            xSql = xSql & "(" & cfGetSubQuery_TenpoShiyoShokuzai(aglngKigyoCd,agintGyoutaiTenpoCd,agObjArgument_Tenpo)
        End Select
        xSql = xSql & ") AS xView "
        xSql = xSql & " WHERE xView.企業CD= ? "
        Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)                      '企業CD…Numeric(8, 0)
        xSql = xSql & " AND xView." & xColumn & "= ? "
        Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)               '業態CD,店舗CD…Numeric(4, 0)
        
        '大分類CD
        If left(agstrDaiBunruiCd,1) <> "0" Then
            xstrArrCd = Split(agstrDaiBunruiCd, ",")
            For xIdx = 0 To UBound(xstrArrCd)
                If xIdx = 0 Then
                    xSql = xSql & " AND ( xView.大分類CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)         '大分類CD…Numeric(4)
                Else
                    xSql = xSql & " OR xView.大分類CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)         '大分類CD…Numeric(4)
                End If
            Next
            xSql = xSql + ")"
        End If
        '中分類CD
        If left(agstrChuBunruiCd,1) <> "0" Then
            xstrArrCd = Split(agstrChuBunruiCd, ",")
            For xIdx = 0 To UBound(xstrArrCd)
                If xIdx = 0 Then
                    xSql = xSql & " AND ( xView.中分類CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)         '中分類CD…Numeric(4)
                Else
                    xSql = xSql & " OR xView.中分類CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)         '中分類CD…Numeric(4)
                End If
            Next
            xSql = xSql + ")"
        End If
        '更新日付
        If left(agstrLastUpdateDate,1)<>"0" Then
            xSql = xSql & " AND xView.更新日付 >= ?"
            Call xParameterList.AddVarchar(agstrLastUpdateDate,19)              '更新日付…Varchar(19)
        End If
        If agintUnit = P_CON_UNIT_TENPO Then
            '新仕入先開始日による新旧が有る項目の取得
            If left(agstrRecordDate,1)<>"0" Then
                xSql = xSql & " AND xView.開始日 <= ?"
                xSql = xSql & " AND xView.終了日 > ?"
                Call xParameterList.AddVarchar(agstrRecordDate,19)                  '基準日…Varchar(19)
                Call xParameterList.AddVarchar(agstrRecordDate,19)                  '基準日…Varchar(19)
            End If
        End If
        '食材コードの指定範囲
        Select Case agintFoodRange
            Case P_CON_FOODRANGE_VALUE
                If agstrFoodCode_From<>"" Then
                    xSql = xSql & " AND xView.企業食材CD = ?"
                    Call xParameterList.AddVarchar(agstrFoodCode_From,13)       '企業食材CD…Varchar(13)
                End If
            Case P_CON_FOODRANGE_MULTI
                If agstrFoodCode_From<>"" Then
                    xstrArrCd = Split(agstrFoodCode_From, ",")
                    For xIdx = 0 To UBound(xstrArrCd)
                        If xIdx = 0 Then
                            xSql = xSql & " AND ( xView.企業食材CD = ?"
                            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)  '企業食材CD…Varchar(13)
                        Else
                            xSql = xSql & " OR xView.企業食材CD = ?"
                            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)  '企業食材CD…Varchar(13)
                        End If
                    Next
                    xSql = xSql + ")"
                End If
            Case P_CON_FOODRANGE_FRONTMATCH
                If agstrFoodCode_From<>"" Then
                    xSql = xSql & " AND xView.企業食材CD Like ? "
                    Call xParameterList.AddVarchar(agstrFoodCode_From & "%",14) '企業食材CD…Varchar(14)
                End If
            Case P_CON_FOODRANGE_FANGE
                If agstrFoodCode_To<>"" Then
                    xSql = xSql & " AND xView.企業食材CD >= ?"
                    Call xParameterList.AddVarchar(agstrFoodCode_From,13)   '企業食材CD…Varchar(13)
                    xSql = xSql & " AND xView.企業食材CD <= ?"
                    Call xParameterList.AddVarchar(agstrFoodCode_To,13)     '企業食材CD…Varchar(13)
                End If
        End Select
        '企業食材名称
        If agstrFoodName<>"" Then
            xSql = xSql & " AND xView.企業食材名称 Like ?"
            Call xParameterList.AddVarchar("%" & agstrFoodName & "%",52)    '企業食材名称…Varchar(52)
        End If
        '配送部門CD
        xSql = xSql & " AND xView.配送部門CD = ?"
        Call xParameterList.AddNumeric(agintHaisoKbn,4,0)                   '配送部門CD…Numeric(4)
        '仕入先CD
        If left(agLngShiiresakiCd,1) <> "0" Then
            xstrArrCd = Split(agLngShiiresakiCd, ",")
            For xIdx = 0 To UBound(xstrArrCd)
                If xIdx = 0 Then
                    xSql = xSql & " AND ( xView.仕入先CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),8,0)     '仕入先CD…Varchar(8)
                Else
                    xSql = xSql & " OR xView.仕入先CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),8,0)     '仕入先CD…Varchar(8)
                End If
            Next
            xSql = xSql + ")"
        End If
        
        xSql = xSql & " AND xView.企業CD = WK_食材情報.企業CD "
        xSql = xSql & " AND xView.企業食材CD = WK_食材情報.企業食材CD "
        xSql = xSql & " ) "
    End If
    
    'タイムアウト時間を180に変更
    xParameterList.CommandTimeout = 180

    'INSERT実行
    If Not (cfExecSql_Param(xSql, xParameterList, xRecCnt, "afCreateWkData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
        Set xParameterList = Nothing
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    End If
    
    'ワークに登録するデータが無ければここで"検索データ無し"と判断し、処理を抜ける
    If xRecCnt = 0 Then
        Set xParameterList = Nothing
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_DATA_NONE
        Exit Function
    End If
    
    If apstrComType = CON_SIIRE Or (apstrComType = CON_HONBU And agintUnit = P_CON_UNIT_GYOTAI) Then '仕入先、本部かつ業態検索時
        xParameterList.Clear()
        'SQL文
        xSql = ""
        xSql = xSql & "INSERT INTO [WM_店舗別食材終了日設定] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名称]"
        xSql = xSql & ",[企業食材CD]"
        xSql = xSql & ",[取扱終了日_発注仕入]"
        xSql = xSql & ",[取扱終了日_在庫]"
        xSql = xSql & ",[取扱終了日_発注仕入_編集]"
        xSql = xSql & ",[取扱終了日_在庫_編集]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " ワーク.[SESSIONID]"
        xSql = xSql & ",ワーク.[作成日時]"
        xSql = xSql & ",? AS [サーバー名]"
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        xSql = xSql & ",ワーク.[企業CD]"
        xSql = xSql & ",[M_店舗].[店舗CD]"
        xSql = xSql & ",[M_店舗].[店舗名称]"
        xSql = xSql & ",ワーク.[食材CD] AS [企業食材CD]"
        xSql = xSql & ",ISNULL([M_店舗別食材終了日設定].[取扱終了日_発注仕入], '9999/99/99') AS 取扱終了日_発注仕入"
        xSql = xSql & ",ISNULL([M_店舗別食材終了日設定].[取扱終了日_在庫], '9999/99/99') AS 取扱終了日_在庫"
        xSql = xSql & ",ISNULL([M_店舗別食材終了日設定].[取扱終了日_発注仕入], '9999/99/99') AS 取扱終了日_発注仕入_編集"
        xSql = xSql & ",ISNULL([M_店舗別食材終了日設定].[取扱終了日_在庫], '9999/99/99') AS 取扱終了日_在庫_編集"
        xSql = xSql & " FROM [WM_ｵｰﾀﾞﾌﾞｯｸ] AS ワーク WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " ON [M_店舗].[企業CD] = ワーク.[企業CD]"
        Select Case agintUnit
        Case P_CON_UNIT_GYOTAI
            xSql = xSql & " AND [M_店舗].[業態CD] = ワーク.[店舗CD]"
        Case P_CON_UNIT_TENPO
            xSql = xSql & " AND [M_店舗].[店舗CD] = ワーク.[店舗CD]"
        End Select
        xSql = xSql & " LEFT JOIN [M_店舗別食材終了日設定] WITH(NOLOCK)"
        xSql = xSql & " ON [M_店舗別食材終了日設定].[企業CD] = ワーク.[企業CD]"
        xSql = xSql & " AND [M_店舗別食材終了日設定].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [M_店舗別食材終了日設定].[企業食材CD] = ワーク.[食材CD]"
        xSql = xSql & " WHERE ワーク.SESSIONID = ?"
        Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
        xSql = xSql & " AND ワーク.作成日時 = ?"
        Call xParameterList.AddVarchar(agstrSysDate,19)             '作成日時…Varchar(19)
        xSql = xSql & " AND ワーク.企業CD = ?"
        Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
        xSql = xSql & " AND ワーク.店舗CD = ?"
        Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
        xSql = xSql & " AND ワーク.発注分類CD = ?"
        Call xParameterList.AddNumeric(agintHacchuCd, 4, 0)         '発注分類CD…Numeric(4, 0)
        If apstrComType = CON_SIIRE And agintUnit = P_CON_UNIT_GYOTAI Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗詳細] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_店舗詳細].[企業CD] = ワーク.[企業CD]"
            xSql = xSql & " AND [M_店舗詳細].[店舗CD] = [M_店舗].[店舗CD]"
            xSql = xSql & " AND [M_店舗詳細].[aspitデータ終了日付] >= ?"
            xSql = xSql & ")"
            Call xParameterList.AddVarchar(LEFT(agstrRecordDate,10),10)      '基準日…Varchar(10)
        End If

        If apstrComType = CON_HONBU And agintUnit = P_CON_UNIT_GYOTAI Then
            xSql = xSql & " AND M_店舗別食材終了日設定.取扱終了日_発注仕入 IS NOT NULL "
            xSql = xSql & " AND M_店舗別食材終了日設定.取扱終了日_発注仕入 <> '9999/99/99' "
        End If
        
        'INSERT実行
        If Not (cfExecSql_Param(xSql, xParameterList, xRecCnt, "afCreateWkData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
            Set xParameterList = Nothing
            apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        End If
    End If

    Set xParameterList = Nothing
    
    afCreateWkData = true
    
End Function


Function afUpdateWkData()
'************************************************************************
'*  関数名      : Function afUpdateWkData()
'*  機能概要    : ワークテーブルの更新処理
'*  引数        : 無し
'*  戻り値      : true:成功 false:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx
Dim xFood
Dim xCheck
Dim xCheck2
Dim xCheck3
Dim xEndDate
    
    afUpdateWkData = false
    
'On Error Resume Next
    
    If CStr(Trim(Request("hidChangeKubun"))) <> "" Then
        '変数のセット
        xFood   = CStr(Trim(Request("hidCsvFoodCode")))
        xCheck  = CStr(Trim(Request("hidChkSelection")))
        xCheck2  = CStr(Trim(Request("hidTxtPriority")))
        xCheck3  = CStr(Trim(Request("hidIntColor")))
        xEndDate  = CStr(Trim(Request("hidEndDate")))
        'Call csOutputLogDebug("afUpdateWkData(meisai_ajax_search_vbs.asp)", "hidCsvFoodCode=" & xFood, apblnConst_DebugMode)
        'Call csOutputLogDebug("afUpdateWkData(meisai_ajax_search_vbs.asp)", "hidChkSelection=" & xCheck, apblnConst_DebugMode)
        'Call csOutputLogDebug("afUpdateWkData(meisai_ajax_search_vbs.asp)", "hidTxtPriority=" & xCheck2, apblnConst_DebugMode)
        'Call csOutputLogDebug("afUpdateWkData(meisai_ajax_search_vbs.asp)", "hidIntColor=" & xCheck3, apblnConst_DebugMode)
        'Call csOutputLogDebug("afUpdateWkData(meisai_ajax_search_vbs.asp)", "hidEndDate=" & xEndDate, apblnConst_DebugMode)
        '配列化
        xFood   = Split(xFood, ",")
        xCheck  = Split(xCheck, ",")
        xCheck2  = Split(xCheck2, ",")
        xCheck3  = Split(xCheck3, ",")
        xEndDate  = Split(xEndDate, ",")
        Set xParameterList = New ParameterList
        For xIdx = 0 To Ubound(xFood)
            'Call csOutputLogDebug("afUpdateWkData(meisai_ajax_search_vbs.asp)", "xCheck(xIdx)=" & xCheck(xIdx), apblnConst_DebugMode)
            'Call csOutputLogDebug("afUpdateWkData(meisai_ajax_search_vbs.asp)", "xCheck2(xIdx)=" & xCheck2(xIdx), apblnConst_DebugMode)
            'Call csOutputLogDebug("afUpdateWkData(meisai_ajax_search_vbs.asp)", "xCheck3(xIdx)=" & xCheck3(xIdx), apblnConst_DebugMode)
            'Call csOutputLogDebug("afUpdateWkData(meisai_ajax_search_vbs.asp)", "xEndDate(xIdx)=" & xEndDate(xIdx), apblnConst_DebugMode)
            If xCheck2(xIdx) = "null" Then
                xCheck2(xIdx) = 9999
            End If
            
            '----------------------------------------------
            '　ワーク更新
            '----------------------------------------------
            'SQL文
            xSql = ""
            xSql = xSql & " UPDATE WM_ｵｰﾀﾞﾌﾞｯｸ"
            xSql = xSql & "   SET 選択 = ?"
            Call xParameterList.AddNumeric(xCheck(xIdx),1,0)      '選択…Numeric(1)
            xSql = xSql & "  ,優先順位 = ?"
            Call xParameterList.AddNumeric(xCheck2(xIdx),4,0)     '優先順位…Numeric(4)
            xSql = xSql & "  ,新優先順位 = ?"
            Call xParameterList.AddNumeric(xCheck2(xIdx),4,0)     '新優先順位…Numeric(4)
            xSql = xSql & "  ,表示色 = ?"
            Call xParameterList.AddNumeric(xCheck3(xIdx),2,0)     '表示色…Numeric(2)
            xSql = xSql & "  WHERE SESSIONID = ?"
            Call xParameterList.AddVarchar(agstrSessionID,20)     'SESSIONID…Varchar(20)
            xSql = xSql & "    AND 食材CD    = ?"
            Call xParameterList.AddVarchar(xFood(xIdx),13)        '食材CD…Varchar(13)
            
            'UPDATE実行
            If Not cfExecSql_Param(xSql,xParameterList,xCnt,"afUpdateWkData(meisai_ajax_search_vbs.asp)",apstrLogName,apblnConst_DebugMode) Then
                Set xParameterList = Nothing
                apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
                Exit Function
            End If
            xParameterList.Clear()
            
            If apstrComType = CON_SIIRE And agintUnit = P_CON_UNIT_TENPO Then
                'SQL文
                xSql = ""
                xSql = xSql & "UPDATE [WM_店舗別食材終了日設定] SET"
                xSql = xSql & " [取扱終了日_発注仕入_編集] = ?"
                Call xParameterList.AddVarchar(xEndDate(xIdx), 10)          '取扱終了日_発注仕入_編集, varchar(10)
                xSql = xSql & " WHERE [SESSIONID] = ?"
                Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
                xSql = xSql & " AND [作成日時] = ?"
                Call xParameterList.AddVarchar(agstrSysDate,19)             '作成日時…Varchar(19)
                xSql = xSql & " AND [サーバー名] = ?"
                Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
                xSql = xSql & " AND [企業CD] = ?"
                Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
                xSql = xSql & " AND [店舗CD] = ?"
                Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
                xSql = xSql & " AND [企業食材CD] = ?"
                Call xParameterList.AddVarchar(xFood(xIdx),13)              '企業食材CD…Varchar(13)
                
                'UPDATE実行
                If Not cfExecSql_Param(xSql,xParameterList,xCnt,"afUpdateWkData(meisai_ajax_search_vbs.asp)",apstrLogName,apblnConst_DebugMode) Then
                    Set xParameterList = Nothing
                    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
                    Exit Function
                End If
                xParameterList.Clear()
            End If
        Next
        Set xParameterList = Nothing
    End If
    
    afUpdateWkData = true
    
End function


Function afGetGyoshaSubQuery(pDateNm,xParameterList)
'************************************************************************
'*  関数名      : Sub afGetGyoshaSubQuery()
'*  機能概要    : 業者食材取得用のサブクエリーSQLを作成
'*  引数        : pDateNm：日付カラム名
'*              : xParameterList：パラメーターリスト変数
'*  戻り値      : サブクエリ
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.11.14 企業未承認を含むかつセレクトの条件指定して検索時にエラーとなる不具合を修正 by 田坂
'************************************************************************
Dim xSql
Dim xstrArrCd
Dim xIdx

    xSql = xSql & "         SELECT "
    xSql = xSql & "             M_業者.企業CD,"
    xSql = xSql & "             M_業者.企業食材CD,"
    xSql = xSql & "             M_業者.業者CD,"
    xSql = xSql & "             M_業者.取扱開始日,"
    Select Case agintUnit
    Case P_CON_UNIT_GYOTAI
        xSql = xSql & "             M_業者.取扱終了日,"
    Case P_CON_UNIT_TENPO
        xSql = xSql & "             CASE WHEN M_業者.取扱終了日 > M_店舗仕入.取引終了日 THEN M_店舗仕入.取引終了日 ELSE M_業者.取扱終了日 END 取扱終了日,"
    End Select
    
    xSql = xSql & "             M_業者." & pDateNm & " as 更新日付 "
    xSql = xSql & "         FROM "
    xSql = xSql & "             M_業者企業食材 M_業者"
    
    If agintUnit = P_CON_UNIT_TENPO Then
        xSql = xSql & "         LEFT JOIN M_店舗仕入先選択 M_店舗仕入"
        xSql = xSql & "         ON  M_業者.企業CD = M_店舗仕入.企業CD"
        xSql = xSql & "         AND M_業者.業者CD = M_店舗仕入.仕入先CD"
        xSql = xSql & "         AND M_店舗仕入.店舗CD = ? "
        Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
    End If

    xSql = xSql & "         WHERE"
    xSql = xSql & "             M_業者.企業CD = ? "
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)              '企業CD…Numeric(8, 0)
    xSql = xSql & "             AND M_業者.業者CD = ? "
    Call xParameterList.AddNumeric(agLngShiiresakiCd, 8, 0)         '仕入先CD…Numeric(8, 0)
    xSql = xSql & "             AND M_業者.企業食材CD <> '' "

    '大分類CD
    If left(agstrDaiBunruiCd,1) <> "0" Then
        xstrArrCd = Split(agstrDaiBunruiCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND ( 大分類CD = ?"
            Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)     '大分類CD…Numeric(4)
        Else
            xSql = xSql & " OR 大分類CD = ?"
            Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)     '大分類CD…Numeric(4)
        End If
        Next
        xSql = xSql + ")"
    End If

    '中分類CD
    If left(agstrChuBunruiCd,1) <> "0" Then
        xstrArrCd = Split(agstrChuBunruiCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND ( 中分類CD = ?"
            Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)     '中分類CD…Numeric(4)
        Else
            xSql = xSql & " OR 中分類CD = ?"
            Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)     '中分類CD…Numeric(4)
        End If
        Next
        xSql = xSql + ")"
    End If

    '食材コードの指定範囲
    Select Case agintFoodRange
        Case P_CON_FOODRANGE_VALUE
            If agstrFoodCode_From<>"" Then
                xSql = xSql & " AND 企業食材CD = ?"
                Call xParameterList.AddVarchar(agstrFoodCode_From,13)       '企業食材CD…Varchar(13)
            End If

        Case P_CON_FOODRANGE_MULTI
            If agstrFoodCode_From<>"" Then
                xstrArrCd = Split(agstrFoodCode_From, ",")
                For xIdx = 0 To UBound(xstrArrCd)
                    If xIdx = 0 Then
                        xSql = xSql & " AND ( 企業食材CD = ?"
                        Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)  '企業食材CD…Varchar(13)
                    Else
                        xSql = xSql & " OR 企業食材CD = ?"
                        Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)  '企業食材CD…Varchar(13)
                    End If
                Next
                xSql = xSql + ")"
            End If

        Case P_CON_FOODRANGE_FRONTMATCH
            If agstrFoodCode_From<>"" Then
                xSql = xSql & " AND 企業食材CD Like ? "
                Call xParameterList.AddVarchar(agstrFoodCode_From & "%",14) '企業食材CD…Varchar(14)
            End If

        Case P_CON_FOODRANGE_FANGE
            If agstrFoodCode_To<>"" Then
                xSql = xSql & " AND 企業食材CD >= ?"
                Call xParameterList.AddVarchar(agstrFoodCode_From,13)   '企業食材CD…Varchar(13)
                xSql = xSql & " AND 企業食材CD <= ?"
                Call xParameterList.AddVarchar(agstrFoodCode_To,13)     '企業食材CD…Varchar(13)
            End If
    End Select

    '企業食材名称
    If agstrFoodName<>"" Then
        xSql = xSql & " AND 企業食材名称 Like ?"
        Call xParameterList.AddVarchar("%" & agstrFoodName & "%",52)    '企業食材名称…Varchar(52)
    End If

    xSql = xSql & " AND 企業反映日付 IS NULL "

    afGetGyoshaSubQuery = xSql

End Function


Function afUpdate()
'************************************************************************
'*  関数名      : Function afUpdate()
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xstrUpdateDate
Dim xCnt
    
    afUpdate = false
    
'On Error Resume Next
    
    xstrUpdateDate = cfSetDatetime()
    
    objconn.BeginTrans
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    Select Case agintUnit
    Case P_CON_UNIT_GYOTAI
        xSql = xSql & "DELETE [M_業態ｵｰﾀﾞﾌﾞｯｸ]"
        xSql = xSql & " FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] AS オーダーブック"
    Case P_CON_UNIT_TENPO
        xSql = xSql & "DELETE [M_ｵｰﾀﾞﾌﾞｯｸ]"
        xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸ] AS オーダーブック"
    End Select
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "(SELECT * FROM [WM_ｵｰﾀﾞﾌﾞｯｸ]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [発注分類CD] = ?"
    Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(agstrSysDate,19)             '作成日時…Varchar(19)
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
    Call xParameterList.AddNumeric(agintHacchuCd, 4, 0)         '発注分類CD…Numeric(4, 0)
    xSql = xSql & ") AS ワーク"
    xSql = xSql & " ON ワーク.[企業CD] = オーダーブック.[企業CD]"
    Select Case agintUnit
    Case P_CON_UNIT_GYOTAI
        xSql = xSql & " AND ワーク.[店舗CD] = オーダーブック.[業態CD]"
    Case P_CON_UNIT_TENPO
        xSql = xSql & " AND ワーク.[店舗CD] = オーダーブック.[店舗CD]"
    End Select
    xSql = xSql & " AND ワーク.[発注分類CD] = オーダーブック.[発注分類CD]"
    xSql = xSql & " AND ワーク.[食材CD] = オーダーブック.[食材CD]"
    
    'DELETE実行
    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"afUpdate(DELETE)(meisai_ajax_search_vbs.asp)",apstrLogName,apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        objConn.RollbackTrans
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    End If
    Call csInsLog_Param(1, xSql, xParameterList, xCnt)
    
    xParameterList.Clear
    'SQL文
    xSql = ""
    Select Case agintUnit
    Case P_CON_UNIT_GYOTAI
        xSql = xSql & "INSERT INTO [M_業態ｵｰﾀﾞﾌﾞｯｸ] "
    Case P_CON_UNIT_TENPO
        xSql = xSql & "INSERT INTO [M_ｵｰﾀﾞﾌﾞｯｸ] "
    End Select
    xSql = xSql & "([企業CD]"
    Select Case agintUnit
    Case P_CON_UNIT_GYOTAI
        xSql = xSql & ",[業態CD]"
    Case P_CON_UNIT_TENPO
        xSql = xSql & ",[店舗CD]"
    End Select
    xSql = xSql & ",[発注分類CD]"
    xSql = xSql & ",[食材CD]"
    xSql = xSql & ",[優先順位]"
    xSql = xSql & ",[表示色]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ",[登録日付]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[発注分類CD]"
    xSql = xSql & ",[食材CD]"
    xSql = xSql & ",[新優先順位]"
    xSql = xSql & ",[表示色]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    xSql = xSql & ",? AS [登録日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId,8)          'ログインユーザID…Varchar(8)
    Call xParameterList.AddVarchar(xstrUpdateDate,19)           'システム日付…Varchar(19)
    Call xParameterList.AddVarchar(xstrUpdateDate,19)           'システム日付…Varchar(19)
    xSql = xSql & " FROM [WM_ｵｰﾀﾞﾌﾞｯｸ]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [発注分類CD] = ?"
    xSql = xSql & " AND [選択] = 1"
    Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(agstrSysDate,19)             '作成日時…Varchar(19)
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
    Call xParameterList.AddNumeric(agintHacchuCd, 4, 0)         '発注分類CD…Numeric(4, 0)
    
    'INSERT実行
    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"afUpdate(INSERT)(meisai_ajax_search_vbs.asp)",apstrLogName,apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        objConn.RollbackTrans
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    End If
    Call csInsLog_Param(1, xSql, xParameterList, xCnt)
    Set xParameterList = Nothing
    
    If Not afUpdateEndDate(xstrUpdateDate) Then
        objConn.RollbackTrans
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    End If
    
    objConn.CommitTrans
    
    afUpdate = true
    
end function


Function afUpdateEndDate(ByVal xstrUpdateDate)
'************************************************************************
'*  関数名      : Function afUpdateEndDate()
'*  機能概要    : [M_店舗別食材終了日設定]更新処理
'*  引数        : ByVal xstrUpdateDate : 更新日付
'*  備考        :
'*  更新履歴    : Rev 14.8.25  新規作成 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
    
    afUpdateEndDate = false
    
    If apstrComType = CON_SIIRE Then
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        xSql = xSql & "UPDATE [M_店舗別食材終了日設定] SET"
        xSql = xSql & " [取扱終了日_発注仕入] = [WM_店舗別食材終了日設定].[取扱終了日_発注仕入_編集]"
        xSql = xSql & ",[取扱終了日_在庫] = [WM_店舗別食材終了日設定].[取扱終了日_在庫_編集]"
        xSql = xSql & ",[ﾕｰｻﾞID] = ?"
        xSql = xSql & ",[更新日付] = ?"
        Call xParameterList.AddVarchar(apstrLogonUserId,8)          'ログインユーザID…Varchar(8)
        Call xParameterList.AddVarchar(xstrUpdateDate,19)           'システム日付…Varchar(19)
        xSql = xSql & " FROM [WM_店舗別食材終了日設定]"
        xSql = xSql & " WHERE [WM_店舗別食材終了日設定].[SESSIONID] = ?"
        xSql = xSql & " AND [WM_店舗別食材終了日設定].[作成日時] = ?"
        xSql = xSql & " AND [WM_店舗別食材終了日設定].[サーバー名] = ?"
        xSql = xSql & " AND [M_店舗別食材終了日設定].[企業CD] = [WM_店舗別食材終了日設定].[企業CD]"
        xSql = xSql & " AND [M_店舗別食材終了日設定].[店舗CD] = [WM_店舗別食材終了日設定].[店舗CD]"
        xSql = xSql & " AND [M_店舗別食材終了日設定].[企業食材CD] = [WM_店舗別食材終了日設定].[企業食材CD]"
        xSql = xSql & " AND ([WM_店舗別食材終了日設定].[取扱終了日_発注仕入_編集] <> [WM_店舗別食材終了日設定].[取扱終了日_発注仕入]"
        xSql = xSql & " OR [WM_店舗別食材終了日設定].[取扱終了日_在庫_編集] <> [WM_店舗別食材終了日設定].[取扱終了日_在庫])"
        Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
        Call xParameterList.AddVarchar(agstrSysDate,19)             '作成日時…Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        'UPDATE実行
        If Not cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdateEndDate(UPDATE)(meisai_ajax_search_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        End If
        Call csInsLog_Param(1, xSql, xParameterList, xCnt)
        
        xParameterList.Clear
        'SQL文
        xSql = ""
        xSql = xSql & "INSERT INTO [M_店舗別食材終了日設定] "
        xSql = xSql & "([企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[企業食材CD]"
        xSql = xSql & ",[取扱終了日_発注仕入]"
        xSql = xSql & ",[取扱終了日_在庫]"
        xSql = xSql & ",[ﾕｰｻﾞID]"
        xSql = xSql & ",[更新日付]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[企業食材CD]"
        xSql = xSql & ",[取扱終了日_発注仕入_編集] AS [取扱終了日_発注仕入]"
        xSql = xSql & ",[取扱終了日_在庫_編集] AS [取扱終了日_在庫]"
        xSql = xSql & ",? AS [ﾕｰｻﾞID]"
        xSql = xSql & ",? AS [更新日付]"
        Call xParameterList.AddVarchar(apstrLogonUserId,8)          'ログインユーザID…Varchar(8)
        Call xParameterList.AddVarchar(xstrUpdateDate,19)           'システム日付…Varchar(19)
        xSql = xSql & " FROM [WM_店舗別食材終了日設定]"
        xSql = xSql & " WHERE [WM_店舗別食材終了日設定].[SESSIONID] = ?"
        xSql = xSql & " AND [WM_店舗別食材終了日設定].[作成日時] = ?"
        xSql = xSql & " AND [WM_店舗別食材終了日設定].[サーバー名] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [M_店舗別食材終了日設定] AS TMP"
        xSql = xSql & " WHERE TMP.[企業CD] = [WM_店舗別食材終了日設定].[企業CD]"
        xSql = xSql & " AND TMP.[店舗CD] = [WM_店舗別食材終了日設定].[店舗CD]"
        xSql = xSql & " AND TMP.[企業食材CD] = [WM_店舗別食材終了日設定].[企業食材CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
        Call xParameterList.AddVarchar(agstrSysDate,19)             '作成日時…Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        'INSERT実行
        If Not cfExecSql_Param(xSql, xParameterList, xCnt, "afUpdateEndDate(INSERT)(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        End If
        Call csInsLog_Param(1, xSql, xParameterList, xCnt)
        Set xParameterList = Nothing
    End If
    
    afUpdateEndDate = true
    
end function


Function afRireki()
'************************************************************************
'*  関数名      : Function afRireki()
'*  機能概要    : 履歴登録処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'************************************************************************
Dim xSql
Dim xTable
Dim xColumn
Dim xPara
Dim xParameterList
Dim xCnt
    
    afRireki = false
    
'On Error Resume Next
    
    Select Case agintUnit
    Case P_CON_UNIT_GYOTAI
        xTable  = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
        xColumn = "業態CD"
        xPara = 0
    Case P_CON_UNIT_TENPO
        xTable  = "M_ｵｰﾀﾞﾌﾞｯｸ"
        xColumn = "店舗CD"
        xPara = 1
    End Select
    
    objconn.BeginTrans
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "INSERT INTO M_履歴_オーダーブック"
    xSql = xSql & " SELECT"
    xSql = xSql & " ?"
    Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(agstrSysDate,19)             '作成日時…Varchar(19)
    xSql = xSql & "," & xPara
    xSql = xSql & "," & xTable & ".企業CD"
    xSql = xSql & "," & xTable & "." & xColumn
    xSql = xSql & "," & xTable & ".発注分類CD"
    xSql = xSql & "," & xTable & ".食材CD"
    xSql = xSql & ", ISNULL(" & xTable & ".優先順位, 9999 )"
    xSql = xSql & "," & xTable & ".表示色"
    xSql = xSql & "," & xTable & ".ﾕｰｻﾞID"
    xSql = xSql & "," & xTable & ".更新日付"
    xSql = xSql & "," & xTable & ".登録日付"
    'FROM句
    xSql = xSql & " FROM " & xTable
    xSql = xSql & " INNER JOIN WM_ｵｰﾀﾞﾌﾞｯｸ"
    xSql = xSql & " ON  " & xTable & ".企業CD = WM_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
    xSql = xSql & " AND " & xTable & "." & xColumn & " = WM_ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
    xSql = xSql & " AND " & xTable & ".発注分類CD = WM_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
    xSql = xSql & " AND " & xTable & ".食材CD = WM_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
    xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ.SESSIONID = ?"
    Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
    xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ.作成日時 = ?"
    Call xParameterList.AddVarchar(agstrSysDate,19)             '作成日時…Varchar(19)
    xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ.選択 = 0 "
    'WHERE句
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & ".企業CD = ?"
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    xSql = xSql & " AND " & xTable & "." & xColumn & " = ?"
    Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
    xSql = xSql & " AND " & xTable & ".発注分類CD = ?"
    Call xParameterList.AddNumeric(agintHacchuCd, 4, 0)         '発注分類CD…Numeric(4, 0)
    
    'INSERT実行
    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"afRireki(meisai_ajax_search_vbs.asp)",apstrLogName,apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        objConn.RollbackTrans
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
        exit function
    end if
    
    objConn.CommitTrans
    
    afRireki = true
    
end function


Function afCreateSQL()
'************************************************************************
'*  関数名      : Function afCreateSQL()
'*  機能概要    : 明細表示データ取得
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'*              : Rev 14.10.2  表示順に「優先順位」を追加 by 森川
'*              : Rev 15.2.23  取扱食材の絞込み条件に取扱終了日（在庫）を追加 by 酒匂
'*              : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintMode
    Dim xStart
    Dim xEnd
    
    afCreateSQL = false
    
    Set xParameterList = New ParameterList
    '----------------------------------------------
    '　結果表示処理
    '----------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ワーク.大分類CD"    '0
    xSql = xSql & ",ワーク.大分類名称"  '1
    xSql = xSql & ",ワーク.中分類CD"    '2
    xSql = xSql & ",ワーク.中分類名称"  '3
    xSql = xSql & ",ワーク.食材CD"      '4
    xSql = xSql & ",ワーク.食材名称"    '5
    xSql = xSql & ",ワーク.規格"        '6
    xSql = xSql & ",ワーク.選択"        '7
    xSql = xSql & ",ワーク.優先順位"    '8
    xSql = xSql & ",ワーク.仕入先名称"  '9
    xSql = xSql & ",ワーク.表示色"      '10
    xSql = xSql & ",ISNULL([MNT_OB色設定].[色コード], '0') AS 色コード" '11
    xSql = xSql & ",ワーク.承認ﾌﾗｸﾞ"    '12
    'xSql = xSql & ",ワーク.取扱終了日"  '13
    xSql = xSql & ",CASE WHEN ワーク.取扱終了日 < ワーク.取扱終了日_在庫"  '13
    xSql = xSql & "   THEN ワーク.取扱終了日"
    xSql = xSql & "   ELSE ワーク.取扱終了日_在庫"
    xSql = xSql & " END"
    If apstrComType = CON_SIIRE Then
        xSql = xSql & ",ISNULL(ワーク店舗別食材終了日設定.[取扱終了日_発注仕入_編集], '9999/99/99') AS 店舗別取扱終了日" '14
    ElseIf apstrComType = CON_HONBU And agintUnit = P_CON_UNIT_GYOTAI Then
        xSql = xSql & ",0 AS ダミーデータ " '14※Indexを合わせるため
        xSql = xSql & ",ISNULL(ワーク店舗別食材終了日設定.店舗別取扱終了日設定日数, 0) " '15
    End If
    '-- ◆FROM
    xSql = xSql & " FROM [WM_ｵｰﾀﾞﾌﾞｯｸ] AS ワーク WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [MNT_OB色設定] WITH(NOLOCK)"
    xSql = xSql & " ON ワーク.[表示色] = [MNT_OB色設定].[色ID]"
    If apstrComType = CON_SIIRE Then
        Select Case agintUnit
        Case P_CON_UNIT_GYOTAI
            xSql = xSql & " LEFT JOIN "
            xSql = xSql & "(SELECT"
            xSql = xSql & " [SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[サーバー名]"
            xSql = xSql & ",[企業CD]"
            xSql = xSql & ",[企業食材CD]"
            xSql = xSql & ",CASE WHEN MIN(取扱終了日_発注仕入_編集) = '9999/99/99'"
            xSql = xSql & " THEN ''"
            xSql = xSql & " ELSE MIN(取扱終了日_発注仕入_編集) + CASE WHEN COUNT(*) > 1 THEN 'など' ELSE '' END"
            xSql = xSql & " END AS 取扱終了日_発注仕入_編集"
            xSql = xSql & " FROM "
            xSql = xSql & "(SELECT DISTINCT"
            xSql = xSql & " [SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[サーバー名]"
            xSql = xSql & ",[企業CD]"
            xSql = xSql & ",[企業食材CD]"
            xSql = xSql & ",ISNULL([取扱終了日_発注仕入_編集], '9999/99/99') AS 取扱終了日_発注仕入_編集"
            xSql = xSql & " FROM [WM_店舗別食材終了日設定] AS ワーク"
            xSql = xSql & ") AS TMP"
            xSql = xSql & " GROUP BY"
            xSql = xSql & " [SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[サーバー名]"
            xSql = xSql & ",[企業CD]"
            xSql = xSql & ",[企業食材CD]"
            xSql = xSql & ") AS ワーク店舗別食材終了日設定"
            xSql = xSql & " ON ワーク店舗別食材終了日設定.[SESSIONID] = ワーク.SESSIONID"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[作成日時] = ワーク.作成日時"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[サーバー名] = ?"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[企業CD] = ワーク.企業CD"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[企業食材CD] = ワーク.食材CD"
            Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
        Case P_CON_UNIT_TENPO
            xSql = xSql & " LEFT JOIN [WM_店舗別食材終了日設定] AS ワーク店舗別食材終了日設定 WITH(NOLOCK)"
            xSql = xSql & " ON ワーク店舗別食材終了日設定.[SESSIONID] = ワーク.SESSIONID"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[作成日時] = ワーク.作成日時"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[サーバー名] = ?"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[企業CD] = ワーク.企業CD"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[店舗CD] = ワーク.店舗CD"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[企業食材CD] = ワーク.食材CD"
            Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
        End Select
    ElseIf apstrComType = CON_HONBU And agintUnit = P_CON_UNIT_GYOTAI Then
            xSql = xSql & " LEFT JOIN "
            xSql = xSql & "(SELECT"
            xSql = xSql & " [SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[サーバー名]"
            xSql = xSql & ",[企業CD]"
            xSql = xSql & ",[企業食材CD]"
            xSql = xSql & ",COUNT(企業CD) AS 店舗別取扱終了日設定日数 "
            xSql = xSql & " FROM (SELECT "
            xSql = xSql & " [SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[サーバー名]"
            xSql = xSql & ",[企業CD]"
            xSql = xSql & ",[企業食材CD]"
            xSql = xSql & ",ISNULL([取扱終了日_発注仕入_編集], '9999/99/99') AS 取扱終了日_発注仕入_編集"
            xSql = xSql & " FROM [WM_店舗別食材終了日設定] AS ワーク WITH(NOLOCK) "
            xSql = xSql & ") AS TMP"
            xSql = xSql & " GROUP BY"
            xSql = xSql & " [SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[サーバー名]"
            xSql = xSql & ",[企業CD]"
            xSql = xSql & ",[企業食材CD]"
            xSql = xSql & ") AS ワーク店舗別食材終了日設定"
            xSql = xSql & " ON ワーク店舗別食材終了日設定.[SESSIONID] = ワーク.SESSIONID"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[作成日時] = ワーク.作成日時"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[サーバー名] = ?"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[企業CD] = ワーク.企業CD"
            xSql = xSql & " AND ワーク店舗別食材終了日設定.[企業食材CD] = ワーク.食材CD"
            Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    End If

    '-- ●WHERE
    xSql = xSql & " WHERE ワーク.SESSIONID = ?"
    Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
    xSql = xSql & " AND ワーク.作成日時 = ?"
    Call xParameterList.AddVarchar(agstrSysDate,19)             '作成日時…Varchar(19)
    xSql = xSql & " AND ワーク.企業CD = ?"
    Call xParameterList.AddNumeric(aglngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    xSql = xSql & " AND ワーク.店舗CD = ?"
    Call xParameterList.AddNumeric(agintGyoutaiTenpoCd, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
    xSql = xSql & " AND ワーク.発注分類CD = ?"
     Call xParameterList.AddNumeric(agintHacchuCd, 4, 0)        '発注分類CD…Numeric(4, 0)
    'xSql = xSql & " AND ワーク.検索フラグ = 1 "
    If apintMode = 2 Then
        xSql = xSql & " AND ワーク.選択 = 1 "
    ElseIf apintMode = 3 Then
        xSql = xSql & " AND ワーク.選択 = 0 "
    End If

    '-- ■order by
    xSql = xSql & " ORDER BY"
    If agblnOrder_Priority Then
        '優先順位順に表示する場合
        If agintStatus = P_CON_STATUS_CONFIGURED Then
            xSql = xSql & " 選択 Desc,"
        End If
        xSql = xSql & " IsNull(ワーク.優先順位,9999),"
    End If
    If agintOrder = P_CON_ORDER_CD Then
        xSql = xSql & " 大分類CD,中分類CD,食材CD "
    Else
        xSql = xSql & " 食材ｶﾅ名称"
    End If

    'SQL実行
    apintResult = cfMkSearchTbl_Param(xSql, xParameterList, apstrHoukou, agListMax, apstrRcdNumber, apRecdCount, apResultTbl, _
                                      "afCreateSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)

    Select Case apintResult
    Case SQL_NG
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
    Case SQL_DATA_NONE
        xintMode = cfRequestToCInt("intMode",0)
        If ((xintMode = 2) OR (xintMode = 3)) Then
            apintResult = SQL_SUCCESS
            apintDefault_ErrCd = P_CON_MEISAI_RESULT_SUCCESS
            Set xParameterList = Nothing
            Exit Function
        End If
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_DATA_NONE
    Case Else
        'SQL_SUCCESS
        apintDefault_ErrCd = P_CON_MEISAI_RESULT_SUCCESS
    End Select

    Set xParameterList = Nothing
    
    afCreateSQL = true
    
End Function
%>
