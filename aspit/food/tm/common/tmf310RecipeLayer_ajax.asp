<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <%'共通HTML定義ファイル'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/tm/common/tmf310RecipeLayer_write_common_js.asp"-->
<!--#INCLUDE FILE="../../../food/tm/common/tmf310RecipeLayer_write_const.asp"-->
<!--#INCLUDE FILE="../../../food/tm/common/tmf310RecipeLayer_ajax_html.asp"-->
<!--#INCLUDE FILE="../../../food/tm/tmf310/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : tmf310RecipeLayer_ajax.asp
'*  機能概要    : メニューレシピ設定レイヤajax
'*  備考        : ★★tmf310より作成★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率を金額に加味するための処理を追加 by 吉村
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'*              : Rev 19.3.28  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'*              : Rev 24.8.22  V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim apRequestDataMap
    Dim apstrMenuCd                     '引継ﾒﾆｭｰｺｰﾄﾞ
    Dim apintDefaultRecipeSetteiTani    '初期表示レシピ設定単位
    Dim apMenuSiyoFlg                   'ﾒﾆｭｰ使用ﾌﾗｸﾞ(0:業態ﾒﾆｭｰ 1:店舗ﾒﾆｭｰ 9:未定(業態/店舗 使用しないが仮))
    Dim xMenuTbl()                      'ﾒﾆｭｰ情報
    Dim apstrWorkCreateDate             'ワーク作成日時
    Dim xCommonRecipeTbl()              '共通ﾚｼﾋﾟ情報
    Dim xCommonRecipeCnt                '共通ﾚｼﾋﾟ情報ｶｳﾝﾄ
    Dim xNewRecipeTbl()                 '新ﾚｼﾋﾟ情報
    Dim xNewRecipeCnt                   '新ﾚｼﾋﾟ情報ｶｳﾝﾄ
    Dim apCommonOtherShokuzaiTbl        '共通その他食材情報
    Dim apNewOtherShokuzaiTbl           '新その他食材情報
    Dim apSearchResult
    Dim apReferenceFlg                  '参照ﾌﾗｸﾞ 0:通常 1:参照のみ
    Dim apintActiveRecipeTani           '更新対象となるレシピ設定単位
    Dim apstrNewReserveDay              '新予約日（画面）
    Dim apstrSelGyotaiTenpoNm           '選択した業態 or 店舗 の名称
    Dim apintMenuUpdFlg                 'メニューマスタ更新フラグ (0:しない 1:する)
    Dim apintHanseihinRecipeTani        '半製品レシピ単位(0:企業 1:店舗)
    Dim apstrMasterKousinTime           'マスタ更新時間
    Dim apMenuGenkaKoshinFlg            'ﾒﾆｭｰ原価更新ﾌﾗｸﾞ (true or false)
    Dim aplngSeiTenpoCd                 '正店舗CD(表示順より求めた店舗CD)
    Dim apstrKaisibi                    '開始日 (新開始日チェック用)
    Dim apstrSyoryobi                   '終了日 (新開始日チェック用)
    Dim apintGyotaiTenpoTransitionFlg   '業態店舗からの遷移フラグ 0:遷移なし 1:遷移あり (店舗CDを表示順としてみるのかの判断)
    Dim aparrMTaniRecordForSelectBox    'セレクトボックス用[M_単位]単位情報
    Dim apMTaniSelectHtml               'セレクトボックス用[M_単位]単位情報
    Dim apCookProcessTableUseFlg        '『その他使用食材使用区分』 True:使用する False:使用しない
    Dim apChkMenuGenkaKoshinFlg         '原価更新チェックボックスHTMLプロパティ用　"checked"
    Dim aplngGenkaKoushinShoriId        '[L_原価更新ﾛｸﾞF].[処理ID]
    Dim apintZeiHyojiKbn	            '税表示区分 1:税込 2:税抜 0:レシピマスタ画面以外からの呼出時
    Dim apNewStartDate                  '新開始日
    '■ﾒﾆｭｰ情報
    Const P_CON_TMF310_LAYER_MENU_MEISYO        = 0     'ﾒﾆｭｰ名称
    Const P_CON_TMF310_LAYER_MENU_BAIKA         = 1     '売価
    Const P_CON_TMF310_LAYER_MENU_GENKA         = 2     '原価
    Const P_CON_TMF310_LAYER_MENU_GENKARITU     = 3     '原価率
    Const P_CON_TMF310_LAYER_MENU_NEW_YOYAKUBI  = 4     '新予約日
    Const P_CON_TMF310_LAYER_MENU_NEW_MEISYO    = 5     '新ﾒﾆｭｰ名称
    Const P_CON_TMF310_LAYER_MENU_NEW_BAIKA     = 6     '新売価
    Const P_CON_TMF310_LAYER_MENU_NEW_GENKA     = 7     '新原価
    Const P_CON_TMF310_LAYER_MENU_NEW_GENKARITU = 8     '新原価率
    Const P_CON_TMF310_LAYER_MENU_TANKATANI     = 9     '単価単位 (半製品 在庫管理単位)
    Const P_CON_TMF310_LAYER_MENU_YOYAKUBI      = 10    '予約日   (半製品 開始日)
    Const P_CON_TMF310_LAYER_MENU_SYURYOBI      = 11    '終了日   
    
    '■半製品情報
    Const P_CON_TMF310_LAYER_HANSEIHIN_MEISYO           = 0 '食材名称
    Const P_CON_TMF310_LAYER_HANSEIHIN_GENKA            = 1 '半製品原価
    Const P_CON_TMF310_LAYER_HANSEIHIN_NEW_KAISIBI      = 2 '新半製品開始日
    Const P_CON_TMF310_LAYER_HANSEIHIN_NEW_GENKA        = 3 '新半製品原価
    Const P_CON_TMF310_LAYER_HANSEIHIN_ZAIKOKANRITANI   = 4 '在庫管理単位(単価単位)
    
    '■ﾚｼﾋﾟ情報
    Const P_CON_TMF310_LAYER_RECIPE_SYOKUZAICD          = 0     '食材CD
    Const P_CON_TMF310_LAYER_RECIPE_SYOKUZAINM          = 1     '食材名称
    Const P_CON_TMF310_LAYER_RECIPE_RECIPEKBN           = 2     'ﾚｼﾋﾟ区分
    Const P_CON_TMF310_LAYER_RECIPE_NEWOLDKBN           = 3     '新旧区分
    Const P_CON_TMF310_LAYER_RECIPE_KIKAKU              = 4     '規格
    Const P_CON_TMF310_LAYER_RECIPE_SIYOSURYO           = 5     '使用数量
    Const P_CON_TMF310_LAYER_RECIPE_TANINM              = 6     '単位名称
    Const P_CON_TMF310_LAYER_RECIPE_CALORIE             = 7     'ｶﾛﾘｰ
    Const P_CON_TMF310_LAYER_RECIPE_TANKA               = 8     '単価
    Const P_CON_TMF310_LAYER_RECIPE_HATTYUCNTLKBN       = 9     '発注制御区分
    Const P_CON_TMF310_LAYER_RECIPE_TOROKURYO           = 10    'レシピ登録量
    Const P_CON_TMF310_LAYER_RECIPE_TENPOMISYOKUZAIFLG  = 11    '店舗未設定食材ﾌﾗｸﾞ (0:設定済、1:未設定)
    Const P_CON_TMF310_LAYER_RECIPE_SYOKUZAIDELFLG      = 12    '食材削除ﾌﾗｸﾞ       (0:通常食材、1:削除済)
    Const P_CON_TMF310_LAYER_RECIPE_HAIKIRATE           = 13    '廃棄率
    Const P_CON_TMF310_LAYER_RECIPE_KINGAKU             = 14    '算出金額（端数未処理）

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If    

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    call asTMF310LayerRequestSet
        
    If agblnDebugMode Then
        agstrLogName = SESSION("PROCID") & "_DebugMode"
    Else
        agstrLogName = SESSION("PROCID")
    End If

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Response.Clear()
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        'agblnDebugMode = True
        Call asTMF310LayerMain()
        'agblnDebugMode = False
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        Response.Clear()
        Response.Write("err")
    End If

    Set apRequestDataMap = Nothing


Sub asTMF310LayerRequestSet
'************************************************************************
'*  関数名      : Sub asTMF310LayerRequestSet
'*  機能概要    : リクエスト値のセット
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
    Dim xNewReserveDayYear
    Dim xNewReserveDayMonth
    Dim xNewReserveDayDay
    Dim xDefRecipeTani
    
    'フェーズフラグ取得
    
    apintPhase                      = cfRequestToCLng("hidPhase",P_CON_TMF310_LAYER_SHORI_MODE_RECIPE_SETTEI)
    agstrLogName                    = cfRequestToCStr("hidLogName")
    apstrSessionId                  = Session.SessionID
    apStrSyoriTime                  = request("hidStrSyoriTime")
    aplngKigyoCd                    = cfRequestToCLng("hidSelKigyoCd",0)
    aplngGyotaiCd                   = cfRequestToCLng("hidSelGyotaiCd",0)
    aplngTenpoCd                    = cfRequestToCLng("hidSelTenpoCd",0) '店舗CDという名前だが、店舗表示順
    aplngSeiTenpoCd                 = 0                                  '店舗CD
    apTMF310LayerintRecipePhase     = CLng(Request("hidMenuPhase"))
    apMenuSiyoFlg                   = cfRequestToCLng("hidMenuSiyoFlg",0)
    apstrMenuCd                     = cfRequestToCStr("hidSelMenuCd")   
    apReferenceFlg                  = cfRequestToCLng("hidReferenceFlg",0)
    apintActiveRecipeTani           = cfRequestToCLng("hidActiveRecipeTani",9)
    apstrSysDate                    = left(cfSetDatetime(),10)
    apMenuGenkaKoshinFlg            = cfRequestToCStr("chkMenuGenkaKoshinFlg")
    apintGyotaiTenpoTransitionFlg   = cfRequestToCLng("hidGyotaiTenpoTransitionFlg",0)
    agblnDebugMode                  = apRequestDataMap.GetBool("hidDebugMode")
    apintZeiHyojiKbn	            = cfRequestToCLng("hidZeiHyojiKbn", 0)
    '半製品
    apintHanseihinRecipeTani        = cfRequestToCLng("hidHanseihinRecipeTani",0)
    '原価更新チェックボックス
    if UCase(cfRequestToCStr("hidChkMenuGenkaKoshinFlg")) = "ON" then 
        apChkMenuGenkaKoshinFlg = "checked"
    end if

    

    '基点日
    if cfRequestToCStr("hidKitenbi") <> "" then
        apstrKiten = cfRequestToCStr("hidKitenbi")
    else
        '半製品生産入力より来た時用 セレクトボックス使用しないので、一応値を入れておく
        apstrKiten = apstrSysDate
    end if
    
    '終了日
    if cfRequestToCStr("hidGetsudoTo") <> "" then
        apstrDateGetsudoTo = request("hidGetsudoTo")
    else
        '半製品生産入力より来た時用 セレクトボックス使用しないので、一応値を入れておく
        apstrDateGetsudoTo = apstrSysDate
    end if
    
    apStrTaisyoBi           = request("hidTaisyobi")
    apintMenuUpdFlg         = 0 
    xNewReserveDayYear      = request("selNewStartYear")
    xNewReserveDayMonth     = request("selNewStartMonth")
    xNewReserveDayDay       = request("selNewStartDay")
    apstrNewReserveDay      = right("0000" & xNewReserveDayYear,4) & "/" & right("00" & xNewReserveDayMonth,2) & "/" & right("00" & xNewReserveDayDay,2)
    
    '◆◆◆半製品生産入力用(始)◆◆◆
    if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN then
        if apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO then
            xDefRecipeTani = P_CON_TMF310_LAYER_RECIPEKBN_KIGYO
        else
            xDefRecipeTani = P_CON_TMF310_LAYER_RECIPEKBN_TENPO
        end if
    else
        xDefRecipeTani = 0
    end if
    '◆◆◆半製品生産入力用(終)◆◆◆
    apintDefaultRecipeSetteiTani    = cfRequestToCLng("hidDefRecipeTani",xDefRecipeTani)
    
end sub



Sub asTMF310LayerMain
'************************************************************************
'*  関数名      : Sub asTMF310LayerMain
'*  機能概要    : レシピ設定画面 メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 処理を２つのSubに分割 by 吉村
'************************************************************************

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    select case apintPhase
    case P_CON_TMF310_LAYER_SHORI_MODE_RECIPE_SETTEI
        '■初期表示
        Call asTMF310LayerMain_SETTEI()
        
    case P_CON_TMF310_LAYER_SHORI_MODE_RECIPE_UPDATE
        '■更新処理
        Call asTMF310LayerMain_UPDATE()
        
    end select
    
end sub

Sub asTMF310LayerMain_SETTEI()
'************************************************************************
'*  関数名      : Sub asTMF310LayerMain_SETTEI()
'*  機能概要    : レシピ設定画面 メイン処理（初期表示）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
    
    if not((apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO)) then
        '選択業態/店舗名称取得
        if afTMF310LayerGetSelGyotaiTenpoNm() = false then
            exit sub
        end if
    end if
    
    'ﾒﾆｭｰ情報取得
    if afTMF310LayerGetMenuData() = false then
        exit sub
    end if
    
    'ワーク作成日時取得
    apstrWorkCreateDate = cfSetDatetime()
    
    '共通ﾚｼﾋﾟ情報取得
    If Not afTMF310LayerGetRecipeData(0, xCommonRecipeCnt, xCommonRecipeTbl) Then
        Exit Sub
    End If
    
    '新ﾚｼﾋﾟ情報取得
    If Not afTMF310LayerGetRecipeData(2, xNewRecipeCnt, xNewRecipeTbl) Then
        Exit Sub
    End If
    
    '『その他使用食材使用区分』取得
    If Not afTMF310LayerGetCookProcessTableUseFlg() Then
        Exit Sub
    End if

    If apCookProcessTableUseFlg Then
        '共通その他食材ﾚｼﾋﾟ情報取得
        if afTMF310LayerGetOtherShokuzaiRecipeData(0) = false then
            exit sub
        end if
        
        '新ﾚｼﾋﾟその他食材情報取得
        if afTMF310LayerGetOtherShokuzaiRecipeData(2) = false then
            exit sub
        end if
        
        'M_単位取得
        if afTMF310LayerGetMTaniSelectBoxhtml() = false then
            exit sub
        end if
    End If
    
    '画面表示処理
    call asTMF310LayerMeisaiMenuRecipeHtml
    
End Sub


function afTMF310LayerGetSelGyotaiTenpoNm
'************************************************************************
'*  関数名      : function afTMF310LayerGetSelGyotaiTenpoNm
'*  機能概要    : 選択業態/店舗名称取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xTbl()

    afTMF310LayerGetSelGyotaiTenpoNm = False
    
    Set xParameterList = New ParameterList
    
    'SQL文  
    xSql = xSql & " SELECT "
    if aplngTenpoCd = 0 then
    '業態選択
        xSql = xSql & "  業態CD,業態名称 "
        xSql = xSql & "  FROM M_業態 "
    else
        xSql = xSql & "  表示店舗CD,表示名称 "
        xSql = xSql & "  FROM MT_店舗選択表示 "
    end if
    
    if aplngTenpoCd = 0 then    
        xSql = xSql & "  WHERE 企業CD=? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
        xSql = xSql & "  AND 業態CD=? "
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD
    else
        xSql = xSql & "  WHERE 表示企業CD=? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
        

        if apintGyotaiTenpoTransitionFlg = 1 then
            xSql = xSql & " AND 表示店舗CD = ?"
        else
            xSql = xSql & "  AND 表示順=? "
        end if      
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD
    end if
    
    'select case cfGetSearchData_Param(xSql,xParameterList,apstrSelGyotaiTenpoNm, "afTMF310LayerGetSelGyotaiTenpoNm(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)
    select case cfMkArraySearchData_Param(xSql,xParameterList,xCnt, xTbl,"afTMF310LayerGetSelGyotaiTenpoNm(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)
    case SQL_NG
        Response.Write("err")
        Exit function
    case SQL_DATA_NONE,SQL_DATA_DEL
        Response.Write("data_none")
        Exit function
    case SQL_SUCCESS
        apstrSelGyotaiTenpoNm = xTbl(1,0)
        if aplngTenpoCd <> 0 then
        '店舗の場合
            aplngSeiTenpoCd   = xTbl(0,0)
        end if
    end select
        
    afTMF310LayerGetSelGyotaiTenpoNm = true
end function

function afTMF310LayerGetMenuData
'************************************************************************
'*  関数名      : function afTMF310LayerGetMenuData
'*  機能概要    : メニューデータ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

    afTMF310LayerGetMenuData = False
    
    Set xParameterList = New ParameterList
    
    'SQL文  
    xSql = xSql & " SELECT "
    if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
    '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
        xSql = xSql & "  ﾒﾆｭｰ名称 "
        xSql = xSql & " ,CASE WHEN ? = 2 AND 消費税区分 = 1"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ROUND(売価 * 100 / (100 + (CASE WHEN 消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 0)"
		xSql = xSql & "       WHEN ? = 1 AND 消費税区分 = 0"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ROUND(売価 * (100 + (CASE WHEN 消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 0)"
		xSql = xSql & "       ELSE 売価"
		xSql = xSql & " END AS 売価"
        xSql = xSql & " ,CASE WHEN ? = 2 AND 消費税区分 = 1"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ROUND(原価 * 100 / (100 + (CASE WHEN 消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2)"
		xSql = xSql & "       WHEN ? = 1 AND 消費税区分 = 0"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ROUND(原価 * (100 + (CASE WHEN 消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2)"
		xSql = xSql & "       ELSE 原価"
		xSql = xSql & " END AS 原価"
        xSql = xSql & " ,原価率 "
        xSql = xSql & " ,新予約日 "
        xSql = xSql & " ,新ﾒﾆｭｰ名称 "
        xSql = xSql & " ,CASE WHEN ? = 2 AND 新消費税区分 = 1"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ROUND(新売価 * 100 / (100 + (CASE WHEN 新消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 0)"
		xSql = xSql & "       WHEN ? = 1 AND 新消費税区分 = 0"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ROUND(新売価 * (100 + (CASE WHEN 新消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 0)"
		xSql = xSql & "       ELSE 新売価"
		xSql = xSql & " END AS 新売価"
        xSql = xSql & " ,CASE WHEN ? = 2 AND 新消費税区分 = 1"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ROUND(新原価 * 100 / (100 + (CASE WHEN 新消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2)"
		xSql = xSql & "       WHEN ? = 1 AND 新消費税区分 = 0"
		Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
		xSql = xSql & "       THEN ROUND(新原価 * (100 + (CASE WHEN 新消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2)"
		xSql = xSql & "       ELSE 新原価"
		xSql = xSql & " END AS 新原価"
        xSql = xSql & " ,新原価率 "
        xSql = xSql & " ,'' AS 単価単位 "
        xSql = xSql & " ,ISNULL(予約日,'0000/00/00') AS 予約日"
        xSql = xSql & " ,ISNULL(終了日,'9999/99/99') AS 終了日"
        xSql = xSql & "  "
        
        xSql = xSql & " FROM (SELECT CASE WHEN CAST(GETDATE() as date) >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
		xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率"
		xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
		xSql = xSql & "              END AS 軽減税率,"
		xSql = xSql & "              CASE WHEN CAST(GETDATE() as date) >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
		xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新消費税率"
		xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
		xSql = xSql & "              END AS 消費税率"
		xSql = xSql & "              FROM M_ｺﾝﾄﾛｰﾙ) AS M_ｺﾝﾄﾛｰﾙ_税率,"
        
        if CLng(apMenuSiyoFlg) = P_CON_TMF310_LAYER_GYOTAIMENU then
        '■業態ﾒﾆｭｰ
            xSql = xSql & "  M_ﾒﾆｭｰ "
        else
        '■店舗ﾒﾆｭｰ
            xSql = xSql & "  M_店舗ﾒﾆｭｰ "
        end if
        
        xSql = xSql & "  WHERE 企業CD=? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
        if CLng(apMenuSiyoFlg) = P_CON_TMF310_LAYER_GYOTAIMENU then
        '■業態ﾒﾆｭｰ
            xSql = xSql & "  AND 業態CD=? "
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD
        else
        '■店舗ﾒﾆｭｰ
            xSql = xSql & " AND 店舗CD = ?"
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
        end if
        xSql = xSql & "  AND ﾒﾆｭｰCD=? "
        Call xParameterList.AddVarchar(apstrMenuCd, 20)             'ﾒﾆｭｰCD
    else
    '■■■半製品ﾚｼﾋﾟ■■■
        xSql = xSql & "  top 1 " 
        xSql = xSql & "  企業食材名称 "
        xSql = xSql & " ,半製品原価 "
        xSql = xSql & " ,新半製品開始日 "
        xSql = xSql & " ,新半製品原価 "
        xSql = xSql & " ,isnull(M_単位.単位名称,'') AS 単価単位 "
        
        xSql = xSql & "  FROM M_企業食材 "
        xSql = xSql & " LEFT JOIN M_単位 "
        xSql = xSql & " ON M_企業食材.本部在庫単位 = M_単位.単位CD "
        
        xSql = xSql & "  WHERE 企業CD=? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
        xSql = xSql & "   AND 企業食材CD = ?"
        Call xParameterList.AddVarchar(apstrMenuCd, 20)             '企業食材CD
    end if
    
    select case cfMkArraySearchData_Param(xSql,xParameterList,xCnt, xMenuTbl,"afTMF310LayerGetMenuData(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)
    case SQL_NG
        Response.Write("err")
        Exit function
    case SQL_DATA_NONE,SQL_DATA_DEL
        Response.Write("data_none")
        Exit function
    case SQL_SUCCESS
        '新開始日チェック用 開始日終了日設定(ﾒﾆｭｰﾚｼﾋﾟのみ使用)
        if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
            apstrKaisibi    = replace(xMenuTbl(P_CON_TMF310_LAYER_MENU_YOYAKUBI,0),"/","")
            apstrSyoryobi   = replace(xMenuTbl(P_CON_TMF310_LAYER_MENU_SYURYOBI,0),"/","")
        end if
        '新開始日取得
        if cstr(xMenuTbl(P_CON_TMF310_LAYER_MENU_NEW_YOYAKUBI,0)) = "9999/99/99" then
            apNewStartDate = Date()
        Else
            apNewStartDate = xMenuTbl(P_CON_TMF310_LAYER_MENU_NEW_YOYAKUBI,0)
        End If
    end select
        
    afTMF310LayerGetMenuData = true
end function

Function afTMF310LayerGetRecipeData(ByVal vNewOldKbn, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*  関数名      : Function afTMF310LayerGetRecipeData
'*  機能概要    : レシピデータ取得
'*  引数        : ByVal vNewOldKbn : 0:共通,2:新(IN)
'*              : ByRef rListCnt   : レシピデータ件数(OUT)
'*              : ByRef rListTbl   : レシピデータ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率を金額に加味するための処理を追加・新規作成 by 吉村
'************************************************************************
    Dim xblnNecessity   'レシピ展開要否
    Dim xInsertCount    '半製品件数
    
    
    afTMF310LayerGetRecipeData = False
    
    'レシピの半製品データをワークに登録
    If Not afTMF310LayerInsertRecipeHanseihinData(vNewOldKbn, xInsertCount) Then
        Exit function
    End If
    
    If xInsertCount > 0 Then
        '半製品のレシピ展開要否チェック
        If Not afTMF310LayerGetNecessityOfExpandRecipe(vNewOldKbn, xblnNecessity) Then
            Exit function
        End If
        If xblnNecessity Then
            'レシピ展開対象登録
            If Not afTMF310LayerInsertWMRecipeExpandTarget(vNewOldKbn) Then
                Exit function
            End If
            
            'レシピ展開実行
            If Not afTMF310LayerExpandRecipe() Then
                Exit function
            End If
        End If
        'ワークの[売価]を更新
        If Not afTMF310LayerUpdateRecipeHanseihinBaika(vNewOldKbn) Then
            Exit function
        End If
    End If
    
    'レシピデータ取得（SELECT文発行）
    If Not afTMF310LayerSelectRecipeData(vNewOldKbn, rListCnt, rListTbl) Then
        Exit function
    End If
    
    afTMF310LayerGetRecipeData = True
    
End Function

Function afTMF310LayerInsertRecipeHanseihinData(ByVal vNewOldKbn, ByRef rInsertCount)
'************************************************************************
'*  関数名      : Function afTMF310LayerInsertRecipeHanseihinData
'*  機能概要    : レシピの半製品データをワークに登録
'*  引数        : ByVal vNewOldKbn   : 0:共通,2:新(IN)
'*              : ByRef rInsertCount : 登録件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 廃棄率・振替単価を金額に加味するための処理を追加・新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afTMF310LayerInsertRecipeHanseihinData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_レシピ食材情報]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[新旧区分]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[企業食材名称]"
    xSql = xSql & ",[大分類CD]"
    xSql = xSql & ",[調理単位CD]"
    xSql = xSql & ",[調理倍率]"
    xSql = xSql & ",[廃棄率]"
    xSql = xSql & ",[半製品原価]"
    xSql = xSql & ",[配送部門設定区分]"
    xSql = xSql & ",[振替単価乗算係数]"
    xSql = xSql & ",[振替単価加算係数]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    xSql = xSql & ",? AS [新旧区分]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)            '新旧区分, numeric(1, 0)
    xSql = xSql & ",[M_企業食材].[企業CD]"
    xSql = xSql & ",[M_企業食材].[企業食材CD]"
    xSql = xSql & ",? AS [業態CD]"
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)
    xSql = xSql & ",? AS [店舗CD]"
    Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)       '店舗CD, numeric(4, 0)
    xSql = xSql & ",[M_企業食材].[企業食材名称]"
    xSql = xSql & ",[M_企業食材].[大分類CD]"
    xSql = xSql & ",[M_企業食材].[調理単位CD]"
    xSql = xSql & ",[M_企業食材].[調理倍率]"
    xSql = xSql & ",[M_企業食材].[廃棄率]"
    xSql = xSql & ",CASE WHEN [M_企業食材].[新半製品開始日] <= ? THEN [M_企業食材].[新半製品原価] ELSE [M_企業食材].[半製品原価] END AS 半製品原価"
    xSql = xSql & ",CASE WHEN ISNULL([M_企業食材].[配送部門CD], 0) = 0 AND [M_企業食材].[配送区分] = 0 THEN 0 ELSE 1 END AS 配送部門設定区分"
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新半製品開始日
    xSql = xSql & ",CASE WHEN(CASE WHEN [M_企業食材].[配送区分] = 1 THEN IsNull([M_配送店舗設定].[配送部門CD], 0) ELSE [M_企業食材].[配送部門CD] END) = 0"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE WHEN [M_企業食材].[新振替単価開始日] <= ?"
    xSql = xSql & "   THEN"
    xSql = xSql & "     CASE [M_企業食材].[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ((100 + [M_企業食材].[新振替単価]) / 100)"
    xSql = xSql & "     WHEN 1 THEN 1"
    xSql = xSql & "     WHEN 2 THEN 0"
    xSql = xSql & "     END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "     CASE [M_企業食材].[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ((100 + [M_企業食材].[振替単価]) / 100)"
    xSql = xSql & "     WHEN 1 THEN 1"
    xSql = xSql & "     WHEN 2 THEN 0"
    xSql = xSql & "     END"
    xSql = xSql & "   END"
    xSql = xSql & " END AS 振替単価乗算係数"
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新振替単価開始日
    xSql = xSql & ",CASE WHEN(CASE WHEN [M_企業食材].[配送区分] = 1 THEN IsNull([M_配送店舗設定].[配送部門CD], 0) ELSE [M_企業食材].[配送部門CD] END) = 0"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE WHEN [M_企業食材].[新振替単価開始日] <= ?"
    xSql = xSql & "   THEN"
    xSql = xSql & "     CASE [M_企業食材].[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     WHEN 1 THEN [M_企業食材].[新振替単価]"
    xSql = xSql & "     WHEN 2 THEN [M_企業食材].[新振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "     CASE [M_企業食材].[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     WHEN 1 THEN [M_企業食材].[振替単価]"
    xSql = xSql & "     WHEN 2 THEN [M_企業食材].[振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "   END"
    xSql = xSql & " END AS 振替単価加算係数"
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新振替単価開始日
    xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_配送店舗設定] WITH(NOLOCK)"
    xSql = xSql & " ON [M_配送店舗設定].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND [M_配送店舗設定].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD, numeric(4, 0)
    If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then
        If CLng(apMenuSiyoFlg) = P_CON_TMF310_LAYER_GYOTAIMENU Then
            '■ 業態メニュー
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = ?"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = ?"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ?"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] IN (0,1)"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[新旧区分] = ?"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[企業CD] = [M_企業食材].[企業CD]"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[食材CD] = [M_企業食材].[企業食材CD]"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD, numeric(4, 0)
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰCD, varchar(20)
            Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)        '新旧区分, numeric(1, 0)
        Else
            '■ 店舗メニュー
            xSql = xSql & " WHERE (EXISTS "
            xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_ﾚｼﾋﾟ].[企業CD]"
            xSql = xSql & " AND [M_店舗].[業態CD] = [M_ﾚｼﾋﾟ].[業態CD]"
            xSql = xSql & " AND [M_店舗].[企業CD] = ?"
            xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
            xSql = xSql & ")"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ?"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] = 1"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[新旧区分] = ?"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[企業CD] = [M_企業食材].[企業CD]"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[食材CD] = [M_企業食材].[企業食材CD]"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD, numeric(4, 0)
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰCD, varchar(20)
            Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)        '新旧区分, numeric(1, 0)
            xSql = xSql & " OR EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = ?"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = ?"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ?"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[新旧区分] = ?"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[企業CD] = [M_企業食材].[企業CD]"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[食材CD] = [M_企業食材].[企業食材CD]"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD, numeric(4, 0)
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰCD, varchar(20)
            Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)        '新旧区分, numeric(1, 0)
            xSql = xSql & ")"
        End If
    Else
        If apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO Then
            '■ 半製品（企業単位）
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = ?"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[業態CD] = 0"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ?"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] = 3"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[新旧区分] = ?"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 1"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[企業CD] = [M_企業食材].[企業CD]"
            xSql = xSql & " AND [M_ﾚｼﾋﾟ].[食材CD] = [M_企業食材].[企業食材CD]"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰCD, varchar(20)
            Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)        '新旧区分, numeric(1, 0)
        Else
            '■ 半製品（店舗単位）
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = ?"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = ?"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ?"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[新旧区分] = ?"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 1"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[企業CD] = [M_企業食材].[企業CD]"
            xSql = xSql & " AND [M_店舗ﾚｼﾋﾟ].[食材CD] = [M_企業食材].[企業食材CD]"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD, numeric(4, 0)
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰCD, varchar(20)
            Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)        '新旧区分, numeric(1, 0)
        End If
    End If
    xSql = xSql & " AND [M_企業食材].[半製品区分] = 1"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afTMF310LayerInsertRecipeHanseihinData(tmf310RecipeLayer_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rInsertCount = xDBResult.RecordCnt
        afTMF310LayerInsertRecipeHanseihinData = True
    Case Else
        'SQL_NG
        Response.Write("err")
    End Select
    Set xParameterList = Nothing
    
End Function

Function afTMF310LayerGetNecessityOfExpandRecipe(ByVal vNewOldKbn, ByRef rblnNecessity)
'************************************************************************
'*  関数名      : Function afTMF310LayerGetNecessityOfExpandRecipe
'*  機能概要    : 半製品のレシピ展開要否チェック
'*  引数        : ByVal vNewOldKbn    : 0:共通,2:新(IN)
'*              : ByRef rblnNecessity : レシピ展開要否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 廃棄率を金額に加味するための処理を追加・新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afTMF310LayerGetNecessityOfExpandRecipe = False
    rblnNecessity = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [WM_レシピ食材情報]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [新旧区分] = ?"
    xSql = xSql & " AND [配送部門設定区分] = 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)            '新旧区分, numeric(1, 0)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WM_レシピ食材情報].[企業CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WM_レシピ食材情報].[企業食材CD]"
    xSql = xSql & " AND レシピ.[業態CD] = 0"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 1"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品] WITH(NOLOCK)"
    xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [WM_レシピ食材情報].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = 0"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [WM_レシピ食材情報].[企業食材CD]"
    xSql = xSql & ")"
    xSql = xSql & ")"
    If CLng(aplngSeiTenpoCd) > 0 Then
        xSql = xSql & " OR EXISTS "
        xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
        xSql = xSql & " WHERE レシピ.[企業CD] = [WM_レシピ食材情報].[企業CD]"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WM_レシピ食材情報].[企業食材CD]"
        xSql = xSql & " AND レシピ.[店舗CD] = [WM_レシピ食材情報].[店舗CD]"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 1"
        xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品] WITH(NOLOCK)"
        xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [WM_レシピ食材情報].[企業CD]"
        xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = [WM_レシピ食材情報].[店舗CD]"
        xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [WM_レシピ食材情報].[企業食材CD]"
        xSql = xSql & ")"
        xSql = xSql & ")"
    End If
    xSql = xSql & ")"
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afTMF310LayerGetNecessityOfExpandRecipe(tmf310RecipeLayer_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rblnNecessity = True
    Case SQL_DATA_NONE
        rblnNecessity = False
    Case Else
        'SQL_NG
        Response.Write("err")
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afTMF310LayerGetNecessityOfExpandRecipe = True
    
End Function

Function afTMF310LayerInsertWMRecipeExpandTarget(ByVal vNewOldKbn)
'************************************************************************
'*  関数名      : Function afTMF310LayerInsertWMRecipeExpandTarget
'*  機能概要    : レシピ展開対象登録
'*  引数        : ByVal vNewOldKbn : 0:共通,2:新(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 廃棄率を金額に加味するための処理を追加・新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afTMF310LayerInsertWMRecipeExpandTarget = False
    
    Set xParameterList = New ParameterList
    'SQL文(事前DELETE)
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_ﾚｼﾋﾟ展開対象]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afTMF310LayerInsertWMRecipeExpandTarget(tmf310RecipeLayer_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Response.Write("err")
    End Select
    xParameterList.Clear()
    
    
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_ﾚｼﾋﾟ展開対象]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[メニューCD]"
    xSql = xSql & ",[メニュー区分]"
    xSql = xSql & ",[事前登録フラグ]"
    xSql = xSql & ")"
    xSql = xSql & "SELECT"
    xSql = xSql & " [WM_レシピ食材情報].[SESSIONID]"
    xSql = xSql & ",[WM_レシピ食材情報].[作成日時]"
    xSql = xSql & ",[M_店舗].[企業CD]"
    xSql = xSql & ",[M_店舗].[業態CD]"
    xSql = xSql & ",[M_店舗].[店舗CD]"
    xSql = xSql & ",[WM_レシピ食材情報].[企業食材CD] AS [メニューCD]"
    xSql = xSql & ",1 AS [メニュー区分]"
    xSql = xSql & ",1 AS [事前登録フラグ]"
    xSql = xSql & " FROM [WM_レシピ食材情報]"
    xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = [WM_レシピ食材情報].[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = [WM_レシピ食材情報].[店舗CD]"
    xSql = xSql & " WHERE [WM_レシピ食材情報].[SESSIONID] = ?"
    xSql = xSql & " AND [WM_レシピ食材情報].[作成日時] = ?"
    xSql = xSql & " AND [WM_レシピ食材情報].[サーバー名] = ?"
    xSql = xSql & " AND [WM_レシピ食材情報].[新旧区分] = ?"
    xSql = xSql & " AND [WM_レシピ食材情報].[配送部門設定区分] = 0"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品]"
    xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [WM_レシピ食材情報].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = [WM_レシピ食材情報].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [WM_レシピ食材情報].[企業食材CD]"
    xSql = xSql & ")"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)            '新旧区分, numeric(1, 0)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afTMF310LayerInsertWMRecipeExpandTarget(tmf310RecipeLayer_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afTMF310LayerInsertWMRecipeExpandTarget = True
    Case Else
        'SQL_NG
        Response.Write("err")
    End Select
    Set xParameterList = Nothing
    
End Function

Function afTMF310LayerExpandRecipe()
'************************************************************************
'*  関数名      : Function afTMF310LayerExpandRecipe
'*  機能概要    : レシピ展開実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 廃棄率を金額に加味するための処理を追加・新規作成 by 吉村
'************************************************************************
    Dim xObjRecipe
    Dim xMessage
    Dim xResult
    
    afTMF310LayerExpandRecipe = False
    
    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Menu
    
    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        xMessage = "【CreateObjectエラー】Server.CreateObject(""{P_CON_COM_NAME_RECIPE}"")"
        xMessage = Replace(xMessage, "{P_CON_COM_NAME_RECIPE}", P_CON_COM_NAME_RECIPE)
        Call csWriteErrorLog("afTMF310LayerExpandRecipe(tmf310RecipeLayer_ajax.asp)", xMessage)
        Response.Write("err")
        Exit Function
    End If
    
    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    If err <> 0 Then
        xMessage = "【Initializeエラー】xObjRecipe.Initialize(""{DB_CONNECTSTRING_MSSQL}"")"
        xMessage = Replace(xMessage, "{DB_CONNECTSTRING_MSSQL}", DB_CONNECTSTRING_MSSQL)
        Call csWriteErrorLog("afTMF310LayerExpandRecipe(tmf310RecipeLayer_ajax.asp)", xMessage)
        Response.Write("err")
        Exit Function
    End If
    
    Call xObjRecipe.InitializeLogSetting(Server.MapPath("/errlog/"), agblnDebugMode)
    If err <> 0 Then
        xMessage = "【InitializeLogSettingエラー】xObjRecipe.InitializeLogSetting(""{vLogFolder}"", {vDebugMode})"
        xMessage = Replace(xMessage, "{vLogFolder}", Server.MapPath("/errlog/"))
        xMessage = Replace(xMessage, "{vDebugMode}", agblnDebugMode)
        Call csWriteErrorLog("afTMF310LayerExpandRecipe(tmf310RecipeLayer_ajax.asp)", xMessage)
        Response.Write("err")
        Exit Function
    End If
    
    '半製品レシピ展開実行
    xMessage = "xObjRecipe.ExpandRecipe_Hanseihin(""{vSessionId}"", ""{vCreateDate}"", {vKigyoCode}, {vTenpoCode}, """")"
    xMessage = Replace(xMessage, "{vSessionId}", Session.SessionID)
    xMessage = Replace(xMessage, "{vCreateDate}", apstrWorkCreateDate)
    xMessage = Replace(xMessage, "{vKigyoCode}", aplngKigyoCd)
    xMessage = Replace(xMessage, "{vTenpoCode}", aplngSeiTenpoCd)
    Call csWriteDebugLog("afTMF310LayerExpandRecipe(tmf310RecipeLayer_ajax.asp)", xMessage)
    xResult = xObjRecipe.ExpandRecipe_Hanseihin(Session.SessionID, apstrWorkCreateDate, aplngKigyoCd, aplngSeiTenpoCd, "")
    If err <> 0 Or xResult <> 0 Then
        xMessage = "【半製品レシピ展開エラー:" & xResult & "】" & xMessage
        Call csWriteErrorLog("afTMF310LayerExpandRecipe(tmf310RecipeLayer_ajax.asp)", xMessage)
        Response.Write("err")
        Exit Function
    End If
    Set xObjRecipe = Nothing
    On Error GoTo 0
    
    afTMF310LayerExpandRecipe = True
    
End Function

Function afTMF310LayerUpdateRecipeHanseihinBaika(ByVal vNewOldKbn)
'************************************************************************
'*  関数名      : Function afTMF310LayerUpdateRecipeHanseihinBaika
'*  機能概要    : ワークの[売価]を更新
'*  引数        : ByVal vNewOldKbn : 0:共通,2:新(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 廃棄率・振替単価を金額に加味するための処理を追加・新規作成 by 吉村
'*              : Rev 24.8.22  V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afTMF310LayerUpdateRecipeHanseihinBaika = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_レシピ食材情報] SET"
    xSql = xSql & " [売価] = TMP.[売価]"
    xSql = xSql & " FROM "
    '売価を求めるサブクエリ…VB.Netの「Recipe_Rev」の「ControlWKGenkaUpdateTarget.vb」の「UpdateHanseihinGenka」のＳＱＬを参考

    xSql = xSql & "(SELECT"
    xSql = xSql & " 計算対象.[SESSIONID]"
    xSql = xSql & ",計算対象.[作成日時]"
    xSql = xSql & ",計算対象.[サーバー名]"
    xSql = xSql & ",計算対象.[新旧区分]"
    xSql = xSql & ",計算対象.[企業CD]"
    xSql = xSql & ",計算対象.[企業食材CD]"
     '売価ココカラ（SUM((基本売価 * 振替単価乗算係数 + 振替単価加算係数) * 食材利用量)…みたいな式。食材利用量で既に調理倍率と廃棄率加味）
    '→さらに『半製品の基本売価 * 半製品の振替単価乗算係数 + 半製品の振替単価加算係数』
    xSql = xSql & ",CASE WHEN 計算対象.[配送部門設定区分] = 1 OR 計算対象.[半製品企業食材CD] IS NULL "
    xSql = xSql & " THEN 計算対象.[半製品原価]"
    xSql = xSql & " ELSE SUM("
     '税表示区分の値により、税込・税抜計算を考慮する
    xSql = xSql & "  CASE WHEN (? = " & G_CON_TAX_HYOJI_KUBUN_INCLUDE & "  AND 計算対象.[消費税区分] = 0) OR (? = " & G_CON_TAX_HYOJI_KUBUN_EXCLUDE & " AND 計算対象.[消費税区分] = 1) "
    Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)           '税表示区分
    Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)           '税表示区分
    xSql = xSql & "         THEN ROUND(計算対象.[基本売価] " & afGetZeiCalculationSQL("計算対象.[消費税率区分]",apintZeiHyojiKbn) & ", 2) "
    xSql = xSql & "         ELSE 計算対象.[基本売価] "
    xSql = xSql & "    END "
    xSql = xSql & " ) * 計算対象.[振替単価乗算係数] + 計算対象.[振替単価加算係数]"
    xSql = xSql & " END AS 売価"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WM_レシピ食材情報].[SESSIONID]"
    xSql = xSql & ",[WM_レシピ食材情報].[作成日時]"
    xSql = xSql & ",[WM_レシピ食材情報].[サーバー名]"
    xSql = xSql & ",[WM_レシピ食材情報].[新旧区分]"
    xSql = xSql & ",[WM_レシピ食材情報].[企業CD]"
    xSql = xSql & ",[WM_レシピ食材情報].[企業食材CD]"
    xSql = xSql & ",CASE WHEN [M_業者企業食材].[新消費税区分開始日] <> '9999/99/99' "
    xSql = xSql & "      THEN CASE WHEN [M_業者企業食材].[新消費税区分開始日] <= ? "
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
    xSql = xSql & "                THEN [M_業者企業食材].[新消費税区分] "
    xSql = xSql & "                ELSE [M_業者企業食材].[消費税区分] "
    xSql = xSql & "           END "
    xSql = xSql & "      ELSE [M_業者企業食材].[消費税区分] "
    xSql = xSql & " END AS 消費税区分 "
    xSql = xSql & ",[M_業者企業食材].[消費税率区分] "
    xSql = xSql & ",[WM_レシピ食材情報].[配送部門設定区分] "
    xSql = xSql & ",[TMP_レシピ展開_半製品].[半製品企業食材CD] "
    xSql = xSql & ",[WM_レシピ食材情報].[半製品原価] "
    xSql = xSql & ",[WM_レシピ食材情報].[振替単価乗算係数] "
    xSql = xSql & ",[WM_レシピ食材情報].[振替単価加算係数] "
    '基本売価ココカラ (基本売価 * 振替単価乗算係数 + 振替単価加算係数)
    xSql = xSql & ",ISNULL(CASE [TMP_レシピ展開_半製品].[半製品区分]"
    xSql = xSql & " WHEN 0"
    xSql = xSql & " THEN"
    If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then
        If apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU Then
            '■ 業態メニュー
            xSql = xSql & " CASE WHEN [VM_企業業態食材].[新仕入先開始日] < '9999/99/99' AND [VM_企業業態食材].[新仕入先開始日] <= ?"
            xSql = xSql & " THEN (CASE WHEN [VM_企業業態食材].[新新単価開始日] < '9999/99/99' AND [VM_企業業態食材].[新新単価開始日] <= ? THEN [VM_企業業態食材].[新店舗新売価] ELSE [VM_企業業態食材].[新店舗旧売価] END)"
            xSql = xSql & " ELSE (CASE WHEN [VM_企業業態食材].[新単価開始日] < '9999/99/99' AND [VM_企業業態食材].[新単価開始日] <= ? THEN [VM_企業業態食材].[店舗新売価] ELSE [VM_企業業態食材].[店舗旧売価] END)"
            xSql = xSql & " END"
            Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新仕入先開始日
            Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新新単価開始日
            Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新単価開始日
        Else
            '■ 店舗メニュー
            xSql = xSql & "   CASE WHEN [VM_店舗使用食材一覧].[新単価開始日] < '9999/99/99' AND [VM_店舗使用食材一覧].[新単価開始日] <= ?"
            xSql = xSql & "   THEN [VM_店舗使用食材一覧].[店舗新売価]"
            xSql = xSql & "   ELSE [VM_店舗使用食材一覧].[店舗旧売価]"
            xSql = xSql & "   END"
            Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新単価開始日
        End If
    Else
        '■ 半製品
        xSql = xSql & "   CASE WHEN 企業食材WK.[新仕入先開始日] < '9999/99/99' AND 企業食材WK.[新仕入先開始日] <= ?"
        xSql = xSql & "   THEN (CASE WHEN 企業食材WK.[新新単価開始日] < '9999/99/99' AND 企業食材WK.[新新単価開始日] <= ? THEN 企業食材WK.[新店舗新売価] ELSE 企業食材WK.[新店舗旧売価] END)"
        xSql = xSql & "   ELSE (CASE WHEN 企業食材WK.[新単価開始日] < '9999/99/99' AND 企業食材WK.[新単価開始日] <= ? THEN 企業食材WK.[店舗新売価] ELSE 企業食材WK.[店舗旧売価] END)"
        xSql = xSql & "   END"
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新仕入先開始日
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新新単価開始日
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新単価開始日
    End If
    xSql = xSql & " WHEN 1"
    xSql = xSql & " THEN"
    xSql = xSql & "   CASE WHEN ISNULL([M_企業食材].[新半製品開始日], '9999/99/99') > ? THEN [M_企業食材].[半製品原価] ELSE [M_企業食材].[新半製品原価] END"
    xSql = xSql & " END"
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新半製品開始日
    xSql = xSql & " * "
    xSql = xSql & "(CASE WHEN(CASE WHEN [M_企業食材].[配送区分] = 1 THEN IsNull([M_配送店舗設定].[配送部門CD], 0) ELSE [M_企業食材].[配送部門CD] END) = 0"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE WHEN ? < ISNULL([M_企業食材].[新振替単価開始日], '9999/99/99')"
    xSql = xSql & "   THEN"
    xSql = xSql & "     CASE [M_企業食材].[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ((100 + [M_企業食材].[振替単価]) / 100)"
    xSql = xSql & "     WHEN 1 THEN 1"
    xSql = xSql & "     WHEN 2 THEN 0"
    xSql = xSql & "     END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "     CASE [M_企業食材].[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ((100 + [M_企業食材].[新振替単価]) / 100)"
    xSql = xSql & "     WHEN 1 THEN 1"
    xSql = xSql & "     WHEN 2 THEN 0"
    xSql = xSql & "     END"
    xSql = xSql & "   END"
    xSql = xSql & " END)"
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新振替単価開始日
    xSql = xSql & " +"
    xSql = xSql & "(CASE WHEN(CASE WHEN [M_企業食材].[配送区分] = 1 THEN IsNull([M_配送店舗設定].[配送部門CD], 0) ELSE [M_企業食材].[配送部門CD] END) = 0"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE"
    xSql = xSql & "   CASE WHEN ? < ISNULL([M_企業食材].[新振替単価開始日], '9999/99/99')"
    xSql = xSql & "   THEN"
    xSql = xSql & "     CASE [M_企業食材].[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     WHEN 1 THEN [M_企業食材].[振替単価]"
    xSql = xSql & "     WHEN 2 THEN [M_企業食材].[振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "     CASE [M_企業食材].[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     WHEN 1 THEN [M_企業食材].[新振替単価]"
    xSql = xSql & "     WHEN 2 THEN [M_企業食材].[新振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "   END"
    xSql = xSql & " END)"
    xSql = xSql & ", 0) * [TMP_レシピ展開_半製品].[食材利用量] AS 基本売価 "
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新振替単価開始日
    '基本売価ココマデ
    xSql = xSql & " FROM [WM_レシピ食材情報] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [TMP_レシピ展開_半製品] WITH(NOLOCK)"
    xSql = xSql & " ON [TMP_レシピ展開_半製品].[企業CD] = [WM_レシピ食材情報].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = [WM_レシピ食材情報].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [WM_レシピ食材情報].[企業食材CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[開始日] <= ?"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[終了日] > ?"
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '開始日
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '終了日
    xSql = xSql & " AND (([TMP_レシピ展開_半製品].[半製品区分] = 0 AND [TMP_レシピ展開_半製品].[上位配送部門設定区分] = 0)"
    xSql = xSql & " OR ([TMP_レシピ展開_半製品].[半製品区分] = 1 AND [TMP_レシピ展開_半製品].[配送部門設定区分] = 1 AND [TMP_レシピ展開_半製品].[上位配送部門設定区分] = 0))"
    If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then
        If apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU Then
            '■ 業態メニュー
            xSql = xSql & " LEFT JOIN [VM_企業業態食材] WITH(NOLOCK)"
            xSql = xSql & " ON [VM_企業業態食材].[企業CD] = [TMP_レシピ展開_半製品].[企業CD]"
            xSql = xSql & " AND [VM_企業業態食材].[業態CD] = [WM_レシピ食材情報].[業態CD]"
            xSql = xSql & " AND [VM_企業業態食材].[企業食材CD] = [TMP_レシピ展開_半製品].[企業食材CD]"
            xSql = xSql & " AND [VM_企業業態食材].[半製品区分] = 0"
        Else
            '■ 店舗メニュー
            xSql = xSql & " LEFT JOIN [VM_店舗使用食材一覧] WITH(NOLOCK)"
            xSql = xSql & " ON  [VM_店舗使用食材一覧].[企業CD] = [TMP_レシピ展開_半製品].[企業CD]"
            xSql = xSql & " AND [VM_店舗使用食材一覧].[店舗CD] = [TMP_レシピ展開_半製品].[店舗CD]"
            xSql = xSql & " AND [VM_店舗使用食材一覧].[企業食材CD] = [TMP_レシピ展開_半製品].[企業食材CD]"
            xSql = xSql & " AND [VM_店舗使用食材一覧].[半製品区分] = 0"
            xSql = xSql & " AND [VM_店舗使用食材一覧].[開始日] <= ?"
            xSql = xSql & " AND [VM_店舗使用食材一覧].[終了日] > ?"
            Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '開始日
            Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '終了日
        End If
    Else
        '■ 半製品
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "(SELECT"
        xSql = xSql & " VM_企業食材WK.企業CD"
        xSql = xSql & ",VM_企業食材WK.企業食材CD"
        xSql = xSql & ",VM_企業食材WK.半製品区分"
        xSql = xSql & ",VM_企業食材WK.新仕入先開始日"
        xSql = xSql & ",M_業者企業食材.新単価開始日"
        xSql = xSql & ",新M_業者企業食材.新単価開始日  新新単価開始日"
        xSql = xSql & ",CASE M_業者企業食材.店舗旧単価適用区分 "
        xSql = xSql & " WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100"
        xSql = xSql & " WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価"
        xSql = xSql & " ELSE M_業者企業食材.店舗旧売価 END 店舗旧売価 "
        xSql = xSql & ",CASE M_業者企業食材.店舗新単価適用区分 "
        xSql = xSql & " WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100"
        xSql = xSql & " WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価"
        xSql = xSql & " ELSE M_業者企業食材.店舗新売価 END 店舗新売価 "
        xSql = xSql & ",CASE 新M_業者企業食材.店舗旧単価適用区分 "
        xSql = xSql & " WHEN 0 THEN ROUND(新M_業者企業食材.本部旧売価*(1+新M_業者企業食材.店舗旧売価/100)*100,0)/100"
        xSql = xSql & " WHEN 1 THEN 新M_業者企業食材.店舗旧売価+新M_業者企業食材.本部旧売価"
        xSql = xSql & " ELSE 新M_業者企業食材.店舗旧売価 END 新店舗旧売価 "
        xSql = xSql & ",CASE 新M_業者企業食材.店舗新単価適用区分 "
        xSql = xSql & " WHEN 0 THEN ROUND(新M_業者企業食材.本部新売価*(1+新M_業者企業食材.店舗新売価/100)*100,0)/100"
        xSql = xSql & " WHEN 1 THEN 新M_業者企業食材.店舗新売価+新M_業者企業食材.本部新売価"
        xSql = xSql & " ELSE 新M_業者企業食材.店舗新売価 END 新店舗新売価 "
        xSql = xSql & " FROM [M_業者企業食材] 新M_業者企業食材 WITH(NOLOCK)"
        xSql = xSql & " RIGHT JOIN [M_業者企業食材] WITH(NOLOCK)"
        xSql = xSql & " RIGHT JOIN"
        xSql = xSql & "(SELECT "
        xSql = xSql & " M_企業食材.企業CD"
        xSql = xSql & ",M_企業食材.企業食材CD"
        xSql = xSql & ",M_企業食材.半製品区分"
        xSql = xSql & ",M_企業食材.新仕入先開始日"
        xSql = xSql & ",M_企業食材.旧食材ID"
        xSql = xSql & ",M_企業食材.新食材ID"
        xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_業者企業食材] WITH(NOLOCK)"
        xSql = xSql & " ON M_企業食材.企業CD = M_業者企業食材.企業CD"
        xSql = xSql & " AND case when 新仕入先開始日 <= ? then M_企業食材.新食材ID  else M_企業食材.旧食材ID end = M_業者企業食材.食材ID"
        xSql = xSql & " AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD"
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新仕入先開始日
        xSql = xSql & ") AS VM_企業食材WK"
        xSql = xSql & " ON M_業者企業食材.食材ID = VM_企業食材WK.旧食材ID "
        xSql = xSql & " AND M_業者企業食材.企業CD = VM_企業食材WK.企業CD"
        xSql = xSql & " ON 新M_業者企業食材.食材ID = VM_企業食材WK.新食材ID "
        xSql = xSql & " AND 新M_業者企業食材.企業CD = VM_企業食材WK.企業CD"
        xSql = xSql & " WHERE"
        xSql = xSql & " ((M_業者企業食材.業者食材CD IS NOT NULL AND M_業者企業食材.業者食材CD <> '')"
        xSql = xSql & " AND (M_業者企業食材.業者食材名称 IS NOT NULL AND M_業者企業食材.業者食材名称 <> ''))"
        xSql = xSql & " OR ((新M_業者企業食材.業者食材CD IS NOT NULL AND 新M_業者企業食材.業者食材CD <> '') "
        xSql = xSql & " AND (新M_業者企業食材.業者食材名称 IS NOT NULL AND 新M_業者企業食材.業者食材名称 <> ''))"
        xSql = xSql & ") AS 企業食材WK "
        xSql = xSql & " ON 企業食材WK.[企業CD] = [TMP_レシピ展開_半製品].[企業CD]"
        xSql = xSql & " AND 企業食材WK.[企業食材CD] = [TMP_レシピ展開_半製品].[企業食材CD]"
        xSql = xSql & " AND 企業食材WK.[半製品区分] = 0"
    End If
    xSql = xSql & " LEFT JOIN [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業食材].[企業CD] = [TMP_レシピ展開_半製品].[企業CD]"
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = [TMP_レシピ展開_半製品].[企業食材CD]"
    xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH(NOLOCK) "
    xSql = xSql & " ON [M_業者企業食材].[企業CD] = [TMP_レシピ展開_半製品].[企業CD] "
    xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = [TMP_レシピ展開_半製品].[企業食材CD] "
    xSql = xSql & " AND CASE WHEN [M_企業食材].[新仕入先開始日] <= ? "
    Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新仕入先開始日
    xSql = xSql & "          THEN [M_企業食材].[新食材ID]  "
    xSql = xSql & "          ELSE [M_企業食材].[旧食材ID]  "
    xSql = xSql & "     END = [M_業者企業食材].[食材ID]  "
    xSql = xSql & " LEFT JOIN [M_配送店舗設定] WITH(NOLOCK)"
    xSql = xSql & " ON [M_配送店舗設定].[企業CD] = [WM_レシピ食材情報].[企業CD]"
    xSql = xSql & " AND [M_配送店舗設定].[店舗CD] = [WM_レシピ食材情報].[店舗CD]"
    xSql = xSql & ""
    xSql = xSql & " WHERE [WM_レシピ食材情報].[SESSIONID] = ?"
    xSql = xSql & " AND [WM_レシピ食材情報].[作成日時] = ?"
    xSql = xSql & " AND [WM_レシピ食材情報].[サーバー名] = ?"
    xSql = xSql & " AND [WM_レシピ食材情報].[新旧区分] = ?"
    xSql = xSql & ") AS 計算対象"
    xSql = xSql & " INNER JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
    xSql = xSql & " ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 計算対象.[SESSIONID]"
    xSql = xSql & ",計算対象.[作成日時]"
    xSql = xSql & ",計算対象.[サーバー名]"
    xSql = xSql & ",計算対象.[新旧区分]"
    xSql = xSql & ",計算対象.[企業CD]"
    xSql = xSql & ",計算対象.[企業食材CD]"
    xSql = xSql & ",計算対象.[半製品原価]"
    xSql = xSql & ",計算対象.[配送部門設定区分]"
    xSql = xSql & ",計算対象.[振替単価乗算係数]"
    xSql = xSql & ",計算対象.[振替単価加算係数]"
    xSql = xSql & ",計算対象.[半製品企業食材CD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)            '新旧区分, numeric(1, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WM_レシピ食材情報].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WM_レシピ食材情報].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WM_レシピ食材情報].[サーバー名] = TMP.[サーバー名]"
    xSql = xSql & " AND [WM_レシピ食材情報].[新旧区分] = TMP.[新旧区分]"
    xSql = xSql & " AND [WM_レシピ食材情報].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WM_レシピ食材情報].[企業食材CD] = TMP.[企業食材CD]"
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afTMF310LayerUpdateRecipeHanseihinBaika(tmf310RecipeLayer_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afTMF310LayerUpdateRecipeHanseihinBaika = True
    Case Else
        'SQL_NG
        Response.Write("err")
    End Select
    Set xParameterList = Nothing
    
End Function


Function afTMF310LayerSelectRecipeData(ByVal vNewOldKbn, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*  関数名      : Function afTMF310LayerSelectRecipeData
'*  機能概要    : レシピデータ取得（SELECT文発行）
'*  引数        : ByVal vNewOldKbn : 0:共通,2:新(IN)
'*              : ByRef rListCnt   : レシピデータ件数(OUT)
'*              : ByRef rListTbl   : レシピデータ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 旧：afTMF310LayerGetRecipeData
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率・振替単価を金額に加味するための処理を追加 by 吉村
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xStartDate

    afTMF310LayerSelectRecipeData = False
    
    Set xParameterList = New ParameterList
    
    'SQL文  
    xSql = " SELECT  "
    xSql = xSql & "  ISNULL(ﾚｼﾋﾟﾏｽﾀ.食材CD,'')  as 企業食材CD"      '0
    xSql = xSql & " ,ISNULL(M_企業食材.企業食材名称,'') "           '1
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ区分,0) "                   '2
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.新旧区分,0) "                   '3
    xSql = xSql & " ,ISNULL(WK_企業食材.規格,'') AS 規格 "          '4
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ登録数使用数量,0) "         '5
    xSql = xSql & " ,ISNULL(単位名称,'') "                          '6
    xSql = xSql & " ,ISNULL(M_栄養成分計算.ｶﾛﾘｰ,0) / ISNULL(M_栄養成分計算.換算係数,1) AS ｶﾛﾘｰ "  '7
    xSql = xSql & " ," & afGetTankaSQL(xParameterList) & " AS 単価" '8
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.発注制御区分,0) "               '9
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ登録数,0) "                 '10
    xSql = xSql & " ,CASE WHEN WK_企業食材.企業CD IS NULL THEN 1 ELSE 0 END AS店舗未設定食材ﾌﾗｸﾞ  " '11
    xSql = xSql & " ,ISNULL(食材削除ﾌﾗｸﾞ, 1) "                      '12
    xSql = xSql & " ,ISNULL(WK_企業食材.廃棄率, 0) "                '13
    '算出金額＝使用数量 * 調理倍率コミ単価 * 100/(100-廃棄率)       '14
    xSql = xSql & " ,ISNULL(ﾚｼﾋﾟﾏｽﾀ.ﾚｼﾋﾟ登録数使用数量,0) * "
    xSql = xSql & afGetTankaSQL(xParameterList)
    xSql = xSql & " * ISNULL(100.0 / NULLIF(100.0 - WK_企業食材.廃棄率, 0), 0) AS 算出金額"
    
    if vNewOldKbn = 2 Then
        xStartDate = "'" & apNewStartDate & "'"
    Else
        xStartDate = "CAST(GETDATE() as date)"
    End If
    xSql = xSql & " FROM (SELECT CASE WHEN " & xStartDate & " >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
	xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率"
	xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
	xSql = xSql & "              END AS 軽減税率,"
	xSql = xSql & "              CASE WHEN " & xStartDate & " >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
	xSql = xSql & "                   THEN M_ｺﾝﾄﾛｰﾙ.新消費税率"
	xSql = xSql & "                   ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
	xSql = xSql & "              END AS 消費税率"
	xSql = xSql & "              FROM M_ｺﾝﾄﾛｰﾙ) AS M_ｺﾝﾄﾛｰﾙ_税率, ("
    if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
    '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
        if CLng(apMenuSiyoFlg) = P_CON_TMF310_LAYER_GYOTAIMENU then
        '■■■業態メニュー■■■
            xSql = xSql & " SELECT * "
            xSql = xSql & " FROM M_ﾚｼﾋﾟ WITH(NOLOCK) "
            xSql = xSql & " WHERE M_ﾚｼﾋﾟ.企業CD=? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
            xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD=? "
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD
            xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD=? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)     'ﾒﾆｭｰｺｰﾄﾞ
            xSql = xSql & " AND (ﾚｼﾋﾟ区分=0 OR ﾚｼﾋﾟ区分=1) "
            xSql = xSql & " AND 新旧区分 =" & vNewOldKbn
            
        else
        '■■■店舗メニュー■■■
            xSql = xSql & " SELECT M_ﾚｼﾋﾟ.企業CD,M_店舗.店舗CD,M_ﾚｼﾋﾟ.ﾒﾆｭｰCD,新旧区分,食材CD,ﾚｼﾋﾟ区分,ﾚｼﾋﾟ登録数使用数量,発注制御区分,ﾚｼﾋﾟ登録数 "
            xSql = xSql & "  FROM M_ﾚｼﾋﾟ WITH(NOLOCK) "
            xSql = xSql & " LEFT JOIN M_店舗 WITH(NOLOCK) "
            xSql = xSql & " ON M_ﾚｼﾋﾟ.企業CD = M_店舗.企業CD "
            xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD = M_店舗.業態CD "
            xSql = xSql & " WHERE M_ﾚｼﾋﾟ.企業CD=? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD
            xSql = xSql & " AND M_店舗.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            xSql = xSql & " AND ﾚｼﾋﾟ区分 = 1 "
            xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD=? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰｺｰﾄﾞ
            xSql = xSql & " AND 新旧区分 =" & vNewOldKbn
            xSql = xSql & " UNION  "
            xSql = xSql & " SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,新旧区分,食材CD,2 AS ﾚｼﾋﾟ区分,ﾚｼﾋﾟ登録数使用数量,発注制御区分,ﾚｼﾋﾟ登録数 "
            xSql = xSql & "  FROM M_店舗ﾚｼﾋﾟ WITH(NOLOCK) "
            xSql = xSql & " WHERE M_店舗ﾚｼﾋﾟ.企業CD=? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD
            xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD=? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰｺｰﾄﾞ
            xSql = xSql & " AND 新旧区分 =" & vNewOldKbn
        end if
    else
    '■■■半製品ﾚｼﾋﾟ■■■
        if apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO then
        '■■■企業単位■■■
            xSql = xSql & " SELECT * "
            xSql = xSql & " FROM M_ﾚｼﾋﾟ WITH(NOLOCK) "
            xSql = xSql & " WHERE M_ﾚｼﾋﾟ.企業CD=? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
            xSql = xSql & " AND M_ﾚｼﾋﾟ.業態CD=0 "
            xSql = xSql & " AND M_ﾚｼﾋﾟ.ﾒﾆｭｰCD=? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20) 'ﾒﾆｭｰｺｰﾄﾞ
            xSql = xSql & " AND ﾚｼﾋﾟ区分 = 3 "
            xSql = xSql & " AND 新旧区分 =" & vNewOldKbn
        else
        '■■■店舗単位■■■
            xSql = xSql & " SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,新旧区分,食材CD,2 AS ﾚｼﾋﾟ区分,ﾚｼﾋﾟ登録数使用数量,発注制御区分,ﾚｼﾋﾟ登録数 "
            xSql = xSql & "  FROM M_店舗ﾚｼﾋﾟ WITH(NOLOCK) "
            xSql = xSql & " WHERE M_店舗ﾚｼﾋﾟ.企業CD=? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD
            xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            xSql = xSql & " AND M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD=? "
            Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰｺｰﾄﾞ
            xSql = xSql & " AND 新旧区分 =" & vNewOldKbn
        end if
    end if
    xSql = xSql & " AND ﾒﾆｭｰ区分 = ? "
    Call xParameterList.AddNumeric(apTMF310LayerintRecipePhase, 1, 0)   'ﾒﾆｭｰ区分
    
    xSql = xSql & " ) AS ﾚｼﾋﾟﾏｽﾀ "  
    
    xSql = xSql & " LEFT JOIN  "
    xSql = xSql & " ("
    if (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU and CLng(apMenuSiyoFlg) = P_CON_TMF310_LAYER_GYOTAIMENU) or (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) then
    '■■■業態メニュー■■■ ﾒﾆｭｰﾚｼﾋﾟ：業態ﾒﾆｭｰ  半製品ﾚｼﾋﾟ：企業単位
        xSql = xSql & " SELECT"
        xSql = xSql & "      W_業態食材.企業CD"
        xSql = xSql & "     ,W_業態食材.企業食材CD"
        xSql = xSql & "     ,W_業態食材.大分類CD"
        xSql = xSql & "     ,W_業態食材.調理単位CD"
        xSql = xSql & "     ,W_業態食材.調理倍率"
        xSql = xSql & "     ,W_業態食材.企業食材名称 "
        xSql = xSql & "     ,(CASE WHEN W_業態食材.新単価開始日 <= ? THEN W_業態食材.新売価 ELSE W_業態食材.旧売価 END)"
        xSql = xSql & "      *"
        xSql = xSql & "      (CASE WHEN (CASE WHEN W_業態食材.[配送区分] = 1 THEN 0 ELSE W_業態食材.[配送部門CD] END) = 0"
        xSql = xSql & "       THEN 1"
        xSql = xSql & "       ELSE"
        xSql = xSql & "         CASE WHEN W_業態食材.[新振替単価開始日] <= ?"
        xSql = xSql & "         THEN (CASE W_業態食材.[新振替単価適用区分] WHEN 0 THEN ((100 + W_業態食材.[新振替単価]) / 100) WHEN 1 THEN 1 WHEN 2 THEN 0 END)"
        xSql = xSql & "         ELSE (CASE W_業態食材.[振替単価適用区分] WHEN 0 THEN ((100 + W_業態食材.[振替単価]) / 100) WHEN 1 THEN 1 WHEN 2 THEN 0 END)"
        xSql = xSql & "         END"
        xSql = xSql & "       END)"
        xSql = xSql & "      +"
        xSql = xSql & "      (CASE WHEN (CASE WHEN W_業態食材.[配送区分] = 1 THEN 0 ELSE W_業態食材.[配送部門CD] END) = 0"
        xSql = xSql & "       THEN 0"
        xSql = xSql & "       ELSE"
        xSql = xSql & "         CASE WHEN W_業態食材.[新振替単価開始日] <= ?"
        xSql = xSql & "         THEN (CASE W_業態食材.[新振替単価適用区分] WHEN 0 THEN 0 WHEN 1 THEN W_業態食材.[新振替単価] WHEN 2 THEN W_業態食材.[新振替単価] END)"
        xSql = xSql & "         ELSE (CASE W_業態食材.[振替単価適用区分] WHEN 0 THEN 0 WHEN 1 THEN W_業態食材.[振替単価] WHEN 2 THEN W_業態食材.[振替単価] END)"
        xSql = xSql & "         END"
        xSql = xSql & "       END)"
        xSql = xSql & "      AS 売価"
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新単価開始日
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新振替単価開始日
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新振替単価開始日
        xSql = xSql & "     ,W_業態食材.規格 "
        xSql = xSql & "     ,W_業態食材.業者食材CD "
        xSql = xSql & "     ,W_業態食材.仕入先CD "
        xSql = xSql & "     ,CASE WHEN M_企業仕入先.企業CD IS NULL THEN 1 ELSE 0 END AS 食材削除ﾌﾗｸﾞ "
        xSql = xSql & "     ,W_業態食材.廃棄率"
        xSql = xSql & "     ,W_業態食材.消費税区分 "
	    xSql = xSql & "     ,W_業態食材.消費税率区分 "
        xSql = xSql & "  FROM "
        xSql = xSql & "     (SELECT  "
        xSql = xSql & "          M_企業食材.企業CD "
        if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
            xSql = xSql & "     ,M_業態.業態CD "
        end if
        xSql = xSql & "         ,M_企業食材.企業食材CD "
        xSql = xSql & "         ,M_企業食材.企業食材名称 "
        xSql = xSql & "         ,M_企業食材.大分類CD "
        xSql = xSql & "         ,M_企業食材.中分類CD "
        xSql = xSql & "         ,M_企業食材.調理単位CD "
        xSql = xSql & "         ,M_企業食材.調理倍率 "
        xSql = xSql & "         ,M_企業食材.廃棄率 "
        xSql = xSql & "         ,M_企業食材.[配送区分]"
        xSql = xSql & "         ,M_企業食材.[配送部門CD]"
        xSql = xSql & "         ,M_企業食材.[新振替単価開始日]"
        xSql = xSql & "         ,M_企業食材.[振替単価適用区分]"
        xSql = xSql & "         ,M_企業食材.[新振替単価適用区分]"
        xSql = xSql & "         ,M_企業食材.[振替単価]"
        xSql = xSql & "         ,M_企業食材.[新振替単価]"
        xSql = xSql & "         ,M_業者企業食材.業者食材CD "
        xSql = xSql & "         ,M_業者企業食材.業者CD AS 仕入先CD "
        xSql = xSql & "         ,M_業者企業食材.規格 "
        xSql = xSql & "         ,CASE M_業者企業食材.店舗旧単価適用区分 "
        xSql = xSql & "          WHEN 0"
        xSql = xSql & "          THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
        xSql = xSql & "          WHEN 1"
        xSql = xSql & "          THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
        xSql = xSql & "          ELSE M_業者企業食材.店舗旧売価 "
        xSql = xSql & "          END AS 旧売価 "
        xSql = xSql & "         ,CASE M_業者企業食材.店舗新単価適用区分  "
        xSql = xSql & "          WHEN 0"
        xSql = xSql & "          THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
        xSql = xSql & "          WHEN 1"
        xSql = xSql & "          THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
        xSql = xSql & "          ELSE M_業者企業食材.店舗新売価 "
        xSql = xSql & "          END AS 新売価 "
        xSql = xSql & "         ,新単価開始日 "
        xSql = xSql & "         ,新半製品開始日 "
        xSql = xSql & "         ,半製品区分 "
        xSql = xSql & "         ,CASE WHEN M_業者企業食材.新消費税区分開始日 <> '9999/99/99' THEN case when M_業者企業食材.新消費税区分開始日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "          THEN M_業者企業食材.新消費税区分 ELSE M_業者企業食材.消費税区分 END ELSE M_業者企業食材.消費税区分 END AS 消費税区分 "
		xSql = xSql & "         ,M_業者企業食材.消費税率区分"
        xSql = xSql & "     FROM M_企業食材 WITH(NOLOCK) "
        if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
            xSql = xSql & " LEFT JOIN M_業態 WITH(NOLOCK) "
            xSql = xSql & " ON M_業態.企業CD = M_企業食材.企業CD "
        end if
        xSql = xSql & "     LEFT JOIN M_業者企業食材 WITH(NOLOCK) "
        xSql = xSql & "      ON M_業者企業食材.企業CD = M_企業食材.企業CD "
        xSql = xSql & "     AND M_業者企業食材.食材ID = (CASE WHEN 新仕入先開始日 >= ? THEN 旧食材ID ELSE 新食材ID END) "
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '対象日
        
        xSql = xSql & "     WHERE M_企業食材.企業CD = ? "
        xSql = xSql & "     AND M_企業食材.半製品区分 = 0"
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
        if (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU and CLng(apMenuSiyoFlg) = P_CON_TMF310_LAYER_GYOTAIMENU) then
            xSql = xSql & " AND M_業態.業態CD= ? "
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD
        end if
        if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "     (SELECT * FROM M_使用食材選択 WITH(NOLOCK)"
            xSql = xSql & "      WHERE M_使用食材選択.企業CD = M_企業食材.企業CD"
            xSql = xSql & "      AND M_使用食材選択.KeyCD = M_業態.業態CD"
            xSql = xSql & "      AND M_使用食材選択.区分 = 0"
            xSql = xSql & "      AND M_使用食材選択.企業食材CD = M_企業食材.企業食材CD"
            xSql = xSql & "     )"
        end if
        xSql = xSql & "     ) W_業態食材 "
        xSql = xSql & "  LEFT JOIN M_企業仕入先 WITH(NOLOCK) "
        xSql = xSql & "   ON W_業態食材.企業CD   = M_企業仕入先.企業CD "
        xSql = xSql & "  AND W_業態食材.仕入先CD = M_企業仕入先.仕入先CD "
        
        xSql = xSql & " "   'ココマデ:半製品区分=0
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "   'ココカラ:半製品区分=1
        xSql = xSql & "  SELECT"
        xSql = xSql & "      企業CD"
        xSql = xSql & "     ,企業食材CD"
        xSql = xSql & "     ,大分類CD"
        xSql = xSql & "     ,調理単位CD"
        xSql = xSql & "     ,調理倍率"
        xSql = xSql & "     ,企業食材名称"
        xSql = xSql & "     ,売価 "
        xSql = xSql & "     ,'' 規格"
        xSql = xSql & "     ,'' AS 業者食材CD"
        xSql = xSql & "     ,0 AS 仕入先CD"
        xSql = xSql & "     ,0 AS 食材削除ﾌﾗｸﾞ "
        xSql = xSql & "     ,廃棄率"
        xSql = xSql & "     ,2 AS 消費税区分"
        xSql = xSql & "     ,0 AS 消費税率区分"
        xSql = xSql & "  FROM [WM_レシピ食材情報] WITH(NOLOCK) "
        xSql = xSql & "   WHERE [SESSIONID] = ?"
        xSql = xSql & "   AND [作成日時] = ?"
        xSql = xSql & "   AND [サーバー名] = ?"
        xSql = xSql & "   AND [新旧区分] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名, varchar(20)
        Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)            '新旧区分, numeric(1, 0)
    else
    '■■■店舗メニュー■■■ ﾒﾆｭｰﾚｼﾋﾟ：店舗ﾒﾆｭｰ  半製品ﾚｼﾋﾟ：店舗単位
        xSql = xSql & " SELECT"
        xSql = xSql & "      VM_店舗使用食材一覧.企業CD"
        xSql = xSql & "     ,VM_店舗使用食材一覧.企業食材CD"
        xSql = xSql & "     ,VM_店舗使用食材一覧.大分類CD"
        xSql = xSql & "     ,VM_店舗使用食材一覧.調理単位CD"
        xSql = xSql & "     ,VM_店舗使用食材一覧.調理倍率"
        xSql = xSql & "     ,VM_店舗使用食材一覧.企業食材名称"
        xSql = xSql & "     ,(CASE WHEN VM_店舗使用食材一覧.新単価開始日 <= ? THEN VM_店舗使用食材一覧.店舗新売価 ELSE VM_店舗使用食材一覧.店舗旧売価 END)"
        xSql = xSql & "      *"
        xSql = xSql & "      (CASE WHEN VM_店舗使用食材一覧.配送部門CD = 0"
        xSql = xSql & "       THEN 1"
        xSql = xSql & "       ELSE"
        xSql = xSql & "         CASE WHEN VM_店舗使用食材一覧.[新振替単価開始日] <= ?"
        xSql = xSql & "         THEN (CASE VM_店舗使用食材一覧.[新振替単価適用区分] WHEN 0 THEN ((100 + VM_店舗使用食材一覧.[新振替単価]) / 100) WHEN 1 THEN 1 WHEN 2 THEN 0 END)"
        xSql = xSql & "         ELSE (CASE VM_店舗使用食材一覧.[振替単価適用区分] WHEN 0 THEN ((100 + VM_店舗使用食材一覧.[振替単価]) / 100) WHEN 1 THEN 1 WHEN 2 THEN 0 END)"
        xSql = xSql & "         END"
        xSql = xSql & "       END)"
        xSql = xSql & "      +"
        xSql = xSql & "      (CASE WHEN VM_店舗使用食材一覧.配送部門CD = 0"
        xSql = xSql & "       THEN 0"
        xSql = xSql & "       ELSE"
        xSql = xSql & "         CASE WHEN VM_店舗使用食材一覧.[新振替単価開始日] <= ?"
        xSql = xSql & "         THEN (CASE VM_店舗使用食材一覧.[新振替単価適用区分] WHEN 0 THEN 0 WHEN 1 THEN VM_店舗使用食材一覧.[新振替単価] WHEN 2 THEN VM_店舗使用食材一覧.[新振替単価] END)"
        xSql = xSql & "         ELSE (CASE VM_店舗使用食材一覧.[振替単価適用区分] WHEN 0 THEN 0 WHEN 1 THEN VM_店舗使用食材一覧.[振替単価] WHEN 2 THEN VM_店舗使用食材一覧.[振替単価] END)"
        xSql = xSql & "         END"
        xSql = xSql & "       END)"
        xSql = xSql & "      AS 売価"
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新単価開始日
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新振替単価開始日
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)   '新振替単価開始日
        xSql = xSql & "     ,VM_店舗使用食材一覧.規格"
        xSql = xSql & "     ,VM_店舗使用食材一覧.業者食材CD "
        xSql = xSql & "     ,VM_店舗使用食材一覧.仕入先CD"
        xSql = xSql & "     ,CASE WHEN M_企業仕入先.企業CD IS NULL THEN 1 ELSE 0 END AS 食材削除ﾌﾗｸﾞ "
        xSql = xSql & "     ,VM_店舗使用食材一覧.廃棄率"
        xSql = xSql & "     ,CASE WHEN VM_店舗使用食材一覧.新消費税区分開始日 <> '9999/99/99' THEN case when VM_店舗使用食材一覧.新消費税区分開始日 <= ?"
		Call xParameterList.AddVarchar(apStrTaisyoBi, 10)	'対象日
		xSql = xSql & "      THEN VM_店舗使用食材一覧.新消費税区分 ELSE VM_店舗使用食材一覧.消費税区分 END ELSE VM_店舗使用食材一覧.消費税区分 END AS 消費税区分 "
        xSql = xSql & "     ,VM_店舗使用食材一覧.消費税率区分"
        xSql = xSql & "  FROM VM_店舗使用食材一覧 WITH(NOLOCK) "
        xSql = xSql & "  LEFT JOIN M_企業仕入先 WITH(NOLOCK) "
        xSql = xSql & "         ON VM_店舗使用食材一覧.企業CD   = M_企業仕入先.企業CD "
        xSql = xSql & "        AND VM_店舗使用食材一覧.仕入先CD = M_企業仕入先.仕入先CD "
        xSql = xSql & " WHERE VM_店舗使用食材一覧.企業CD= ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD
        xSql = xSql & "   AND VM_店舗使用食材一覧.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
        xSql = xSql & "   AND VM_店舗使用食材一覧.開始日<= ?"
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)       '対象日
        xSql = xSql & "   AND VM_店舗使用食材一覧.終了日> ?"
        Call xParameterList.AddVarchar(apStrTaisyoBi, 10)       '対象日
        xSql = xSql & "   AND VM_店舗使用食材一覧.半製品区分=0"
        xSql = xSql & " "   'ココマデ:半製品区分=0
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "   'ココカラ:半製品区分=1
        xSql = xSql & "  SELECT"
        xSql = xSql & "      企業CD"
        xSql = xSql & "     ,企業食材CD"
        xSql = xSql & "     ,大分類CD"
        xSql = xSql & "     ,調理単位CD"
        xSql = xSql & "     ,調理倍率"
        xSql = xSql & "     ,企業食材名称"
        xSql = xSql & "     ,売価 "
        xSql = xSql & "     ,'' 規格"
        xSql = xSql & "     ,'' AS 業者食材CD"
        xSql = xSql & "     ,0 AS 仕入先CD"
        xSql = xSql & "     ,0 AS 食材削除ﾌﾗｸﾞ "
        xSql = xSql & "     ,廃棄率"
        xSql = xSql & "     ,2 AS 消費税区分"
        xSql = xSql & "     ,0 AS 消費税率区分"
        xSql = xSql & "  FROM [WM_レシピ食材情報] WITH(NOLOCK) "
        xSql = xSql & "   WHERE [SESSIONID] = ?"
        xSql = xSql & "   AND [作成日時] = ?"
        xSql = xSql & "   AND [サーバー名] = ?"
        xSql = xSql & "   AND [新旧区分] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名, varchar(20)
        Call xParameterList.AddNumeric(vNewOldKbn, 1, 0)            '新旧区分, numeric(1, 0)
    end if
    xSql = xSql & "  ) WK_企業食材 "        
    xSql = xSql & "   ON ﾚｼﾋﾟﾏｽﾀ.企業CD=WK_企業食材.企業CD "
    xSql = xSql & "  AND ﾚｼﾋﾟﾏｽﾀ.食材CD=WK_企業食材.企業食材CD "
    xSql = xSql & "  LEFT JOIN M_企業食材 WITH(NOLOCK) "
    xSql = xSql & "  ON  ﾚｼﾋﾟﾏｽﾀ.企業CD = M_企業食材.企業CD "
    xSql = xSql & "  AND ﾚｼﾋﾟﾏｽﾀ.食材CD = M_企業食材.企業食材CD "
    xSql = xSql & " LEFT JOIN M_単位 WITH(NOLOCK) "
    xSql = xSql & " ON M_企業食材.調理単位CD = M_単位.単位CD "
    xSql = xSql & " LEFT JOIN M_栄養成分計算 WITH(NOLOCK) "
    xSql = xSql & " ON WK_企業食材.企業CD=M_栄養成分計算.企業CD "
    xSql = xSql & " AND WK_企業食材.企業食材CD=M_栄養成分計算.企業食材CD "
    xSql = xSql & " AND IsNull(WK_企業食材.業者食材CD,'')=M_栄養成分計算.業者食材CD "
    xSql = xSql & " AND IsNull(WK_企業食材.仕入先CD,0)=M_栄養成分計算.業者CD "
    
    if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
        xSql = xSql & " ORDER BY レシピ区分,M_企業食材.企業食材CD "
    else
        xSql = xSql & " ORDER BY レシピ区分 desc,企業食材CD "
    end if
    
    apSearchResult = cfMkArraySearchData_Param(xSql,xParameterList,rListCnt, rListTbl,"afTMF310LayerSelectRecipeData(" & vNewOldKbn & ")(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)
    select case apSearchResult
    case SQL_NG
        Response.Write("err")
        Exit function
    case SQL_DATA_NONE,SQL_DATA_DEL
    case SQL_SUCCESS
    end select
    
    afTMF310LayerSelectRecipeData = True
    
end function


Function afTMF310LayerGetCookProcessTableUseFlg()
'************************************************************************
'*  関数名      : Function afTMF310LayerGetCookProcessTableUseFlg()
'*  機能概要    : 『その他使用食材使用区分』取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xDBResult
    
    afTMF310LayerGetCookProcessTableUseFlg = False

    Set xParameterList = New ParameterList
    xSql = xSql & " SELECT "
    xSql = xSql & "   調理工程表使用区分 "
    xSql = xSql & " FROM M_ﾚｼﾋﾟ基本設定 WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afTMF310LayerGetCookProcessTableUseFlg(tmf310RecipeLayer_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apCookProcessTableUseFlg = (CLng(xDBResult.FirstData) = P_CON_TMF310_LAYER_COOKPROCESS_TABLE_USE_KBN_USE)
    Case SQL_DATA_NONE
        apCookProcessTableUseFlg = False
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Response.Write("err")
        Exit Function
    End Select
    
    '半製品の場合、M_企業食材.ロス管理対象区分も加味する
    If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN And apCookProcessTableUseFlg Then
    
        xParameterList.Clear()
        xSql = " SELECT "
        xSql = xSql & "   ロス管理対象区分 "
        xSql = xSql & " FROM M_企業食材 WITH(NOLOCK) "
        xSql = xSql & " WHERE 企業CD = ? "
        xSql = xSql & "   AND 企業食材CD = ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD
        Call xParameterList.AddVarchar(apstrMenuCd, 13)         '企業食材CD

        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afTMF310LayerGetCookProcessTableUseFlg(tmf310RecipeLayer_ajax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            apCookProcessTableUseFlg = (CLng(xDBResult.FirstData) <> 0) 'ロス管理対象区分が0の場合、『その他使用食材』は使用しない
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Response.Write("err")
            Exit Function
        End Select

    End If
    Set xParameterList = Nothing

    afTMF310LayerGetCookProcessTableUseFlg = True

End Function


function afTMF310LayerGetOtherShokuzaiRecipeData(xNewOldKbn)
'************************************************************************
'*  関数名      : function afTMF310LayerGetOtherShokuzaiRecipeData()
'*  機能概要    : レシピデータ取得
'*  引数        : xNewOldKbn : 0:共通,2:新
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 [M_ﾚｼﾋﾟ食材_直接入力用]の[使用量]→[ﾚｼﾋﾟ登録数使用数量]と[ﾚｼﾋﾟ登録数]追加 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

    afTMF310LayerGetOtherShokuzaiRecipeData = False
    
    Set xParameterList = New ParameterList
    
    'SQL文  
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   M_ﾚｼﾋﾟ食材_直接入力用.食材名称 "
    xSql = xSql & "   , M_ﾚｼﾋﾟ食材_直接入力用.ﾚｼﾋﾟ登録数使用数量 "
    xSql = xSql & "   , M_ﾚｼﾋﾟ食材_直接入力用.調理単位CD "
    xSql = xSql & "   , M_ﾚｼﾋﾟ食材_直接入力用.ﾚｼﾋﾟ区分 "
    xSql = xSql & "   , M_ﾚｼﾋﾟ食材_直接入力用.ﾚｼﾋﾟ登録数 "
    xSql = xSql & " FROM M_ﾚｼﾋﾟ食材_直接入力用 "
    If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU And CLng(apMenuSiyoFlg) = P_CON_TMF310_LAYER_TENPOMENU then
        xSql = xSql & " LEFT JOIN M_店舗 "
        xSql = xSql & " ON M_ﾚｼﾋﾟ食材_直接入力用.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND M_ﾚｼﾋﾟ食材_直接入力用.業態CD = M_店舗.業態CD "
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & "   M_ﾚｼﾋﾟ食材_直接入力用.企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD    
    If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
        '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
        If CLng(apMenuSiyoFlg) = P_CON_TMF310_LAYER_GYOTAIMENU then
            '■■■業態メニュー■■■
    
            xSql = xSql & "   AND M_ﾚｼﾋﾟ食材_直接入力用.業態CD = ? "
            Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD
            xSql = xSql & "   AND (M_ﾚｼﾋﾟ食材_直接入力用.ﾚｼﾋﾟ区分 = ? OR ﾚｼﾋﾟ区分 = ?) "
            Call xParameterList.AddNumeric(P_CON_TMF310_LAYER_RECIPEKBN_GYOTAI, 1, 0)   'ﾚｼﾋﾟ区分
            Call xParameterList.AddNumeric(P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO, 1, 0)   'ﾚｼﾋﾟ区分
        Else
            '■■■店舗メニュー■■■
            '店舗レシピ情報
            xSql = xSql & "   AND (( M_ﾚｼﾋﾟ食材_直接入力用.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            xSql = xSql & " AND ﾚｼﾋﾟ区分 = ? )  "
            Call xParameterList.AddNumeric(P_CON_TMF310_LAYER_RECIPEKBN_TENPO, 1, 0)   'ﾚｼﾋﾟ区分
            '業態/店舗レシピ情報
            xSql = xSql & "    OR ( M_店舗.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)     '店舗CD
            xSql = xSql & " AND ﾚｼﾋﾟ区分 = ? )) "
            Call xParameterList.AddNumeric(P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO, 1, 0)   'ﾚｼﾋﾟ区分
        End If
        xSql = xSql & "   AND M_ﾚｼﾋﾟ食材_直接入力用.ﾒﾆｭｰ区分 = 0 "
    Else
        '■■■半製品ﾚｼﾋﾟ■■■
        If apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO then
            '■■■企業単位■■■
            xSql = xSql & " AND M_ﾚｼﾋﾟ食材_直接入力用.業態CD=0 "
            xSql = xSql & " AND ﾚｼﾋﾟ区分 = ? "
            Call xParameterList.AddNumeric(P_CON_TMF310_LAYER_RECIPEKBN_KIGYO, 1, 0)   'ﾚｼﾋﾟ区分:企業
        Else
            '■■■店舗単位■■■
            xSql = xSql & "   AND M_ﾚｼﾋﾟ食材_直接入力用.店舗CD = ? "
            Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            xSql = xSql & " AND ﾚｼﾋﾟ区分 = ? "
            Call xParameterList.AddNumeric(P_CON_TMF310_LAYER_RECIPEKBN_HANSEIHIN_TENPO, 1, 0)   'ﾚｼﾋﾟ区分:半製品店舗
        End if
        xSql = xSql & "   AND M_ﾚｼﾋﾟ食材_直接入力用.ﾒﾆｭｰ区分 = 1 "
    End If

    xSql = xSql & "   AND M_ﾚｼﾋﾟ食材_直接入力用.ﾒﾆｭｰCD = ? "
    Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰｺｰﾄﾞ
    xSql = xSql & "   AND 新旧区分 = ? "
    Call xParameterList.AddVarchar(xNewOldKbn, 3)           '新旧区分
    xSql = xSql & " ORDER BY "
    xSql = xSql & "   食材名称 "

    If xNewOldKbn = 0 then
        Set apCommonOtherShokuzaiTbl = cfSelectArrayData(xSql, xParameterList, "afTMF310LayerGetOtherShokuzaiRecipeData(tmf310RecipeLayer_ajax.asp)")
        Select Case apCommonOtherShokuzaiTbl.Code
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Response.Write("err")
            Exit Function
        End Select
    Else
        Set apNewOtherShokuzaiTbl = cfSelectArrayData(xSql, xParameterList, "afTMF310LayerGetOtherShokuzaiRecipeData(tmf310RecipeLayer_ajax.asp)")
        Select Case apNewOtherShokuzaiTbl.Code
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Response.Write("err")
            Exit Function
        End Select
    End if
    Set xParameterList = Nothing

    afTMF310LayerGetOtherShokuzaiRecipeData = true
end function

Function afTMF310LayerGetMTaniSelectBoxhtml()
'************************************************************************
'*  関数名      : Function afTMF310LayerGetMTaniSelectBoxhtml()
'*  機能概要    : M_単位セレクトボックスのHTMLを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : M_単位から取得したデータを元にセレクトボックスを作成
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    
    afTMF310LayerGetMTaniSelectBoxhtml = False

    Set xParameterList = New ParameterList
    xSql = xSql & " SELECT "
    xSql = xSql & "   単位CD "
    xSql = xSql & "   , 単位名称 "
    xSql = xSql & " FROM M_単位 WITH(NOLOCK) "
    xSql = xSql & " ORDER BY CASE 単位CD WHEN 9998 THEN -9999 ELSE 単位CD END"

    Set aparrMTaniRecordForSelectBox = cfSelectArrayData(xSql, xParameterList, "afTMF310LayerGetMTaniSelectBoxhtml(tmf310RecipeLayer_ajax.asp)")
    Select Case aparrMTaniRecordForSelectBox.Code
    Case SQL_SUCCESS
        apMTaniSelectHtml = "<select id=" & Chr(34) & "ForReplaceIdTMF310Layer" & Chr(34) & ">"

        For xIdx = 0 To UBound(aparrMTaniRecordForSelectBox.RecordTbl, 2)
            apMTaniSelectHtml = apMTaniSelectHtml & "<option value=" & Chr(34) & aparrMTaniRecordForSelectBox.RecordTbl(0, xIdx) & Chr(34) & ">" & aparrMTaniRecordForSelectBox.RecordTbl(1, xIdx) & "</option>"
        Next
        apMTaniSelectHtml = apMTaniSelectHtml & "</select>"


    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Response.Write("err")
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afTMF310LayerGetMTaniSelectBoxhtml = True

End Function





Sub asTMF310LayerMain_UPDATE()
'************************************************************************
'*  関数名      : Sub asTMF310LayerMain_UPDATE()
'*  機能概要    : レシピ設定画面 メイン処理（更新処理）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 吉村
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
    
    '調理工程表使用区分取得
    If Not afTMF310LayerGetCookProcessTableUseFlg() Then
        Exit Sub
    End if
    
    'レシピ削除登録・メニュー更新処理
    if afTMF310LayerRegistRecipe() = false then
        exit sub
    end if
    
    'ﾒﾆｭｰ登録がある場合
    if apMenuGenkaKoshinFlg = "true" then
        '原価更新処理指示
        if afTMF310LayerGenkaKoshinCtrlRecipe() = false then
            exit sub
        end if
    end if
    
End Sub


function afTMF310LayerRegistRecipe()
'************************************************************************
'*  関数名      : function afTMF310LayerRegistRecipe()
'*  機能概要    : レシピデータ登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx

    afTMF310LayerRegistRecipe = False
    
    if (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU and CLng(apintActiveRecipeTani) = P_CON_TMF310_LAYER_RECIPEKBN_TENPO) or (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPETANI_TENPO) then
        '表示順より店舗CD取得
        if afTMF310LayerGetTenpoIdx() = false then
            exit function
        end if
    else
        aplngSeiTenpoCd = 0
    end if
    'マスタ更新時間設定
    apstrMasterKousinTime = cfSetDatetime()
    
    '▼▼▼トランザクション開始▼▼▼
    objConn.BeginTrans
    
        'ﾚｼﾋﾟﾏｽﾀ削除
        if afTMF310LayerDelRecipeData() = false then
            'ﾛｰﾙﾊﾞｯｸ
            objConn.RollbackTrans
            exit function
        end if
        
        'ﾚｼﾋﾟﾏｽﾀ登録
        if afTMF310LayerInsRecipeData() = false then
            'ﾛｰﾙﾊﾞｯｸ
            objConn.RollbackTrans
            exit function
        end if      

        '『その他使用食材使用区分』確認
        If apCookProcessTableUseFlg Then
            If Not afTMF310LayerDeleteMRecipeShokuzai_DirectInput() Then
                'ﾛｰﾙﾊﾞｯｸ
                objConn.RollbackTrans
                Exit Function
            End If

            If Not afTMF310LayerInsertMRecipeShokuzai_DirectInput() Then
                'ﾛｰﾙﾊﾞｯｸ
                objConn.RollbackTrans
                Exit Function
            End If
        End If

        if apintMenuUpdFlg = 1 then
        '新ﾚｼﾋﾟのﾃﾞｰﾀ更新がある場合
            if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
            '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
                'ﾒﾆｭｰﾏｽﾀ更新
                if afTMF310LayerUpdMenuData() = false then
                    'ﾛｰﾙﾊﾞｯｸ
                    objConn.RollbackTrans
                    exit function
                end if
                
                if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU and CLng(apintActiveRecipeTani) = P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO then
                '業態/店舗の場合、M_店舗ﾒﾆｭｰも更新
                    if afTMF310LayerUpdGyotaiTenpoTenpoMenuData() = false then
                        'ﾛｰﾙﾊﾞｯｸ
                        objConn.RollbackTrans
                        exit function
                    end if
                end if
            else
            '■■■半製品ﾚｼﾋﾟ■■■
            'ﾒﾆｭｰﾏｽﾀ更新
                if afTMF310LayerUpdKigyoSyokuzaiData() = false then
                    'ﾛｰﾙﾊﾞｯｸ
                    objConn.RollbackTrans
                    exit function
                end if
            end if
        end if
                    
        'TMP_ﾚｼﾋﾟ展開 削除
        if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
        '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
            if afTMF310LayerDelTMPMenuRecipe()=false then
                'ﾛｰﾙﾊﾞｯｸ
                objConn.RollbackTrans
                exit function
            end if
        else
        '■■■半製品ﾚｼﾋﾟ■■■
            if afTMF310LayerDelTMPHanseihinRecipe() = false then
                'ﾛｰﾙﾊﾞｯｸ
                objConn.RollbackTrans
                exit function
            end if  
        end if

    '***** ｺﾐｯﾄ *****
    objConn.CommitTrans
    '▲▲▲トランザクション終了▲▲▲
    
    
    afTMF310LayerRegistRecipe = true
end function

function afInsertGenkaKoushinLog()
'************************************************************************
'*  関数名      : function afInsertGenkaKoushinLog()
'*  機能概要    : [L_原価更新ﾛｸﾞF] に登録し、登録した処理IDを取得する
'*  引数        : なし
'*  戻り値      : 処理ID
'*  備考        : 
'*  更新履歴    : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xShoriId

	afInsertGenkaKoushinLog = 0

	on error resume next

	Set xParameterList = New ParameterList
	
	'SQL文（INSERT）
	xSql = ""
    xSql = xSql & "INSERT INTO [L_原価更新ﾛｸﾞF] ( "
    xSql = xSql & "       [企業CD]  "
    xSql = xSql & "      ,[処理ｽﾃｰﾀｽ]  "
    xSql = xSql & "      ,[ﾊﾞｯﾁ起動日時]  "
    xSql = xSql & "      ,[ﾊﾞｯﾁ終了日時]  "
    xSql = xSql & "      ,[実行ﾕｰｻﾞID]  "
    xSql = xSql & "      )  "
	xSql = xSql & "VALUES ( "
    xSql = xSql & "       ?  "  'ﾛｸﾞｵﾝ企業CD
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)
    xSql = xSql & "      ,0  "  '処理ｽﾃｰﾀｽ
    xSql = xSql & "      ,?  "  'ﾊﾞｯﾁ起動日時
    Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)
    xSql = xSql & "      ,''  " 'ﾊﾞｯﾁ終了日時
    xSql = xSql & "      ,?  "  '実行ﾕｰｻﾞID
    Call xParameterList.AddVarchar(Session("LogonID"), 8)
    xSql = xSql & "      )  "
	
	'SQL発行
	If xSql <> "" Then
		If cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsertGenkaKoushinLog(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode) <> SQL_SUCCESS Then
			Set xParameterList = Nothing
			Response.Write("err_log")
			Exit Function
		End If
	End If
		
    'SQL文（処理ID取得）
	xSql = ""
    xSql = xSql & "SELECT @@IDENTITY AS SCOPE FROM [L_原価更新ﾛｸﾞF] WITH(NOLOCK)"
	
	'SQL発行
    Set xParameterList = New ParameterList
	If xSql <> "" Then
		If cfGetSearchData(xSql, xShoriId, False) <> SQL_SUCCESS Then
			Set xParameterList = Nothing
			Response.Write("err_log")
			Exit Function
		End If
	End If

	afInsertGenkaKoushinLog = xShoriId
end function

Sub asUpdateGenkaKoushinLog(ByVal vShoriStatus)
'************************************************************************
'*  関数名      : Sub asUpdateGenkaKoushinLog()
'*  機能概要    : [L_原価更新ﾛｸﾞF].[処理ｽﾃｰﾀｽ] を更新する
'*  引数        : vShoriStatus : 処理ｽﾃｰﾀｽ
'*  戻り値      : なし
'*  備考        : 
'*  更新履歴    : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

	on error resume next

	Set xParameterList = New ParameterList
	
	'SQL文（INSERT）
	xSql = ""
    xSql = xSql & "UPDATE [L_原価更新ﾛｸﾞF] SET "
    xSql = xSql & "       [処理ｽﾃｰﾀｽ] = ?  "
    Call xParameterList.AddNumeric(vShoriStatus, 3, 0)
    xSql = xSql & "      ,[ﾊﾞｯﾁ終了日時] = ?  "
    Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)
	xSql = xSql & " WHERE [処理ID] = ? "
    Call xParameterList.AddNumeric(aplngGenkaKoushinShoriId, 32, 0)
	
	'SQL発行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "asUpdateGenkaKoushinLog(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)) Then
			Set xParameterList = Nothing
            Response.Clear()
			Response.Write("err")
			Exit Sub
		End If
	End If
end Sub

function afTMF310LayerGetTenpoIdx()
'************************************************************************
'*  関数名      : function afTMF310LayerGetTenpoIdx()
'*  機能概要    : 店舗CDを取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xTenpCd
    
    afTMF310LayerGetTenpoIdx = false
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     表示店舗CD "
    xSql = xSql & " FROM"
    xSql = xSql & "     MT_店舗選択表示 "
    xSql = xSql & " WHERE"
    xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
    if apintGyotaiTenpoTransitionFlg = 1 then
        xSql = xSql & " AND 表示店舗CD = ?"
    else
        xSql = xSql & " AND 表示順 = ?"
    end if
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD

    'SQL実行
    Select Case cfGetSearchData_Param(xSql, xParameterList, aplngSeiTenpoCd,"afTMF310LayerGetTenpoIdx(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)
    Case SQL_NG,SQL_DATA_NONE,SQL_DATA_DEL
        Response.Write("err")
        Exit function
    End Select
    
    afTMF310LayerGetTenpoIdx = true
    
End Function

function afTMF310LayerDelRecipeData()
'************************************************************************
'*  関数名      : function afTMF310LayerDelRecipeData()
'*  機能概要    : レシピデータ削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

    afTMF310LayerDelRecipeData = False
    
    Set xParameterList = New ParameterList
    
    if (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU and CLng(apintActiveRecipeTani) <> P_CON_TMF310_LAYER_RECIPEKBN_TENPO) or (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) then
        xSql = "DELETE FROM M_ﾚｼﾋﾟ "
    else
        xSql = "DELETE FROM M_店舗ﾚｼﾋﾟ "        
    end if

    xSql = xSql & " WHERE 企業CD=?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
    
    if (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU and CLng(apintActiveRecipeTani) <> P_CON_TMF310_LAYER_RECIPEKBN_TENPO) then
        xSql = xSql & "   AND 業態CD = ?"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD
        xSql = xSql & "   AND ﾚｼﾋﾟ区分 = ?"
        Call xParameterList.AddNumeric(apintActiveRecipeTani, 1, 0) 'ﾚｼﾋﾟ区分
    elseif apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO then
    '半製品レシピ で 企業単位
        xSql = xSql & "   AND 業態CD = 0"
    else
        xSql = xSql & "   AND 店舗CD = ?"
        Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
    end if
    
    xSql = xSql & "   AND ﾒﾆｭｰ区分 = ?"
    Call xParameterList.AddNumeric(apTMF310LayerintRecipePhase, 1, 0)   'ﾒﾆｭｰ区分
    
    xSql = xSql & "   AND メニューCD = ?"
    Call xParameterList.AddVarchar(apstrMenuCd, 20) 'メニューCD
    
    'SQL実行
    If xSql <> "" Then
        If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afTMF310LayerDelRecipeData(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)) Then
            call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,0)
            Set xParameterList = Nothing
            Response.Write("err")
            Exit function
        End If
    End If
        
    call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,xCnt)
        
    afTMF310LayerDelRecipeData = true
    
end function

function afTMF310LayerInsRecipeData()
'************************************************************************
'*  関数名      : function afTMF310LayerInsRecipeData()
'*  機能概要    : レシピデータ登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

Dim xNewOldKbn
Dim xRow
Dim xInsRow
Dim xInsSyokuzaiCd
Dim xInsSuryo
Dim xInsHattyuCtrlKbn
Dim xDelFlg
Dim xInsFlg
Dim xHattyuCtrlKbn
Dim xRecipeTorokuryo

    afTMF310LayerInsRecipeData = False
    
    for xNewOldKbn = 0 to 2 step 2 
        xInsFlg = 0 

        if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN then
        '■■■半製品ﾚｼﾋﾟ■■■
            if xNewOldKbn = 0 then
                xRecipeTorokuryo = cfRequestToCStr("hidCommonRecipeTorokuryo")
            else
                xRecipeTorokuryo = cfRequestToCStr("hidNewRecipeTorokuryo")
            end if
        end if
        
        if xNewOldKbn = 0 then
            if cfRequestToCStr("hidCommonRecipeSyokuzaiCdComma") <> "" then
                xInsSyokuzaiCd = split(request("hidCommonRecipeSyokuzaiCdComma"),",")
                xInsSuryo = split(request("hidCommonRecipeSuryoComma"),",")
                xInsHattyuCtrlKbn = split(request("hidCommonRecipeHattyuCtrlKbnComma"),",")
                xDelFlg = split(request("hidCommonRecipeDelFlgComma"),",")
                xInsFlg = 1
            end if
        else
            if cfRequestToCStr("hidNewRecipeSyokuzaiCdComma") <> "" then
                xInsSyokuzaiCd = split(cfRequestToCStr("hidNewRecipeSyokuzaiCdComma"),",")
                xInsSuryo = split(cfRequestToCStr("hidNewRecipeSuryoComma"),",")
                xInsHattyuCtrlKbn = split(cfRequestToCStr("hidNewRecipeHattyuCtrlKbnComma"),",")
                xDelFlg = split(request("hidNewRecipeDelFlgComma"),",")
                xInsFlg = 1
            end if
        end if
        
        if xInsFlg = 1 then
            xInsRow = ubound(xInsSyokuzaiCd)
            
            for xRow = 0 to xInsRow             
                if CLng(xDelFlg(xRow)) = 0 then
                
                    Set xParameterList = New ParameterList
    
                    if CLng(apintActiveRecipeTani) <> P_CON_TMF310_LAYER_RECIPEKBN_TENPO then
                        xSql = "INSERT INTO M_ﾚｼﾋﾟ ("
                    else
                        xSql = "INSERT INTO M_店舗ﾚｼﾋﾟ ("
                    end if
                    
                    xSql = xSql & " 企業CD"
                    'if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
                    if CLng(apintActiveRecipeTani) <> P_CON_TMF310_LAYER_RECIPEKBN_TENPO then
                    '業態メニュー
                        xSql = xSql & ",業態CD"
                        xSql = xSql & ",ﾚｼﾋﾟ区分"
                    else
                    '店舗メニュー
                        xSql = xSql & ",店舗CD"
                    end if
                    xSql = xSql & ",ﾒﾆｭｰ区分"
                    xSql = xSql & ",ﾒﾆｭｰCD"
                    xSql = xSql & ",新旧区分"
                    xSql = xSql & ",基本食材CD"
                    xSql = xSql & ",食材CD"
                    xSql = xSql & ",発注制御区分"
                    xSql = xSql & ",使用数量"
                    xSql = xSql & ",ﾚｼﾋﾟ登録数"
                    xSql = xSql & ",ﾚｼﾋﾟ登録数使用数量"
                    xSql = xSql & ",ﾕｰｻﾞID"
                    xSql = xSql & ",更新日付)"
                    
                    xSql = xSql & " VALUES ("
                    xSql = xSql & " ?"
                    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
                    
                    'if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
                    if CLng(apintActiveRecipeTani) <> P_CON_TMF310_LAYER_RECIPEKBN_TENPO then
                    '業態メニュー
                        xSql = xSql & ",?"
                        xSql = xSql & ",?"
                        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD
                        Call xParameterList.AddNumeric(apintActiveRecipeTani, 1, 0) 'ﾚｼﾋﾟ区分
                    else
                    '店舗メニュー
                        xSql = xSql & ",?"
                        Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
                    end if
                    xSql = xSql & ",?"
                    Call xParameterList.AddNumeric(apTMF310LayerintRecipePhase, 1, 0)   'ﾒﾆｭｰ区分
                    xSql = xSql & ",?"
                    Call xParameterList.AddVarchar(apstrMenuCd, 20) 'ﾒﾆｭｰCD
                    xSql = xSql & ",?"
                    Call xParameterList.AddNumeric(xNewOldKbn, 1, 0)    '新旧区分
                    xSql = xSql & ",''" '基本食材 ''
                    xSql = xSql & ",?"
                    Call xParameterList.AddVarchar(xInsSyokuzaiCd(xRow), 13)    '食材CD
                    xSql = xSql & ",?"
                    if cstr(xInsHattyuCtrlKbn(xRow)) = "true" then
                        xHattyuCtrlKbn = 1
                    else
                        xHattyuCtrlKbn = 0
                    end if
                    Call xParameterList.AddNumeric(xHattyuCtrlKbn, 1, 0)    '発注制御区分
                    
                    'ﾚｼﾋﾟ登録数・ﾚｼﾋﾟ登録数使用数量
                    if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
                    '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
                        xSql = xSql & ",?"
                        Call xParameterList.AddMoney(xInsSuryo(xRow))   '使用数量
                        xSql = xSql & ",1"
                        xSql = xSql & ",?"
                        Call xParameterList.AddMoney(ccur(xInsSuryo(xRow)))
                    else
                    '■■■半製品ﾚｼﾋﾟ■■■
                        xSql = xSql & ",?"
                        Call xParameterList.AddMoney(cfRoundFormatNumber(ccur(xInsSuryo(xRow)) / ccur(xRecipeTorokuryo),3)) '使用数量
                        xSql = xSql & ",?"
                        Call xParameterList.AddMoney(ccur(xRecipeTorokuryo))
                        xSql = xSql & ",?"
                        Call xParameterList.AddMoney(ccur(xInsSuryo(xRow)))
                    end if
                    xSql = xSql & ",?"
                    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
                    xSql = xSql & ",?"
                    Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)   '更新日付
                    xSql = xSql & ")"
                    
                    
                    'SQL実行
                    If xSql <> "" Then
                        If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afTMF310LayerInsRecipeData(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)) Then
                            call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,0)
                            Set xParameterList = Nothing
                            Response.Write("err")
                            Exit function
                        End If
                        
                        call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,xCnt)
                    End If
                    
                    
                    'ﾒﾆｭｰﾃﾞｰﾀを更新するかのﾌﾗｸﾞ
                    if xNewOldKbn = 2 then
                        apintMenuUpdFlg = 1
                    end if
                end if
            next
        end if
    next
    
    afTMF310LayerInsRecipeData = true
end function

Function afTMF310LayerDeleteMRecipeShokuzai_DirectInput()
'************************************************************************
'*  関数名      : Function afTMF310LayerDeleteMRecipeShokuzai_DirectInput()
'*  機能概要    : [M_ﾚｼﾋﾟ食材_直接入力用]への削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult

    afTMF310LayerDeleteMRecipeShokuzai_DirectInput = False
    
    Set xParameterList = New ParameterList
    
    'SQL文  
    xSql = " DELETE FROM M_ﾚｼﾋﾟ食材_直接入力用 "
    xSql = xSql & " WHERE 企業CD=?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
    
    if (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU and CLng(apintActiveRecipeTani) <> P_CON_TMF310_LAYER_RECIPEKBN_TENPO) then
        xSql = xSql & "   AND 業態CD = ?"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD
        xSql = xSql & "   AND ﾚｼﾋﾟ区分 = ?"
        Call xParameterList.AddNumeric(apintActiveRecipeTani, 1, 0) 'ﾚｼﾋﾟ区分
    elseif apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO then
    '半製品レシピ で 企業単位
        xSql = xSql & "   AND 業態CD = 0"
    else
        xSql = xSql & "   AND 店舗CD = ?"
        Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
    end if
    
    xSql = xSql & "   AND ﾒﾆｭｰ区分 = ?"
    Call xParameterList.AddNumeric(apTMF310LayerintRecipePhase, 1, 0)   'ﾒﾆｭｰ区分
    
    xSql = xSql & "   AND メニューCD = ?"
    Call xParameterList.AddVarchar(apstrMenuCd, 20) 'メニューCD

    'Delete実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afTMF310LayerDeleteMRecipeShokuzai_DirectInput(tmf310RecipeLayer_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Response.Write("err")
        Exit Function
    End Select
        
    afTMF310LayerDeleteMRecipeShokuzai_DirectInput = true

End Function

Function afTMF310LayerInsertMRecipeShokuzai_DirectInput()
'************************************************************************
'*  関数名      : Function afTMF310LayerInsertMRecipeShokuzai_DirectInput()
'*  機能概要    : [M_ﾚｼﾋﾟ食材_直接入力用]への登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 [M_ﾚｼﾋﾟ食材_直接入力用]の[使用量]→[ﾚｼﾋﾟ登録数使用数量]と[ﾚｼﾋﾟ登録数]追加 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
Dim xIdx

Dim xNewOldKbn
Dim xRow
Dim xInsRow
Dim xInsOtherSyokuzaiName
Dim xInsOtherSyokuzaiCount
Dim xInsOtherSyokuzaiTaniCode
Dim xDelFlg
Dim xInsFlg
Dim xHattyuCtrlKbn
Dim xRecipeTorokuryo
Dim xInsertFlg

    afTMF310LayerInsertMRecipeShokuzai_DirectInput = False

    For xNewOldKbn = 0 To 2 Step 2 

        'ﾚｼﾋﾟ登録数
        If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then
            '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
            xRecipeTorokuryo = 1
        Else
            '■■■半製品ﾚｼﾋﾟ■■■
            If xNewOldKbn = 0 Then
                xRecipeTorokuryo = cfRequestToCStr("hidCommonRecipeTorokuryo")
            Else
                xRecipeTorokuryo = cfRequestToCStr("hidNewRecipeTorokuryo")
            End If
        End If

        xInsertFlg = False
        If xNewOldKbn = 0 Then
            If cfRequestToCStr("hidCommonOtherShokuzaiName") <> "" Then
                xInsOtherSyokuzaiName = Split(apRequestDataMap.GetStr("hidCommonOtherShokuzaiName"),"~|~")
                xInsOtherSyokuzaiCount = Split(apRequestDataMap.GetStr("hidCommonOtherShokuzaiCount"),"~|~")
                xInsOtherSyokuzaiTaniCode = Split(apRequestDataMap.GetStr("hidCommonOtherShokuzaiTaniCode"),"~|~")
                xInsertFlg = True
            End If
        Else
            If cfRequestToCStr("hidNewOtherShokuzaiName") <> "" Then
                xInsOtherSyokuzaiName = Split(apRequestDataMap.GetStr("hidNewOtherShokuzaiName"),"~|~")
                xInsOtherSyokuzaiCount = Split(apRequestDataMap.GetStr("hidNewOtherShokuzaiCount"),"~|~")
                xInsOtherSyokuzaiTaniCode = Split(apRequestDataMap.GetStr("hidNewOtherShokuzaiTaniCode"),"~|~")
                xInsertFlg = True
            End If
        End If
        
        If xInsertFlg Then

            Set xParameterList = New ParameterList
    
            For xIdx = 0 To UBound(xInsOtherSyokuzaiName)

            'SQL文  
            xSql = ""
            xSql = xSql & " INSERT INTO M_ﾚｼﾋﾟ食材_直接入力用 ( "

            xSql = xSql & " 企業CD"
            If CLng(apintActiveRecipeTani) <> P_CON_TMF310_LAYER_RECIPEKBN_TENPO Then
                '業態メニュー
                xSql = xSql & ",業態CD"
            Else
                '店舗メニュー
                xSql = xSql & ",店舗CD"
            End if
            xSql = xSql & "   ,ﾚｼﾋﾟ区分"
            xSql = xSql & "   , ﾒﾆｭｰ区分 "
            xSql = xSql & "   , ﾒﾆｭｰCD "
            xSql = xSql & "   , 新旧区分 "
            xSql = xSql & "   , ｻﾌﾞﾒﾆｭｰCD "
            xSql = xSql & "   , 食材名称 "
            xSql = xSql & "   , ﾚｼﾋﾟ登録数 "
            xSql = xSql & "   , ﾚｼﾋﾟ登録数使用数量 "
            xSql = xSql & "   , 調理単位CD "
            xSql = xSql & "   , ﾕｰｻﾞID "
            xSql = xSql & "   , 更新日付 "
            xSql = xSql & " ) "
            xSql = xSql & " VALUES ( "
            xSql = xSql & " ?"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD

            'if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
            If CLng(apintActiveRecipeTani) <> P_CON_TMF310_LAYER_RECIPEKBN_TENPO Then
                '業態メニュー
                xSql = xSql & ",?"
                Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD
            Else
                '店舗メニュー
                xSql = xSql & ",?"
                Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            End if
        
        'ﾚｼﾋﾟ区分
        xSql = xSql & ",?"
        If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN And apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO then
            '■■■半製品ﾚｼﾋﾟ・店舗単位■■■
            Call xParameterList.AddNumeric(P_CON_TMF310_LAYER_RECIPEKBN_HANSEIHIN_TENPO, 1, 0)  'ﾚｼﾋﾟ区分
        Else
            Call xParameterList.AddNumeric(apintActiveRecipeTani, 1, 0) 'ﾚｼﾋﾟ区分
        End If

            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , 0 "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & "   , ? "
            xSql = xSql & " ) "
            Call xParameterList.AddNumeric(apTMF310LayerintRecipePhase, 1, 0)       'ﾒﾆｭｰ区分
            Call xParameterList.AddVarchar(apstrMenuCd, 20)                         'ﾒﾆｭｰCD
            Call xParameterList.AddNumeric(xNewOldKbn, 1, 0)                        '新旧区分
            Call xParameterList.AddVarchar(xInsOtherSyokuzaiName(xIdx), 50)         '食材名称
            Call xParameterList.AddMoney(xRecipeTorokuryo)                          'ﾚｼﾋﾟ登録数
            Call xParameterList.AddMoney(xInsOtherSyokuzaiCount(xIdx))              'ﾚｼﾋﾟ登録数使用数量
            Call xParameterList.AddNumeric(xInsOtherSyokuzaiTaniCode(xIdx), 4, 0)   '調理単位CD
            Call xParameterList.AddVarchar(Session("LogonID"), 8)                   'ﾕｰｻﾞID
            Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)               '更新日付


            'Insert実行
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afTMF310LayerInsertMRecipeShokuzai_DirectInput(tmf310RecipeLayer_ajax.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                Set xParameterList = Nothing
                Response.Write("err")
                Exit Function
            End Select

            xParameterList.Clear

            Next
        End If
    Next
    
    afTMF310LayerInsertMRecipeShokuzai_DirectInput = true

End Function


function afTMF310LayerUpdMenuData()
'************************************************************************
'*  関数名      : function afTMF310LayerUpdMenuData()
'*  機能概要    : メニューデータの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

Dim xNewReserveDay

    afTMF310LayerUpdMenuData = False

    '■■■新予約日取得■■■
    Set xParameterList = New ParameterList

    xSql = " SELECT 新予約日 "
    if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
    '業態メニュー
        xSql = xSql & " FROM M_ﾒﾆｭｰ "
    else
    '店舗メニュー
        xSql = xSql & " FROM M_店舗ﾒﾆｭｰ "
    end if
    
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
    if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
    '業態メニュー
        xSql = xSql & " AND 業態CD = ?"
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD
    else
    '店舗メニュー
        xSql = xSql & " AND 店舗CD = ?"
        Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
    end if
    xSql = xSql & " AND ﾒﾆｭｰCD = ?"
    Call xParameterList.AddVarchar(apstrMenuCd, 20) 'ﾒﾆｭｰCD
    
    'SQL実行
    select case cfGetSearchData_Param(xSql, xParameterList, xNewReserveDay,"afTMF310LayerUpdMenuData(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)
    case SQL_NG
        Exit function
    case SQL_DATA_NONE,SQL_DATA_DEL
    case SQL_SUCCESS
        if cstr(xNewReserveDay) = "9999/99/99" then
        '■■■新ﾒﾆｭｰﾃﾞｰﾀ登録■■■
            
            Set xParameterList = New ParameterList

            xSql = ""
            
            if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
            '業態メニュー
                xSql = xSql & "UPDATE M_ﾒﾆｭｰ"
            else
            '店舗メニュー
                xSql = xSql & "UPDATE M_店舗ﾒﾆｭｰ"
            end if
            xSql = xSql & " SET "
            xSql = xSql & " 新予約日 = ?" 
            Call xParameterList.AddVarchar(apstrNewReserveDay, 10)  '新開始日
            xSql = xSql & ",新ﾒﾆｭｰ名称 = ﾒﾆｭｰ名称" 
            xSql = xSql & ",新ﾒﾆｭｰ部門CD = ﾒﾆｭｰ部門CD" 
            xSql = xSql & ",新売価 = 売価" 
            xSql = xSql & ",新発注ﾘｰﾄﾞﾀｲﾑ = 発注ﾘｰﾄﾞﾀｲﾑ" 
            xSql = xSql & ",新原価 = 原価" 
            xSql = xSql & ",新原価率 = 原価率" 
            if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
            '業態メニュー
                xSql = xSql & ",新ABC区分 = ABC区分" 
            end if
            xSql = xSql & ",新消費税区分 = 消費税区分" 
            xSql = xSql & ",ﾕｰｻﾞID=?"
            Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
            xSql = xSql & ",更新日付=?"
            Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)   '更新日付
            
            xSql = xSql & " WHERE 企業CD = ?"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
            
            if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
            '業態メニュー
                xSql = xSql & " AND 業態CD = ?"
                Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD
            else
            '店舗メニュー
                xSql = xSql & " AND 店舗CD = ?"
                Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            end if          
            xSql = xSql & " AND ﾒﾆｭｰCD = ?"
            Call xParameterList.AddVarchar(apstrMenuCd, 20) 'ﾒﾆｭｰCD
            
            If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afTMF310LayerUpdMenuData(tmf310RecipeLayer_ajax.asp):新ﾒﾆｭｰﾃﾞｰﾀ登録", agstrLogName, agblnDebugMode)) Then   
                call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,0)
                Set xParameterList = Nothing
                Response.Write("err")
                Exit function
            End If
            
            call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,xCnt)
            
        elseif cstr(apstrNewReserveDay) <> cstr(xNewReserveDay) then
        '■■■新予約日更新■■■

            Set xParameterList = New ParameterList

            xSql = ""
            
            if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
            '業態メニュー
                xSql = xSql & " UPDATE M_ﾒﾆｭｰ"
            else
            '店舗メニュー
                xSql = xSql & " UPDATE M_店舗ﾒﾆｭｰ"
            end if
            xSql = xSql & " SET "
            xSql = xSql & " 新予約日 = ?" 
            Call xParameterList.AddVarchar(apstrNewReserveDay, 10)  'ﾒﾆｭｰCD
            xSql = xSql & ",ﾕｰｻﾞID=?"
            Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
            xSql = xSql & ",更新日付=?"
            Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)   '更新日付
            
            xSql = xSql & " WHERE 企業CD = ?"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
            
            if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
            '業態メニュー
                xSql = xSql & " AND 業態CD = ?"
                Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD
            else
            '店舗メニュー
                xSql = xSql & " AND 店舗CD = ?"
                Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)   '店舗CD
            end if          
            xSql = xSql & " AND ﾒﾆｭｰCD = ?"
            Call xParameterList.AddVarchar(apstrMenuCd, 20) 'ﾒﾆｭｰCD
            
            If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afTMF310LayerUpdMenuData(tmf310RecipeLayer_ajax.asp):新予約日更新", agstrLogName, agblnDebugMode)) Then 
                call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,0)
                Set xParameterList = Nothing
                Response.Write("err")
                Exit function
            End If
            
            call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,xCnt)
            
        end if
    end select  
    
    afTMF310LayerUpdMenuData = true
    
end function

function afTMF310LayerUpdGyotaiTenpoTenpoMenuData()
'************************************************************************
'*  関数名      : function afTMF310LayerUpdGyotaiTenpoTenpoMenuData()
'*  機能概要    : 店舗メニューデータの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 設定単位が業態/店舗の場合のみ 業態ﾒﾆｭｰ登録ﾃﾞｰﾀより反映
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx


    afTMF310LayerUpdGyotaiTenpoTenpoMenuData = False
    
    for xIdx = 0 to 1
    '0:新予約日の更新 1:新ﾒﾆｭｰﾃﾞｰﾀ登録

        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "UPDATE M_店舗ﾒﾆｭｰ"       
        xSql = xSql & " SET "
        xSql = xSql & " 予約日   = M_ﾒﾆｭｰ.予約日" 
        xSql = xSql & ",新予約日 = ?" 
        Call xParameterList.AddVarchar(apstrNewReserveDay, 10)  '新予約日
        if xIdx = 1 then
            xSql = xSql & ",新ﾒﾆｭｰ名称    = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称" 
            xSql = xSql & ",新ﾒﾆｭｰ部門CD  = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD" 
            xSql = xSql & ",新売価        = M_店舗ﾒﾆｭｰ.売価" 
            xSql = xSql & ",新発注ﾘｰﾄﾞﾀｲﾑ = M_店舗ﾒﾆｭｰ.発注ﾘｰﾄﾞﾀｲﾑ" 
            xSql = xSql & ",新原価        = M_店舗ﾒﾆｭｰ.原価" 
            xSql = xSql & ",新原価率      = M_店舗ﾒﾆｭｰ.原価率" 
            xSql = xSql & ",新消費税区分  = M_店舗ﾒﾆｭｰ.消費税区分" 
        end if
            
        xSql = xSql & ",ﾕｰｻﾞID=?"
        Call xParameterList.AddVarchar(Session("LogonID"), 8)       'ﾕｰｻﾞID
        xSql = xSql & ",更新日付=?"
        Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)   '更新日付
        xSql = xSql & " FROM M_店舗ﾒﾆｭｰ"
        
        xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ "
        xSql = xSql & " ON M_ﾒﾆｭｰ.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
        xSql = xSql & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
        xSql = xSql & " LEFT JOIN M_店舗  "
        xSql = xSql & " ON M_ﾒﾆｭｰ.企業CD=M_店舗.企業CD  "
        xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=M_店舗.業態CD  "
        xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD=M_店舗.店舗CD  "
        xSql = xSql & " WHERE M_ﾒﾆｭｰ.企業CD=? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
        xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=? "
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0) '業態CD
        xSql = xSql & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=? "
        Call xParameterList.AddVarchar(apstrMenuCd, 20)     'ﾒﾆｭｰCD
        xSql = xSql & " AND EXISTS  "
        xSql = xSql & "   (  "
        xSql = xSql & "   SELECT * FROM M_店舗ﾒﾆｭｰ  "
        xSql = xSql & "   WHERE M_ﾒﾆｭｰ.企業CD=M_店舗ﾒﾆｭｰ.企業CD  "
        xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD  "
        xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD  "
        if xIdx = 0 then
            xSql = xSql & "   AND ISNULL(新予約日,'9999/99/99') <> '9999/99/99' "
        else
            xSql = xSql & "   AND ISNULL(新予約日,'9999/99/99') = '9999/99/99' "
        end if
        xSql = xSql & "   )  "
        xSql = xSql & " AND NOT EXISTS  "
        xSql = xSql & "   (  "
        xSql = xSql & "   SELECT * FROM M_店舗ﾚｼﾋﾟ  "
        xSql = xSql & "   WHERE M_ﾒﾆｭｰ.企業CD=M_店舗ﾚｼﾋﾟ.企業CD  "
        xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾚｼﾋﾟ.店舗CD  "
        xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD    "
        xSql = xSql & "   )  "
        
        
        If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afTMF310LayerUpdGyotaiTenpoTenpoMenuData(tmf310RecipeLayer_ajax.asp):新予約日更新", agstrLogName, agblnDebugMode)) Then 
            call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,0)
            Set xParameterList = Nothing
            Response.Write("err")
            Exit function
        End If
        
        call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,xCnt)

    next
    
    afTMF310LayerUpdGyotaiTenpoTenpoMenuData = true
    
end function

function afTMF310LayerUpdKigyoSyokuzaiData()
'************************************************************************
'*  関数名      : function afTMF310LayerUpdKigyoSyokuzaiData()
'*  機能概要    : 半製品データの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 19.3.28  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

Dim xNewReserveDay

    afTMF310LayerUpdKigyoSyokuzaiData = False

    '■■■新半製品開始日取得■■■
    Set xParameterList = New ParameterList

    xSql = " SELECT 新半製品開始日 "
    xSql = xSql & " FROM M_企業食材 "
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
    xSql = xSql & " AND 企業食材CD = ?"
    Call xParameterList.AddVarchar(apstrMenuCd, 20) '企業食材CD
    
    'SQL実行
    select case cfGetSearchData_Param(xSql, xParameterList, xNewReserveDay,"afTMF310LayerUpdMenuData(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)
    case SQL_NG
        Exit function
    case SQL_DATA_NONE,SQL_DATA_DEL
    case SQL_SUCCESS
        if cstr(xNewReserveDay) = "9999/99/99" then
        '■■■新企業食材ﾃﾞｰﾀ登録■■■
            
            Set xParameterList = New ParameterList

            xSql = ""
            xSql = xSql & " UPDATE M_企業食材"
            xSql = xSql & " SET "
            xSql = xSql & " 新半製品開始日 = ?" 
            Call xParameterList.AddVarchar(apstrNewReserveDay, 10)      '新開始日
            xSql = xSql & ",新半製品原価 = 半製品原価" 
            xSql = xSql & ",ﾕｰｻﾞID=?"
            Call xParameterList.AddVarchar(Session("LogonID"), 8)       'ﾕｰｻﾞID
            xSql = xSql & ",更新日付=?"
            Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)   '更新日付
            xSql = xSql & " ,最終更新ﾕｰｻﾞID = ? "
            Call xParameterList.AddVarchar(Session("LogonID"), 8)       'ﾕｰｻﾞID
            xSql = xSql & " ,最終更新日付 = ? "
            Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)   '更新日付
            xSql = xSql & " ,最終更新利用者区分 = ? "
            Call xParameterList.AddNumeric(Session("ComType"), 1, 0)    '利用者区分
            xSql = xSql & " ,最終更新ｽﾃｰﾀｽ = 10 "
            
            xSql = xSql & " WHERE 企業CD = ?"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
            xSql = xSql & " AND 企業食材CD = ?"
            Call xParameterList.AddVarchar(apstrMenuCd, 20) '半製品食材CD
            
            If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afTMF310LayerUpdMenuData(tmf310RecipeLayer_ajax.asp):新企業食材ﾃﾞｰﾀ登録", agstrLogName, agblnDebugMode)) Then   
                call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,0)
                Set xParameterList = Nothing
                Response.Write("err")
                Exit function
            End If
            
            call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,xCnt)
            
        elseif cstr(apstrNewReserveDay) <> cstr(xNewReserveDay) then
        '■■■新半製品開始日更新■■■

            Set xParameterList = New ParameterList

            xSql = ""
            xSql = xSql & " UPDATE M_企業食材"
            xSql = xSql & " SET "
            xSql = xSql & " 新半製品開始日 = ?" 
            Call xParameterList.AddVarchar(apstrNewReserveDay, 10)  '新開始日
            xSql = xSql & ",ﾕｰｻﾞID=?"
            Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
            xSql = xSql & ",更新日付=?"
            Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)   '更新日付
            xSql = xSql & " ,最終更新ﾕｰｻﾞID = ? "
            Call xParameterList.AddVarchar(Session("LogonID"), 8)       'ﾕｰｻﾞID
            xSql = xSql & " ,最終更新日付 = ? "
            Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)   '更新日付
            xSql = xSql & " ,最終更新利用者区分 = ? "
            Call xParameterList.AddNumeric(Session("ComType"), 1, 0)    '利用者区分
            xSql = xSql & " ,最終更新ｽﾃｰﾀｽ = 10 "
            
            xSql = xSql & " WHERE 企業CD = ?"
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD
            xSql = xSql & " AND 企業食材CD = ?"
            Call xParameterList.AddVarchar(apstrMenuCd, 20) '半製品食材CD
            
            If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afTMF310LayerUpdKigyoSyokuzaiData(tmf310RecipeLayer_ajax.asp):新半製品開始日更新", agstrLogName, agblnDebugMode)) Then  
                call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,0)
                Set xParameterList = Nothing
                Response.Write("err")
                Exit function
            End If
            
            call csInsLog_Param(P_CON_TMF310_LAYER_INS_UPD_DEL,xSql,xParameterList,xCnt)
            
        end if
    end select  
    
    afTMF310LayerUpdKigyoSyokuzaiData = true
    
end function


function afTMF310LayerDelTMPMenuRecipe
'************************************************************************
'*  関数名      : function afTMF310LayerDelTMPMenuRecipe
'*  機能概要    : TMP_レシピ展開_メニュー削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

    afTMF310LayerDelTMPMenuRecipe = False
    
    Set xParameterList = New ParameterList
    
    'SQL文  
    xSql = "DELETE FROM TMP_レシピ展開_メニュー "
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
    if aplngGyotaiCd <> "0" then
    '◆業態選択
        xSql = xSql & "  AND 業態CD=? "
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)     '業態CD
    else
    '◆店舗選択
        xSql = xSql & "  AND 店舗CD=? "
        Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)       '店舗CD
    end if
    xSql = xSql & "  AND ﾒﾆｭｰCD=? "
    Call xParameterList.AddVarchar(apstrMenuCd, 20)         'ﾒﾆｭｰCD
    
    If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afTMF310LayerDelTMPMenuRecipe(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)) Then
        Set xParameterList = Nothing
        Response.Write("err")
        Exit function
    End If

    afTMF310LayerDelTMPMenuRecipe = true
end function

function afTMF310LayerDelTMPHanseihinRecipe
'************************************************************************
'*  関数名      : function afTMF310LayerDelTMPHanseihinRecipe
'*  機能概要    : TMP_レシピ展開_半製品削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
Dim xIdx                'ｶｳﾝﾀ
Dim apobjCommand        'ｺﾏﾝﾄﾞ
Dim ErrCd

    afTMF310LayerDelTMPHanseihinRecipe = False

    on error resume next

    'ｵﾌﾞｼﾞｪｸﾄ生成
    Set apobjCommand = Server.CreateObject ("ADODB.Command")
    
    'TMP_レシピ展開_半製品削除処理
    With apobjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = objConn
        'TimeOut時間の設定
        .CommandTimeout = SQL_TIMEOUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名設定    
        .CommandText = "PM_レシピ関連食材設定変更"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("R_value",3,4)                                              '戻り値
        .Parameters.Append .CreateParameter("strSessionID",200,1,19,Session.SessionID)                  'セッション
        .Parameters.Append .CreateParameter("numKigyoCd",3,1,,aplngKigyoCd)                             '企業CD
        .Parameters.Append .CreateParameter("numTenpoCd",3,1,,aplngSeiTenpoCd)                          '店舗CD
        .Parameters.Append .CreateParameter("strKigyoFoodCd",200,1,13,apstrMenuCd)                      '半製品企業食材CD
        .Parameters.Append .CreateParameter("numHanseihinKubun",3,1,,1)                                 '半製品区分（0:食材 1:半製品）
        .Parameters.Append .CreateParameter("strMstChgDateTime",200,1,19,apstrMasterKousinTime)         'マスタ変更日時
        .Parameters.Append .CreateParameter("numChgKubun",3,1,,1)                                       '変更区分  （0:食材マスタ 1:レシピ）

        '実行
        .Execute
    end with
    'エラーｺｰﾄﾞｾｯﾄ
    ErrCd = apobjCommand.Parameters("R_value").value
    'エラーチェック
    If ErrCd=0 and ErrCd<>"" Then
        
    Else
        'エラー     
        Response.Write("err")
        call csOutputSqlLogError("afTMF310LayerDelTMPHanseihinRecipe","afTMF310LayerDelTMPHanseihinRecipe(tmf310RecipeLayer_ajax.asp) ErrCd:" & ErrCd)
        Exit function
    End if

    afTMF310LayerDelTMPHanseihinRecipe = true
end function


function afTMF310LayerGenkaKoshinCtrlRecipe()
'************************************************************************
'*  関数名      : function afTMF310LayerGenkaKoshinCtrlRecipe
'*  機能概要    : 原価更新処理指示
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
    Dim xMenuPhase
    Dim xWkTorokuFlg    'WM_原価更新対象作成登録データ有無フラグ 0:登録データなし 1:登録データあり
    
    afTMF310LayerGenkaKoshinCtrlRecipe = false
    
    if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
    '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
        if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU then
            '原価更新(EXE起動):業態ﾒﾆｭｰﾃﾞｰﾀ
            if afTMF310LayerExecuteTWP320(P_CON_TMF310_LAYER_GYOTAIMENU,0)=false then
                exit function
            end if
            'WM_原価更新対象削除
            if afTMF310LayerDelWMGenkaRecipe() = false then
                exit function
            end if
            'WM_原価更新対象作成
            if afTMF310LayerInsWMGenkaRecipe(xWkTorokuFlg)=false then
                exit function
            end if          
            'EXE起動
            if xWkTorokuFlg > 0 then
            'WM_原価更新対象に登録あるデータのみEXE起動:店舗ﾒﾆｭｰﾃﾞｰﾀ(設定単位:業態/店舗用)
                if afTMF310LayerExecuteTWP320(P_CON_TMF310_LAYER_TENPOMENU,1)=false then
                    exit function
                end if
            end if
        else
            '原価更新(EXE起動)
            if afTMF310LayerExecuteTWP320(P_CON_TMF310_LAYER_TENPOMENU,0)=false then
                exit function
            end if
        end if
    else
    '■■■半製品ﾚｼﾋﾟ■■■
        '原価更新(EXE起動)
        if afTMF310LayerExecuteTWP320(0,0)=false then
            exit function
        end if
    end if
    
    afTMF310LayerGenkaKoshinCtrlRecipe = true

end function

function afTMF310LayerDelWMGenkaRecipe()
'************************************************************************
'*  関数名      : function afTMF310LayerDelWMGenkaRecipe()
'*  機能概要    : WM_原価更新対象削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 明細単位:業態/店舗のみで使用
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt

    afTMF310LayerDelWMGenkaRecipe = False
    
    Set xParameterList = New ParameterList
    
    'SQL文  
    xSql = " DELETE FROM WM_原価更新対象 "
    xSql = xSql & "  WHERE SESSIONID = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)          'ｾｯｼｮﾝID
    xSql = xSql & "  AND 作成日時 = ?"  
    Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)   '作成日時   
    xSql = xSql & "  AND サーバー名 = ?"  
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名
    
    If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afTMF310LayerDelWMGenkaRecipe(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)) Then
        Set xParameterList = Nothing    
        Response.Write("err")   
        Exit Function
    End If
        
        
    afTMF310LayerDelWMGenkaRecipe = true
end function

function afTMF310LayerInsWMGenkaRecipe(rTorokuFlg)
'************************************************************************
'*  関数名      : function afTMF310LayerInsWMGenkaRecipe()
'*  機能概要    : WM_原価更新対象作成
'*  引数        : rTorokuFlg : 登録レコード有無フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 業態ﾒﾆｭｰﾃﾞｰﾀの更新かつ設定単位が業態/店舗のみ使用
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xIdx

    afTMF310LayerInsWMGenkaRecipe = False
    
    Set xParameterList = New ParameterList
    
    'SQL文  
    xSql = " INSERT INTO WM_原価更新対象 "
    xSql = xSql & " (SESSIONID "
    xSql = xSql & " ,作成日時 "
    xSql = xSql & " ,サーバー名 "
    xSql = xSql & " ,企業CD "
    xSql = xSql & " ,業態CD "
    xSql = xSql & " ,店舗CD "
    xSql = xSql & " ,メニューCD "
    xSql = xSql & " ,メニュー区分 "
    xSql = xSql & " ,事前登録フラグ "
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & "  ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)          'ｾｯｼｮﾝID
    xSql = xSql & " ,? "    
    Call xParameterList.AddVarchar(apstrMasterKousinTime, 19)   '作成日時
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名
    xSql = xSql & " ,M_ﾒﾆｭｰ.企業CD "
    xSql = xSql & " ,0 AS 業態CD "
    xSql = xSql & " ,M_店舗.店舗CD "
    xSql = xSql & " ,? AS ﾒﾆｭｰCD "
    Call xParameterList.AddVarchar(apstrMenuCd, 20)             'ﾒﾆｭｰCD
    xSql = xSql & " ,0 AS ﾒﾆｭｰ区分 "
    xSql = xSql & " ,1 "
    xSql = xSql & "  "
    xSql = xSql & " FROM M_ﾒﾆｭｰ "
    xSql = xSql & " LEFT JOIN M_店舗  "
    xSql = xSql & " ON M_ﾒﾆｭｰ.企業CD=M_店舗.企業CD  "
    xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=M_店舗.業態CD  "
    xSql = xSql & "  "
    xSql = xSql & " WHERE M_ﾒﾆｭｰ.企業CD=? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
    xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=? "
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD
    xSql = xSql & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=? "
    Call xParameterList.AddVarchar(apstrMenuCd, 20)             'ﾒﾆｭｰCD
    xSql = xSql & " AND EXISTS  "
    xSql = xSql & "   (  "
    xSql = xSql & "   SELECT * FROM M_店舗ﾒﾆｭｰ  "
    xSql = xSql & "   WHERE M_ﾒﾆｭｰ.企業CD=M_店舗ﾒﾆｭｰ.企業CD  "
    xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD  "
    xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD  "
    xSql = xSql & "   )  "
    xSql = xSql & " AND NOT EXISTS  "
    xSql = xSql & "   (  "
    xSql = xSql & "   SELECT * FROM M_店舗ﾚｼﾋﾟ  "
    xSql = xSql & "   WHERE M_ﾒﾆｭｰ.企業CD=M_店舗ﾚｼﾋﾟ.企業CD  "
    xSql = xSql & "   AND M_店舗.店舗CD=M_店舗ﾚｼﾋﾟ.店舗CD  "
    xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=M_店舗ﾚｼﾋﾟ.ﾒﾆｭｰCD    "
    xSql = xSql & "   )  "
    
    If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afTMF310LayerInsWMGenkaRecipe(tmf310RecipeLayer_ajax.asp)", agstrLogName, agblnDebugMode)) Then
        Set xParameterList = Nothing    
        Response.Write("err")   
        Exit Function
    End If
    
    'EXE起動のためのフラグを立てる
    if xCnt > 0 then
        rTorokuFlg = 1
    end if
        
    afTMF310LayerInsWMGenkaRecipe = true
end function


function afTMF310LayerExecuteTWP320(vMenuPhase,vWkSiyoFlg)
'************************************************************************
'*  関数名      : function afTMF310LayerExecuteTWP320()
'*  機能概要    : TWP320起動処理
'*  引数        : vMenuPhase : メニューフェーズ (0:業態ﾒﾆｭｰ   1:店舗ﾒﾆｭｰ)
'*              : vWkSiyoFlg : ワーク使用フラグ (0:使用しない 1:使用する)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
    Dim xExe
    Dim wshShell
    
    afTMF310LayerExecuteTWP320 = False
    
    On Error Resume Next

    '[L_原価更新ﾛｸﾞF] 登録, 処理ID取得
    aplngGenkaKoushinShoriId = afInsertGenkaKoushinLog()
    if Clng(aplngGenkaKoushinShoriId) = 0 then
        afTMF310LayerExecuteTWP320 = True
        exit Function
    end if
    
    'バッチ起動用のコマンド生成
    xExe = "TWP320.exe"

    If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then
        '■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
        If vMenuPhase = P_CON_TMF310_LAYER_GYOTAIMENU Then
            '業態メニュー
            xExe = xExe & " ""UpdateGenka_GyotaiMenu"""         '実行区分文字列
            xExe = xExe & " """ & apstrSessionId & """"         'SessionId
            xExe = xExe & " """ & apstrMasterKousinTime & """"  '作成日時
            xExe = xExe & " """ & aplngKigyoCd & """"           '対象企業CD
            xExe = xExe & " """ & aplngGyotaiCd & """"          '対象業態CD
			xExe = xExe & " """ & apstrMenuCd & """"            '対象メニューCD
        Else
            '店舗メニュー
            xExe = xExe & " ""UpdateGenka_TenpoMenu"""          '実行区分文字列
            xExe = xExe & " """ & apstrSessionId & """"         'SessionId
            xExe = xExe & " """ & apstrMasterKousinTime & """"  '作成日時
            xExe = xExe & " """ & aplngKigyoCd & """"           '対象企業CD
            If vWkSiyoFlg = 0 Then
                'ﾒﾆｭｰCD指定
                xExe = xExe & " """ & aplngSeiTenpoCd & """"    '対象店舗CD
                xExe = xExe & " """ & apstrMenuCd & """"        '対象メニューCD
            Else
                'WM_原価更新対象使用
                xExe = xExe & " """""                           '対象店舗CD
                xExe = xExe & " """""                           '対象メニューCD
            End If
        End If
    Else
        '■■■半製品ﾚｼﾋﾟ■■■
            xExe = xExe & " ""UpdateGenka_Hanseihin"""          '実行区分文字列
            xExe = xExe & " """ & apstrSessionId & """"         'SessionId
            xExe = xExe & " """ & apstrMasterKousinTime & """"  '作成日時
            xExe = xExe & " """ & aplngKigyoCd & """"           '対象企業CD
            If vWkSiyoFlg = 0 Then
                'ﾒﾆｭｰCD指定
                xExe = xExe & " """ & apstrMenuCd & """"        '対象メニューCD
            Else
                'WM_原価更新対象使用
                xExe = xExe & " """""                           '対象メニューCD
            End If
    End If

    xExe = xExe & " ""1"""                                      '派生更新フラグ
	xExe = xExe & " """ & Session("PROCID") & """"              'プログラムID
    xExe = xExe & " """ & aplngGenkaKoushinShoriId & """"       '処理ID
    xExe = xExe & " """ & cfGetServerName() & """"              'サーバ名
	
	'バッチ起動
	Set wshShell = Server.CreateObject("WScript.Shell")

	If wshShell.Run(SERVER_EXEPATH & "BATCH\TWP320\" & xExe) <> 0 Then
        '起動失敗
        Response.Write("err_bat")
        Call asUpdateGenkaKoushinLog(998)
    Else
        afTMF310LayerExecuteTWP320 = True
    End If
    Set wshShell = Nothing
    
end function

function afGetTankaSQL(ByVal xParameterList)
'************************************************************************
'*	ファイル名	: Sub afGetBaikaSQL
'*	版数		: 001
'*	機能概要	: 単価情報SQL
'*	備考		: 
'*  更新履歴    : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

Dim xSqlTanka

    'SQL文	
	xSqlTanka = "  "
    xSqlTanka = xSqlTanka & " ISNULL(CASE WHEN ? = 2 AND WK_企業食材.消費税区分 = 1"
    Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
    xSqlTanka = xSqlTanka & "              THEN CASE WHEN WK_企業食材.調理倍率=0"
    xSqlTanka = xSqlTanka & "                        THEN 0"
    xSqlTanka = xSqlTanka & "                        ELSE ROUND(WK_企業食材.売価/WK_企業食材.調理倍率 * 100 / (100 + (CASE WHEN WK_企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)), 2) END"
    xSqlTanka = xSqlTanka & "              WHEN ? = 1 AND WK_企業食材.消費税区分 = 0"
    Call xParameterList.AddNumeric(apintZeiHyojiKbn, 1, 0)	'税表示区分
    xSqlTanka = xSqlTanka & "              THEN CASE WHEN WK_企業食材.調理倍率=0 "
    xSqlTanka = xSqlTanka & "                        THEN 0 "
    xSqlTanka = xSqlTanka & "                        ELSE ROUND(WK_企業食材.売価/WK_企業食材.調理倍率 * (100 + (CASE WHEN WK_企業食材.消費税率区分 = 0 THEN M_ｺﾝﾄﾛｰﾙ_税率.軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ_税率.消費税率 END)) / 100, 2) END"
    xSqlTanka = xSqlTanka & "              ELSE CASE WHEN WK_企業食材.調理倍率=0 THEN 0 ELSE WK_企業食材.売価/WK_企業食材.調理倍率 END"
    xSqlTanka = xSqlTanka & "         END, 0)"

    afGetTankaSQL = xSqlTanka

end function

function afGetZeiCalculationSQL(ByVal vZeiritsuKbn, ByVal vZeiHyojiKbn)
'************************************************************************
'*	ファイル名	: Sub afGetZeiCalculationSQL
'*	版数		: 001
'*	機能概要	: 税抜・税込計算するSQLを作成
'*  引数        : vZeiritsuKbn ：消費税率区分
'*              : vZeiHyojiKbn ：税表示区分
'*  戻り値      : SQL
'*	備考		: 
'*  更新履歴    : Rev 24.8.22  V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************

Dim xSql

    'SQL文	
     xSql = "  "

    If vZeiHyojiKbn = 2 Then
        xSql = xSql & " * 100 / (100 + " & afGetZeiritsuSQL(vZeiritsuKbn) & ") "
    Else
        xSql = xSql & "  *  (100 + " & afGetZeiritsuSQL(vZeiritsuKbn) & ") / 100 "
    End If

    afGetZeiCalculationSQL = xSql

end function

function afGetZeiritsuSQL(ByVal vZeiritsuKbn)
'************************************************************************
'*	ファイル名	: Sub afGetZeiritsuSQL
'*	版数		: 001
'*	機能概要	: 税率（消費税率・軽減税率）を取得するSQLを作成
'*  引数        : vZeiritsuKbn ：消費税率区分
'*  戻り値      : SQL
'*	備考		: 
'*  更新履歴    : Rev 24.8.22  V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************

Dim xSql

    'SQL文
    xSql = "  "
    xSql = xSql & " (CASE WHEN " & vZeiritsuKbn & " = 1"
    xSql = xSql & "       THEN "
    xSql = xSql & "       (CASE WHEN [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] <= CONVERT(VARCHAR, GETDATE(), 111) "
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] "
    xSql = xSql & "             WHEN [M_ｺﾝﾄﾛｰﾙ].[旧消費税開始日] <= CONVERT(VARCHAR, GETDATE(), 111) "
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] "
    xSql = xSql & "             ELSE 0 "
    xSql = xSql & "        END "
    xSql = xSql & "       ) "
    xSql = xSql & "       ELSE "
    xSql = xSql & "       (CASE WHEN [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] <= CONVERT(VARCHAR, GETDATE(), 111)"
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] "
    xSql = xSql & "             ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] "
    xSql = xSql & "        END "
    xSql = xSql & "       ) "
    xSql = xSql & " END "
    xSql = xSql & ") "

    afGetZeiritsuSQL = xSql

end function

%>
