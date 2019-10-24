<%
'************************************************************************
'*  ファイル名  : UserActionLog.asp
'*  機能概要    : アクションログ関連関数
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************

'************************************************************************
'*  関数名      : asPutUserActionLog_Start
'*  機能概要    : アクションログ出力(画面起動)
'*  引数        : vTenpoCd    ：店舗CD
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Start(ByVal vTenpoCd)
    Call asPutUserActionLog("")
    Call asPutUserActionLog("□物流センター用発注入力画面表示")
    Call asPutUserActionLog("  [企業CD]        ：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  [店舗CD]        ：" & vTenpoCd)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Search_Start
'*  機能概要    : アクションログ出力(検索開始)
'*  引数        : vOrderEnteredSearchFlg ：検索区分(0:検索実行、1:発注入力済検索)
'*              : vHyojiKensu            ：表示件数
'*              : vHatchuSoteibi         ：発注想定日
'*              : vHyojiTaishoKikanFrom  ：表示対象期間From
'*              : vHyojiTaishoKikanTo    ：表示対象期間To
'*              : vButuryuCenterCD       ：物流ｾﾝﾀｰCD
'*              : vHatchuBunruiCD        ：発注分類CD
'*              : vToriatsukaiShohinGroup：取扱商品ｸﾞﾙｰﾌﾟ
'*              : vShiiresakiCD          ：仕入先CD
'*              : vHaisoPatternCD        ：配送パターンCD
'*              : vDaibunruiCD           ：大分類CD
'*              : vSyokuzaiCD_Kubun      ：食材CD_検索区分
'*              : vSyokuzaiCD_From       ：食材CD_From
'*              : vSyokuzaiCD_To         ：食材CD_To
'*              : vSyokuzaiCD_To         ：食材CD_Multi
'*              : vSyokuzaiMeisho        ：食材名称
'*              : vRefiner_Kubun         ：絞り込み条件区分
'*              : vDisplayOrder_Kubun    ：表示順区分
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Search_Start(ByVal vOrderEnteredSearchFlg _
                                   ,ByVal vHyojiKensu _
                                   ,ByVal vHatchuSoteibi _
                                   ,ByVal vHyojiTaishoKikanFrom _
                                   ,ByVal vHyojiTaishoKikanTo _
                                   ,ByVal vButuryuCenterCD _
                                   ,ByVal vHatchuBunruiCD _
                                   ,ByVal vToriatsukaiShohinGroup _
                                   ,ByVal vShiiresakiCD _
                                   ,ByVal vHaisoPatternCD _
                                   ,ByVal vDaibunruiCD _
                                   ,ByVal vSyokuzaiCD_Kubun _
                                   ,ByVal vSyokuzaiCD_From _
                                   ,ByVal vSyokuzaiCD_To _
                                   ,ByVal vSyokuzaiCD_Multi _
                                   ,ByVal vSyokuzaiMeisho _
                                   ,ByVal vRefiner_Kubun _
                                   ,ByVal vDisplayOrder_Kubun)
    If vOrderEnteredSearchFlg Then
        Call asPutUserActionLog("□発注入力済検索処理開始")
    Else
        Call asPutUserActionLog("□検索処理開始")
    End If
    
    Call asPutUserActionLog("  [表示件数]      ：" & vHyojiKensu)
    Call asPutUserActionLog("  [発注想定日]    ：" & vHatchuSoteibi)
    Call asPutUserActionLog("  [表示対象期間]  ：" & vHyojiTaishoKikanFrom & "～" & vHyojiTaishoKikanTo)
    Call asPutUserActionLog("  [物流ｾﾝﾀｰCD]    ：" & vButuryuCenterCD)
    Call asPutUserActionLog("  [発注分類CD]    ：" & vHatchuBunruiCD)
    Call asPutUserActionLog("  [取扱商品ｸﾞﾙｰﾌﾟ]：" & vToriatsukaiShohinGroup)
    Call asPutUserActionLog("  [仕入先CD]      ：" & vShiiresakiCD)
    Call asPutUserActionLog("  [配送パターンCD]：" & vHaisoPatternCD)
    Call asPutUserActionLog("  [大分類CD]      ：" & vDaibunruiCD)
    
    Select Case CLng(vSyokuzaiCD_Kubun)
    Case G_CON_SHITEI_METHOD_VALUE
        Call asPutUserActionLog("  [検索区分]      ：値指定")
    Case G_CON_SHITEI_METHOD_MULTIPLE
        Call asPutUserActionLog("  [検索区分]      ：複数指定")
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        Call asPutUserActionLog("  [検索区分]      ：前方一致")
    Case G_CON_SHITEI_METHOD_RANGE
        Call asPutUserActionLog("  [検索区分]      ：範囲指定")
    End Select
    
    Call asPutUserActionLog("  [食材CD_From]   ：" & vSyokuzaiCD_From)
    Call asPutUserActionLog("  [食材CD_To]     ：" & vSyokuzaiCD_To)
    Call asPutUserActionLog("  [食材CD_Multi]  ：" & vSyokuzaiCD_Multi)
    Call asPutUserActionLog("  [食材名称]      ：" & vSyokuzaiMeisho)
    
    Select Case CLng(vRefiner_Kubun)
    Case P_CON_REFINER_NOT_SPECIFIED
        Call asPutUserActionLog("  [絞込み条件]    ：指定無し")
    Case P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT
        Call asPutUserActionLog("  [絞込み条件]    ：基準日時点で発注勧告数を割る食材のみ表示(設定がない食材は発注勧告数 = 0 で判定)")
    Case P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT_SETTING_EXIST
        Call asPutUserActionLog("  [絞込み条件]    ：基準日時点で発注勧告数を割る食材のみ表示(発注勧告数の設定がある食材のみ")
    End Select

    Select Case CLng(vDisplayOrder_Kubun)
    Case P_CON_DISPLAY_ORDER_supplier_largeclassification_ingredientscode
        Call asPutUserActionLog("  [表示順]        ：仕入先、大分類、食材CD順")
    Case P_CON_DISPLAY_ORDER_largeclassification_ingredientscode
        Call asPutUserActionLog("  [表示順]        ：大分類、食材CD順")
    Case P_CON_DISPLAY_ORDER_ingredientscode
        Call asPutUserActionLog("  [表示順]        ：食材CD順")
    End Select
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Search_End
'*  機能概要    : アクションログ出力(検索終了)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Search_End(ByVal vSearchCount)
    Call asPutUserActionLog("  [検索処理結果]  ：検索処理終了 (" & vSearchCount & "件)")
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Start
'*  機能概要    : アクションログ出力(更新開始)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Update_Start()
    Call asPutUserActionLog("□更新処理開始")
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Check
'*  機能概要    : アクションログ出力(更新処理対象)
'*  引数        : vShiiresakiCD  ：仕入先CD
'*              : vHaisoBumonCD  ：配送部門CD
'*              : vHaisoPatternCD：配送パターンCD
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Update_Target(ByVal vShiiresakiCD,ByVal vTenpoCd,ByVal vHaisoPatternCD)
    Call asPutUserActionLog("  [処理対象]      ：仕入先CD:" & vShiiresakiCD & "  店舗CD:" & vTenpoCd & "  配送パターンCD:" & vHaisoPatternCD)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Check
'*  機能概要    : アクションログ出力(更新前チェック)
'*  引数        : vCheckMeisho：チェック名称
'*              : vCheckResult：チェック結果("OK","NG")
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Update_Check(ByVal vCheckMeisho,ByVal vCheckResult)
    Call asPutUserActionLog("  [更新前チェック]：" & vCheckMeisho & " " & vCheckResult)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update
'*  機能概要    : アクションログ出力(更新対象)
'*  引数        : vShokuzaiCd：食材CD
'*              : vNohimbi   ：納品日
'*              : vSuuryou   ：発注量
'*              : vKingaku   ：金額
'*              : vResult    ：結果("OK","NG")
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Update(ByVal vShokuzaiCd _
                             ,ByVal vNohimbi _
                             ,ByVal vSuuryou _
                             ,ByVal vKingaku _
                             ,ByVal vResult _
                             )
        Const CON_MAX_SHOKUZAICD_LENGTH = 13
        Dim xContent
        xContent = "   ‐更新対象     ："
        xContent = xContent & "食材CD：" & Left(vShokuzaiCd & Space(CON_MAX_SHOKUZAICD_LENGTH),CON_MAX_SHOKUZAICD_LENGTH)
        xContent = xContent & "  納品日：" & vNohimbi
        xContent = xContent & "  発注量：" & vSuuryou
        xContent = xContent & "  金額：" & vKingaku
        xContent = xContent & "  結果：" & vResult
        Call asPutUserActionLog(xContent)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_End
'*  機能概要    : アクションログ出力(更新終了)
'*  引数        : vUpdateCount：更新件数
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Update_End(ByVal vUpdateCount)
    Call asPutUserActionLog("  [更新処理結果]  ：更新処理終了 (" & vUpdateCount & "件)")
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_StockMoveInputUpdate_Start
'*  機能概要    : アクションログ出力(在庫移動入力更新開始)
'*  引数        : vMoveDate             ：移動日
'*              : vSourceButuryuCenterCD：移動元物流センターCD
'*              : vSyokuzaiCD           ：企業食材CD
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_StockMoveInputUpdate_Start(ByVal vMoveDate _
                                                 ,ByVal vSourceButuryuCenterCD _
                                                 ,ByVal vSyokuzaiCD _
                                                 )
    Call asPutUserActionLog("□在庫移動入力更新処理開始")
    Call asPutUserActionLog("  [移動日]        ：" & vMoveDate)
    Call asPutUserActionLog("  [移動元ｾﾝﾀｰCD]  ：" & vSourceButuryuCenterCD)
    Call asPutUserActionLog("  [企業食材CD]    ：" & vSyokuzaiCD)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_StockMoveInputUpdate
'*  機能概要    : アクションログ出力(更新対象)
'*  引数        : vDestinationButuryuCenterCD：移動先物流センターCD
'*              : vMoveCount                 ：移動数
'*              : vLeadTime                  ：リードタイム
'*              : vResult                    ：結果
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_StockMoveInputUpdate(ByVal vDestinationButuryuCenterCD _
                                           ,ByVal vMoveCount _
                                           ,ByVal vLeadTime _
                                           ,ByVal vResult _
                                           )
    Dim xContent
    xContent = "  [更新対象]      ："
    xContent = xContent & "移動先ｾﾝﾀｰCD：" & vDestinationButuryuCenterCD
    xContent = xContent & "  移動数：" & vMoveCount
    xContent = xContent & "  リードタイム：" & vLeadTime
    xContent = xContent & "  結果：" & vResult
    Call asPutUserActionLog(xContent)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog
'*  機能概要    : アクションログ出力
'*  引数        : vContent  :出力内容
'*  備考        : 当ファイルの関数から呼ばれる。直接呼ばれることは無い
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog(ByVal vContent)
    Call csPutUserActionLog("THF420",vContent)
End Sub
%>
