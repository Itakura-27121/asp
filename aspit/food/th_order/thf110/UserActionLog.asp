<%
'************************************************************************
'*  ファイル名  : UserActionLog.asp
'*  機能概要    : アクションログ関連関数
'*  備考        :
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*             : Rev 25.01.29 V2A9-1185 help-13204 発注実績の詳細を確認したい by 廣瀬
'************************************************************************

'************************************************************************
'*  関数名      : asPutUserActionLog_Start
'*  機能概要    : アクションログ出力(画面起動)
'*  引数        : vTenpoCd    ：店舗CD
'*              : vBumonCd    ：部門CD
'*              : vKamokuCd   ：科目CD
'*              : vHattyuDay  ：発注想定日
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Start(ByVal vSenimoto,ByVal vTenpoCd,ByVal vBumonCd,ByVal vKamokuCd,ByVal vHatchuSoteibi)
    Call asPutUserActionLog("")
    Call asPutUserActionLog("□週間発注入力画面表示")
    Call asPutUserActionLog("  [遷移元情報]    ：" & vSenimoto)
    Call asPutUserActionLog("  [企業CD]        ：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  [店舗CD]        ：" & vTenpoCd)
    Call asPutUserActionLog("  [部門CD]        ：" & vBumonCd)
    Call asPutUserActionLog("  [科目CD]        ：" & vKamokuCd)
    Call asPutUserActionLog("  [発注想定日]    ：" & vHatchuSoteibi)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Search_Start
'*  機能概要    : アクションログ出力(検索開始)
'*  引数        : vSearchKubun     ：検索区分
'*              : vHyojiKensu      ：表示件数
'*              : vHyojiJoken      ：表示条件
'*              : vBumonCd         ：部門CD
'*              : vHatchuBunruiCD  ：発注分類CD
'*              : vShiiresakiCD    ：仕入先CD
'*              : vHaisoPatternCD  ：配送パターンCD
'*              : vDaibunruiCD     ：大分類CD
'*              : vChubunruiCD     ：中分類CD
'*              : vSyokuzaiCD_Kubun：食材CD_検索区分
'*              : vSyokuzaiCD_From ：食材CD_From
'*              : vSyokuzaiCD_To   ：食材CD_To
'*              : vSyokuzaiCD_To   ：食材CD_Multi
'*              : vSyokuzaiMeisho  ：食材名称
'*              : vKitembi         ：基点日
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*             : Rev 25.01.29 V2A9-1185 help-13204 発注実績の詳細を確認したい by 廣瀬
'************************************************************************
Sub asPutUserActionLog_Search_Start(ByVal vSearchKubun _
                                   ,ByVal vHyojiKensu _
                                   ,ByVal vHyojiJoken _
                                   ,ByVal vBumonCd _
                                   ,ByVal vHatchuBunruiCD _
                                   ,ByVal vShiiresakiCD _
                                   ,ByVal vHaisoPatternCD _
                                   ,ByVal vDaibunruiCD _
                                   ,ByVal vChubunruiCD _
                                   ,ByVal vSyokuzaiCD_Kubun _
                                   ,ByVal vSyokuzaiCD_From _
                                   ,ByVal vSyokuzaiCD_To _
                                   ,ByVal vSyokuzaiCD_Multi _
                                   ,ByVal vSyokuzaiMeisho _
                                   ,ByVal vKitembi)
    Select Case CLng(vSearchKubun)
    Case P_CON_SHORI_MODE_SEARCH
        Call asPutUserActionLog("□検索処理開始")
    Case P_CON_SHORI_MODE_SEARCH_ENTERD
        Call asPutUserActionLog("□発注入力済検索処理開始")
    End Select
    
    Call asPutUserActionLog("  [表示件数]      ：" & vHyojiKensu)

    Select Case CLng(vHyojiJoken)
    Case P_CON_HYOJIJOKEN_SHUKAN
        Call asPutUserActionLog("  [表示条件]      ：週間入力")
    Case P_CON_HYOJIJOKEN_KAKUTEI
        Call asPutUserActionLog("  [表示条件]      ：確定入力")
    End Select
    
    Call asPutUserActionLog("  [部門CD]        ：" & vBumonCd)
    Call asPutUserActionLog("  [発注分類]      ：" & vHatchuBunruiCD)
    Call asPutUserActionLog("  [仕入先CD]      ：" & vShiiresakiCD)
    Call asPutUserActionLog("  [配送パターンCD]：" & vHaisoPatternCD)
    Call asPutUserActionLog("  [大分類CD]      ：" & vDaibunruiCD)
    Call asPutUserActionLog("  [中分類CD]      ：" & vChubunruiCD)
    
    Select Case CLng(vSyokuzaiCD_Kubun)
    Case 0  '値指定
        Call asPutUserActionLog("  [検索区分]      ：値指定")
    Case 1  '複数指定
        Call asPutUserActionLog("  [検索区分]      ：複数指定")
    Case 2  '前方一致
        Call asPutUserActionLog("  [検索区分]      ：前方一致")
    Case 3  '範囲指定
        Call asPutUserActionLog("  [検索区分]      ：範囲指定")
    End Select
    
    Call asPutUserActionLog("  [食材CD_From]   ：" & vSyokuzaiCD_From)
    Call asPutUserActionLog("  [食材CD_To]     ：" & vSyokuzaiCD_To)
    Call asPutUserActionLog("  [食材CD_Multi]  ：" & vSyokuzaiCD_Multi)
    Call asPutUserActionLog("  [食材名称]      ：" & vSyokuzaiMeisho)
    Call asPutUserActionLog("  [基点日]        ：" & vKitembi)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Search_End
'*  機能概要    : アクションログ出力(検索終了)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Search_End(ByVal vSearchCount)
    Call asPutUserActionLog("  [検索処理結果]  ：検索処理終了 (" & vSearchCount & "件)")
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Start
'*  機能概要    : アクションログ出力(更新開始)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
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
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Update_Target(ByVal vShiiresakiCD,ByVal vHaisoBumonCD,ByVal vHaisoPatternCD)
    Call asPutUserActionLog("  [処理対象]      ：仕入先CD:" & vShiiresakiCD & "  配送部門CD:" & vHaisoBumonCD & "  配送パターンCD:" & vHaisoPatternCD)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Check
'*  機能概要    : アクションログ出力(更新前チェック)
'*  引数        : vCheckMeisho：チェック名称
'*              : vCheckResult：チェック結果("OK","NG")
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Update_Check(ByVal vCheckMeisho,ByVal vCheckResult)
    Call asPutUserActionLog("  [更新前チェック]：" & vCheckMeisho & " " & vCheckResult)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_End
'*  機能概要    : アクションログ出力(更新終了)
'*  引数        : vUpdateCount：更新件数
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Update_End(ByVal vUpdateCount)
    Call asPutUserActionLog("  [更新処理結果]  ：更新処理終了 (" & vUpdateCount & "件)")
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Start
'*  機能概要    : アクションログ出力(更新開始)
'*  引数        : vProgramID：遷移先プログラムID
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Transition(ByVal vProgramID,ByVal vUnUpdateDataExistsFlag)
    Select Case vProgramID
    Case "THF010"
        Call asPutUserActionLog("□発注条件設定へ遷移")
    End Select
    If vUnUpdateDataExistsFlag Then
        Call asPutUserActionLog("  [未更新データ有無]：有り")
    Else
        Call asPutUserActionLog("  [未更新データ有無]：無し")
    End If
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Delete_OrderBook_Start
'*  機能概要    : アクションログ出力(オーダーブック削除処理開始)
'*  引数        : vShokuzaiCD    ：食材CD
'*              : vHatchuBunruiCD：発注分類CD
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Delete_OrderBook_Start(ByVal vShokuzaiCD,ByVal vHatchuBunruiCD)
    Call asPutUserActionLog("□オーダーブック削除処理開始")
    Call asPutUserActionLog("  [食材CD]        ：" & vShokuzaiCD)
    Call asPutUserActionLog("  [発注分類]      ：" & CLng(vHatchuBunruiCD))
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Delete_OrderBook_End
'*  機能概要    : アクションログ出力(オーダーブック削除処理終了)
'*  引数        : vResult：チェック結果("OK","NG")
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Delete_OrderBook_End(ByVal vResult)
    Call asPutUserActionLog("  [削除処理結果]  ：削除処理終了 " & vResult)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Delete_OrderBook_Setting
'*  機能概要    : アクションログ出力(オーダーブック設定)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Setting_OrderBook(ByVal vShokuzaiCD)
    Call asPutUserActionLog("□オーダーブック設定")
    Call asPutUserActionLog("  [食材CD]        ：" & vShokuzaiCD)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Add_OrderBook_Start
'*  機能概要    : アクションログ出力(オーダーブック登録処理開始)
'*  引数        : vShokuzaiCD    ：食材CD
'*              : vHatchuBunruiCD：発注分類CD
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Add_OrderBook_Start(ByVal vShokuzaiCD,ByVal vHatchuBunruiCD)
    Call asPutUserActionLog("□オーダーブック登録処理開始")
    Call asPutUserActionLog("  [食材CD]        ：" & vShokuzaiCD)
    Call asPutUserActionLog("  [発注分類]      ：" & CLng(vHatchuBunruiCD))
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Add_OrderBook_End
'*  機能概要    : アクションログ出力(オーダーブック登録処理終了)
'*  引数        : vResult：チェック結果("OK","NG")
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Add_OrderBook_End(ByVal vResult)
    Call asPutUserActionLog("  [登録処理結果]  ：登録処理終了 " & vResult)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Tekiyo_Update_Start
'*  機能概要    : アクションログ出力(摘要登録処理開始)
'*  引数        : vShokuzaiCD    ：食材CD
'*              : vHaisoPatternCD：配送パターンCD
'*              : vNohinbi       ：基点日
'*              : vTekiyoCD()    ：摘要CD
'*              : vTekiyoMongon()：摘要文言
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Tekiyo_Update_Start(ByVal vShokuzaiCD,ByVal vHaisoPatternCD,ByVal vKitembi,ByVal vTekiyoCD(),ByVal vTekiyoMongon())
    Dim xIdx
    Call asPutUserActionLog("□摘要登録処理開始")
    Call asPutUserActionLog("  [処理対象]      ：食材CD:" & vShokuzaiCD & "  配送パターンCD:" & vHaisoPatternCD)
    For xIdx = 0 To 6
        Call asPutUserActionLog("   -納品日        ：" & Format(DateAdd("d",xIdx,vKitembi),"yyyy/mm/dd"))
        Call asPutUserActionLog("     -摘要CD      ：" & vTekiyoCD(xIdx))
        Call asPutUserActionLog("     -摘要文言    ：" & vTekiyoMongon(xIdx))
    Next
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Add_OrderBook_End
'*  機能概要    : アクションログ出力(摘要登録処理終了)
'*  引数        : vResult：チェック結果("OK","NG")
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog_Tekiyo_Update_End(ByVal vResult)
    Call asPutUserActionLog("  [登録処理結果]  ：登録処理終了 " & vResult)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog
'*  機能概要    : アクションログ出力
'*  引数        : vContent  :出力内容
'*  備考        : 当ファイルの関数から呼ばれる。直接呼ばれることは無い
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
Sub asPutUserActionLog(ByVal vContent)
    Call csPutUserActionLog("THF110",vContent)
End Sub
%>
