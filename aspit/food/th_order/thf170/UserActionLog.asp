<%
'************************************************************************
'*  ファイル名  : UserActionLog.asp
'*  機能概要    : アクションログ関連関数
'*  備考        :
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************

'************************************************************************
'*  関数名      : asPutUserActionLog_Start
'*  機能概要    : アクションログ出力(画面起動)
'*  引数        : vTenpoCd    ：店舗CD(店舗ログイン時のみ)
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asPutUserActionLog_Start(ByVal vTenpoCd)
    Call asPutUserActionLog("")
    Call asPutUserActionLog("□マルチ発注入力画面表示")
    Call asPutUserActionLog("  [企業CD]        ：" & Session("wk_ComCD"))
    If vTenpoCd <> "0"  Then
    	Call asPutUserActionLog("  [店舗CD]        ：" & vTenpoCd)
    End If
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Search_Start
'*  機能概要    : アクションログ出力(検索開始)
'*  引数        : vSearchKubun     ：検索区分
'*              : vTenpoCD	       ：店舗CD
'*              : vBumonCD         ：部門CD
'*              : vKamokuShiteCD   ：科目指定CD
'*              : vHidukeShitei    ：日付指定方法
'*              : vShiteiDate      ：指定日付
'*              : vHacchuInputDay  ：発注入力日
'*              : vHyojiKensu      ：表示件数
'*              : vHyojiJun        ：表示順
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
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asPutUserActionLog_Search_Start(ByVal vSearchKubun _
                                   ,ByVal vTenpoCD _
                                   ,ByVal vBumonCD _
                                   ,ByVal vKamokuShiteCD _
                                   ,ByVal vHidukeShitei _
                                   ,ByVal vShiteiDate _
                                   ,ByVal vHacchuInputDay _
                                   ,ByVal vHyojiKensu _
                                   ,ByVal vHyojiJun _                                   
                                   ,ByVal vHatchuBunruiCD _
                                   ,ByVal vShiiresakiCD _
                                   ,ByVal vHaisoPatternCD _
                                   ,ByVal vDaibunruiCD _
                                   ,ByVal vChubunruiCD _
                                   ,ByVal vSyokuzaiCD_Kubun _
                                   ,ByVal vSyokuzaiCD_From _
                                   ,ByVal vSyokuzaiCD_To _
                                   ,ByVal vSyokuzaiCD_Multi _
                                   ,ByVal vSyokuzaiMeisho)
    Select Case CInt(vSearchKubun)
    Case P_CON_SHORI_MODE_SEARCH
        Call asPutUserActionLog("□検索処理開始")
    Case P_CON_SHORI_MODE_SEARCH_ENTERD
        Call asPutUserActionLog("□発注入力済検索処理開始")
    End Select
    Call asPutUserActionLog("  [店舗CD]        ：" & vTenpoCD)
    Call asPutUserActionLog("  [部門CD]        ：" & vBumonCD)
    Call asPutUserActionLog("  [指定科目CD]    ：" & vKamokuShiteCD)
     Select Case CInt(vHidukeShitei)
    Case 0  '納品日
    	Call asPutUserActionLog("  [日付指定方法]  ：納品日")
    Case 1  '発注日
        Call asPutUserActionLog("  [日付指定方法]  ：発注日")
    Case 2  '直近納品日
        Call asPutUserActionLog("  [日付指定方法]  ：直近納品日")
    End Select    
    Call asPutUserActionLog("  [指定日付]      ：" & vShiteiDate)
    Call asPutUserActionLog("  [発注入力日]    ：" & vHacchuInputDay)
    Call asPutUserActionLog("  [表示件数]      ：" & vHyojiKensu)
    Call asPutUserActionLog("  [表示順CD]      ：" & vHyojiJun)
    Call asPutUserActionLog("  [発注分類]      ：" & vHatchuBunruiCD)
    Call asPutUserActionLog("  [仕入先CD]      ：" & vShiiresakiCD)
    Call asPutUserActionLog("  [配送パターンCD]：" & vHaisoPatternCD)
    Call asPutUserActionLog("  [大分類CD]      ：" & vDaibunruiCD)
    Call asPutUserActionLog("  [中分類CD]      ：" & vChubunruiCD)
    Select Case CInt(vSyokuzaiCD_Kubun)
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
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Search_End
'*  機能概要    : アクションログ出力(検索終了)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asPutUserActionLog_Search_End(ByVal vSearchCount)
    Call asPutUserActionLog("  [検索処理結果]  ：検索処理終了 (" & vSearchCount & "件)")
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Start
'*  機能概要    : アクションログ出力(更新開始)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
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
'*              : vNohinbi       ：納品日
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asPutUserActionLog_Update_Target(ByVal vShiiresakiCD,ByVal vHaisoBumonCD,ByVal vHaisoPatternCD,ByVal vNohinbi)
    Call asPutUserActionLog("  [処理対象]      ：仕入先CD:" & vShiiresakiCD & "  配送部門CD:" & vHaisoBumonCD & "  配送パターンCD:" & vHaisoPatternCD & "  納品日:" & vNohinbi)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Check
'*  機能概要    : アクションログ出力(更新前チェック)
'*  引数        : vCheckMeisho：チェック名称
'*              : vCheckResult：チェック結果("OK","NG")
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asPutUserActionLog_Update_Check(ByVal vCheckMeisho,ByVal vCheckResult)
    Call asPutUserActionLog("  [更新前チェック]：" & vCheckMeisho & " " & vCheckResult)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_End
'*  機能概要    : アクションログ出力(更新終了)
'*  引数        : vUpdateCount：更新件数
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asPutUserActionLog_Update_End(ByVal vUpdateCount)
    Call asPutUserActionLog("  [更新処理結果]  ：更新処理終了 (" & vUpdateCount & "件)")
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Tekiyo_Update_Start
'*  機能概要    : アクションログ出力(摘要登録処理開始)
'*  引数        : vShokuzaiCD    ：食材CD
'*              : vHaisoPatternCD：配送パターンCD
'*              : vNohinbi       ：納品日
'*              : vTekiyoCD      ：摘要CD
'*              : vTekiyoMongon  ：摘要文言
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asPutUserActionLog_Tekiyo_Update_Start(ByVal vShokuzaiCD,ByVal vHaisoPatternCD,ByVal vNohinbi,ByVal vTekiyoCD,ByVal vTekiyoMongon)
    Call asPutUserActionLog("□摘要登録処理開始")
    Call asPutUserActionLog("  [食材CD]        ：" & vShokuzaiCD)
    Call asPutUserActionLog("  [配送パターンCD]：" & vHaisoPatternCD)
    Call asPutUserActionLog("  [納品日]        ：" & vNohinbi)
    Call asPutUserActionLog("  [摘要CD]        ：" & vTekiyoCD)
    Call asPutUserActionLog("  [摘要文言]      ：" & vTekiyoMongon)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Tekiyo_Update_End
'*  機能概要    : アクションログ出力(摘要登録処理終了)
'*  引数        : vResult：チェック結果("OK","NG")
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asPutUserActionLog_Tekiyo_Update_End(ByVal vResult)
    Call asPutUserActionLog("  [登録処理結果]  ：登録処理終了 " & vResult)
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog
'*  機能概要    : アクションログ出力
'*  引数        : vContent  :出力内容
'*  備考        : 当ファイルの関数から呼ばれる。直接呼ばれることは無い
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asPutUserActionLog(ByVal vContent)
    Call csPutUserActionLog("THF170",vContent)
End Sub
%>
