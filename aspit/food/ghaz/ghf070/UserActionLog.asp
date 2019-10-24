<%
'************************************************************************
'*  ファイル名  : UserActionLog.asp
'*  機能概要    : 操作ログ関連関数
'*  備考        :
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************

Sub asPutUserActionLog(ByVal vContent)
'************************************************************************
'*  関数名      : asPutUserActionLog
'*  機能概要    : 操作ログ出力
'*  引数        : vContent  :出力内容
'*  備考        : 
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    Call csPutUserActionLog(SESSION("PROCID"), vContent)
End Sub

Sub asPutUserActionLog_Start()
'************************************************************************
'*  関数名      : asPutUserActionLog_Start
'*  機能概要    : 操作ログ出力(画面起動)
'*  引数        : なし
'*  備考        : 本部振替入力専用
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    '操作ログ出力
    Call asPutUserActionLog("本部振替入力画面表示")
    Call asPutUserActionLog("  企業CD    ：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  店舗CD    ：" & Session("wk_BrcCD"))
End Sub


Sub asPutUserActionLog_Search_Start(ByVal vShiiresakiCd _
									, ByVal vHaisoBumonCd _
									, ByVal vNouhinDay _
									, ByVal vKamokuCd _
									, ByVal vFoodCd _
									, ByVal vDispCnt)
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_Start
'*  機能概要    : 操作ログ出力(検索開始)
'*  引数        : vShiiresakiCd ：仕入先CD
'*  引数        : vHaisoBumonCd ：配送部門CD
'*              : vNouhinDay    ：納品日
'*              : vNouhinDay    ：納品日
'*              : vKamokuCd     ：科目CD
'*              : vFoodCd       ：食材CD
'*              : vDispCnt      ：表示件数
'*  備考        : 
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    Call asPutUserActionLog("検索処理開始")
    Call asPutUserActionLog("  仕入先     ：" & vShiiresakiCd)
    Call asPutUserActionLog("  配送部門CD ：" & vHaisoBumonCd)
    Call asPutUserActionLog("  納品日     ：" & vNouhinDay)
    Call asPutUserActionLog("  科目CD     ：" & vKamokuCd)
    Call asPutUserActionLog("  食材CD     ：" & vFoodCd)
    Call asPutUserActionLog("  表示件数   ：" & vDispCnt)
End Sub

Sub asPutUserActionLog_Search_End(ByVal vSearchCount)
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_End
'*  機能概要    : 操作ログ出力(検索終了)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    Call asPutUserActionLog("  検索処理終了 [" & vSearchCount & "件]")
End Sub

Sub asPutUserActionLog_Update_Start
'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Start
'*  機能概要    : 操作ログ出力(更新開始)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    Call asPutUserActionLog("更新処理開始")
End Sub

Sub asPutUserActionLog_Update(ByVal vTenpoCd, ByVal vBumonCd, ByVal vSuuryou, ByVal vKingaku, ByVal vShinkiFlg)
'************************************************************************
'*  関数名      : asPutUserActionLog_Update
'*  機能概要    : 操作ログ出力(更新)
'*  引数        : vTenpoCd   ：店舗CD
'*              : vBumonCd   ：部門CD
'*              : vSuuryou   ：数量
'*              : vKingaku   ：金額
'*              : vShinkiFlg ：新規フラグ
'*  備考        : 
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    Dim xContent
    xContent = ""
    xContent = xContent & "  店舗CD：" & Left(vTenpoCd & Space(4), 4)
    xContent = xContent & "  部門CD：" & Left(vBumonCd & Space(4), 4)
    xContent = xContent & "  数量：" & vSuuryou
    xContent = xContent & "  金額：" & vKingaku
    If vShinkiFlg = True Then
        xContent = xContent & "  (新規)"
    End If
    Call csPutUserActionLog(SESSION("PROCID"), xContent)
End Sub

Sub asPutUserActionLog_Update_End(ByVal vUpdateCount)
'************************************************************************
'*  関数名      : asPutUserActionLog_Update_End
'*  機能概要    : 操作ログ出力(更新終了)
'*  引数        : vUpdateCount：更新件数
'*  備考        : 
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    Call csPutUserActionLog(SESSION("PROCID"), "  更新処理終了 [" & vUpdateCount & "件]")
End Sub

%>
