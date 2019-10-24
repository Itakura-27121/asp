<%
'************************************************************************
'*  ファイル名	: UserActionLog.asp
'*  機能概要	: 操作ログ関連関数
'*  備考		:
'*  更新履歴	: Rev 12.2.14 新規作成 by 田坂
'************************************************************************

Sub asPutUserActionLog(ByVal vContent)
'************************************************************************
'*  関数名　　      : asPutUserActionLog
'*  機能概要　　　　: 操作ログ出力
'*  引数　　　　　　: vContent  :出力内容
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.2.14 新規作成 by 田坂
'************************************************************************
    Call csPutUserActionLog("ghf110",vContent)
End Sub

Sub asPutUserActionLog_Start(ByVal vTenpoCd,ByVal vBumonCd,ByVal vKamokuCd,ByVal vHattyuDay)
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Start
'*  機能概要　　　　: 操作ログ出力(画面起動)
'*  引数　　　　　　: vTenpoCd    ：店舗CD
'*      　　　　　　: vBumonCd    ：部門CD
'*      　　　　　　: vKamokuCd   ：科目CD
'*      　　　　　　: vHattyuDay  ：発注想定日
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.2.14 新規作成 by 田坂
'************************************************************************
    '操作ログ出力
    Call asPutUserActionLog("週間発注入力画面表示")
    Call asPutUserActionLog("  企業CD：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  店舗CD：" & vTenpoCd)
    Call asPutUserActionLog("  部門CD：" & vBumonCd)
    Call asPutUserActionLog("  科目CD：" & vKamokuCd)
    Call asPutUserActionLog("  発注想定日：" & vHattyuDay)
End Sub

Sub asPutUserActionLog_Search_Start(ByVal vhidZumi,ByVal vselKensu,ByVal vhidPhase,ByVal vselHBunrui,ByVal vselShiiresaki,ByVal vselDaibunrui,ByVal vtxtSyokuzai,ByVal vhidBaseDay)
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Search_Start
'*  機能概要　　　　: 操作ログ出力(検索開始)
'*  引数　　　　　　: vhidZumi      ：検索区分
'*      　　　　　　: vselKensu     ：表示件数
'*      　　　　　　: vhidPhase     ：入力区分
'*      　　　　　　: vselHBunrui   ：発注分類
'*      　　　　　　: vselShiiresaki：仕入先
'*      　　　　　　: vselDaibunrui ：食材大分類
'*      　　　　　　: vtxtSyokuzai  ：食材名
'*      　　　　　　: vhidBaseDay   ：起点日
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.2.14 新規作成 by 田坂
'************************************************************************
    Const CON_KENSAKU = "0"             '検索
    Const CON_HATYUZUMIKENSAKU = "2"    '発注済検索
    Const CON_SHUUKANNYUURYOKU = "0"    '週間入力
    Const CON_KAKUTEINYUURYOKU = "1"    '確定入力

    Dim xLogString      '操作ログ出力文字列

    '操作ログ出力文字列生成
    xLogString = ""
    Select Case vhidZumi
    Case CON_KENSAKU            '検索時
        Call asPutUserActionLog("検索処理開始")
    Case CON_HATYUZUMIKENSAKU   '発注済検索時
        Call asPutUserActionLog("発注済検索処理開始")
    End Select

    xLogString = xLogString & "  表示条件：" & vselKensu
    Select Case vhidPhase
    Case CON_SHUUKANNYUURYOKU   '週間入力選択時
        xLogString = xLogString & "(週間入力)"
    Case CON_KAKUTEINYUURYOKU   '確定入力選択時
        xLogString = xLogString & "(確定入力)"
    End Select
    Call asPutUserActionLog(xLogString)

    Call asPutUserActionLog("  発注分類：" & vselHBunrui)
    Call asPutUserActionLog("  仕入先：" & Right(vselShiiresaki, 8))
    Call asPutUserActionLog("  食材大分類：" & vselDaibunrui)
    Call asPutUserActionLog("  食材名：" & vtxtSyokuzai)
    Call asPutUserActionLog("  基点日：" & vhidBaseDay)
End Sub

Sub asPutUserActionLog_Search_End(ByVal vSearchCount)
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Search_End
'*  機能概要　　　　: 操作ログ出力(検索終了)
'*  引数　　　　　　: なし
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.2.14 新規作成 by 田坂
'************************************************************************
    Call asPutUserActionLog("  検索処理終了 [" & vSearchCount & "件]")
End Sub

Sub asPutUserActionLog_Update_Start
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Update_Start
'*  機能概要　　　　: 操作ログ出力(更新開始)
'*  引数　　　　　　: なし
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.2.14 新規作成 by 田坂
'************************************************************************
    Call asPutUserActionLog("更新処理開始")
End Sub

Sub asPutUserActionLog_Update(ByVal vShokuzaiCd,ByVal vNouhinbi,ByVal vSuuryou,ByVal vKingaku,ByVal vShinkiFlg)
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Update
'*  機能概要　　　　: 操作ログ出力(更新)
'*  引数　　　　　　: vShokuzaiCd：食材CD
'*      　　　　　　: vNouhinbi  ：納品日
'*      　　　　　　: vSuuryou   ：数量
'*      　　　　　　: vKingaku   ：金額
'*      　　　　　　: vShinkiFlg：新規フラグ
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.2.14 新規作成 by 田坂
'************************************************************************
    Const CON_MAX_SHOKUZAICD_LENGTH = 13
    Dim xContent

    xContent = ""
    xContent = xContent & "  食材CD：" & Left(vShokuzaiCd & Space(CON_MAX_SHOKUZAICD_LENGTH),CON_MAX_SHOKUZAICD_LENGTH)
    xContent = xContent & "  納品日：" & vNouhinbi
    xContent = xContent & "  数量：" & vSuuryou
    xContent = xContent & "  金額：" & vKingaku
    If vShinkiFlg = True Then
        xContent = xContent & "  (新規)"
    End If

    Call asPutUserActionLog(xContent)
End Sub

Sub asPutUserActionLog_Update_End(ByVal vUpdateCount)
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Update_End
'*  機能概要　　　　: 操作ログ出力(更新終了)
'*  引数　　　　　　: vUpdateCount：更新件数
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.2.14 新規作成 by 田坂
'************************************************************************
    Call asPutUserActionLog("  更新処理終了 [" & vUpdateCount & "件]")
End Sub
%>
