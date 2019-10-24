<%
'************************************************************************
'*  ファイル名  : UserActionLog.asp
'*  機能概要    : 操作ログ関連関数
'*  備考        :
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************

Sub asPutUserActionLog(ByVal vContent)
'************************************************************************
'*  関数名      : asPutUserActionLog
'*  機能概要    : 操作ログ出力
'*  引数        : vContent  :出力内容
'*  備考        : 
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    Call csPutUserActionLog(SESSION("PROCID"), vContent)
End Sub

Sub asPutUserActionLog_Start(ByVal vTenpoCd, ByVal vBumonCd, ByVal vBumonKbn, ByVal vKamokuCd, ByVal vHattyuDay)
'************************************************************************
'*  関数名      : asPutUserActionLog_Start
'*  機能概要    : 操作ログ出力(画面起動)
'*  引数        : vTenpoCd      ：店舗CD
'*              : vBumonCd      ：部門CD
'*              : vBumonKbn     ：部門区分(0:通常、1:全部門入力)
'*              : vKamokuCd     ：科目CD
'*              : vHattyuDay    ：発注想定日
'*  備考        : 仕入先別発注入力専用
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    '操作ログ出力
    Call asPutUserActionLog("発注入力画面表示(仕入先別)")
    Call asPutUserActionLog("  企業CD    ：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  店舗CD    ：" & vTenpoCd)
    If CStr(vBumonKbn) = "1" Then
		Call asPutUserActionLog("  部門CD    ：全部門")
    Else
		Call asPutUserActionLog("  部門CD    ：" & vBumonCd)
    End If
    Call asPutUserActionLog("  科目CD    ：" & vKamokuCd)
    Call asPutUserActionLog("  発注想定日：" & vHattyuDay)
End Sub

Sub asPutUserActionLog_Start_k(ByVal vTenpoCd, ByVal vBumonCd, ByVal vBumonKbn, ByVal vKamokuCd, ByVal vHattyuDay, ByVal vShiiresakiCd, ByVal vNouhinDay)
'************************************************************************
'*  関数名      : asPutUserActionLog_Start_k
'*  機能概要    : 操作ログ出力(画面起動)
'*  引数        : vTenpoCd      ：店舗CD
'*              : vBumonCd      ：部門CD
'*              : vBumonKbn     ：部門区分(0:通常、1:全部門入力)
'*              : vKamokuCd     ：科目CD
'*              : vHattyuDay    ：発注想定日
'*              : vShiiresakiCd ：仕入先CD
'*              : vNouhinDay    ：納品日
'*  備考        : 仕入先・納品日指定時専用
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    '操作ログ出力
    Call asPutUserActionLog("発注入力画面表示(仕入先・納品日指定)")
    Call asPutUserActionLog("  企業CD    ：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  店舗CD    ：" & vTenpoCd)
    If CStr(vBumonKbn) = "1" Then
		Call asPutUserActionLog("  部門CD    ：全部門")
    Else
		Call asPutUserActionLog("  部門CD    ：" & vBumonCd)
	End If
    Call asPutUserActionLog("  科目CD    ：" & vKamokuCd)
    Call asPutUserActionLog("  発注想定日：" & vHattyuDay)
    If Left(vShiiresakiCd, 1) = "h" Then
		Call asPutUserActionLog("  仕入先CD  ：(配送)" & Right(vShiiresakiCd, Len(vShiiresakiCd)-1))
    Else
		Call asPutUserActionLog("  仕入先CD  ：" & Right(vShiiresakiCd, Len(vShiiresakiCd)-1))
    End If
    Call asPutUserActionLog("  納品日    ：" & vNouhinDay)
End Sub

Sub asPutUserActionLog_Start_n(ByVal vTenpoCd, ByVal vBumonCd, ByVal vKamokuCd, ByVal vHattyuDay)
'************************************************************************
'*  関数名      : asPutUserActionLog_Start_n
'*  機能概要    : 操作ログ出力(画面起動)
'*  引数        : vTenpoCd      ：店舗CD
'*              : vBumonCd      ：部門CD
'*              : vKamokuCd     ：科目CD
'*              : vHattyuDay    ：発注想定日
'*  備考        : 食材別発注入力専用
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    '操作ログ出力
    Call asPutUserActionLog("発注入力画面表示(食材別)")
    Call asPutUserActionLog("  企業CD    ：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  店舗CD    ：" & vTenpoCd)
    Call asPutUserActionLog("  部門CD    ：" & vBumonCd)
    Call asPutUserActionLog("  科目CD    ：" & vKamokuCd)
    Call asPutUserActionLog("  発注想定日：" & vHattyuDay)
End Sub

Sub asPutUserActionLog_Search_Start(ByVal vhidZumi, ByVal vselKensu, ByVal vselHBunrui, ByVal vselShiiresaki, ByVal vselHaisouKbn, ByVal vselDaibunrui, ByVal vtxtSyokuzai)
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_Start
'*  機能概要    : 操作ログ出力(検索開始)
'*  引数        : vhidZumi      ：検索区分(0:検索、2:発注済検索)
'*              : vselKensu     ：表示件数
'*              : vselHBunrui   ：発注分類
'*              : vselShiiresaki：仕入先
'*              : vselHaisouKbn ：配送区分(0:通常仕入先, 1:配送部門)
'*              : vselDaibunrui ：食材大分類
'*              : vtxtSyokuzai  ：食材名
'*  備考        : 
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    If CStr(vhidZumi) = "2" Then
		Call asPutUserActionLog("発注済検索処理開始")
	Else
		Call asPutUserActionLog("検索処理開始")
    End If
	Call asPutUserActionLog("  表示件数  ：" & vselKensu)
	If Left(vselHBunrui, 1) = "G" Then
		Call asPutUserActionLog("  発注分類  ：(業態)" & Right(vselHBunrui, Len(vselHBunrui)-1))
	Else
		Call asPutUserActionLog("  発注分類  ：" & vselHBunrui)
	End If
    If vselHaisouKbn = "1" Then
		Call asPutUserActionLog("  仕入先    ：(配送)" & vselShiiresaki)
    Else
		Call asPutUserActionLog("  仕入先    ：" & vselShiiresaki)
    End If
    Call asPutUserActionLog("  食材大分類：" & vselDaibunrui)
    Call asPutUserActionLog("  食材名    ：" & vtxtSyokuzai)
End Sub

Sub asPutUserActionLog_Search_End(ByVal vSearchCount)
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_End
'*  機能概要    : 操作ログ出力(検索終了)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    Call asPutUserActionLog("  検索処理終了 [" & vSearchCount & "件]")
End Sub

Sub asPutUserActionLog_Update_Start
'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Start
'*  機能概要    : 操作ログ出力(更新開始)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    Call asPutUserActionLog("更新処理開始")
End Sub

%>
