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

Sub asPutUserActionLog_Start()
'************************************************************************
'*  関数名      : asPutUserActionLog_Start
'*  機能概要    : 操作ログ出力(画面起動)
'*  引数        : なし
'*  備考        : 仕入先別発注入力専用
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    '操作ログ出力
    Call asPutUserActionLog("発注入力画面表示(マルチ)")
    Call asPutUserActionLog("  企業CD    ：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  店舗CD    ：" & Session("wk_BrcCD"))
End Sub


Sub asPutUserActionLog_Search_Start(ByVal vZumiKbn _
									, ByVal vTenpoCd _
									, ByVal vBumonCd _
									, ByVal vKamokuCd _
									, ByVal vDayKubun _
									, ByVal vDay _
									, ByVal vDispCnt _
									, ByVal vHBunruiCd _
									, ByVal vHaisouKbn _
									, ByVal vShiiresakiCd _
									, ByVal vDaibunruiCd _
									, ByVal vFoodCdFrom _
									, ByVal vFoodCdTo _
									, ByVal vFoodName)
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_Start
'*  機能概要    : 操作ログ出力(検索開始)
'*  引数        : vZumiKbn     ：検索区分(0:検索、2:発注済検索)
'*              : vTenpoCd     ：店舗CD
'*              : vBumonCd     ：部門CD
'*              : vKamokuCd    ：科目CD
'*              : vDayKubun    ：日付指定(0:納品日、1:発注日、2:直近納品)
'*              : vDay         ：日付
'*              : vDispCnt     ：表示件数
'*              : vHBunruiCd   ：発注分類
'*              : vHaisouKbn   ：配送区分(0:通常仕入先, 1:配送部門)
'*              : vShiiresakiCd：仕入先CD
'*              : vDaibunruiCd ：大分類CD
'*              : vFoodCdFrom  ：食材CDFrom
'*              : vFoodCdTo    ：食材CDTo
'*              : vFoodName    ：食材名
'*  備考        : 
'*  更新履歴    : Rev 12.6.12 新規作成 by 鈴木
'************************************************************************
    If CStr(vZumiKbn) = "2" Then
		Call asPutUserActionLog("発注済検索処理開始")
	Else
		Call asPutUserActionLog("検索処理開始")
    End If
    Call asPutUserActionLog("  店舗CD  ：" & vTenpoCd)
    Call asPutUserActionLog("  部門CD  ：" & vBumonCd)
    Call asPutUserActionLog("  科目CD  ：" & vKamokuCd)
    Select Case CStr(vDayKubun)
		Case "0"
			Call asPutUserActionLog("  納品日  ：" & vDay)
		Case "1"
			Call asPutUserActionLog("  発注日  ：" & vDay)
		Case "2"
			Call asPutUserActionLog("  直近納品：" & vDay)
    End Select
    Call asPutUserActionLog("  表示件数：" & vDispCnt)
    
    If Len(vHBunruiCd) = 5 Then
		Call asPutUserActionLog("  発注分類：(業態)" & Right(vHBunruiCd, 4))
    Else
		Call asPutUserActionLog("  発注分類：" & vHBunruiCd)
    End If
    If CStr(vHaisouKbn) = "1" Then
		Call asPutUserActionLog("  仕入先  ：(配送)" & vShiiresakiCd)
    Else
		Call asPutUserActionLog("  仕入先  ：" & vShiiresakiCd)
    End If
    Call asPutUserActionLog("  大分類  ：" & vDaibunruiCd)
    If vFoodCdFrom <> "" And vFoodCdTo <> "" Then
		Call asPutUserActionLog("  食材CD  ：" & vFoodCdFrom & " ～ " & vFoodCdTo)
    ElseIf vFoodCdFrom <> "" Then
		Call asPutUserActionLog("  食材CD  ：" & vFoodCdFrom & " ～")
	ElseIf vFoodCdTo <> "" Then
		Call asPutUserActionLog("  食材CD  ：～ " & vFoodCdTo)
	End If
    Call asPutUserActionLog("  食材名  ：" & vFoodName)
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
