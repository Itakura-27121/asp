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

Sub asPutUserActionLog_Start(vBumonCd)
'************************************************************************
'*  関数名      : asPutUserActionLog_Start
'*  機能概要    : 操作ログ出力(画面起動)
'*  引数        : vBumonCd : 部門CD
'*  備考        : メニュー計算週間発注入力専用
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    '操作ログ出力
    Call asPutUserActionLog("メニュー計算週間発注入力画面表示")
    Call asPutUserActionLog("  企業CD    ：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  店舗CD    ：" & Session("wk_BrcCD"))
    Call asPutUserActionLog("  部門CD    ：" & vBumonCd)
End Sub



Sub asPutUserActionLog_Search_Start(ByVal vZumiKbn _
									, ByVal vDispCnt _
									, ByVal vSearchKbn _
									, ByVal vHBunruiCd _
									, ByVal vHaisouKbn _
									, ByVal vShiiresakiCd _
									, ByVal vDaibunruiCd _
									, ByVal vBaseDay)
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_Start
'*  機能概要    : 操作ログ出力(検索開始)
'*  引数        : vZumiKbn     ：検索区分(0:検索、2:発注済検索)
'*              : vDispCnt     ：表示件数
'*              : vSearchKbn   ：表示条件(0:全て、1:食材計算分のみ)
'*              : vHBunruiCd   ：発注分類
'*              : vHaisouKbn   ：配送区分(0:通常仕入先, 1:配送部門)
'*              : vShiiresakiCd：仕入先CD
'*              : vDaibunruiCd ：大分類CD
'*              : vBaseDay     ：基点日
'*  備考        : 
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    Select Case CStr(vZumiKbn)
		Case "2"
			Call asPutUserActionLog("計算値セット検索処理開始")
		Case "1"
			Call asPutUserActionLog("発注済検索処理開始")
		Case Else
			Call asPutUserActionLog("検索処理開始")
    End Select
    Call asPutUserActionLog("  表示件数：" & vDispCnt)
    If CStr(vSearchKbn) = "0" Then
		Call asPutUserActionLog("  表示条件：全て")
    Else
		Call asPutUserActionLog("  表示条件：食材計算分のみ")
    End If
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
    Call asPutUserActionLog("  基点日  ：" & vBaseDay)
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

Sub asPutUserActionLog_Update(ByVal vFoodCd, ByVal vNouhinDate, ByVal vSuuryou, ByVal vKingaku, ByVal vShinkiFlg)
'************************************************************************
'*  関数名      : asPutUserActionLog_Update
'*  機能概要    : 操作ログ出力(更新)
'*  引数        : vFoodCd    ：食材CD
'*              : vNouhinDate：納品日
'*              : vSuuryou   ：数量
'*              : vKingaku   ：金額
'*              : vShinkiFlg ：新規フラグ
'*  備考        : 
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    Dim xContent
    xContent = ""
    xContent = xContent & "  食材CD：" & Left(vFoodCd & Space(13), 13)
    xContent = xContent & "  納品日：" & vNouhinDate
    xContent = xContent & "  数量：" & vSuuryou
    xContent = xContent & "  金額：" & vKingaku
    If vShinkiFlg = True Then
        xContent = xContent & "  (新規)"
    End If
    Call asPutUserActionLog(xContent)
End Sub

Sub asPutUserActionLog_Update_End(ByVal vUpdateCount)
'************************************************************************
'*  関数名      : asPutUserActionLog_Update_End
'*  機能概要    : 操作ログ出力(更新終了)
'*  引数        : vUpdateCount：更新件数
'*  備考        : 
'*  更新履歴    : Rev 12.6.26 新規作成 by 鈴木
'************************************************************************
    Call asPutUserActionLog("  更新処理終了 [" & vUpdateCount & "件]")
End Sub

%>
