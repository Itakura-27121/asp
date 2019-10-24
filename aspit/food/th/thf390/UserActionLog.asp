<%
'************************************************************************
'*  ファイル名  : UserActionLog.asp
'*  機能概要    : 操作ログ関連関数
'*  備考        :
'*  更新履歴  　: Rev 12.10.22  新規作成 by tamura
'************************************************************************

'-------------------------------------------------------------------------
' 発注ログ出力用関数
'-------------------------------------------------------------------------
Sub asPutUserActionLog_Update_Start
'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Start
'*  機能概要    : 操作ログ出力(更新開始)
'*  引数        : なし
'*  備考        : 
'*  更新履歴  　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
    Call asPutUserActionLog("更新処理開始")
End Sub
Sub asPutUserActionLog_Update(ByVal vNouhinDay, ByVal vShokuzaiCd, ByVal vSuuryou, ByVal vKingaku, ByVal vShinkiFlg)
'************************************************************************
'*  関数名      : asPutUserActionLog_Update
'*  機能概要    : 操作ログ出力(更新)
'*  引数        : vNouhinDay ：納品日
'*              : vShokuzaiCd：食材CD
'*              : vSuuryou   ：数量
'*              : vKingaku   ：金額
'*              : vShinkiFlg ：新規フラグ
'*  備考        : 
'*  更新履歴  　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
    Dim xContent
    xContent = ""
    xContent = xContent & "  納品日：" & vNouhinDay
    xContent = xContent & "  食材CD：" & Left(vShokuzaiCd & Space(13), 13)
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
'*  更新履歴  　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
    Call csPutUserActionLog(SESSION("PROCID"), "  更新処理終了 [" & vUpdateCount & "件]")
End Sub

Sub asPutUserActionLog(ByVal vContent)
'************************************************************************
'*  関数名      : asPutUserActionLog
'*  機能概要    : 操作ログ出力
'*  引数        : vContent  :出力内容
'*  備考        : 
'*  更新履歴  　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
    Call csPutUserActionLog(SESSION("PROCID"), vContent)
End Sub

Sub asPutUserActionLog_Search_Start(ByVal vhidZumi, ByVal vselKensu, ByVal vselTenpo, ByVal vselBumon, ByVal vselHBunrui, ByVal vselShiiresaki)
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
'*  更新履歴  　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
    If CStr(vhidZumi) = "0" Then
		Call asPutUserActionLog("予測結果表示")
	Else
		Call asPutUserActionLog("発注予測実行")
    End If
	Call asPutUserActionLog("  表示件数  ：" & vselKensu)
    Call asPutUserActionLog("  店舗CD    ：" & vselTenpo)
    Call asPutUserActionLog("  部門CD    ：" & vselBumon)
	If Left(vselHBunrui, 1) = "G" Then
		Call asPutUserActionLog("  発注分類  ：(業態)" & Right(vselHBunrui, Len(vselHBunrui)-1))
	Else
		Call asPutUserActionLog("  発注分類  ：" & vselHBunrui)
	End If
	Call asPutUserActionLog("  仕入先    ：" & vselShiiresaki)
End Sub

Sub asPutUserActionLog_Search_End(ByVal vSearchCount)
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_End
'*  機能概要    : 操作ログ出力(検索終了)
'*  引数        : なし
'*  備考        : 
'*  更新履歴  　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
    Call asPutUserActionLog("  検索処理終了 [" & vSearchCount & "件]")
End Sub

%>
