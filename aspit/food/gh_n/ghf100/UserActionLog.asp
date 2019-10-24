<%
'************************************************************************
'*  ファイル名	: UserActionLog.asp
'*  機能概要	: 操作ログ関連関数
'*  備考		: 発注コメント入力用
'*  更新履歴	: Rev 12.8.10 新規作成 by tamura
'************************************************************************

Sub asPutUserActionLog(ByVal vContent)
'************************************************************************
'*  関数名　　      : asPutUserActionLog
'*  機能概要　　　　: 操作ログ出力
'*  引数　　　　　　: vContent  :出力内容
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
    Call csPutUserActionLog("ghf100",vContent)
End Sub

Sub asPutUserActionLog_Start(ByVal vTenpoCd,ByVal vBumonCd,ByVal vShiireCd,ByVal vHaisoPtn,ByVal vNouhinKbn,ByVal vHattyuDay)
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Start
'*  機能概要　　　　: 操作ログ出力(画面起動)
'*  引数　　　　　　: vTenpoCd：店舗CD
'*      　　　　　　: vBumonCd：部門CD
'*      　　　　　　: vShiireCd：仕入先CD
'*      　　　　　　: vHaisoPtn：配送パターンCD
'*      　　　　　　: vNouhinKbn：当日ﾌﾗｸﾞ
'*      　　　　　　: vHattyuDay：発注想定日
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
    '操作ログ出力
    Call asPutUserActionLog("発注コメント入力画面表示")
    Call asPutUserActionLog("  企業CD：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  店舗CD：" & vTenpoCd)
    Call asPutUserActionLog("  部門CD：" & vBumonCd)
    Call asPutUserActionLog("  仕入先CD：" & vShiireCd)
    Call asPutUserActionLog("  配送パターンCD：" & vHaisoPtn)
    Call asPutUserActionLog("  当日ﾌﾗｸﾞ：" & vNouhinKbn)
    Call asPutUserActionLog("  発注想定日：" & vHattyuDay)
End Sub

Sub asPutUserActionLog_Search_Start(ByVal vselKensu,ByVal vHattyuDay,ByVal vhidBaseDay,ByVal vTenpoCd,ByVal vBumonCd,ByVal vKamokuCd)
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Search_Start
'*  機能概要　　　　: 操作ログ出力(検索開始)
'*      　　　　　　: vselKensu：表示件数
'*      　　　　　　: vHattyuDay：発注想定日
'*      　　　　　　: vhidBaseDay：基点日
'*      　　　　　　: vTenpoCd：店舗CD
'*      　　　　　　: vBumonCd：部門CD
'*      　　　　　　: vKamokuCd：科目CD
'*  備考　　　　　　: WK作成時
'*  更新履歴　　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
    Call asPutUserActionLog("検索処理開始")
    Call asPutUserActionLog("  表示条件：" & vselKensu)
    Call asPutUserActionLog("  発注想定日：" & vHattyuDay)
    Call asPutUserActionLog("  基点日：" & vhidBaseDay)
    Call asPutUserActionLog("  店舗CD：" & vTenpoCd)
    Call asPutUserActionLog("  部門CD：" & vBumonCd)
    Call asPutUserActionLog("  科目CD：" & vKamokuCd)
End Sub

Sub asPutUserActionLog_Search_End(ByVal vSearchCount)
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Search_End
'*  機能概要　　　　: 操作ログ出力(検索終了)
'*  引数　　　　　　: vSearchCount 検索レコード件数
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
    Call asPutUserActionLog("  検索処理終了 [" & vSearchCount & "件]")
End Sub

Sub asPutUserActionLog_Update_Start
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Update_Start
'*  機能概要　　　　: 操作ログ出力(更新開始)
'*  引数　　　　　　: なし
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
    Call asPutUserActionLog("更新処理開始")
End Sub

Sub asPutUserActionLog_Update(ByVal vHaisoPtn,ByVal vNouhinKbn,ByVal vNouhinbi,ByVal vComment,ByVal vShinkiFlg)
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Update
'*  機能概要　　　　: 操作ログ出力(更新)
'*  引数　　　　　　: vHaisoPtn：配送パターンCD
'*      　　　　　　: vNouhinKbn：当日ﾌﾗｸﾞ
'*      　　　　　　: vNouhinbi：納品日
'*      　　　　　　: vComment：発注コメント
'*      　　　　　　: vShinkiFlg：新規フラグ
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
    Dim xContent

    xContent = ""
    xContent = xContent & "  配送パターンCD：" & vHaisoPtn
    xContent = xContent & "  当日ﾌﾗｸﾞ：" & vNouhinKbn
    xContent = xContent & "  納品日：" & vNouhinbi
    xContent = xContent & "  発注コメント：" & vComment
    select case vShinkiFlg
		case 0:
			xContent = xContent & "  (新規)"
		case 1:
			xContent = xContent & "  (更新)"
		case else
			xContent = xContent & "  (削除)"
	end select

    Call asPutUserActionLog(xContent)
End Sub

Sub asPutUserActionLog_Update_End(ByVal vUpdateCount)
'************************************************************************
'*  関数名　　      : asPutUserActionLog_Update_End
'*  機能概要　　　　: 操作ログ出力(更新終了)
'*  引数　　　　　　: vUpdateCount：更新件数
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
    Call asPutUserActionLog("  更新処理終了 [" & vUpdateCount & "件]")
End Sub
%>
