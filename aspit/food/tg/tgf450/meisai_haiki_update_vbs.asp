<!-- meisai_haiki_update_vbs.asp -->
<%
'************************************************************************
'*  モジュール名	: 廃棄入力共通関数
'*  機能概要		: 廃棄入力処理共通
'*  備考			:
'*  更新履歴		: Rev 13.10.7  新規作成 by 福岡
'*                　: 2014/05/08   Rev 14.5.8 半製品のG_食材廃棄F登録処理を修正 by 福岡
'*                　: 2014/05/21   Rev 14.5.21 レシピ展開DLLオブジェクト作成処理外出し by 福岡
'*					: Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*                  : Rev 16.5.24  NOLOCKヒント追加 by 高木
'*                  : Rev 21.1.22  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*                  : Rev 21.6.29 【保守対応】No.259 ロス管理対象外半製品の廃棄でレシピ展開されない不具合(help-6808) by 松尾
'************************************************************************
%>
<%
'**************************************************************
'インクルード
'**************************************************************
%>
<!--#INCLUDE FILE="../common/vbs_vbscript_sub.asp"-->
<%
'**************************************************************
'共通定数定義
'**************************************************************
'■■■ PG定義 ■■■
Const P_CON_PG_FILENM =  "meisai_haiki_update_vbs.asp"	'PGファイル名
'■■■ 戻り値 ■■■
Const P_CON_RET_TIMEOUT		= "timeout"		'タイムアウト
Const P_CON_RET_DATA_NONE   = "data_none"   '≪更新対象≫取得結果がデータ無し
Const P_CON_RET_ERR         = "err"         '食材ループ外（トランザクション外）にてエラー発生
Const P_CON_RET_ERR_FOOD    = "err_food"    '食材ループ内（トランザクション内）にてエラー発生
Const P_CON_RET_SUCCESS     = "success"     '正常終了

'■■■ 更新対象リスト ■■■
Const P_CON_UPDLIST_KIGYOCD = 0
Const P_CON_UPDLIST_TENPOCD = 1
Const P_CON_UPDLIST_BUMONCD = 2
Const P_CON_UPDLIST_HAIKIBI = 3
Const P_CON_UPDLIST_MENUKBN = 4
Const P_CON_UPDLIST_SYOKUCD = 5
Const P_CON_UPDLIST_MENU_CD = 6
Const P_CON_UPDLIST_DISP_NO = 7

'■■■ 廃棄対象リスト ■■■
Const P_CON_HAIKILIST_WORK_KIGYOCD =  0
Const P_CON_HAIKILIST_WORK_TENPOCD =  1
Const P_CON_HAIKILIST_WORK_BUMONCD =  2
Const P_CON_HAIKILIST_WORK_HAIKIBI =  3
Const P_CON_HAIKILIST_WORK_KEY__CD =  4
Const P_CON_HAIKILIST_WORK_RIYU_CD =  5
Const P_CON_HAIKILIST_WORK_HAIKISU =  6
Const P_CON_HAIKILIST_WORK_HAIKTAN =  7
Const P_CON_HAIKILIST_DATA_KIGYOCD =  8
Const P_CON_HAIKILIST_DATA_TENPOCD =  9
Const P_CON_HAIKILIST_DATA_BUMONCD = 10
Const P_CON_HAIKILIST_DATA_HAIKIBI = 11
Const P_CON_HAIKILIST_DATA_KEY__CD = 12
Const P_CON_HAIKILIST_DATA_RIYU_CD = 13
Const P_CON_HAIKILIST_DATA_HAIKISU = 14
Const P_CON_HAIKILIST_DATA_HAIKTAN = 15

'■■■ メニュー区分 ■■■
Const P_CON_MENUKBN_MENU =  0   'メニュー
Const P_CON_MENUKBN_HANS =  1   '半製品
Const P_CON_MENUKBN_SYOK =  2   '食材

'■■■ 年月 ■■■
Const P_CON_MONTH_THIS = 0  '当月
Const P_CON_MONTH_NEXT = 1  '翌月

'■■■ 処理 ■■■
Const P_CON_EXEC_CRE = 0  '新規登録
Const P_CON_EXEC_UPD = 1  '更新
Const P_CON_EXEC_DEL = 2  '削除
%>

<%
'**************************************************************
'共通変数定義
'**************************************************************
'■■■ データ件数と配列 ■■■
Dim apstrUpdateCnt	    '-- 更新対象リスト件数
Dim apstrUpdateList()	'-- 更新対象リスト配列

Dim apstrHaikiCnt	    '-- 廃棄対象リスト件数
Dim apstrHaikiList()	'-- 廃棄対象リスト配列

'■■■ ワーク作成情報 ■■■
Dim apstrSessionIdHaiki
Dim apstrCreateDateHaiki

'■■■ 更新情報 ■■■
Dim apstrLogonUserIdHaiki
Dim apstrUpdDate

'■■■ デバッグ ■■■
Dim apblnLogFlg

'■■■ 在庫・棚卸関連 ■■■
Dim apstrZaikoYM
Dim apstrHaikiYM
Dim apintMonthFlg
Dim apstrLastTanaDay
Dim apstrMonthLastTanaDay
Dim apstrMonthDateF
Dim apstrMonthDateT

'■■■ 廃棄対象リスト ■■■
Dim apintKigyoCd
Dim apintTenpoCd
Dim apintBumonCd
Dim apstrHaikibi
Dim apstrKeyCd
Dim apintRiyuCd
Dim aplngHaikisu
Dim aplngHaikiTan
Dim aplngHaikisuBefore
Dim aplngHaikiTanBefore

'■■■ 廃棄処理実行結果 ■■■
Dim apintResult_HaikiUpdate
%>

<%
Function afUpdateHaiki( ByVal vSessionId,   ByVal vCreateDate,  ByVal vHaikibi, _
                        ByVal vKessanDay,   ByVal vGetsudoFlg,  ByVal vShimeYM, _
                        ByVal vblnLogFlg)
'************************************************************************
'*  関数名　　: Function afUpdateHaiki() 
'*  機能概要　: 廃棄処理の実行
'*  引数　　　: vSessionId  ： セッションID
'*  引数　　　: vCreateDate ： 作成日時
'*            : vHaikibi    ： 廃棄日
'*            : vKessanDay  ： 決算日
'*            : vGetsudoFlg ： 月度フラグ
'*            : vShimeYM    ： 締年月(M_在庫ｺﾝﾄﾛｰﾙ)
'*            : vblnLogFlg  ： デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値　　: "data_none" ：≪更新対象≫取得結果がデータ無し
'*      　　　: "err"       ：食材ループ外（トランザクション外）にてエラー発生
'*      　　　: "err_food"  ：食材ループ内（トランザクション内）にてエラー発生
'*      　　　: "timeout"  ：タイムアウト発生
'*      　　　: "success"   ：正常終了
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*          　: 2014/05/21 Rev 14.5.21 レシピ展開DLLオブジェクト作成処理変更 by 福岡
'*			  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*            : Rev 21.1.22  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
	Dim xModuleNm
	
	Dim xIdx
	Dim xIdy
	
	Dim xErrFlg
	Dim xExecFlg
		
	Dim xZaikoSu
	Dim xZaikoKin
	
	Dim xHonbuTanka
	Dim xZaikoCnt
	
	Dim xblnZaikoShimeCheck '在庫締状況のチェックフラグ
	xblnZaikoShimeCheck = True
	Dim xstrZaikoShimeJyokyoYM
	Dim xstrZaikoShimeJyokyoStatus
	
	xModuleNm = "afUpdateHaiki(" & P_CON_PG_FILENM & ")"

    Call csCollectOperationLog("更新実行")
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 共通変数のセット
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    apstrLogonUserIdHaiki   = Trim(Session("LogonId"))
    apstrCreateDateHaiki    = vCreateDate
    apstrUpdDate            = cfSetDatetime()
    apblnLogFlg             = vblnLogFlg
    apstrSessionIdHaiki     = vSessionId   

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 在庫関連変数のセット
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    '在庫年月の設定
'    apstrZaikoYM = Format(Dateadd("m", +1, vShimeYM & "/01"),"yyyy/mm")
    apstrZaikoYM = vShimeYM

    '廃棄年月の設定
 	Call csGetGetudo(vHaikibi, vKessanDay, vGetsudoFlg, apstrHaikiYM)

    '当月・翌月の設定
 	If apstrHaikiYM = apstrZaikoYM Then
 	    apintMonthFlg = P_CON_MONTH_THIS
 	ElseIf apstrHaikiYM = Format(Dateadd("m", +1, apstrZaikoYM & "/01"),"yyyy/mm") Then
 	    apintMonthFlg = P_CON_MONTH_NEXT
 	Else
        afUpdateHaiki = P_CON_RET_ERR
        Exit Function 	
 	End If

    '処理対象期間の取得
 	Call csGetGetudoDate(apstrHaikiYM, vKessanDay, vGetsudoFlg, apstrMonthDateF, apstrMonthDateT)

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' ワークテーブルから≪更新対象≫の一覧を取得
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    If afGetUpdateList() = False Then
		afUpdateHaiki = apintResult_HaikiUpdate
        Exit Function
    End If

    ' ≪更新対象≫がない場合
    If apstrUpdateCnt = 0 Then
        afUpdateHaiki = P_CON_RET_DATA_NONE
        Exit Function
    End If
    
    xErrFlg = False

    ' ▼▼▼ 取得した≪更新対象≫毎にループ ここから ▼▼▼
    For xIdx = 0 To UBound(apstrUpdateList, 2)
		Do	'-- ループ制御（ループ中の次ループへをexit Doにて実装）
		
		'----------------------------------------------
		' 在庫締状況のチェック（トランザクション前） ※一度NGとなったら以降は全てNG
		'----------------------------------------------
		If xblnZaikoShimeCheck Then
			If afGetZaikoShimeJyokyo(xstrZaikoShimeJyokyoYM, xstrZaikoShimeJyokyoStatus) Then
				If (apstrZaikoShimeJyokyoYM <> xstrZaikoShimeJyokyoYM) Or (apstrZaikoShimeJyokyoStatus <> xstrZaikoShimeJyokyoStatus) Then
					Call csOutputLogTxt(err.number, "afUpdateHaiki(meisai_haiki_update.asp):在庫締状況変動のため以降の処理を全てNGとする", "Error", "tgf450")
					xblnZaikoShimeCheck = False
				End If
			Else
				Call csOutputLogTxt(err.number, "afUpdateHaiki(meisai_haiki_update.asp):在庫締状況取得エラー", "Error", "tgf450")
				xblnZaikoShimeCheck = False
			End If
		End If
		If Not xblnZaikoShimeCheck Then
			xErrFlg = True
			Exit Do
		End If
		
		
		'◆◆◆トランザクション開始
		objConn.BeginTrans

        Select Case CLng(apstrUpdateList(P_CON_UPDLIST_MENUKBN, xIdx))
        ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
        '≪更新対象≫が"食材"の場合
        ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
        Case P_CON_MENUKBN_SYOK    
            'ワークテーブルとG_食材廃棄Fから≪廃棄一覧≫を取得する
            If afGetHaikiList(  P_CON_MENUKBN_SYOK,                             _
                                apstrUpdateList(P_CON_UPDLIST_DISP_NO, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_KIGYOCD, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_TENPOCD, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_BUMONCD, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_HAIKIBI, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_SYOKUCD, xIdx)) = False Then
    	    	'-- ロールバック
	    	    objConn.RollbackTrans
                xErrFlg = True
	    	    Exit Do	
            End If

            ' データなしの場合
            If apstrHaikiCnt = 0 Then
    	    	'-- ロールバック
	    	    objConn.RollbackTrans
                Exit Do	
            End If
            
            For xIdy = 0 To UBound(apstrHaikiList, 2)
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                ' G_食材廃棄Fの新規登録・更新・削除処理判断
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                
                ' 実行フラグ(登録・更新・削除)をセット
                xExecFlg = afSetExecFlg(apstrHaikiList(P_CON_HAIKILIST_WORK_KIGYOCD, xIdy), apstrHaikiList(P_CON_HAIKILIST_DATA_KIGYOCD, xIdy))
                
                ' 実行処理(登録・更新・削除)に応じて処理に必要なパラメータを変数にセット
                Call asSetParameter(xExecFlg, xIdy)

                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                ' G_食材廃棄Fの新規登録・更新・削除処理
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                Select Case xExecFlg
                Case P_CON_EXEC_UPD
                    '食材廃棄『更新』処理
                    If afUpdateSyokuzaiHaikiF() = False Then
            	    	'-- ロールバック
	            	    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                Case P_CON_EXEC_CRE
                    '食材廃棄『新規登録』処理
                    If afCreateSyokuzaiHaikiF() = False Then
            	    	'-- ロールバック
	            	    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                Case P_CON_EXEC_DEL
                    '食材廃棄『削除』処理
                    If afDeleteSyokuzaiHaikiF(P_CON_MENUKBN_SYOK, 1) = False Then
            	    	'-- ロールバック
	            	    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                End Select
                
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                ' G_在庫Fの新規登録・更新・削除処理
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□                
                'G_在庫F存在チェック
                If cfChkZaikoF_Param(apintKigyoCd, apintTenpoCd, apintBumonCd, apstrKeyCd, xZaikoCnt, apblnLogFlg) = False Then
            		'-- ロールバック
	                objConn.RollbackTrans
                    xErrFlg = True
	    	        Exit Do	
                End If
                
                'G_在庫Fが存在しない場合
                If xZaikoCnt = 0 Then
                    '本部単価の取得
                    If afGetHonbuTanka(xHonbuTanka) = False Then
            		    '-- ロールバック
	                    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                    'G_在庫Fの登録
                    If afCreateZaikoF(xHonbuTanka) = False Then
            		    '-- ロールバック
	                    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                '在庫ファイルが存在する場合
                Else
                    '最新棚卸日の取得
                     If cfGetLastTanaDay(apintKigyoCd, apintTenpoCd, apintBumonCd, apstrKeyCd, apstrLastTanaDay, apblnLogFlg) = False Then
            		    '-- ロールバック
	                    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                   
                    '処理対象月最新棚卸日の取得
                      If cfGetMonthLastTanaDay(apintKigyoCd, apintTenpoCd, apintBumonCd, apstrKeyCd, apstrMonthDateF, apstrMonthDateT, apstrMonthLastTanaDay, apblnLogFlg) = False Then
            		    '-- ロールバック
	                    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                    
                      'G_在庫Fの更新
                    If afUpdateZaikoF(xExecFlg) = False Then
            		    '-- ロールバック
	                    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                End If
            Next

        ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
        '≪更新対象≫が"半製品"の場合
        ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
        Case P_CON_MENUKBN_HANS
             'ワークテーブルとG_ﾒﾆｭｰ廃棄Fから≪廃棄一覧≫を取得する
            If afGetHaikiList(  P_CON_MENUKBN_HANS,                             _
                                apstrUpdateList(P_CON_UPDLIST_DISP_NO, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_KIGYOCD, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_TENPOCD, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_BUMONCD, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_HAIKIBI, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_SYOKUCD, xIdx)) = False Then
    	    	'-- ロールバック
	    	    objConn.RollbackTrans
                xErrFlg = True
	    	    Exit Do	
            End If

            ' データなしの場合
            If apstrHaikiCnt = 0 Then
    	    	'-- ロールバック
	    	    objConn.RollbackTrans
                Exit Do	
            End If

            For xIdy = 0 To UBound(apstrHaikiList, 2)
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                ' G_ﾒﾆｭｰ廃棄Fの新規登録・更新・削除処理判断
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

                xExecFlg = afSetExecFlg(apstrHaikiList(P_CON_HAIKILIST_WORK_KIGYOCD, xIdy), apstrHaikiList(P_CON_HAIKILIST_DATA_KIGYOCD, xIdy))
                
                ' 実行処理(登録・更新・削除)に応じて処理に必要なパラメータを変数にセット
                Call asSetParameter(xExecFlg, xIdy)

                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                ' G_ﾒﾆｭｰ廃棄Fの新規登録・更新・削除処理
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                Select Case xExecFlg
                Case P_CON_EXEC_UPD
                    'ﾒﾆｭｰ廃棄『更新』処理
                    If afUpdateExecMenuHaiki(P_CON_MENUKBN_HANS) = False Then
            	    	'-- ロールバック
	            	    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                Case P_CON_EXEC_CRE
                    'ﾒﾆｭｰ廃棄『新規登録』処理
                    If afCreateExecMenuHaiki(P_CON_MENUKBN_HANS) = False Then
            	    	'-- ロールバック
	            	    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                Case P_CON_EXEC_DEL
                    'ﾒﾆｭｰ廃棄『削除』処理
                    If afDeleteExecMenuHaiki(P_CON_MENUKBN_HANS) = False Then
            	    	'-- ロールバック
	            	    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                End Select
            Next
      
        ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
        '≪更新対象≫が"ﾒﾆｭｰ"の場合
        ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
        Case P_CON_MENUKBN_MENU
             'ワークテーブルとG_ﾒﾆｭｰ廃棄Fから≪廃棄一覧≫を取得する
            If afGetHaikiList(  P_CON_MENUKBN_MENU,                             _
                                apstrUpdateList(P_CON_UPDLIST_DISP_NO, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_KIGYOCD, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_TENPOCD, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_BUMONCD, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_HAIKIBI, xIdx),   _
                                apstrUpdateList(P_CON_UPDLIST_MENU_CD, xIdx)) = False Then
    	    	'-- ロールバック
	    	    objConn.RollbackTrans
                xErrFlg = True
	    	    Exit Do	
            End If


            ' データなしの場合
            If apstrHaikiCnt = 0 Then
    	    	'-- ロールバック
	    	    objConn.RollbackTrans
                Exit Do	
            End If

            For xIdy = 0 To UBound(apstrHaikiList, 2)
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                ' G_ﾒﾆｭｰ廃棄Fの新規登録・更新・削除処理判断
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□

                xExecFlg = afSetExecFlg(apstrHaikiList(P_CON_HAIKILIST_WORK_KIGYOCD, xIdy), apstrHaikiList(P_CON_HAIKILIST_DATA_KIGYOCD, xIdy))
                
                ' 実行処理(登録・更新・削除)に応じて処理に必要なパラメータを変数にセット
                Call asSetParameter(xExecFlg, xIdy)

                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                ' G_ﾒﾆｭｰ廃棄Fの新規登録・更新・削除処理
                ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
                Select Case xExecFlg
                Case P_CON_EXEC_UPD
                    'ﾒﾆｭｰ廃棄『更新』処理
                    If afUpdateExecMenuHaiki(P_CON_MENUKBN_MENU) = False Then
            	    	'-- ロールバック
	            	    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                Case P_CON_EXEC_CRE
                    'ﾒﾆｭｰ廃棄『新規登録』処理
                    If afCreateExecMenuHaiki(P_CON_MENUKBN_MENU) = False Then
            	    	'-- ロールバック
	            	    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                Case P_CON_EXEC_DEL
                    'ﾒﾆｭｰ廃棄『削除』処理
                    If afDeleteExecMenuHaiki(P_CON_MENUKBN_MENU) = False Then
            	    	'-- ロールバック
	            	    objConn.RollbackTrans
                        xErrFlg = True
	    	            Exit Do	
                    End If
                End Select
            Next
        End Select
		
		'----------------------------------------------
		' 在庫締状況のチェック（コミット前） ※一度NGとなったら以降は全てNG
		'----------------------------------------------
		If xblnZaikoShimeCheck Then
			If afGetZaikoShimeJyokyo(xstrZaikoShimeJyokyoYM, xstrZaikoShimeJyokyoStatus) Then
				If (apstrZaikoShimeJyokyoYM <> xstrZaikoShimeJyokyoYM) Or (apstrZaikoShimeJyokyoStatus <> xstrZaikoShimeJyokyoStatus) Then
					Call csOutputLogTxt(err.number, "afUpdateHaiki(meisai_haiki_update.asp):在庫締状況変動のため以降の処理を全てNGとする", "Error", "tgf450")
					xblnZaikoShimeCheck = False
				End If
			Else
				Call csOutputLogTxt(err.number, "afUpdateHaiki(meisai_haiki_update.asp):在庫締状況取得エラー", "Error", "tgf450")
				xblnZaikoShimeCheck = False
			End If
		End If
		If Not xblnZaikoShimeCheck Then
			'-- ロールバックして次ループへ
			objConn.RollbackTrans
			xErrFlg = True
			Exit Do
		End If
		
       '◆◆◆トランザクション終了（コミット）
    	'-- コミット
	    objConn.CommitTrans
 
		Loop Until 1
    Next
    ' ▲▲▲ 取得した≪更新対象≫毎にループ ここまで ▲▲▲

' Add -S- Rev 14.5.21
    Call csDisposeObjRecipeDll  'レシピ展開DLLオブジェクトの解放
' Add -E- Rev 14.5.21

    If xErrFlg = False Then
        '正常終了
	    afUpdateHaiki = P_CON_RET_SUCCESS
	Else
        '食材ループ内（トランザクション内）にてエラーが発生
	    afUpdateHaiki = P_CON_RET_ERR_FOOD
	End If
	
End Function
%>

<%
Function afGetUpdateList()
'************************************************************************
'*  関数名　　: Function afGetUpdateList() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルから≪更新対象≫の一覧を取得
'*  引数　　　: なし
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07   Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*            : Rev 16.5.24  NOLOCKヒント追加 by 高木
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    afGetUpdateList = False

	xModuleNm = "afGetUpdateList(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

    ' ワークテーブルから≪更新対象≫の一覧を取得
 	xSql = ""
    xSql = xSql & "SELECT DISTINCT "
    xSql = xSql & "       企業CD "
    xSql = xSql & "     , 店舗CD "
    xSql = xSql & "     , 部門CD "
    xSql = xSql & "     , 廃棄日 "
    xSql = xSql & "     , メニュー区分 "
    xSql = xSql & "     , 企業食材CD "
    xSql = xSql & "     , メニューCD "
    xSql = xSql & "     , 表示順 "
    xSql = xSql & "  FROM WTG_廃棄入力 WITH(NOLOCK)"
    xSql = xSql & " WHERE 作成日時 = ? "
    xSql = xSql & "   AND AspitID  = ? "
    xSql = xSql & "   AND (更新前廃棄理由CD <> 廃棄理由CD "
    xSql = xSql & "    OR  更新前廃棄数量   <> 廃棄数量) "
	Call xParameterList.AddVarchar(apstrCreateDateHaiki, 19)    '-- 作成日時 …Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      '-- AspitID …Nvarchar(60)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apstrUpdateCnt, apstrUpdateList, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apintResult_HaikiUpdate = cfIIf(cfSystemRetryPossible(xResultCode), P_CON_RET_TIMEOUT, P_CON_RET_ERR)
		Set xParameterList = Nothing
		Exit Function
    End Select

  	Set xParameterList = Nothing

    '正常終了
    afGetUpdateList = True	
	
End Function
%>

<%
Function afGetHaikiList(ByVal vExeKbn,  ByVal vDispNo,  ByVal vKigyoCd, _
                        ByVal vTenpoCd, ByVal vBumonCd, ByVal vHaikibi, _
                        ByVal vKeyCd)
'************************************************************************
'*  関数名　　: Function afGetHaikiList() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブルとG_食材廃棄F、またはG_ﾒﾆｭｰ廃棄Fから≪廃棄一覧≫を取得
'*  引数　　　: vExeKbn     ： 実行区分
'*            : vDispNo     ： 表示順
'*            : vKigyoCd    ： 企業CD
'*            : vTenpoCd    ： 店舗CD
'*            : vBumonCd    ： 部門CD
'*            : vHaikibi    ： 廃棄日
'*            : vKeyCd      ： 企業食材CD/ﾒﾆｭｰCD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07   Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*            : Rev 16.5.24  NOLOCKヒント追加 by 高木
'*            : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	Dim xResultCode
    Dim xDataKeyCdNm
    Dim xWorkKeyCdNm
    
    afGetHaikiList = False

	xModuleNm = "afGetHaikiList(" & P_CON_PG_FILENM & ")"
	
	Select Case vExeKbn
	Case P_CON_MENUKBN_SYOK
	    xDataKeyCdNm = "企業食材CD"
	    xWorkKeyCdNm = "企業食材CD"
	Case P_CON_MENUKBN_HANS
	    xDataKeyCdNm = "ﾒﾆｭｰCD"
	    xWorkKeyCdNm = "企業食材CD"
	Case P_CON_MENUKBN_MENU
	    xDataKeyCdNm = "ﾒﾆｭｰCD"
	    xWorkKeyCdNm = "ﾒﾆｭｰCD"
	End Select

	Set xParameterList = New ParameterList

    ' ワークテーブルから≪更新対象≫の一覧を取得
 	xSql = ""
    xSql = xSql & "SELECT * "
    xSql = xSql & "FROM ( "
    xSql = xSql & "SELECT 企業CD "
    xSql = xSql & "     , 店舗CD "
    xSql = xSql & "     , 部門CD "
    xSql = xSql & "     , 廃棄日 "
    xSql = xSql & "     , " & xWorkKeyCdNm & " "
    xSql = xSql & "     , 廃棄理由CD "
    xSql = xSql & "     , SUM(廃棄数量) AS 廃棄数量 "
	If vExeKbn = P_CON_MENUKBN_SYOK Then
        xSql = xSql & "     , 廃棄単価 "
	Else
        xSql = xSql & "     , 0 廃棄単価 "
    End If
    xSql = xSql & "  FROM WTG_廃棄入力 WITH(NOLOCK)"
    xSql = xSql & " WHERE 作成日時   = ? "
    xSql = xSql & "   AND AspitID    = ? "
    xSql = xSql & "   AND 廃棄理由CD <> 0 "
    xSql = xSql & "   AND 表示順      = ? "
    xSql = xSql & " GROUP BY 企業CD "
    xSql = xSql & "        , 店舗CD "
    xSql = xSql & "        , 部門CD "
    xSql = xSql & "        , 廃棄日 "
    xSql = xSql & "        , " & xWorkKeyCdNm & " "
    xSql = xSql & "        , 廃棄理由CD "
    xSql = xSql &  "       , 廃棄単価 "
    xSql = xSql & ") TBL_WORK "
	Call xParameterList.AddVarchar(apstrCreateDateHaiki, 19)    '-- 作成日時 …Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      '-- AspitID …Nvarchar(60)
	Call xParameterList.AddNumeric(vDispNo, 4, 0)	            '-- 表示順…Numeric(4, 0)
    xSql = xSql & "FULL JOIN ( "
    xSql = xSql & "SELECT 企業CD "
    xSql = xSql & "     , 店舗CD "
    xSql = xSql & "     , 部門CD "
    xSql = xSql & "     , 廃棄日 "
    xSql = xSql & "     , " & xDataKeyCdNm & " "
    xSql = xSql & "     , 廃棄理由CD "
    xSql = xSql & "     , 廃棄数量 "
	If vExeKbn = P_CON_MENUKBN_SYOK Then
        xSql = xSql &  "    , 廃棄単価 "
		xSql = xSql & "  FROM  G_食材廃棄F WITH(NOLOCK)"
	Else
        xSql = xSql & "     , 0 廃棄単価 "
		xSql = xSql & "  FROM  G_ﾒﾆｭｰ廃棄F WITH(NOLOCK)"
    End If
    
    xSql = xSql & " WHERE 企業CD     = ? "
    xSql = xSql & "   AND 店舗CD     = ? "
    xSql = xSql & "   AND 部門CD     = ? "
    xSql = xSql & "   AND 廃棄日     = ? "
    xSql = xSql & "   AND " & xDataKeyCdNm & " = ? "
	Select Case vExeKbn
	Case P_CON_MENUKBN_SYOK
        xSql = xSql & "   AND 廃棄区分   = 1 "
        xSql = xSql & "   AND ﾒﾆｭｰ区分   = 2 "
	Case P_CON_MENUKBN_HANS
        xSql = xSql & "   AND ﾒﾆｭｰ区分   = 1 "	
	Case P_CON_MENUKBN_MENU
        xSql = xSql & "   AND ﾒﾆｭｰ区分   = 0 "	
    End Select
    xSql = xSql & ") TBL_DATA "
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)	    '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vTenpoCd, 4, 0)	    '-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vBumonCd, 4, 0)	    '-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vHaikibi, 10)	    '-- 廃棄日…Varchar(10)
	Call xParameterList.AddVarchar(vKeyCd, 20)	        '-- 企業食材CD/ﾒﾆｭｰCD…Varchar(20)
    xSql = xSql & "    ON TBL_WORK.企業CD           = TBL_DATA.企業CD "
    xSql = xSql & "   AND TBL_WORK.店舗CD           = TBL_DATA.店舗CD "
    xSql = xSql & "   AND TBL_WORK.部門CD           = TBL_DATA.部門CD "
    xSql = xSql & "   AND TBL_WORK.廃棄日           = TBL_DATA.廃棄日 "
    xSql = xSql & "   AND TBL_WORK." & xWorkKeyCdNm & " = TBL_DATA." & xDataKeyCdNm & " "
    xSql = xSql & "   AND TBL_WORK.廃棄理由CD       = TBL_DATA.廃棄理由CD "
    xSql = xSql & " WHERE IsNull(TBL_WORK.廃棄数量, 0) <> IsNull(TBL_DATA.廃棄数量, 0) "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apstrHaikiCnt, apstrHaikiList, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		Exit Function
    End Select	

  	Set xParameterList = Nothing

    '正常終了
    afGetHaikiList = True	
	
End Function
%>

<%
Function afCreateSyokuzaiHaikiF()
'************************************************************************
'*  関数名　　: Function afCreateSyokuzaiHaikiF() 
'*  版数　　　: 001
'*  機能概要　: G_食材廃棄Fを登録する
'*  引数　　　: なし
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	Dim xResultCode
	Dim xRecCnt

    afCreateSyokuzaiHaikiF = False

	xModuleNm = "afCreateSyokuzaiHaikiF(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

    ' G_食材廃棄Fを登録
 	xSql = ""
    xSql = xSql & "INSERT INTO G_食材廃棄F( "
    xSql = xSql & "  企業CD "
    xSql = xSql & ", 店舗CD "
    xSql = xSql & ", 部門CD "
    xSql = xSql & ", 廃棄日 "
    xSql = xSql & ", 廃棄区分 "
    xSql = xSql & ", ﾒﾆｭｰ区分 "
    xSql = xSql & ", ﾒﾆｭｰCD "
    xSql = xSql & ", 企業食材CD "
    xSql = xSql & ", 廃棄理由CD "
    xSql = xSql & ", 廃棄数量 "
    xSql = xSql & ", 廃棄金額 "
    xSql = xSql & ", 廃棄単価 "
    xSql = xSql & ", ﾕｰｻﾞID "
    xSql = xSql & ", 更新日付 "
    xSql = xSql & ")VALUES( "
    xSql = xSql & "  ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ROUND(? * ?, 0) "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ") "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)	                '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	                '-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	                '-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrHaikibi, 10)	                '-- 廃棄日…Varchar(10)
	Call xParameterList.AddNumeric(1, 1, 0)	                            '-- 廃棄区分…Numeric(1, 0)
	Call xParameterList.AddNumeric(2, 1, 0)	                            '-- ﾒﾆｭｰ区分…Numeric(1, 0)
	Call xParameterList.AddVarchar("0", 20)	                            '-- ﾒﾆｭｰCD…Varchar(20)
	Call xParameterList.AddVarchar(apstrKeyCd, 13)	                    '-- 企業食材CD…Varchar(13)
	Call xParameterList.AddNumeric(apintRiyuCd, 2, 0)	                '-- 廃棄理由CD…Numeric(2, 0)
	Call xParameterList.AddMoney(aplngHaikisu)	                        '-- 廃棄数量…Money
	Call xParameterList.AddMoney(aplngHaikisu)	                        '-- 廃棄数量…Money
	Call xParameterList.AddMoney(aplngHaikiTan)	                        '-- 廃棄単価…Money
	Call xParameterList.AddMoney(aplngHaikiTan)	                        '-- 廃棄単価…Money
	Call xParameterList.AddVarchar(apstrLogonUserIdHaiki, 8)	        '-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrUpdDate, 19)	                '-- 更新日付…Varchar(19)
	
	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

  	Set xParameterList = Nothing

    '正常終了
    afCreateSyokuzaiHaikiF = True	
	
End Function
%>

<%
Function afUpdateSyokuzaiHaikiF()
'************************************************************************
'*  関数名　　: Function afUpdateSyokuzaiHaikiF() 
'*  版数　　　: 001
'*  機能概要　: G_食材廃棄Fを更新する
'*  引数　　　: なし
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode	
	Dim xRecCnt

    afUpdateSyokuzaiHaikiF = False

	xModuleNm = "afUpdateSyokuzaiHaikiF(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

    ' G_食材廃棄Fを更新
 	xSql = ""
    xSql = xSql & "UPDATE G_食材廃棄F "
    xSql = xSql & "   SET 廃棄数量 = ? "
    xSql = xSql & "     , 廃棄金額 = ROUND(廃棄単価 * ?, 0) "
    xSql = xSql & "     , ﾕｰｻﾞID   = ? "
    xSql = xSql & "     , 更新日付 = ? "
	Call xParameterList.AddMoney(aplngHaikisu)	                        '-- 廃棄数量…Money
	Call xParameterList.AddMoney(aplngHaikisu)	                        '-- 廃棄数量…Money
	Call xParameterList.AddVarchar(apstrLogonUserIdHaiki, 8)	        '-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrUpdDate, 19)	                '-- 更新日付…Varchar(19)
    xSql = xSql & " WHERE 企業CD     = ? "
    xSql = xSql & "   AND 店舗CD     = ? "
    xSql = xSql &  "  AND 部門CD     = ? "
    xSql = xSql & "   AND 廃棄日     = ? "
    xSql = xSql & "   AND 廃棄区分   = ? "
    xSql = xSql & "   AND ﾒﾆｭｰ区分   = ? "
    xSql = xSql & "   AND ﾒﾆｭｰCD     = ? "
    xSql = xSql & "   AND 企業食材CD = ? "
    xSql = xSql & "   AND 廃棄理由CD = ? "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)	                '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	                '-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	                '-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrHaikibi, 10)	                '-- 廃棄日…Varchar(10)
	Call xParameterList.AddNumeric(1, 1, 0)	                            '-- 廃棄区分…Numeric(1, 0)
	Call xParameterList.AddNumeric(2, 1, 0)	                            '-- ﾒﾆｭｰ区分…Numeric(1, 0)
	Call xParameterList.AddVarchar("0", 20)	                            '-- ﾒﾆｭｰCD…Varchar(20)
	Call xParameterList.AddVarchar(apstrKeyCd, 13)	                    '-- 企業食材CD…Varchar(13)
	Call xParameterList.AddNumeric(apintRiyuCd, 2, 0)	                '-- 廃棄理由CD…Numeric(2, 0)
	
	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

  	Set xParameterList = Nothing

    '正常終了
    afUpdateSyokuzaiHaikiF = True	
	
End Function
%>


<%
Function afDeleteSyokuzaiHaikiF(ByVal vMenuKbn, ByVal vHaikiKbn)
'************************************************************************
'*  関数名　　: Function afDeleteSyokuzaiHaikiF() 
'*  版数　　　: 001
'*  機能概要　: G_食材廃棄Fを削除する
'*  引数　　　: vMenuKbn  : メニュー区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	Dim xResultCode
	Dim xRecCnt

    Dim xHaikiKbn
    
    afDeleteSyokuzaiHaikiF = False

	xModuleNm = "afDeleteSyokuzaiHaikiF(" & P_CON_PG_FILENM & ")"
    
	Set xParameterList = New ParameterList

    ' G_食材廃棄Fを削除
 	xSql = ""
    xSql = xSql & "DELETE FROM G_食材廃棄F "
    xSql = xSql & " WHERE 企業CD     = ? "
    xSql = xSql & "   AND 店舗CD     = ? "
    xSql = xSql & "   AND 部門CD     = ? "
    xSql = xSql & "   AND 廃棄日     = ? "
    xSql = xSql & "   AND 廃棄区分   = ? "
    xSql = xSql & "   AND ﾒﾆｭｰ区分   = ? "
    xSql = xSql & "   AND ﾒﾆｭｰCD     = ? "
    xSql = xSql & "   AND 廃棄理由CD = ? "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)  '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrHaikibi, 10)	'-- 廃棄日…Varchar(10)
	Call xParameterList.AddNumeric(vHaikiKbn, 1, 0)	    '-- 廃棄区分…Numeric(1, 0)
	Call xParameterList.AddNumeric(vMenuKbn, 1, 0)	    '-- ﾒﾆｭｰ区分…Numeric(1, 0)
    If vMenuKbn = P_CON_MENUKBN_SYOK Then
    	Call xParameterList.AddVarchar("0", 20)	        '-- ﾒﾆｭｰCD…Varchar(20)
	Else
    	Call xParameterList.AddVarchar(apstrKeyCd, 20)  '-- ﾒﾆｭｰCD…Varchar(20)
	End If
	Call xParameterList.AddNumeric(apintRiyuCd, 2, 0)	'-- 廃棄理由CD…Numeric(2, 0)
    If vMenuKbn = P_CON_MENUKBN_SYOK Then
        xSql = xSql & "   AND 企業食材CD = ? "
    	Call xParameterList.AddVarchar(apstrKeyCd, 13)  '-- 企業食材CD…Varchar(13)
    End If
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If 

  	Set xParameterList = Nothing

    '正常終了
    afDeleteSyokuzaiHaikiF = True	
	
End Function
%>

<%
Function afCreateZaikoF(ByVal vHonbuTan)
'************************************************************************
'*  関数名　　: Function afCreateZaikoF() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fを登録する
'*  引数　　　: vHonbuTan   ： 本部単価
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	Dim xResultCode
	Dim xRecCnt

    afCreateZaikoF = False

	xModuleNm = "afCreateZaikoF(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

    ' G_食材廃棄Fを登録
 	xSql = ""
    xSql = xSql & "INSERT INTO G_在庫F( "
    xSql = xSql & "  企業CD "
    xSql = xSql & ", 店舗CD "
    xSql = xSql & ", 部門CD "
    xSql = xSql & ", 企業食材CD "
    xSql = xSql & ", 年月 "
    xSql = xSql & ", 現在庫数 "
    xSql = xSql & ", 現在庫金額 "
    xSql = xSql & ", 現移動平均単価 "
    If apintMonthFlg = P_CON_MONTH_THIS Then
        xSql = xSql & ", 当月食材廃棄数 "
        xSql = xSql & ", 当月食材廃棄金額 "
    Else
        xSql = xSql & ", 翌月食材廃棄数 "
        xSql = xSql & ", 翌月食材廃棄金額 "
    End If
    xSql = xSql & ", 当月末最終仕入単価 "
    xSql = xSql & ", 当月末本部最終仕入単価 "
    xSql = xSql & ", 翌月末最終仕入単価 "
    xSql = xSql & ", 翌月末本部最終仕入単価 "
    xSql = xSql & ", ﾕｰｻﾞID "
    xSql = xSql & ", 更新日付 "
    xSql = xSql & ")VALUES( "
    xSql = xSql & "  ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ROUND(? * ? * -1, 0) "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ROUND(? * ?, 0) "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ") "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)	                '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	                '-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	                '-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrKeyCd, 13)	                    '-- 企業食材CD…Varchar(13)
	Call xParameterList.AddVarchar(apstrZaikoYM, 7)	                    '-- 年月…Varchar(7)
	Call xParameterList.AddMoney(aplngHaikisu*-1)	                    '-- 現在庫数…Money
	Call xParameterList.AddMoney(aplngHaikisu)	                        '-- 廃棄数…Money
	Call xParameterList.AddMoney(aplngHaikiTan)	                        '-- 廃棄単価…Money
	Call xParameterList.AddMoney(aplngHaikiTan)	                        '-- 現移動平均単価…Money
	Call xParameterList.AddMoney(aplngHaikisu)	                        '-- (当月/翌月)食材廃棄数…Money
	Call xParameterList.AddMoney(aplngHaikisu)	                        '-- 廃棄数…Money
	Call xParameterList.AddMoney(aplngHaikiTan)	                        '-- 廃棄単価…Money
	Call xParameterList.AddMoney(aplngHaikiTan)	                        '-- 当月末最終仕入単価…Money
	Call xParameterList.AddMoney(vHonbuTan)	                            '-- 当月末本部最終仕入単価…Money
	Call xParameterList.AddMoney(aplngHaikiTan)	                        '-- 翌月末最終仕入単価…Money
	Call xParameterList.AddMoney(vHonbuTan)	                            '-- 翌月末本部最終仕入単価…Money
	Call xParameterList.AddVarchar(apstrLogonUserIdHaiki, 8)	        '-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrUpdDate, 19)	                '-- 更新日付…Varchar(19)
	
	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

  	Set xParameterList = Nothing

    '正常終了
    afCreateZaikoF = True	
	
End Function
%>

<%
Function afUpdateZaikoF(ByVal vExecFlg)
'************************************************************************
'*  関数名　　: Function afUpdateZaikoF() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fを更新する
'*  引数　　　: vExecFlg        ： 実行フラグ
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xRecCnt
	
	Dim xSabunSu
	Dim xSabunKin

    afUpdateZaikoF = False

	xModuleNm = "afUpdateZaikoF(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList
    
    ' G_在庫Fを更新
 	xSql = ""
    xSql = xSql & "UPDATE G_在庫F "
    xSql = xSql & "SET "
    If apintMonthFlg = P_CON_MONTH_THIS Then
        ' 差分数・差分金額のセット
        Call asMakeSqlSabun(vExecFlg, xSabunSu, xSabunKin, xParameterList)

        xSql = xSql & "  当月食材廃棄数   = 当月食材廃棄数   + " &  xSabunSu
        xSql = xSql & ", 当月食材廃棄金額 = 当月食材廃棄金額 + " &  xSabunKin
    Else
        ' 差分数・差分金額のセット
        Call asMakeSqlSabun(vExecFlg, xSabunSu, xSabunKin, xParameterList)

        xSql = xSql & "  翌月食材廃棄数   = 翌月食材廃棄数   + " &  xSabunSu
        xSql = xSql & ", 翌月食材廃棄金額 = 翌月食材廃棄金額 + " &  xSabunKin
    End If
    If apstrHaikibi > apstrLastTanaDay Then
        ' 差分数・差分金額のセット
        Call asMakeSqlSabun(vExecFlg, xSabunSu, xSabunKin, xParameterList)

        xSql = xSql & ", 現在庫数   = 現在庫数   - " &  xSabunSu
        xSql = xSql & ", 現在庫金額 = 現在庫金額 - " &  xSabunKin
    End If
    If apintMonthFlg = P_CON_MONTH_THIS And apstrHaikibi <= apstrMonthLastTanaDay Then
        ' 差分数・差分金額のセット
        Call asMakeSqlSabun(vExecFlg, xSabunSu, xSabunKin, xParameterList)

        xSql = xSql & ", 当月棚卸出庫数   = 当月棚卸出庫数   - " &  xSabunSu
        xSql = xSql & ", 当月棚卸出庫金額 = 当月棚卸出庫金額 - " &  xSabunKin
    End if
    If (apstrHaikibi <= apstrLastTanaDay) And (apintMonthFlg = P_CON_MONTH_NEXT Or (apstrMonthLastTanaDay = "0000/00/00" And apintMonthFlg = P_CON_MONTH_THIS)) Then
        ' 差分数・差分金額のセット
        Call asMakeSqlSabun(vExecFlg, xSabunSu, xSabunKin, xParameterList)

        xSql = xSql & ", 翌月棚卸出庫数   = 翌月棚卸出庫数   - " &  xSabunSu
        xSql = xSql & ", 翌月棚卸出庫金額 = 翌月棚卸出庫金額 - " &  xSabunKin
    End If
    xSql = xSql & ", ﾕｰｻﾞID   = ?  "
    xSql = xSql & ", 更新日付 = ?  "
	Call xParameterList.AddVarchar(apstrLogonUserIdHaiki, 8)    '-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrUpdDate, 19)            '-- 更新日付…Varchar(19)
    xSql = xSql & "WHERE 企業CD     = ? "
    xSql = xSql & "  AND 店舗CD     = ? "
    xSql = xSql & "  AND 部門CD     = ? "
    xSql = xSql & "  AND 企業食材CD = ? "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrKeyCd, 13)	    '-- 企業食材CD…Varchar(13)
	
	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

  	Set xParameterList = Nothing

    '正常終了
    afUpdateZaikoF = True	
	
End Function
%>

<%
Sub asMakeSqlSabun(ByVal vExecFlg, ByRef rSqlSabunSu, ByRef rSqlSabunKin, ByRef rParameterList)
'************************************************************************
'*  関数名　　: Function asMakeSqlSabun() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの差分数・金額SQLを作成する
'*  引数　　　: vExecFlg        ： 実行フラグ
'*            : rSqlSabunSu     ： 差分数量SQL
'*            : rSqlSabunKin    ： 差分金額SQL
'*            : rParameterList  ： パラメータリスト
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*			　: Rev 15.2.18 更新時の計算方法を修正 by 末永
'************************************************************************

    '在庫更新用数量・金額をセット
    Select Case vExecFlg
    Case P_CON_EXEC_CRE
        rSqlSabunSu     = "? "
    	Call rParameterList.AddMoney(aplngHaikisu)          '-- 廃棄数…Money
    	
    	rSqlSabunKin    = "ROUND(? * ?, 0) "
	    Call rParameterList.AddMoney(aplngHaikisu)          '-- 廃棄数…Money
	    Call rParameterList.AddMoney(aplngHaikiTan)         '-- 廃棄単価…Money
    Case P_CON_EXEC_UPD
        rSqlSabunSu = "(? - ?) "
    	Call rParameterList.AddMoney(aplngHaikisu)          '-- 廃棄数…Money
    	Call rParameterList.AddMoney(aplngHaikisuBefore)    '-- 更新前廃棄数…Money

    	rSqlSabunKin    = "(ROUND((? * ?), 0) - ROUND((? * ?), 0)) "
	    Call rParameterList.AddMoney(aplngHaikisu)          '-- 廃棄数…Money
	    Call rParameterList.AddMoney(aplngHaikiTanBefore)   '-- 更新前廃棄単価…Money
    	Call rParameterList.AddMoney(aplngHaikisuBefore)    '-- 更新前廃棄数…Money
	    Call rParameterList.AddMoney(aplngHaikiTanBefore)   '-- 更新前廃棄単価…Money
    Case P_CON_EXEC_DEL
        rSqlSabunSu     = "-? "
    	Call rParameterList.AddMoney(aplngHaikisuBefore)    '-- 廃棄数…Money

    	rSqlSabunKin    = "-ROUND(? * ?, 0) "
	    Call rParameterList.AddMoney(aplngHaikisuBefore)    '-- 廃棄数…Money
	    Call rParameterList.AddMoney(aplngHaikiTanBefore)   '-- 廃棄単価…Money
    End Select
	
End Sub
%>

<%
Function afGetHonbuTanka(ByRef rHonbuTanka)
'************************************************************************
'*  関数名　　: Function afGetHonbuTanka() 
'*  版数　　　: 001
'*  機能概要　: 食材共通関数より本部単価を取得
'*  引数　　　: rHonbuTanka   ： 本部単価
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
    Dim xResultCode	
	Dim xSql
	Dim xParameterList
	
	Dim xObjArgument

    afGetHonbuTanka = False

	xModuleNm = "afGetHonbuTanka(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList
	
	Set xObjArgument = New Argument_TenpoShiyoShokuzai
	xObjArgument.Select_BaikaItem = True

    ' 食材共通関数より本部単価を取得
 	xSql = ""
    xSql = xSql & "SELECT ISNULL(SUBQ.本部売価, 0) "
    xSql = xSql & "  FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") SUBQ "
    xSql = xSql & "WHERE SUBQ.企業CD     = ? "
    xSql = xSql & "  AND SUBQ.店舗CD     = ? "
    xSql = xSql & "  AND SUBQ.企業食材CD = ? "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrKeyCd, 13)	    '-- 企業食材CD…Varchar(13)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rHonbuTanka, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rHonbuTanka = 0
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
		Exit Function
    End Select

  	Set xParameterList = Nothing

    Set xObjArgument = Nothing
    
    '正常終了
    afGetHonbuTanka = True	
	
End Function
%>

<%
Function afSetExecFlg(ByVal vKigyoCdWork, ByVal vKigyoCdData)
'************************************************************************
'*  関数名　　: Function afSetExecFlg() 
'*  版数　　　: 001
'*  機能概要　: 実行フラグを返す
'*  引数　　　: vKigyoCdWork          ： 企業CD
'*            : vKigyoCdData          ： 店舗CD
'*  戻り値　　: 0 : 登録  1 : 更新  2 : 削除
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'************************************************************************
    'WTG_廃棄入力とG_食材廃棄Fの両方にデータが存在する場合
    If IsNull(vKigyoCdWork) = False And IsNull(vKigyoCdData) = False Then
        afSetExecFlg = P_CON_EXEC_UPD
    'WTG_廃棄入力にのみデータが存在する場合
    ElseIf IsNull(vKigyoCdWork) = False Then
        afSetExecFlg = P_CON_EXEC_CRE
    'G_食材廃棄Fにのみデータが存在する場合
    Else
        afSetExecFlg = P_CON_EXEC_DEL
    End If
End Function
%>

<%
Sub asSetParameter( ByVal vExeFlg, ByVal vIdx)
'************************************************************************
'*  関数名　　: Function asSetParameter() 
'*  版数　　　: 001
'*  機能概要　: 実行処理(登録・更新・削除)に応じて処理に必要なパラメータを返す
'*  引数　　　: vExeFlg         ： 実行フラグ
'*            : vIdx            ： インデックス
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'************************************************************************
    ' 更新・新規登録の場合、ワーク情報を変数にセット
    If vExeFlg = P_CON_EXEC_UPD Or vExeFlg = P_CON_EXEC_CRE Then
        apintKigyoCd    =  apstrHaikiList(P_CON_HAIKILIST_WORK_KIGYOCD, vIdx)
        apintTenpoCd    =  apstrHaikiList(P_CON_HAIKILIST_WORK_TENPOCD, vIdx)
        apintBumonCd    =  apstrHaikiList(P_CON_HAIKILIST_WORK_BUMONCD, vIdx)
        apstrHaikibi    =  apstrHaikiList(P_CON_HAIKILIST_WORK_HAIKIBI, vIdx)
        apstrKeyCd      =  apstrHaikiList(P_CON_HAIKILIST_WORK_KEY__CD, vIdx)
        apintRiyuCd     =  apstrHaikiList(P_CON_HAIKILIST_WORK_RIYU_CD, vIdx)
        aplngHaikisu    =  apstrHaikiList(P_CON_HAIKILIST_WORK_HAIKISU, vIdx)
        aplngHaikiTan   =  apstrHaikiList(P_CON_HAIKILIST_WORK_HAIKTAN, vIdx)
    ' 削除の場合、トランザクションデータ情報を変数にセット
    Else
        apintKigyoCd    =  apstrHaikiList(P_CON_HAIKILIST_DATA_KIGYOCD, vIdx)
        apintTenpoCd    =  apstrHaikiList(P_CON_HAIKILIST_DATA_TENPOCD, vIdx)
        apintBumonCd    =  apstrHaikiList(P_CON_HAIKILIST_DATA_BUMONCD, vIdx)
        apstrHaikibi    =  apstrHaikiList(P_CON_HAIKILIST_DATA_HAIKIBI, vIdx)
        apstrKeyCd      =  apstrHaikiList(P_CON_HAIKILIST_DATA_KEY__CD, vIdx)
        apintRiyuCd     =  apstrHaikiList(P_CON_HAIKILIST_DATA_RIYU_CD, vIdx)
    End If

    ' 更新・削除の場合、トランザクションデータの変更前情報を変数にセット
    If vExeFlg = P_CON_EXEC_UPD Or vExeFlg = P_CON_EXEC_DEL Then
        aplngHaikisuBefore  =  apstrHaikiList(P_CON_HAIKILIST_DATA_HAIKISU, vIdx)
        aplngHaikiTanBefore =  apstrHaikiList(P_CON_HAIKILIST_DATA_HAIKTAN, vIdx)
    End If
End Sub
%>

<%
Function afCreateExecMenuHaiki(ByVal vMenuKbn)
'************************************************************************
'*  関数名　　: Function afCreateExecMenuHaiki() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ廃棄処理(登録)を実行する
'*  引数　　　: vMenuKbn    ： ﾒﾆｭｰ区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	
	Dim xRecCnt

    afCreateExecMenuHaiki = False

	xModuleNm = "afCreateExecMenuHaiki(" & P_CON_PG_FILENM & ")"

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' G_ﾒﾆｭｰ廃棄Fの存在チェック
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    If afCheckMenuHaikiF(vMenuKbn, xRecCnt) = False Then Exit Function
    
    'データが存在する場合
    If CLng(xRecCnt) > 0 Then Exit Function

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' G_ﾒﾆｭｰ廃棄Fの登録
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    If afCreateMenuHaikiF(vMenuKbn) = False Then Exit Function

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 自動生産処理の実行
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 処理に必要なパラメータをセット
    Call csP_SetParameter(  apstrUpdDate, apblnLogFlg, apintKigyoCd, _
                            apintTenpoCd, apintBumonCd, apstrKeyCd, _
                            aplngHaikisu, apstrHaikibi, apstrHaikiYM, _
                            apstrZaikoYM, apintMonthFlg, apstrMonthDateF, _
                            apstrMonthDateT)
    Call csP_SetParameterHaiki(vMenuKbn, apintRiyuCd)
    
    ' 自動生産処理の実行
    If afJidouSeisan(vMenuKbn) = False Then Exit Function

    '正常終了
    afCreateExecMenuHaiki = True	
	
End Function
%>


<%
Function afUpdateExecMenuHaiki(ByVal vMenuKbn)
'************************************************************************
'*  関数名　　: Function afUpdateExecMenuHaiki() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ廃棄処理(更新)を実行する
'*  引数　　　: vMenuKbn    ： ﾒﾆｭｰ区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	
	Dim xRecCnt

    afUpdateExecMenuHaiki = False

	xModuleNm = "afUpdateExecMenuHaiki(" & P_CON_PG_FILENM & ")"

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' G_ﾒﾆｭｰ廃棄Fの存在チェック
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    If afCheckMenuHaikiF(vMenuKbn, xRecCnt) = False Then Exit Function
    
    'データが存在しない場合
    If xRecCnt = 0 Then Exit Function

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' G_ﾒﾆｭｰ廃棄Fの更新
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    If afUpdateMenuHaikiF(vMenuKbn) = False Then Exit Function

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 自動生産処理の実行
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 処理に必要なパラメータをセット
    Call csP_SetParameter(  apstrUpdDate, apblnLogFlg, apintKigyoCd, _
                            apintTenpoCd, apintBumonCd, apstrKeyCd, _
                            aplngHaikisu, apstrHaikibi, apstrHaikiYM, _
                            apstrZaikoYM, apintMonthFlg, apstrMonthDateF, _
                            apstrMonthDateT)
    Call csP_SetParameterHaiki(vMenuKbn, apintRiyuCd)

    ' 前回処理の消し込み
    If afJidouSeisanKeshikomi(vMenuKbn) = False Then Exit Function
    
    ' 自動生産処理の実行
    If afJidouSeisan(vMenuKbn) = False Then Exit Function
    
    '正常終了
    afUpdateExecMenuHaiki = True	
	
End Function
%>

<%
Function afDeleteExecMenuHaiki(ByVal vMenuKbn)
'************************************************************************
'*  関数名　　: Function afDeleteExecMenuHaiki() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ廃棄処理(削除)を実行する
'*  引数　　　: vMenuKbn    ： ﾒﾆｭｰ区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	
	Dim xRecCnt

    afDeleteExecMenuHaiki = False

	xModuleNm = "afDeleteExecMenuHaiki(" & P_CON_PG_FILENM & ")"

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' G_ﾒﾆｭｰ廃棄Fの存在チェック
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    If afCheckMenuHaikiF(vMenuKbn, xRecCnt) = False Then Exit Function
    
    'データが存在しない場合
    If xRecCnt = 0 Then Exit Function

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' G_ﾒﾆｭｰ廃棄Fの削除
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    If afDeleteMenuHaikiF(vMenuKbn) = False Then Exit Function

    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 自動生産処理の実行
    ' □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
    ' 処理に必要なパラメータをセット
    Call csP_SetParameter(  apstrUpdDate, apblnLogFlg, apintKigyoCd, _
                            apintTenpoCd, apintBumonCd, apstrKeyCd, _
                            aplngHaikisu, apstrHaikibi, apstrHaikiYM, _
                            apstrZaikoYM, apintMonthFlg, apstrMonthDateF, _
                            apstrMonthDateT)
    Call csP_SetParameterHaiki(vMenuKbn, apintRiyuCd)

    ' 前回処理の消し込み
    If afJidouSeisanKeshikomi(vMenuKbn) = False Then Exit Function
    
    '正常終了
    afDeleteExecMenuHaiki = True	
	
End Function
%>

<%
Function afCreateMenuHaikiF(ByVal vMenuKbn)
'************************************************************************
'*  関数名　　: Function afCreateMenuHaikiF() 
'*  版数　　　: 001
'*  機能概要　: G_ﾒﾆｭｰ廃棄Fを登録する
'*  引数　　　: vMenuKbn    ： ﾒﾆｭｰ区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	Dim xResultCode
	Dim xRecCnt

    afCreateMenuHaikiF = False

	xModuleNm = "afCreateMenuHaikiF(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

    ' G_食材廃棄Fを登録
 	xSql = ""
    xSql = xSql & "INSERT INTO G_ﾒﾆｭｰ廃棄F( "
    xSql = xSql & "  企業CD "
    xSql = xSql & ", 店舗CD "
    xSql = xSql & ", 部門CD "
    xSql = xSql & ", 廃棄日 "
    xSql = xSql & ", ﾒﾆｭｰ区分 "
    xSql = xSql & ", ﾒﾆｭｰCD "
    xSql = xSql & ", 廃棄理由CD "
    xSql = xSql & ", 廃棄数量 "
    xSql = xSql & ", ﾕｰｻﾞID "
    xSql = xSql & ", 更新日付 "
    xSql = xSql & ")VALUES( "
    xSql = xSql & "  ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ", ? "
    xSql = xSql & ") "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)          '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	        '-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	        '-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrHaikibi, 10)	        '-- 廃棄日…Varchar(10)
	Call xParameterList.AddNumeric(vMenuKbn, 1, 0)	            '-- ﾒﾆｭｰ区分…Numeric(1, 0)
	Call xParameterList.AddVarchar(apstrKeyCd, 20)	            '-- ﾒﾆｭｰCD…Varchar(20)
	Call xParameterList.AddNumeric(apintRiyuCd, 2, 0)	        '-- 廃棄理由CD…Numeric(2, 0)
	Call xParameterList.AddMoney(aplngHaikisu)	                '-- 廃棄数量…Money
	Call xParameterList.AddVarchar(apstrLogonUserIdHaiki, 8)    '-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrUpdDate, 19)	        '-- 更新日付…Varchar(19)
	
	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If


  	Set xParameterList = Nothing

    '正常終了
    afCreateMenuHaikiF = True	
	
End Function
%>

<%
Function afUpdateMenuHaikiF(ByVal vMenuKbn)
'************************************************************************
'*  関数名　　: Function afUpdateMenuHaikiF() 
'*  版数　　　: 001
'*  機能概要　: G_ﾒﾆｭｰ廃棄Fを更新する
'*  引数　　　: vMenuKbn    ： ﾒﾆｭｰ区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	Dim xResultCode
	Dim xRecCnt

    afUpdateMenuHaikiF = False

	xModuleNm = "afUpdateMenuHaikiF(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

    ' G_食材廃棄Fを更新
 	xSql = ""
    xSql = xSql & "UPDATE G_ﾒﾆｭｰ廃棄F "
    xSql = xSql & "   SET 廃棄数量 = ? "
    xSql = xSql & "     , ﾕｰｻﾞID   = ? "
    xSql = xSql & "     , 更新日付 = ? "
	Call xParameterList.AddMoney(aplngHaikisu)	                '-- 廃棄数量…Money
	Call xParameterList.AddVarchar(apstrLogonUserIdHaiki, 8)	'-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(apstrUpdDate, 19)	        '-- 更新日付…Varchar(19)
    xSql = xSql & " WHERE 企業CD     = ? "
    xSql = xSql & "   AND 店舗CD     = ? "
    xSql = xSql &  "  AND 部門CD     = ? "
    xSql = xSql & "   AND 廃棄日     = ? "
    xSql = xSql & "   AND ﾒﾆｭｰ区分   = ? "
    xSql = xSql & "   AND ﾒﾆｭｰCD     = ? "
    xSql = xSql & "   AND 廃棄理由CD = ? "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)  '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrHaikibi, 10)	'-- 廃棄日…Varchar(10)
	Call xParameterList.AddNumeric(vMenuKbn, 1, 0)	    '-- ﾒﾆｭｰ区分…Numeric(1, 0)
	Call xParameterList.AddVarchar(apstrKeyCd, 20)	    '-- ﾒﾆｭｰCD…Varchar(20)
	Call xParameterList.AddNumeric(apintRiyuCd, 2, 0)	'-- 廃棄理由CD…Numeric(2, 0)
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

  	Set xParameterList = Nothing

    '正常終了
    afUpdateMenuHaikiF = True	
	
End Function
%>

<%
Function afDeleteMenuHaikiF(ByVal vMenuKbn)
'************************************************************************
'*  関数名　　: Function afDeleteMenuHaikiF() 
'*  版数　　　: 001
'*  機能概要　: G_ﾒﾆｭｰ廃棄Fを削除する
'*  引数　　　: vMenuKbn    ： ﾒﾆｭｰ区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	Dim xResultCode
	Dim xSql
	Dim xParameterList
	
	Dim xRecCnt

    afDeleteMenuHaikiF = False

	xModuleNm = "afDeleteMenuHaikiF(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

    ' G_食材廃棄Fを削除
 	xSql = ""
    xSql = xSql & "DELETE FROM G_ﾒﾆｭｰ廃棄F "
    xSql = xSql & " WHERE 企業CD     = ? "
    xSql = xSql & "   AND 店舗CD     = ? "
    xSql = xSql &  "  AND 部門CD     = ? "
    xSql = xSql & "   AND 廃棄日     = ? "
    xSql = xSql & "   AND ﾒﾆｭｰ区分   = ? "
    xSql = xSql & "   AND ﾒﾆｭｰCD     = ? "
    xSql = xSql & "   AND 廃棄理由CD = ? "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)  '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrHaikibi, 10)	'-- 廃棄日…Varchar(10)
	Call xParameterList.AddNumeric(vMenuKbn, 1, 0)	    '-- ﾒﾆｭｰ区分…Numeric(1, 0)
	Call xParameterList.AddVarchar(apstrKeyCd, 20)	    '-- ﾒﾆｭｰCD…Varchar(20)
	Call xParameterList.AddNumeric(apintRiyuCd, 2, 0)	'-- 廃棄理由CD…Numeric(2, 0)
	
	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

  	Set xParameterList = Nothing

    '正常終了
    afDeleteMenuHaikiF = True	
	
End Function
%>

<%
Function afCheckMenuHaikiF(ByVal vMenuKbn, ByRef rRecCnt)
'************************************************************************
'*  関数名　　: Function afCheckMenuHaikiF() 
'*  版数　　　: 001
'*  機能概要　: G_ﾒﾆｭｰ廃棄Fの存在チェック
'*  引数　　　: vMenuKbn    ： ﾒﾆｭｰ区分
'*            : rRecCnt     ： レコード件数
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07   Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*            : Rev 16.5.24  NOLOCKヒント追加 by 高木
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode	
    Dim xTempTbl()
    
    afCheckMenuHaikiF = False

	xModuleNm = "afCheckMenuHaikiF(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList
	
    ' G_ﾒﾆｭｰ廃棄Fを取得
 	xSql = ""
    xSql = xSql & "SELECT ﾒﾆｭｰCD "
    xSql = xSql & "  FROM G_ﾒﾆｭｰ廃棄F WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD     = ? "
    xSql = xSql & "   AND 店舗CD     = ? "
    xSql = xSql &  "  AND 部門CD     = ? "
    xSql = xSql & "   AND 廃棄日     = ? "
    xSql = xSql & "   AND ﾒﾆｭｰ区分   = ? "
    xSql = xSql & "   AND ﾒﾆｭｰCD     = ? "
    xSql = xSql & "   AND 廃棄理由CD = ? "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)  '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrHaikibi, 10)	'-- 廃棄日…Varchar(10)
	Call xParameterList.AddNumeric(vMenuKbn, 1, 0)	    '-- ﾒﾆｭｰ区分…Numeric(1, 0)
	Call xParameterList.AddVarchar(apstrKeyCd, 20)	    '-- ﾒﾆｭｰCD…Varchar(20)
	Call xParameterList.AddNumeric(apintRiyuCd, 2, 0)	'-- 廃棄理由CD…Numeric(2, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rRecCnt, xTempTbl, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
      	Set xParameterList = Nothing
        Exit Function
    End Select
	
  	Set xParameterList = Nothing

    '正常終了
    afCheckMenuHaikiF = True	
	
End Function
%>


<%
Function afCreateZaikoFFromHaiki(ByVal vSyokuCd, ByVal vMenuKbn)
'************************************************************************
'*  関数名　　: Function afCreateZaikoFFromHaiki() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの登録
'*  引数　　　: vSyokuCd         ： 企業食材CD
'*  引数　　　: vMenuKbn         ： メニュー区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07   Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*            : Rev 16.5.24  NOLOCKヒント追加 by 高木
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	Dim xResultCode
	Dim xRecCnt
	Dim xTargetMonth		'当月 / 翌月

    afCreateZaikoFFromHaiki = False

	xModuleNm = "afCreateZaikoFFromHaiki(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	' G_在庫Fの登録時に使用する対象月
	If agintP_MonthFlg = 0 Then
		xTargetMonth = "当月"
	Else
		xTargetMonth = "翌月"
	End If

	' ■ G_在庫Fの登録
	xSql = ""
	xSql = xSql & "INSERT INTO G_在庫F ( "
	xSql = xSql & "  企業CD " 
	xSql = xSql & ", 店舗CD " 
	xSql = xSql & ", 部門CD "
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", 年月 "
	xSql = xSql & ", 現在庫数 "
	xSql = xSql & ", 現在庫金額 "
	xSql = xSql & ", 現移動平均単価 "
	xSql = xSql & ", " & xTargetMonth & "ﾒﾆｭｰ廃棄数 "
	xSql = xSql & ", " & xTargetMonth & "ﾒﾆｭｰ廃棄金額 "
	xSql = xSql & ", 当月末最終仕入単価 "
	xSql = xSql & ", 当月末本部最終仕入単価 "
	xSql = xSql & ", 翌月末最終仕入単価 "
	xSql = xSql & ", 翌月末本部最終仕入単価 "
	xSql = xSql & ", ﾕｰｻﾞID "
	xSql = xSql & ", 更新日付 "
	xSql = xSql & ") " 
	xSql = xSql & "SELECT " 
	xSql = xSql & "  企業CD " 
	xSql = xSql & ", 店舗CD "
	xSql = xSql & ", 部門CD "
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(agstrP_ZaikoYM, 7)      '-- 在庫年月 …Varchar(7)
	xSql = xSql & ", -1*廃棄数量 " 
	xSql = xSql & ", -1*廃棄金額 "
	xSql = xSql & ", 廃棄単価 "
	xSql = xSql & ", 廃棄数量 "
	xSql = xSql & ", 廃棄金額 "
	xSql = xSql & ", 廃棄単価 " '当月末最終仕入単価
	xSql = xSql & ", 廃棄単価 " '当月末本部最終仕入単価
	xSql = xSql & ", 廃棄単価 " '翌月末最終仕入単価
	xSql = xSql & ", 廃棄単価 " '翌月末本部最終仕入単価
	xSql = xSql & ", ? "
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(Session("LogonID"), 20)	'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)      '-- 作成日時 …Varchar(19)
	
    xSql = xSql & "FROM G_食材廃棄F WITH(NOLOCK) "
    xSql = xSql & "WHERE 企業CD     = ? "
    xSql = xSql & "  AND 店舗CD     = ? "
    xSql = xSql & "  AND 部門CD     = ? "
    xSql = xSql & "  AND 廃棄日     = ? "
    xSql = xSql & "  AND 廃棄区分   = ? "
    xSql = xSql & "  AND ﾒﾆｭｰ区分   = ? "
    xSql = xSql & "  AND ﾒﾆｭｰCD     = ? "
    xSql = xSql & "  AND 廃棄理由CD = ? "
    Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
    Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
    Call xParameterList.AddVarchar(apstrHaikibi, 10)	'-- 廃棄日…Varchar(10)
   	Call xParameterList.AddNumeric(0, 1, 0)	            '-- 廃棄区分…Numeric(1, 0)
   	Call xParameterList.AddNumeric(vMenuKbn, 1, 0)	    '-- ﾒﾆｭｰ区分…Numeric(1, 0)
    Call xParameterList.AddVarchar(apstrKeyCd, 20)	    '-- ﾒﾆｭｰCD…Varchar(20)
    Call xParameterList.AddNumeric(apintRiyuCd, 2, 0)	'-- 廃棄理由CD…Numeric(2, 0)

    If vSyokuCd <> "" Then
        xSql = xSql & " AND 企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
    End If

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

  	Set xParameterList = Nothing

	afCreateZaikoFFromHaiki = True

End Function
%>

<%
Function afUpdateZaikoFFromHaiki(vPlusMinus, ByVal vSyokuCd, ByVal vMenuKbn)
'************************************************************************
'*  関数名　　: Function afUpdateZaikoFFromHaiki() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの更新(Minus(-)指定時は消し込み)
'*  引数　　　: vPlusMinus       ： Plus(+) / Minus(-)
'*      　　　: vSyokuCd         ： 企業食材CD
'*      　　　: vMenuKbn         ： メニュー区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07   Rev 13.10.7 新規作成 by 福岡
'*			  : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*            : Rev 16.5.24  NOLOCKヒント追加 by 高木
'************************************************************************
	Dim xModuleNm

	Dim xSql
	Dim xSqlJoinWhere
	
	Dim xParameterList
	Dim xResultCode
	Dim xRecCnt

	Dim xTargetMonth		'当月 / 翌月
	Dim xDateNm				'日付名
	Dim xPlusMinusGenTana	'Plus(+) / Minus(-)現在庫/棚卸出庫
	Dim xPlusMinusSeisan	'Plus(+) / Minus(-)生産入庫/出庫

    Dim xLastTanaDay
    Dim xMonthLastTanaDay
    
    Dim xKigyoSyokuzaiCd

	afUpdateZaikoFFromHaiki = False

	xModuleNm = "afUpdateZaikoFFromHaiki(" & P_CON_PG_FILENM & ")"
	
	If vSyokuCd <> "" Then
	    xKigyoSyokuzaiCd = vSyokuCd
	Else
	    xKigyoSyokuzaiCd = apstrKeyCd
	End If

    '最新棚卸日の取得
    If cfGetLastTanaDay(apintKigyoCd, apintTenpoCd, apintBumonCd, xKigyoSyokuzaiCd, xLastTanaDay, apblnLogFlg) = False Then Exit Function
                   
    '処理対象月最新棚卸日の取得
    If cfGetMonthLastTanaDay(apintKigyoCd, apintTenpoCd, apintBumonCd, xKigyoSyokuzaiCd, apstrMonthDateF, apstrMonthDateT, xMonthLastTanaDay, apblnLogFlg) = False Then Exit Function

	Set xParameterList = New ParameterList

	' 更新と消し込みの判断
	If vPlusMinus = "+" Then
		xPlusMinusGenTana	= "-"
		xPlusMinusSeisan	= "+"
	Else
		xPlusMinusGenTana	= "+"
		xPlusMinusSeisan	= "-"
	End If

	' G_在庫Fの更新時に使用する対象月
	If agintP_MonthFlg = G_CON_MONTH_THIS Then
		xTargetMonth = "当月"
	Else
		xTargetMonth = "翌月"
	End If

	' ■ G_在庫Fの更新
	xSql = ""
	xSql = xSql & "UPDATE G_在庫F "
	xSql = xSql & "SET " 
	xSql = xSql & "  " & xTargetMonth	& "ﾒﾆｭｰ廃棄数       = "  & xTargetMonth & "ﾒﾆｭｰ廃棄数   " & xPlusMinusSeisan	& " HAIKI.廃棄数量 "
	xSql = xSql & ", " & xTargetMonth	& "ﾒﾆｭｰ廃棄金額     = "  & xTargetMonth & "ﾒﾆｭｰ廃棄金額 " & xPlusMinusSeisan	& " HAIKI.廃棄金額 "

    If apstrHaikibi > xLastTanaDay Then
	    xSql = xSql & ",                   現在庫数         =                      現在庫数     " & xPlusMinusGenTana	& " HAIKI.廃棄数量"	
	    xSql = xSql & ",                   現在庫金額       =                      現在庫金額   " & xPlusMinusGenTana	& " HAIKI.廃棄金額"
    End If

    If apstrHaikibi <= xMonthLastTanaDay And apintMonthFlg = G_CON_MONTH_THIS Then
	    xSql = xSql & ",                   当月棚卸出庫数   =                 当月棚卸出庫数   " & xPlusMinusGenTana	& " HAIKI.廃棄数量"
	    xSql = xSql & ",                   当月棚卸出庫金額 =                 当月棚卸出庫金額 " & xPlusMinusGenTana	& " HAIKI.廃棄金額"
    End If

    If (apstrHaikibi <= xLastTanaDay) And ((apintMonthFlg = G_CON_MONTH_NEXT) Or (xMonthLastTanaDay = "0000/00/00" And apintMonthFlg = G_CON_MONTH_THIS)) Then
	    xSql = xSql & ",                   翌月棚卸出庫数   =                 翌月棚卸出庫数   " & xPlusMinusGenTana	& " HAIKI.廃棄数量"
	    xSql = xSql & ",                   翌月棚卸出庫金額 =                 翌月棚卸出庫金額 " & xPlusMinusGenTana	& " HAIKI.廃棄金額"
    End If

	xSql = xSql & ", ﾕｰｻﾞID   = ? "
	xSql = xSql & ", 更新日付 = ? "

	Call xParameterList.AddVarchar(Session("LogonID"), 8)   '-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)	    '-- 更新日付…Varchar(19)

	xSql = xSql & "FROM G_在庫F MAIN "

  	xSql = xSql & "LEFT JOIN G_食材廃棄F HAIKI WITH(NOLOCK) "
    xSql = xSql & "   ON MAIN.企業CD     = HAIKI.企業CD "  
    xSql = xSql & "  AND MAIN.店舗CD     = HAIKI.店舗CD "  
    xSql = xSql & "  AND MAIN.部門CD     = HAIKI.部門CD "  
    xSql = xSql & "  AND MAIN.企業食材CD = HAIKI.企業食材CD "
   	xSql = xSql & "WHERE HAIKI.企業CD     = ? "
    xSql = xSql & "  AND HAIKI.店舗CD     = ? "
    xSql = xSql & "  AND HAIKI.部門CD     = ? "
    xSql = xSql & "  AND HAIKI.廃棄日     = ? "
    xSql = xSql & "  AND HAIKI.廃棄区分   = ? "
    xSql = xSql & "  AND HAIKI.ﾒﾆｭｰ区分   = ? "
    xSql = xSql & "  AND HAIKI.ﾒﾆｭｰCD     = ? "
    xSql = xSql & "  AND HAIKI.廃棄理由CD = ? "
    Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
    Call xParameterList.AddNumeric(apintBumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
    Call xParameterList.AddVarchar(apstrHaikibi, 10)	'-- 廃棄日…Varchar(10)
   	Call xParameterList.AddNumeric(0, 1, 0)	            '-- 廃棄区分…Numeric(1, 0)
   	Call xParameterList.AddNumeric(vMenuKbn, 1, 0)	    '-- ﾒﾆｭｰ区分…Numeric(1, 0)
    Call xParameterList.AddVarchar(apstrKeyCd, 20)	    '-- ﾒﾆｭｰCD…Varchar(20)
    Call xParameterList.AddNumeric(apintRiyuCd, 2, 0)	'-- 廃棄理由CD…Numeric(2, 0)

    If vSyokuCd <> "" Then
        xSql = xSql & " AND HAIKI.企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
    End If
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Exit Function
    End If

  	Set xParameterList = Nothing
	
	afUpdateZaikoFFromHaiki = True

End Function
%>

<%
Function afJidouSeisanKeshikomi(ByVal vMenuKbn)
'************************************************************************
'*  関数名　　: Function afJidouSeisanKeshikomi() 
'*  版数　　　: 001
'*  機能概要　: 前回自動生産の消込処理
'*  引数　　　: vMenuKbn  :  メニュー区分
'*  戻り値　　: 正常 ： True / 異常 ： Flse
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'************************************************************************
	Dim xModuleNm

    Dim xIdx
    Dim	xJidouDataIn()		' 自動生産データ(入庫)
    Dim	xJidouCntIn			' 自動生産件数  (入庫)
    Dim	xJidouDataOut()		' 自動生産データ(出庫)
    Dim	xJidouCntOut		' 自動生産件数  (出庫)
    Dim	xHaikiData()		' 食材廃棄データ
    Dim	xHaikiCnt			' 食材廃棄件数

	afJidouSeisanKeshikomi = False

	xModuleNm = "afJidouSeisanKeshikomi(" & P_CON_PG_FILENM & ")"

	' ■ G_生産入庫Fの消し込み
	If cfP_UpdateSeisanNyuukoF_Param(G_CON_EXEC_HAIK, "-", "") = False Then Exit Function

	' ■ G_出庫Fの消し込み
	If cfP_UpdateSyukkoF_Param(G_CON_EXEC_HAIK, "-", "") = False Then Exit Function
	
	' ■ G_在庫Fの消し込み

	'------------------------------
	'入出庫区分： 1(入庫) 
	'------------------------------
	If cfP_SelectJidouSeisanF_Param(G_CON_EXEC_HAIK, 1, 9, xJidouDataIn, xJidouCntIn) = False Then Exit Function

    If xJidouCntIn > 0 Then
        For xIdx = 0 To UBound(xJidouDataIn, 2)
    	    If cfP_UpdateZaikoF_Param(G_CON_EXEC_HAIK, "-", xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_NYUK) = False Then Exit Function
        Next
    End If
	'------------------------------
	'入出庫区分： 2(出庫) 
	'------------------------------
	If cfP_SelectJidouSeisanF_Param(G_CON_EXEC_HAIK, 2, 9, xJidouDataOut, xJidouCntOut) = False Then Exit Function

    If xJidouCntOut > 0 Then
        For xIdx = 0 To UBound(xJidouDataOut, 2)
	        If cfP_UpdateZaikoF_Param(G_CON_EXEC_HAIK, "-", xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_SYUK) = False Then Exit Function
        Next
    End If

	'------------------------------
	'≪前回食材廃棄データ≫
	'------------------------------
	If cfP_SelectJidouSeisanF_Param(G_CON_EXEC_SHAI, 9, 0, xHaikiData, xHaikiCnt) = False Then Exit Function

    If xHaikiCnt > 0 Then
        For xIdx = 0 To UBound(xHaikiData, 2)
            If afUpdateZaikoFFromHaiki("-", xHaikiData(G_CON_RECDATA_SYKZCD, xIdx), vMenuKbn) = False Then Exit Function
        Next
    End If
    
	' ■ G_自動生産F_廃棄の削除
	If cfP_DeleteJidouSeisanF_Param(G_CON_EXEC_HAIK) = False Then Exit Function

	' ■ G_食材廃棄Fの削除
    If afDeleteSyokuzaiHaikiF(vMenuKbn, 0) = False Then  Exit Function

	afJidouSeisanKeshikomi = True
	
End Function
%>

<%
Private Function afJidouSeisan(ByVal vMenuKbn) 
'************************************************************************
'* 関数名　　: afJidouSeisan
'* 機能概要　: 自動生産処理の実行
'* 引数　　　: vMenuKbn  :  ﾒﾆｭｰ区分
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*         　: 2014/05/08 Rev 14.5.8 半製品のG_食材廃棄F登録処理を修正 by 福岡
'*           : 2015/03/30 Rev 15.3.30 レシピ分解実行ﾌﾗｸﾞONでかつレシピ内未登録の場合に起きるバグ修正 by 藤本
'*           : Rev 21.6.29 【保守対応】No.259 ロス管理対象外半製品の廃棄でレシピ展開されない不具合(help-6808) by 松尾
'************************************************************************
	Dim xModuleNm

    ' ■■■定数定義■■■
    Const P_CON_KSYOKU_LS_KUBUN = 0    'ロス管理対象区分
    Const P_CON_KSYOKU_HS_BUMON = 1    '配送部門CD
    Const P_CON_KSYOKU_HS_KUBUN = 2    '配送区分

    Dim xIdx
    Dim xSyokuzaiM()	    ' M_企業食材情報
    Dim xTenpoKbn		    ' 店舗区分
    Dim xFlgBunkai		    ' レシピ分解実行フラグ
    Dim xFlgSeisan		    ' 自動生産実行フラグ
    Dim xRecipeData()	    ' レシピ分解情報
    Dim xRecipeCnt		    ' レシピ分解件数
    Dim xTableNm		    ' レシピ展開テーブル名
    Dim xSyokuzaiCdNm	    ' レシピ展開テーブルの企業食材CDカラム名
    Dim xKeyCd			    ' 存在チェック用CD

    ' ■■■ループ処理用配列・カウンタ■■■
    Dim	xRendoDataIn()		' 連動自動生産食材データ(入庫)
    Dim	xRendoCntIn			' 連動自動生産食材件数  (入庫)
    Dim	xRendoDataOut()		' 連動自動生産食材データ(出庫)
    Dim	xRendoCntOut		' 連動自動生産食材件数  (出庫)
    Dim	xJidouDataIn()		' 自動生産データ(入庫)
    Dim	xJidouCntIn			' 自動生産件数  (入庫)
    Dim	xJidouDataOut()		' 自動生産データ(出庫)
    Dim	xJidouCntOut		' 自動生産件数  (出庫)
    Dim	xHaikiData()		' 食材廃棄データ
    Dim	xHaikiCnt			' 食材廃棄件数

    Dim xRecipeKbn			' 1:半製品 / 2:メニュー
    Dim xHaisoBumonSet		' 配送部門設定
    Dim xSyukoKbn			' 自動生産出庫 Or 自動生産出庫 + 出庫

    Dim xGyotaiCd           ' 業態CD
    Dim xCntDummy           ' 件数(未使用)

	afJidouSeisan = False

	xModuleNm = "afJidouSeisan(" & P_CON_PG_FILENM & ")"
	
	xFlgBunkai = False	'レシピ分解実行フラグOFF
	xFlgSeisan = False	'自動生産実行フラグOFF

	' 半製品廃棄の場合
	If CLng(vMenuKbn) = 1 Then
		' 企業食材情報の取得
		If afGetSyokuzaiM(xSyokuzaiM) = False Then Exit Function

		' 店舗区分の取得
		If cfGetTenpoKbn(apintKigyoCd, apintTenpoCd, xTenpoKbn) = False Then Exit Function

		' 店舗区分が2(配送部門)の場合
		If CLng(xTenpoKbn) = 2 Then
			' ロス管理対象区分が0(対象外)の場合
			If CLng(xSyokuzaiM(P_CON_KSYOKU_LS_KUBUN, 0)) = 0 Then
				xFlgBunkai = True	'レシピ分解実行フラグON
			End If
		' 店舗区分が2(配送部門)以外の場合・・・0(店舗) Or 2(本部)
		Else
			' ロス管理対象区分が0(対象外)、かつ配送部門CDが0、かつ配送区分が0(特定配送部門)の場合
			If CLng(xSyokuzaiM(P_CON_KSYOKU_LS_KUBUN, 0)) = 0 And   _
			   CLng(xSyokuzaiM(P_CON_KSYOKU_HS_BUMON, 0)) = 0 And   _
			   CLng(xSyokuzaiM(P_CON_KSYOKU_HS_KUBUN, 0)) = 0 Then
				xFlgBunkai = True	'レシピ分解実行フラグON
			End If		
		End If

		' 店舗区分が2(配送部門)の場合
		If CLng(xTenpoKbn) = 2 Then
			' ロス管理対象区分が2(対象（廃棄ロスのみ）)の場合
			If CLng(xSyokuzaiM(P_CON_KSYOKU_LS_KUBUN, 0)) = 2 Then
				xFlgSeisan = True	'自動生産実行フラグON
			End If
		' 店舗区分が2(配送部門)以外の場合・・・0(店舗) Or 2(本部)
		Else
			' ロス管理対象区分が0(対象外)、かつ配送部門CDが0、かつ配送区分が0(特定配送部門)の場合
			If CLng(xSyokuzaiM(P_CON_KSYOKU_LS_KUBUN, 0)) = 2 And   _
			   CLng(xSyokuzaiM(P_CON_KSYOKU_HS_BUMON, 0)) = 0 And   _
			   CLng(xSyokuzaiM(P_CON_KSYOKU_HS_KUBUN, 0)) = 0 Then
				xFlgSeisan = True	'自動生産実行フラグON
			End If		
		End If
	End If

    ' 業態CDの取得
    If afGetGyotaiM(xGyotaiCd) = False Then Exit Function

'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
	' メニュー廃棄の場合
	If CLng(vMenuKbn) = 0 Then
		' ■ メニューのレシピ展開処理を実行
		If cfEsecExpandRecipe(G_CON_RECIPE_MENU, apstrUpdDate, apintKigyoCd, apintTenpoCd, xGyotaiCd, apstrKeyCd) = False Then Exit Function

		' ■ 生成されたレシピ展開情報が他処理から削除されるのを防ぐためにロック取得
		If cfLockRecipe(G_CON_RECIPE_MENU, apintKigyoCd, apintTenpoCd, apstrKeyCd, apstrHaikibi, xCntDummy) = False Then Exit Function

	' 半製品廃棄の場合
	Else
		' ■ 半製品のレシピ展開処理を実行
		If cfEsecExpandRecipe(G_CON_RECIPE_HANS, apstrUpdDate, apintKigyoCd, apintTenpoCd, 0, apstrKeyCd) = False Then Exit Function

		' ■ 生成されたレシピ展開情報が他処理から削除されるのを防ぐためにロック取得
		If cfLockRecipe(G_CON_RECIPE_HANS, apintKigyoCd, apintTenpoCd, apstrKeyCd, apstrHaikibi, xCntDummy) = False Then Exit Function
	End If
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
	
	'半製品 かつ 実際にレシピに登録されていないものについては、分解不可能のため、ﾌﾗｸﾞを切る
	If CLng(vMenuKbn) = 1 And xFlgBunkai = True Then
		'廃棄対象をレシピ分解したデータから≪レシピ分解廃棄対象食材≫の一覧を取得する
		If cfP_GetTmpRecipe_Param(G_CON_RECIPE_HANS, G_CON_SYUKO, xRecipeCnt, xRecipeData) = False Then Exit Function
			
		If xRecipeCnt <= 0 Then
			xFlgBunkai = False	'レシピ分解実行フラグOFF
		End If
	End If

	'メニュー区分が0(メニュー廃棄)の場合
	If CLng(vMenuKbn) = 0 Then
		xTableNm = "TMP_レシピ展開_メニュー"
		xSyokuzaiCdNm = "メニューCD"
	'メニュー区分が0(半製品廃棄)の場合
	Else
		xTableNm = "TMP_レシピ展開_半製品"
		xSyokuzaiCdNm = "半製品企業食材CD"
	End If

	'メニュー区分が0(メニュー廃棄)の場合
	If CLng(vMenuKbn) = 0 Then
		xRecipeKbn = G_CON_RECIPE_MENU
	'メニュー区分が0(半製品廃棄)の場合
	Else
		xRecipeKbn = G_CON_RECIPE_HANS
	End If

	' 半製品廃棄、かつレシピ分解対象外の場合
	If CLng(vMenuKbn) = 1 And xFlgBunkai = False Then

		' 配送部門CDが0以外、もしくは配送区分が1(特定配送部門)の場合
		If CLng(xSyokuzaiM(P_CON_KSYOKU_HS_BUMON, 0)) <> 0 Or _
		   CLng(xSyokuzaiM(P_CON_KSYOKU_HS_KUBUN, 0)) <> 0 Then
			xHaisoBumonSet = 1	'配送部門設定=1
		Else
			xHaisoBumonSet = 0	'配送部門設定=0		
		End If		

		' G_在庫Fの存在チェック
		xKeyCd = ""
		If cfP_ChkTankaSetZaikoF_Param(agstrP_KeyCd, xKeyCd) = False Then Exit Function
	
		' 手動半製品、かつ在庫が存在する場合
		If (CLng(xSyokuzaiM(P_CON_KSYOKU_LS_KUBUN, 0)) = 1 Or CLng(xHaisoBumonSet) = 1) And xKeyCd <> "" Then
			If cfP_CreateJidouSeisanFFromZaiko_Param(G_CON_EXEC_SHAI, 9, "", 0) = False Then Exit Function
' Upd -S- Rev 14.5.8
		' 配送部門設定=1(設定あり)の場合
		Else
'		ElseIf CLng(xHaisoBumonSet) = 1 Then
' Upd -E- Rev 14.5.8
			If cfP_CreateJidouSeisanFZaikoOrMaster_Param(G_CON_EXEC_SHAI, 9, agstrP_KeyCd, 1, xHaisoBumonSet) = False Then Exit Function						
' Del -S- Rev 14.5.8
'		Else
'			If cfP_CreateJidouSeisanF_Param(G_CON_EXEC_SHAI, G_CON_RECIPE_HANS, 9, "", 0, 0, 0, 0) = False Then Exit Function
' Del -E- Rev 14.5.8
		End If
	'上記以外（メニュー廃棄またはレシピ分解対象）の場合
	Else
		'廃棄対象をレシピ分解したデータから≪レシピ分解廃棄対象食材≫の一覧を取得する
		If cfP_GetTmpRecipe_Param(xRecipeKbn, G_CON_SYUKO, xRecipeCnt, xRecipeData) = False Then Exit Function
	
		'▽▽▽ 取得した≪レシピ分解廃棄対象食材≫毎にループ ここから ▽▽▽
		If xRecipeCnt > 0 Then
			For xIdx = 0 To Ubound(xRecipeData, 2)

				xKeyCd = ""
'				xSqlWhereSub = ""
'				xSqlWhereSub = xSqlWhereSub & " JIDOU.企業食材CD = '"	& xRecipeData(G_CON_RECDATA_SYKZCD, xIdx) & "'"

				If cfP_ChkJidouSeisanF_Param(G_CON_EXEC_SHAI, 9, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

				' 存在チェックでデータがある場合、入庫数量、金額を加算する
				If xKeyCd <> "" Then
					If cfP_UpdateJidouSeisanF_Param(G_CON_EXEC_SHAI, 9, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xRecipeData(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
				Else
					' G_在庫Fの存在チェック
					xKeyCd = ""
					If cfP_ChkTankaSetZaikoF_Param(xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

					' 食材の場合
					If CLng(xRecipeData(G_CON_RECDATA_HANKBN, xIdx)) = 0 Then
						If cfP_CreateJidouSeisanFZaikoOrMaster_Param(G_CON_EXEC_SHAI, 9, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xRecipeData(G_CON_RECDATA_SYKCNT, xIdx), xRecipeData(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function
					' 半製品の場合
					Else
						' 手動半製品、かつ在庫が存在する場合
						If (CLng(xRecipeData(G_CON_RECDATA_LOSKBN, xIdx)) = 1 Or CLng(xRecipeData(G_CON_RECDATA_HAISOU, xIdx)) = 1) And xKeyCd <> "" Then
	
							If cfP_CreateJidouSeisanFFromZaiko_Param(G_CON_EXEC_SHAI, 9, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xRecipeData(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
						' 配送部門設定=1(設定あり)、または最下層(4階層)の場合
						ElseIf CLng(xRecipeData(G_CON_RECDATA_HAISOU, xIdx)) = 1  Or CLng(xRecipeData(G_CON_RECDATA_KAISOU, xIdx)) = 4 Then
							If cfP_CreateJidouSeisanFZaikoOrMaster_Param(G_CON_EXEC_SHAI, 9, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xRecipeData(G_CON_RECDATA_SYKCNT, xIdx), xRecipeData(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function						
						Else
							'≪レシピ分解廃棄対象食材≫の廃棄データを『G_食材廃棄F』に登録する
							If cfP_CreateJidouSeisanF_Param(G_CON_EXEC_SHAI, xRecipeKbn, 9, xRecipeData(G_CON_RECDATA_SYKZCD, xIdx), xRecipeData(G_CON_RECDATA_SYKCNT, xIdx), _
													xRecipeData(G_CON_RECDATA_KAISOU, xIdx), xRecipeData(G_CON_RECDATA_JOUI_1, xIdx), _
													xRecipeData(G_CON_RECDATA_JOUI_2, xIdx)) = False Then Exit Function
						End If
					End If
				End If
			Next
		End If

	End If

	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■	
	' メニュー・半製品廃棄に伴う自動生産処理を実行する
	' ■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■	

	' 半製品廃棄かつ、自動生産対象の場合
	If CLng(vMenuKbn) = 1 And xFlgSeisan = True Then
		' 廃棄対象半製品の自動生産入庫データをG_自動生産F_廃棄に登録

		If cfP_CreateJidouSeisanF_Param(G_CON_EXEC_HAIK, G_CON_RECIPE_HANS, G_CON_INOUT_NYUK, "", 0, 0, 0, 0) = False Then Exit Function
	End If

	' 半製品廃棄で、自動生産対象でない場合以外に以下の処理を行う
	If Not (CLng(vMenuKbn) = 1 And xFlgSeisan = False And xFlgBunkai = False) Then
	
		' メニュー廃棄に連動して自動生産が発生する≪連動自動生産食材≫の一覧を取得
		xRendoCntIn = 0

		If cfP_GetTmpRecipe_Param(xRecipeKbn, G_CON_INOUT_NYUK, xRendoCntIn, xRendoDataIn) = False Then Exit Function

		' ▽▽▽ 取得した≪連動自動生産食材≫毎にループ ここから ▽▽▽
		If xRendoCntIn > 0 Then
			For xIdx = 0 To Ubound(xRendoDataIn, 2)

				xKeyCd = ""
'				xSqlWhereSub = ""
'				xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'
'				xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx) & "'"

				If cfP_ChkJidouSeisanF_Param(G_CON_EXEC_HAIK, 1, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

				' 存在チェックでデータがある場合、入庫数量、金額を加算する
				If xKeyCd <> "" Then
					If cfP_UpdateJidouSeisanF_Param(G_CON_EXEC_HAIK, 9, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function

				' 存在チェックでデータがない場合、データを新規登録する
				Else
					If cfP_CreateJidouSeisanF_Param(G_CON_EXEC_HAIK, xRecipeKbn, G_CON_INOUT_NYUK, xRendoDataIn(G_CON_RECDATA_SYKZCD, xIdx), _
					                                xRendoDataIn(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataIn(G_CON_RECDATA_KAISOU, xIdx), _
					                                xRendoDataIn(G_CON_RECDATA_JOUI_1, xIdx), xRendoDataIn(G_CON_RECDATA_JOUI_2, xIdx)) = False Then Exit Function
				End If
	
			Next
		End If
		' △△△ 取得した≪連動自動生産食材≫毎にループ ここまで △△△


		' ■ ≪廃棄対象食材≫と≪連動自動生産食材≫が自動生産入庫されることにより発生する自動生産出庫を
		' 　 ≪自動生産出庫食材≫の一覧として取得する
		xRendoCntOut = 0
		
		' 廃棄対象が自動生産対象の場合
		If xFlgSeisan = True Then
			xSyukoKbn = G_CON_SYUKO_SYUK	'自動生産出庫 + 出庫
		Else
			xSyukoKbn = G_CON_INOUT_SYUK	'自動生産出庫
		End If
		
		If cfP_GetTmpRecipe_Param(xRecipeKbn, xSyukoKbn, xRendoCntOut, xRendoDataOut) = False Then Exit Function

		' ▽▽▽ 取得した≪自動生産出庫食材≫毎にループ ここから ▽▽▽
		If xRendoCntOut > 0 Then
			For xIdx = 0 To Ubound(xRendoDataOut, 2)
				xKeyCd = ""

				If cfP_ChkJidouSeisanF_Param(G_CON_EXEC_HAIK, 2, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
			
				' 存在チェックでデータがある場合、出庫数量、金額を加算する
				If xKeyCd <> "" Then				
					If cfP_UpdateJidouSeisanF_Param(G_CON_EXEC_HAIK, 2, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
				' 存在チェックでデータがない場合、データを新規登録する
				Else

				' G_在庫Fの存在チェック
					xKeyCd = ""
					If cfP_ChkTankaSetZaikoF_Param(xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

					' 食材の場合
					If CLng(xRendoDataOut(G_CON_RECDATA_HANKBN, xIdx)) = 0 Then
						If cfP_CreateJidouSeisanFZaikoOrMaster_Param(G_CON_EXEC_HAIK, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function
					' 半製品の場合
					Else
						' 手動半製品、かつ在庫が存在する場合
						If (CLng(xRendoDataOut(G_CON_RECDATA_LOSKBN, xIdx)) = 1 Or CLng(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = 1) And xKeyCd <> "" Then
							If cfP_CreateJidouSeisanFFromZaiko_Param(G_CON_EXEC_HAIK, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx)) = False Then Exit Function
						' 配送部門設定=1(設定あり)、または最下層(4階層)の場合
						ElseIf CLng(xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = 1  Or CLng(xRendoDataOut(G_CON_RECDATA_KAISOU, xIdx)) = 4 Then
							If cfP_CreateJidouSeisanFZaikoOrMaster_Param(G_CON_EXEC_HAIK, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_HAISOU, xIdx)) = False Then Exit Function				
						Else
							If cfP_CreateJidouSeisanF_Param(G_CON_EXEC_HAIK, xRecipeKbn, G_CON_INOUT_SYUK, xRendoDataOut(G_CON_RECDATA_SYKZCD, xIdx), _
							                                xRendoDataOut(G_CON_RECDATA_SYKCNT, xIdx), xRendoDataOut(G_CON_RECDATA_KAISOU, xIdx), _
													        xRendoDataOut(G_CON_RECDATA_JOUI_1, xIdx), xRendoDataOut(G_CON_RECDATA_JOUI_2, xIdx)) = False Then

								Exit Function
							End If
						End If
					End If
				End If
			Next
		End If
		' △△△ 取得した≪自動生産出庫食材≫毎にループ ここまで △△△

		' G_自動生産F_廃棄に登録された自動生産入庫データを元にG_生産入庫Fを登録する

		' 自動生産入庫データの取得

		xJidouCntIn = 0
		If cfP_SelectJidouSeisanF_Param(G_CON_EXEC_HAIK, 1, 9, xJidouDataIn, xJidouCntIn) = False Then Exit Function

		' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
		If xJidouCntIn > 0 Then
			For xIdx = 0 To Ubound(xJidouDataIn, 2)
				' G_生産入庫Fの存在チェック
'				xSqlWhereSub = ""
'				xSqlWhereSub = xSqlWhereSub & "      JIDOU.入出庫区分 = 1 "	'1(入庫)
'				xSqlWhereSub = xSqlWhereSub & "  AND JIDOU.企業食材CD = '"	& xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx) & "'"	' 企業食材CD

				' G_生産入庫Fの存在チェック
				xKeyCd = ""
				If cfP_ChkSeisanNyuukoF_Param(xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
		
				' 既にデータが存在する場合は更新を行う
				If xKeyCd <> "" Then
					If cfP_UpdateSeisanNyuukoF_Param(G_CON_EXEC_HAIK, "+", xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
				' データが無い場合は登録を行う
				Else
					If cfP_CreateSeisanNyuukoF_Param(G_CON_EXEC_HAIK, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
				End If
			Next
		End If
		' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

		' G_自動生産F_廃棄に登録された自動生産出庫データを元にG_出庫Fを登録する

		' 自動生産出庫データの取得

		xJidouCntOut = 0

		If cfP_SelectJidouSeisanF_Param(G_CON_EXEC_HAIK, 2, 9, xJidouDataOut, xJidouCntOut) = False Then Exit Function

		' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
		If xJidouCntOut > 0 Then
			For xIdx = 0 To Ubound(xJidouDataOut, 2)
		
				' G_出庫Fの存在チェック
				xKeyCd = ""
				If cfP_ChkSyukkooF_Param(xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
				' 既にデータが存在する場合は更新を行う
				If xKeyCd <> "" Then
					If cfP_UpdateSyukkoF_Param(G_CON_EXEC_HAIK, "+", xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
				' データが無い場合は登録を行う
				Else
					If cfP_CreateSyukkoF_Param(G_CON_EXEC_HAIK, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx)) = False Then Exit Function
				End If
			Next
		End If
		' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△

		' G_自動生産F_廃棄に登録された自動生産入庫・出庫データを元にG_在庫Fを登録する

		' ○入庫

		' ▽▽▽ 取得した≪自動生産入庫データ≫毎にループ ここから ▽▽▽
		If xJidouCntIn > 0 Then
			For xIdx = 0 To Ubound(xJidouDataIn, 2)
				'------------------------------
				'入出庫区分： 1(入庫) 
				'------------------------------

				' G_在庫Fの存在チェック
				xKeyCd = ""
				If cfP_ChkZaikoF_Param(xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function

				' G_在庫Fの存在チェック
	
				' 既にデータが存在する場合は更新を行う
				If xKeyCd <> "" Then
					If cfP_UpdateZaikoF_Param(G_CON_EXEC_HAIK, "+", xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_NYUK) = False Then Exit Function
				' データが無い場合は登録を行う
				Else
					If cfP_CreateZaikoF_Param(G_CON_EXEC_HAIK, xJidouDataIn(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_NYUK) = False Then Exit Function
				End If
			Next
		End If
		' △△△ 取得した≪自動生産入庫データ≫毎にループ ここまで △△△

		' ○出庫

		' ▽▽▽ 取得した≪自動生産出庫データ≫毎にループ ここから ▽▽▽
		If xJidouCntOut > 0 Then
			For xIdx = 0 To Ubound(xJidouDataOut, 2)
				'------------------------------
				'入出庫区分： 2(出庫) 
				'------------------------------

				' G_在庫Fの存在チェック
				xKeyCd = ""
				If cfP_ChkZaikoF_Param(xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), xKeyCd) = False Then Exit Function
	
				' 既にデータが存在する場合は更新を行う
				If xKeyCd <> "" Then
					If cfP_UpdateZaikoF_Param(G_CON_EXEC_HAIK, "+", xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_SYUK) = False Then Exit Function
				' データが無い場合は登録を行う
				Else
					If cfP_CreateZaikoF_Param(G_CON_EXEC_HAIK, xJidouDataOut(G_CON_RECDATA_SYKZCD, xIdx), G_CON_INOUT_SYUK) = False Then Exit Function
				End If
			Next
		End If
		' △△△ 取得した≪自動生産出庫データ≫毎にループ ここまで △△△
	End If

	' G_食材廃棄Fに登録された食材廃棄データをG_出庫Fを登録する

	' G_食材廃棄Fデータの取得
	xHaikiCnt = 0
	
	If cfP_SelectJidouSeisanF_Param(G_CON_EXEC_SHAI, 9, 0, xHaikiData, xHaikiCnt) = False Then Exit Function

	' ○食材廃棄

	' ▽▽▽ 取得した≪食材廃棄データ≫毎にループ ここから ▽▽▽
	If xHaikiCnt > 0 Then
		For xIdx = 0 To Ubound(xHaikiData, 2)

			' G_在庫Fの存在チェック
			xKeyCd = ""
			If cfP_ChkZaikoF_Param(xHaikiData(0, xIdx), xKeyCd) = False Then Exit Function
	
			' 既にデータが存在する場合は更新を行う
			If xKeyCd <> "" Then
			    If afUpdateZaikoFFromHaiki("+", xHaikiData(0, xIdx), vMenuKbn) = False Then Exit Function
			' データが無い場合は登録を行う
			Else
			    If afCreateZaikoFFromHaiki(xHaikiData(0, xIdx), vMenuKbn) = False Then Exit Function
			End If
		Next
	End If
	' △△△ 取得した≪食材廃棄データ≫毎にループ ここまで △△△
		
	afJidouSeisan = True

End function
%>

<%
Function afGetSyokuzaiM(ByRef rSyokuzaiM) 
'************************************************************************
'* 関数名　　: afChkSyokuzaiM
'* 機能概要　: M_企業食材より半製品のマスタ情報を取得する
'* 引数　　　: なし
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: 2013/10/07   Rev 13.10.7 新規作成 by 福岡
'*           : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*           : Rev 16.5.24  NOLOCKヒント追加 by 高木
'************************************************************************
	Dim xModuleNm
	Dim xResultCode
	Dim xSql
	Dim xParameterList
    Dim xRecCnt
	  
    afGetSyokuzaiM = False

	xModuleNm = "afGetSyokuzaiM(" & P_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

    'M_企業食材データの取得
    
    xSql = "SELECT ロス管理対象区分, 配送部門CD, 配送区分 FROM M_企業食材 WITH(NOLOCK) "
    xSql = xSql & "WHERE 企業CD     = ? "
    xSql = xSql & "  AND 企業食材CD = ? "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKeyCd, 13)	    '-- 企業食材CD…Varchar(13)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xRecCnt, rSyokuzaiM, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
	    afGetSyokuzaiM = True		
    End Select

	Set xParameterList = Nothing

End function
%>

<%
function afGetGyotaiM(rGyotaiCd)
'************************************************************************
'*  関数名　　: function afGetGyotaiM() 
'*  版数　　　: 001
'*  機能概要　: 業態CD取得
'*  引数　　　: rGyotaiCd  :  業態CD
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2013/10/07   Rev 13.10.7 新規作成 by 福岡
'*            : Rev 16.5.24  NOLOCKヒント追加 by 高木
'************************************************************************
 	Dim xModuleNm
	Dim xResultCode
	Dim xSql
	Dim xParameterList
    Dim xRecCnt

	afGetGyotaiM = False

	Set xParameterList = New ParameterList
	
	'M_店舗から業態CD取得
	xSql = ""
	xSql = "SELECT 業態CD"
	xSql =  xSql & " FROM M_店舗 WITH(NOLOCK) "
	xSql =  xSql & " WHERE 企業CD = ? " 
	xSql =  xSql & " AND 店舗CD   = ? "
	Call xParameterList.AddNumeric(apintKigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rGyotaiCd, xModuleNm, SESSION("PROCID"), apblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetGyotaiM = True
    End Select

    Set xParameterList = Nothing
	
End function
%>
