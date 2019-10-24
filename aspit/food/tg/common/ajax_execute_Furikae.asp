<%

Dim afstrLogonUserId
Dim afstrStartUpDateTime
Dim afintMeisai_DenpyouBangou
Dim afstrLogName
Dim afblnConst_DebugMode
Dim aflngLogonKigyoCd        '-- ログイン企業CD
Dim afintKessanDay
Dim afintGatsudoFlg
'

'************************************************************************
'*  ファイル名	: ajax_execute_Furikae.asp
'*  機能概要	: 振替伝票登録処理
'*  引数		: ByVal mKamoku		    : 振替元科目CD(IN)
'*              : ByVal mTenpo		    : 振替元店舗CD(IN)
'*              : ByVal mBumon		    : 振替元部門CD(IN)
'*              : ByVal sKamoku		    : 振替先科目CD(IN)
'*              : ByVal sTenpo		    : 振替先店舗CD(IN)
'*              : ByVal sBumon		    : 振替先部門CD(IN)
'*              : ByVal fNowTime		: アプリケーション起動日時(IN)
'*              : Byval fFurikaeDay	    : 振替日(IN)
'*              : ByVal fValue		    : 入力区分[1：食材 2：ﾒﾆｭｰ](IN)
'*              : ByVal fBiko			: 備考(IN)
'*              : ByVal fDenpyoNumber	: 伝票番号(IN)
'*              : ByVal fTableKubun	    : 実行処理区分[1：振替伝票 2：振替一括入力](IN)
'*              :
'*              : ByRef rStat			: 実行結果ステータス(OUT)
'*              :                       :   データ無し     ："SQL_DATA_NONE"  
'*              :                       :   SQLタイムアウト："SQL_NG"
'*              :                       :   振替金額超過   ："FURIKAE_OVER"
'*              :                       :   伝票番号超過   ："NUMBER_OVER_NG"
'*              :                       :   締日エラー     ："SHIMEBI_ERROR"
'*              :                       :   データ削除     ："SQL_DATA_DEL"
'*              :                       :   エラー         ："ERROR"
'*              : ByRef rDenpyouNo	    : 処理した伝票番号(OUT)
'*  備考        :
'*  更新履歴	: Rev 13.10.08 新規作成 by 成尾
'*              : Rev 13.11.05 共通関数化 by minenaga
'*              : Rev 13.11.06 引数追加 By 成尾
'*              : Rev 15.8.3   振替伝票番号のCintでオーバーフローするバグ修正 By 鈴木
'*              : Rev 15.8.6   新規登録時、振替数量が全て０の場合の振替データの不整合対応 by 高木
'*              : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function asExecute_Furikae(ByVal mKamoku,ByVal mTenpo,ByVal mBumon,ByVal sKamoku,ByVal sTenpo,ByVal sBumon, ByVal fNowTime, Byval fFurikaeDay , ByVal fValue, ByVal fBiko, ByVal fDenpyoNumber, ByVal fTableKubun, ByRef rStat, ByRef rDenpyouNo)

	Dim xIdx
	Dim xSql
	Dim xSecond
	Dim xParameterList
	Dim xintResult
    Dim xRecCnt
    Dim xResultCode
   
    Dim xZaikoCntrollCnt
    Dim xZaikoCntrollTbl()
    
    Dim xFurikaeKingakuGoukeiCnt
    Dim xFurikaeKingakuGoukeiTbl()
    
    Dim xTempCnt
    Dim xTempTbl()
    
    Dim xStartDay
    Dim xEndDay
	
	' 【パラメータ格納変数】
	
	Dim xintNyuryokuHouhou      '-- 処理区分　1.食材/半製品　2.ﾒﾆｭｰ
	Dim xintTableKubun          '-- テーブル区分 1.WTS_振替伝票MF_食材 2.WG_食材振替一括入力
	Dim xstrFurikaebi           '-- 振替日
    Dim xstrBikou               '-- 備考
    
    Dim xstrTableName           '-- WTS_振替伝票MF_食材 / WG_食材振替一括入力
    
    
    Dim xintFurikaeMotoKamokuCd '-- 振替元科目CD
    Dim xintFurikaeMotoTenpoCd  '-- 振替元店舗CD
    Dim xintFurikaeMotoBumonCd  '-- 振替元部門CD
    
    Dim xintFurikaeSakiKamokuCd '-- 振替先科目CD
    Dim xintFurikaeSakiTenpoCd  '-- 振替先店舗CD
    Dim xintFurikaeSakiBumonCd  '-- 振替先部門CD
    
    Dim xintFurikaeKingaku      '-- 振替金額
	
    Set xParameterList = New ParameterList
    xintFurikaeKingaku = 0
    
    afstrLogName = SESSION("PROCID")    '-- ログ名
    afblnConst_DebugMode = False

	'--------------------------------------------------
	' POSTされた値を取得
	'　※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'--------------------------------------------------
	
	' SESSION
	aflngLogonKigyoCd            = cfTryCLng(Trim(Session("wk_ComCd")), 0)
	afstrLogonUserId	        = Trim(Session("LogonId"))
    
    afstrStartUpDateTime        = fNowTime
    afintMeisai_DenpyouBangou   = Clng(fDenpyoNumber)
    xintNyuryokuHouhou          = fValue
    xstrFurikaebi               = fFurikaeDay
    xstrBikou                   = fBiko
    
    xintFurikaeMotoKamokuCd     = mKamoku
    xintFurikaeMotoTenpoCd      = mTenpo
    xintFurikaeMotoBumonCd      = mBumon
    
    xintFurikaeSakiKamokuCd     = sKamoku
    xintFurikaeSakiTenpoCd      = sTenpo
    xintFurikaeSakiBumonCd      = sBumon
    
    xintTableKubun = fTableKubun
    
    if xintTableKubun = 1 then
        xstrTableName = "WTS_振替伝票MF_食材"
    elseif xintTableKubun = 2 then
        xstrTableName = "WG_食材振替一括入力"
    elseif xintTableKubun = 3 then
        xstrTableName = "WG_本部振替未確定一覧"
    else
        Exit Function
    end if
    
    afblnConst_DebugMode = False    '初期値でFalse
    
    asExecute_Furikae = False
    
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Function
	End If

	
	'--------------------
	' --前処理--
	'--------------------
	' ■■(1):入力可能ﾁｪｯｸ■■
    xSql = ""
    xSql = xSql & "SELECT" 
    xSql = xSql & " [M_在庫ｺﾝﾄﾛｰﾙ].[締年月]"
   
    xSql = xSql & "FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
    xSql = xSql & "WHERE"
    xSql = xSql & " [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = ?"
    Call xParameterList.AddNumeric(aflngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		agstrShimeNengetsu = xTempTbl(0,0)
		'決算日＆月度ﾌﾗｸﾞを取得
	    If Not(afGetKessanDayGatsudoFlg(afintKessanDay, afintGatsudoFlg, rStat)) Then
		    Exit Function
	    End If
		Call csGetGetudoDate(xTempTbl(0,0),afintKessanDay, afintGatsudoFlg,xStartDay,xEndDay)
		If xEndDay < xstrFurikaebi Then
		    ' 振替日が月度終了日以降だった場合エラーを返す。
		    rStat = "SHIMEBI_ERROR"
		    'Exit Function
		End If
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asExecute_Furikae(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
		rStat = "SQL_DATA_NONE"
		Exit Function
    Case Else
        'SQL_NG
	    rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
		Exit Function
    End Select

    Call xParameterList.Clear()
	' ■■M_在庫ｺﾝﾄﾛｰﾙ　ﾃﾞｰﾀ取得■■
    xSql = ""
    xSql = xSql & "SELECT" 
    xSql = xSql & " [M_在庫ｺﾝﾄﾛｰﾙ].[経費科目在庫計上区分]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分2]"
    xSql = xSql & "FROM [M_在庫ｺﾝﾄﾛｰﾙ]"
    xSql = xSql & "WHERE"
    xSql = xSql & " [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = ?"
    Call xParameterList.AddNumeric(aflngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	
	'SQL実行
    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,0, 5,0, xZaikoCntrollCnt, xZaikoCntrollTbl,"asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("asExecute_Furikae(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
		rStat = "SQL_DATA_NONE"
		Exit Function
    Case SQL_DATA_DEL
        rStat = "SQL_DATA_DEL"
        Exit Function
    Case Else
        'SQL_NG
	    rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
		Exit Function
    End Select

	Call xParameterList.Clear()
	
	'■■■■■■■■■■■■■■■■■■■■■■■■■
	' ヘッダファイル
	'■■■■■■■■■■■■■■■■■■■■■■■■■
	
	' 振替金額の合計取得
    xSql = ""
    If xintNyuryokuHouhou = 1 Then
        if xintTableKubun = 1 then
            xSql = " SELECT SUM([金額])"
            xSql = xSql & " FROM " & xstrTableName
	        xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND 企業CD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND 作成日時 =  '" & afstrStartUpDateTime & "'"
        elseif xintTableKubun = 2 then
            xSql = " SELECT 振替金額"
            xSql = xSql & " FROM " & xstrTableName
	        xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND 企業CD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND 作成日時 =  '" & afstrStartUpDateTime & "'"
	        xSql = xSql & " AND 振替元店舗CD = " & xintFurikaeMotoTenpoCd
	        xSql = xSql & " AND 振替元部門CD = " & xintFurikaeMotoBumonCd
	        xSql = xSql & " AND 振替先店舗CD = " & xintFurikaeSakiTenpoCd
	        xSql = xSql & " AND 振替先部門CD = " & xintFurikaeSakiBumonCd
	        if afintMeisai_DenpyouBangou = 0 Then
	            xSql = xSql & " AND 振替伝票番号 = -1 "
	        else
	            xSql = xSql & " AND 振替伝票番号 = " & afintMeisai_DenpyouBangou
	        end if
	        
        elseif xintTableKubun = 3 then
            xSql = " SELECT SUM([発注金額])"
            xSql = xSql & " FROM " & xstrTableName
	        xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND 企業CD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND 作成日時 =  '" & afstrStartUpDateTime & "'"
	        xSql = xSql & " AND 振替元店舗CD = " & xintFurikaeMotoTenpoCd
	        xSql = xSql & " AND 振替先店舗CD = " & xintFurikaeSakiTenpoCd
	        xSql = xSql & " AND 振替先部門CD = " & xintFurikaeSakiBumonCd
	        xSql = xSql & " AND 振替日 = '" & xstrFurikaebi & "'"
	        xSql = xSql & " AND 振替伝票番号 = " & afintMeisai_DenpyouBangou
        end if
    	'xSql = xSql & " FROM " & xstrTableName
	    'xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	    'xSql = xSql & " AND 企業CD = " &  aflngLogonKigyoCd
	    'xSql = xSql & " AND 作成日時 =  '" & afstrStartUpDateTime & "'"
	    
	    'if xintTableKubun = 3 Then
	    '    xSql = xSql & " AND 振替元店舗CD = " & xintFurikaeMotoTenpoCd
	    '    xSql = xSql & " AND 振替先店舗CD = " & xintFurikaeSakiTenpoCd
	    '    xSql = xSql & " AND 振替先部門CD = " & xintFurikaeSakiBumonCd
	    '    xSql = xSql & " AND 振替日 = " & xintFurikaeSakiBumonCd
	    '    xSql = xSql & " AND 振替伝票番号 = " & afintMeisai_DenpyouBangou
	    '    xSql = xSql & " GROUP BY 企業CD,振替元店舗CD,振替先店舗CD,振替日,振替伝票番号 "
	    'End if
	    
    Else
        xSql = xSql & " SELECT SUM([金額])"
    	xSql = xSql & " FROM [WTS_振替伝票MF_ﾒﾆｭｰ食材]"
	    xSql = xSql & " WHERE [WTS_振替伝票MF_ﾒﾆｭｰ食材].[SESSIONID] = '" & Session.SessionID & "'" 
	    xSql = xSql & " AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].[企業CD] = " &  aflngLogonKigyoCd
	    xSql = xSql & " AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].[作成日時] =  '" & afstrStartUpDateTime & "'"
    End If
	
	'SQL実行
    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,0, 5,0, xFurikaeKingakuGoukeiCnt, xFurikaeKingakuGoukeiTbl,"asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("asExecute_Furikae(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
		rStat = "SQL_DATA_NONE"
		Exit Function
    Case SQL_DATA_DEL
        rStat = "SQL_DATA_DEL"
        Exit Function
    Case Else
        'SQL_NG
		rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
		Exit Function
    End Select

	Call xParameterList.Clear()
	
	' 振替金額合計の最大値チェック
	If ISNULL(xFurikaeKingakuGoukeiTbl(0,0)) Then
	    ''
	else
	    If CLng(xFurikaeKingakuGoukeiTbl(0,0)) > 99999999 Then
	        rStat = "FURIKAE_OVER"
	        Exit Function
	    End If
	End If
	
	
	
	'------------------------------
	' ヘッダファイル-新規伝票登録
	'------------------------------
	'###一括入力では常にINSET処理に変更
	if xintTableKubun = 2 then
	    afintMeisai_DenpyouBangou = 0
	end if
	
	if afintMeisai_DenpyouBangou = 0 Then
	
	    'ログイン企業内での最大番号+1を新規で割り当てる
        If Not afGet_FurikaeDenpyouBangou(aflngLogonKigyoCd, afintMeisai_DenpyouBangou, rStat) Then
            Exit Function
        End If
	    '最大番号が登録可能かどうか
	    If Not afGet_FurikaeInsertBool(aflngLogonKigyoCd, afintMeisai_DenpyouBangou, rStat) Then
            Exit Function
	    End If

	    
	    ' 新規の場合の処理
	    xSql = ""
	    xSql = xSql & "INSERT INTO [S_振替伝票HF]"
	    xSql = xSql & "  ("

        xSql = xSql & "  [S_振替伝票HF].[企業CD]"
        xSql = xSql & " ,[S_振替伝票HF].[振替伝票番号]"
        xSql = xSql & " ,[S_振替伝票HF].[振替日]"
        xSql = xSql & " ,[S_振替伝票HF].[備考]"
        
        xSql = xSql & " ,[S_振替伝票HF].[振替元科目CD]"
        xSql = xSql & " ,[S_振替伝票HF].[振替元店舗CD]"
        xSql = xSql & " ,[S_振替伝票HF].[振替元部門CD]"
                
        xSql = xSql & " ,[S_振替伝票HF].[振替先科目CD]"
        xSql = xSql & " ,[S_振替伝票HF].[振替先店舗CD]"
        xSql = xSql & " ,[S_振替伝票HF].[振替先部門CD]"
        
        xSql = xSql & " ,[S_振替伝票HF].[入力方法]"
        xSql = xSql & " ,[S_振替伝票HF].[振替金額]"
        xSql = xSql & " ,[S_振替伝票HF].[ﾕｰｻﾞID]"
        xSql = xSql & " ,[S_振替伝票HF].[更新日付]"
        xSql = xSql & ")"
	    
	    xSql = xSql & "  VALUES"
        xSql = xSql & "  ("
        xSql = xSql & " " & aflngLogonKigyoCd                   '-- ログイン企業CD
        xSql = xSql & " ," & afintMeisai_DenpyouBangou          '-- 伝票番号
        xSql = xSql & " ,'" & xstrFurikaebi & "'"               '-- 振替日
        xSql = xSql & " ,'" & xstrBikou & "'"                   '-- 備考
        
        xSql = xSql & " ," & xintFurikaeMotoKamokuCd            '-- 振替元科目CD
        xSql = xSql & " ," & xintFurikaeMotoTenpoCd             '-- 振替元店舗CD
        xSql = xSql & " ," & xintFurikaeMotoBumonCd             '-- 振替元部門CD
        
        xSql = xSql & " ," & xintFurikaeSakiKamokuCd            '-- 振替先科目CD
        xSql = xSql & " ," & xintFurikaeSakiTenpoCd             '-- 振替先店舗CD
        xSql = xSql & " ," & xintFurikaeSakiBumonCd             '-- 振替先部門CD
        
        xSql = xSql & " ," & xintNyuryokuHouhou                 '-- 入力方法
        If IsNull(xFurikaeKingakuGoukeiTbl(0,0)) Then
            xSql = xSql & " ," & xintFurikaeKingaku             '-- 振替金額
        'ElseIF xintNyuryokuHouhou = 2 Then
        '    xSql = xSql & " ," & xintFurikaeKingaku
        Else
            xSql = xSql & " ," & xFurikaeKingakuGoukeiTbl(0,0)  '-- 振替金額
        End If
        
        xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- ユーザーID
        xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- 更新日付
        
        xSql = xSql & ")"
	Else
	    '----------------------
	    ' ヘッダファイル-更新
	    '----------------------
	    xSql = ""
	    xSql = xSql & "UPDATE [S_振替伝票HF]"
	    xSql = xSql & "  SET " 
	    
	    xSql = xSql & "  [S_振替伝票HF].[振替日] = '" & xstrFurikaebi & "'" 
        xSql = xSql & " ,[S_振替伝票HF].[備考] = '" & xstrBikou & "'" 
        
        xSql = xSql & " ,[S_振替伝票HF].[振替元科目CD] = " & xintFurikaeMotoKamokuCd
        xSql = xSql & " ,[S_振替伝票HF].[振替元店舗CD] = " & xintFurikaeMotoTenpoCd
        xSql = xSql & " ,[S_振替伝票HF].[振替元部門CD] = " & xintFurikaeMotoBumonCd
                
        xSql = xSql & " ,[S_振替伝票HF].[振替先科目CD] = " & xintFurikaeSakiKamokuCd
        xSql = xSql & " ,[S_振替伝票HF].[振替先店舗CD] = " & xintFurikaeSakiTenpoCd 
        xSql = xSql & " ,[S_振替伝票HF].[振替先部門CD] = " & xintFurikaeSakiBumonCd
        
        xSql = xSql & " ,[S_振替伝票HF].[入力方法] = " & xintNyuryokuHouhou
        If IsNull(xFurikaeKingakuGoukeiTbl(0,0)) Then
            xSql = xSql & " ,[S_振替伝票HF].[振替金額] = " & xintFurikaeKingaku
        'ElseIF xintNyuryokuHouhou = 2 Then
        '    xSql = xSql & " ,[S_振替伝票HF].[振替金額] = " & xintFurikaeKingaku
        Else
            xSql = xSql & " ,[S_振替伝票HF].[振替金額] = " & xFurikaeKingakuGoukeiTbl(0,0)
        End If
        xSql = xSql & " ,[S_振替伝票HF].[ﾕｰｻﾞID] = '" & afstrLogonUserId & "'"
        xSql = xSql & " ,[S_振替伝票HF].[更新日付] = '" & afstrStartUpDateTime & "'"

		xSql = xSql & " WHERE "
		xSql = xSql & " [S_振替伝票HF].[企業CD] = " & aflngLogonKigyoCd 
		xSql = xSql & " AND [S_振替伝票HF].[振替伝票番号] = " & afintMeisai_DenpyouBangou
		
	End If
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
		Set xParameterList = Nothing
		Exit Function        
    End If

	Call xParameterList.Clear()
	
	
	'■■■■■■■■■■■■■■■■■■■■■■■■■
	' 明細ファイル(DEL/INS)
	'■■■■■■■■■■■■■■■■■■■■■■■■■
	'----------------------------------------------------
	' S_振替伝票MF_食材をDEL/INS
	'----------------------------------------------------
	xSql = ""	
	' DELETE
	xSql = xSql & " DELETE FROM "
	xSql = xSql & " [S_振替伝票MF_食材]" 

	' WHERE
	xSql = xSql & " WHERE "
	xSql = xSql & "     [S_振替伝票MF_食材].[振替伝票番号] =  " & afintMeisai_DenpyouBangou
	xSql = xSql & " AND [S_振替伝票MF_食材].[企業CD] =  " & aflngLogonKigyoCd

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
		Set xParameterList = Nothing
		Exit Function        
    End If
    
    Call xParameterList.Clear()
	
	' INSERT
	If xintNyuryokuHouhou = 1 Then
        ' 【　食　材　】を選択している場合	    
	    xSql = ""
	    xSql = xSql & "INSERT INTO [S_振替伝票MF_食材] "
	    xSql = xSql & "  ("

        xSql = xSql & "  [S_振替伝票MF_食材].[企業CD]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[振替伝票番号]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[行番号]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[企業食材CD]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[振替数量]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[振替単価]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[振替金額]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[摘要]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[ﾕｰｻﾞID]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[更新日付]"

        xSql = xSql & ")"
    	
    	if xintTableKubun = 1 then
            xSql = xSql & "  SELECT "
            xSql = xSql & " " & aflngLogonKigyoCd                  '-- ログイン企業CD
            xSql = xSql & " ," & afintMeisai_DenpyouBangou          '-- 伝票番号
            if Clng(fDenpyoNumber) = 0 then							'-- 行番号
		        '-- 新規登録時、振替数量が0のデータは登録しないため行番号の再付番
	            xSql = xSql & " ,ROW_NUMBER() OVER(ORDER BY 行番号) AS 行番号"        
			else
	            xSql = xSql & " ,行番号"
			end if
            xSql = xSql & " ,企業食材CD"    '-- 企業食材CD
            xSql = xSql & " ,振替数量"      '-- 振替数量
            xSql = xSql & " ,単価"          '-- 振替単価
            xSql = xSql & " ,金額"          '-- 振替金額
            xSql = xSql & " ,摘要"          '-- 摘要
            xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- ﾕｰｻﾞID
            xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- 更新日付
            xSql = xSql & " FROM " & xstrTableName
	        xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND 企業CD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND 作成日時 =  '" & afstrStartUpDateTime & "'"
            if Clng(fDenpyoNumber) = 0 then
		        '-- 新規登録時、振替数量が0のデータは登録しない
		        xSql = xSql & " AND 振替数量 > 0 "
		    end if
        elseif xintTableKubun = 2 then
            xSql = xSql & "  SELECT "
            xSql = xSql & " " & aflngLogonKigyoCd                  '-- ログイン企業CD
            xSql = xSql & " ,S_振替伝票HF.振替伝票番号"               '-- 伝票番号
            'xSql = xSql & " ,1"        '-- 行番号
            xSql = xSql & " ,ROW_NUMBER() OVER(ORDER BY S_振替伝票HF.企業CD) AS 行番号"        '-- 行番号
            xSql = xSql & " ,WG_食材振替一括入力.企業食材CD"    '-- 企業食材CD
            xSql = xSql & " ,WG_食材振替一括入力.振替数量"     '-- 振替数量
            xSql = xSql & " ,WG_食材振替一括入力.振替単価"          '-- 振替単価
            xSql = xSql & " ,WG_食材振替一括入力.振替金額"          '-- 振替金額
            xSql = xSql & " ,''"          '-- 摘要
            xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- ﾕｰｻﾞID
            xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- 更新日付
            xSql = xSql & " FROM S_振替伝票HF"
            xSql = xSql & " INNER JOIN WG_食材振替一括入力 "
            xSql = xSql & " ON S_振替伝票HF.企業CD = WG_食材振替一括入力.企業CD "
            xSql = xSql & " AND S_振替伝票HF.振替日 = WG_食材振替一括入力.振替日 "
            xSql = xSql & " AND S_振替伝票HF.振替元店舗CD = WG_食材振替一括入力.振替元店舗CD "
            xSql = xSql & " AND S_振替伝票HF.振替元部門CD = WG_食材振替一括入力.振替元部門CD "
            xSql = xSql & " AND S_振替伝票HF.振替先店舗CD = WG_食材振替一括入力.振替先店舗CD "
            xSql = xSql & " AND S_振替伝票HF.振替先部門CD = WG_食材振替一括入力.振替先部門CD "
            xSql = xSql & " AND S_振替伝票HF.更新日付 = WG_食材振替一括入力.作成日時 "
	        xSql = xSql & " WHERE WG_食材振替一括入力.SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND S_振替伝票HF.企業CD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND S_振替伝票HF.更新日付 =  '" & afstrStartUpDateTime & "'"
	        xSql = xSql & " AND S_振替伝票HF.振替伝票番号 = " & afintMeisai_DenpyouBangou
	        ''追記(振替数量0のときデータ更新しないため)
	        xSql = xSql & " AND WG_食材振替一括入力.振替数量 > 0 "
	        xSql = xSql & " AND WG_食材振替一括入力.振替伝票番号 = -1 "
	    elseif xintTableKubun = 3 then
	        xSql = xSql & "  SELECT "
            xSql = xSql & " " & aflngLogonKigyoCd                  '-- ログイン企業CD
            xSql = xSql & " ,S_振替伝票HF.振替伝票番号"
            xSql = xSql & " ,ROW_NUMBER() OVER(ORDER BY S_振替伝票HF.企業CD) AS 行番号"        '-- 行番号
            xSql = xSql & " ,G_入荷予定F.企業食材CD"
            xSql = xSql & " ,G_入荷予定F.発注数量"
            xSql = xSql & " ,G_入荷予定F.発注単価"
            xSql = xSql & " ,G_入荷予定F.発注金額"
            xSql = xSql & " ,''"          '-- 摘要
            xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- ﾕｰｻﾞID
            xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- 更新日付
            xSql = xSql & " FROM S_振替伝票HF"
            xSql = xSql & " INNER JOIN G_入荷予定F"
            xSql = xSql & " ON G_入荷予定F.企業CD = S_振替伝票HF.企業CD AND "
            xSql = xSql & " G_入荷予定F.店舗CD = S_振替伝票HF.振替先店舗CD AND "
            xSql = xSql & " G_入荷予定F.部門CD = S_振替伝票HF.振替先部門CD AND "
            xSql = xSql & " G_入荷予定F.配送部門CD = S_振替伝票HF.振替元店舗CD "
            xSql = xSql & "  AND G_入荷予定F.納品日 = S_振替伝票HF.振替日 "
         
            xSql = xSql & "  INNER JOIN WG_本部振替未確定一覧 ON"
            xSql = xSql & "  WG_本部振替未確定一覧.企業CD = G_入荷予定F.企業CD AND"
            xSql = xSql & "  WG_本部振替未確定一覧.振替先店舗CD = G_入荷予定F.店舗CD AND"
            xSql = xSql & "  WG_本部振替未確定一覧.振替先部門CD = G_入荷予定F.部門CD AND"
            xSql = xSql & "  WG_本部振替未確定一覧.振替元店舗CD = G_入荷予定F.配送部門CD AND"
            xSql = xSql & "  WG_本部振替未確定一覧.科目CD = G_入荷予定F.科目CD AND"
            xSql = xSql & "  WG_本部振替未確定一覧.納品日 = G_入荷予定F.納品日"
            xSql = xSql & "  LEFT JOIN VM_企業店舗食材 ON"
            xSql = xSql & "      G_入荷予定F.企業CD = VM_企業店舗食材.企業CD AND"
            xSql = xSql & "       G_入荷予定F.店舗CD = VM_企業店舗食材.店舗CD AND"
            xSql = xSql & "       G_入荷予定F.企業食材CD = VM_企業店舗食材.企業食材CD"
            
            '2013/10/10 Ver 005 G_振替Fから振替伝票番号を取得する
            xSql = xSql & "  LEFT JOIN G_振替F ON "
            xSql = xSql & "      G_入荷予定F.企業CD = G_振替F.企業CD AND "
            xSql = xSql & "       G_入荷予定F.店舗CD = G_振替F.振替先店舗CD AND "
            xSql = xSql & "       G_入荷予定F.部門CD = G_振替F.振替先部門CD AND "
            xSql = xSql & "       G_入荷予定F.配送部門CD = G_振替F.振替元店舗CD AND "
            xSql = xSql & "       G_入荷予定F.企業食材CD = G_振替F.企業食材CD AND "
            xSql = xSql & "       G_入荷予定F.納品日 = G_振替F.振替日"
            'xSql = xSql & "       G_入荷予定F.科目CD = G_振替F.科目CD "
            
            xSql = xSql & " WHERE WG_本部振替未確定一覧.SESSIONID = '" & Session.SessionID & "'" 
	        xSql = xSql & " AND S_振替伝票HF.企業CD = " &  aflngLogonKigyoCd
	        xSql = xSql & " AND S_振替伝票HF.更新日付 =  '" & afstrStartUpDateTime & "'"
	        xSql = xSql & " AND S_振替伝票HF.振替伝票番号 = " & afintMeisai_DenpyouBangou
	        xSql = xSql & " AND WG_本部振替未確定一覧.確定指定 = 1 "
            
            xSql = xSql & " AND  WG_本部振替未確定一覧.企業CD = " & aglngKigyoCd & " AND"
            xSql = xSql & "      WG_本部振替未確定一覧.作成日時 = '" & agstrWKDate & "'"
            xSql = xSql & " AND  G_入荷予定F.振替確定ﾌﾗｸﾞ=0 "
            ''追記(振替数量0のときデータ削除のため)
	        'xSql = xSql & " AND G_入荷予定F.発注数量 > 0 "
        else
            Exit Function
        end if
	    
	Else
	    ' 【　ﾒﾆｭｰ　】を選択している場合
	    xSql = ""
	    xSql = xSql & "INSERT INTO [S_振替伝票MF_食材]"
	    xSql = xSql & "  ("

        xSql = xSql & "  [S_振替伝票MF_食材].[企業CD]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[振替伝票番号]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[行番号]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[枝番号]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[ﾒﾆｭｰCD]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[企業食材CD]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[振替数量]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[振替単価]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[振替金額]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[摘要]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[ﾕｰｻﾞID]"
        xSql = xSql & " ,[S_振替伝票MF_食材].[更新日付]"

        xSql = xSql & ")"
    	    
	    xSql = xSql & "  SELECT "
        xSql = xSql & " " & aflngLogonKigyoCd                   '-- ログイン企業CD
        xSql = xSql & " ," & afintMeisai_DenpyouBangou          '-- 伝票番号
        if Clng(fDenpyoNumber) = 0 then							'-- 行番号
		    '-- 新規登録時、振替数量が0のデータは登録しないため行番号の再付番
	        xSql = xSql & " ,(SELECT 新行番号 FROM ("
	        xSql = xSql & "     SELECT ROW_NUMBER() OVER(ORDER BY 行番号) 新行番号,* FROM ("
	        xSql = xSql & "         SELECT DISTINCT SESSIONID,作成日時,企業CD,行番号,ﾒﾆｭｰCD FROM [WTS_振替伝票MF_ﾒﾆｭｰ食材]"
	        xSql = xSql & "         WHERE [WTS_振替伝票MF_ﾒﾆｭｰ食材].[SESSIONID] = '" & Session.SessionID & "'" 
	        xSql = xSql & "           AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].[企業CD] = " &  aflngLogonKigyoCd
	        xSql = xSql & "           AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].[作成日時] =  '" & afstrStartUpDateTime & "'"
	        xSql = xSql & "           AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].[振替数量] > 0 "
	        xSql = xSql & "         ) TMP_行番号再付番_sub"
	        xSql = xSql & "     ) TMP_行番号再付番"
	        xSql = xSql & "     WHERE [WTS_振替伝票MF_ﾒﾆｭｰ食材].SESSIONID = TMP_行番号再付番.SESSIONID"
	        xSql = xSql & "       AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].作成日時 = TMP_行番号再付番.作成日時"
	        xSql = xSql & "       AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].企業CD = TMP_行番号再付番.企業CD"
	        xSql = xSql & "       AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].ﾒﾆｭｰCD = TMP_行番号再付番.ﾒﾆｭｰCD"
	        xSql = xSql & " ) AS 行番号"
		else
            xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ食材].[行番号]"
		end if
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ食材].[枝番号]"        '-- 枝番号
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ食材].[ﾒﾆｭｰCD]"        '-- ﾒﾆｭｰCD
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ食材].[企業食材CD]"    '-- 企業食材CD
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ食材].[振替数量]"      '-- 振替数量
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ食材].[単価]"          '-- 振替単価
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ食材].[金額]"          '-- 振替金額
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ食材].[摘要]"          '-- 摘要
        xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- ﾕｰｻﾞID
        xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- 更新日付
    	
	    xSql = xSql & " FROM [WTS_振替伝票MF_ﾒﾆｭｰ食材]"
	    xSql = xSql & " WHERE [WTS_振替伝票MF_ﾒﾆｭｰ食材].[SESSIONID] = '" & Session.SessionID & "'" 
	    xSql = xSql & " AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].[企業CD] = " &  aflngLogonKigyoCd
	    xSql = xSql & " AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].[作成日時] =  '" & afstrStartUpDateTime & "'"
        if Clng(fDenpyoNumber) = 0 then
		    '-- 新規登録時、振替数量が0のデータは登録しない
		    xSql = xSql & " AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].[振替数量] > 0 "
		end if
	    xSql = xSql & " ORDER BY [WTS_振替伝票MF_ﾒﾆｭｰ食材].[行番号] ASC"
	    xSql = xSql & "         ,[WTS_振替伝票MF_ﾒﾆｭｰ食材].[枝番号] ASC"
	End If
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
		Set xParameterList = Nothing
		Exit Function        
    End If

    Call xParameterList.Clear()
    
    If xintNyuryokuHouhou = 2 Then
        '--------------------------------------------------
        ' S_振替伝票MF_ﾒﾆｭｰのDEL/INS
        '--------------------------------------------------
	    xSql = ""	
	    ' DELETE
	    xSql = xSql & " DELETE FROM "
	    xSql = xSql & " [S_振替伝票MF_ﾒﾆｭｰ]" 

	    ' WHERE
	    xSql = xSql & " WHERE "
	    xSql = xSql & "     [S_振替伝票MF_ﾒﾆｭｰ].[振替伝票番号] =  " & afintMeisai_DenpyouBangou
	    xSql = xSql & " AND [S_振替伝票MF_ﾒﾆｭｰ].[企業CD] =  " & aflngLogonKigyoCd
	    
	    'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
		    Set xParameterList = Nothing
		    Exit Function        
        End If

        Call xParameterList.Clear()
	    
	    ' INSERT
	    xSql = ""
	    xSql = xSql & "INSERT INTO [S_振替伝票MF_ﾒﾆｭｰ]"
	    xSql = xSql & "  ("

        xSql = xSql & "  [S_振替伝票MF_ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & " ,[S_振替伝票MF_ﾒﾆｭｰ].[振替伝票番号]"
        xSql = xSql & " ,[S_振替伝票MF_ﾒﾆｭｰ].[行番号]"
        xSql = xSql & " ,[S_振替伝票MF_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " ,[S_振替伝票MF_ﾒﾆｭｰ].[振替数量]"
        xSql = xSql & " ,[S_振替伝票MF_ﾒﾆｭｰ].[売価]"
        xSql = xSql & " ,[S_振替伝票MF_ﾒﾆｭｰ].[売価金額]"
        xSql = xSql & " ,[S_振替伝票MF_ﾒﾆｭｰ].[原価]"
        xSql = xSql & " ,[S_振替伝票MF_ﾒﾆｭｰ].[原価金額]"
        xSql = xSql & " ,[S_振替伝票MF_ﾒﾆｭｰ].[ﾕｰｻﾞID]"
        xSql = xSql & " ,[S_振替伝票MF_ﾒﾆｭｰ].[更新日付]"

        xSql = xSql & ")"
    	    
	    xSql = xSql & "  SELECT "
        xSql = xSql & " " & aflngLogonKigyoCd                   '-- ログイン企業CD
        xSql = xSql & " ," & afintMeisai_DenpyouBangou          '-- 振替伝票番号
        if Clng(fDenpyoNumber) = 0 then							'-- 行番号
		    '-- 新規登録時、振替数量が0のデータは登録しないため行番号の再付番
	        xSql = xSql & " ,ROW_NUMBER() OVER(ORDER BY [WTS_振替伝票MF_ﾒﾆｭｰ].[行番号]) AS 行番号"        
		else
            xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ].[行番号]"
		end if
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"        '-- ﾒﾆｭｰCD
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ].[振替数量]"      '-- 振替数量
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ].[売価]"          '-- 売価
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ].[売価金額]"      '-- 売価金額
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ].[原価]"          '-- 原価
        xSql = xSql & " ,[WTS_振替伝票MF_ﾒﾆｭｰ].[原価金額]"      '-- 原価金額
        xSql = xSql & " ,'" & afstrLogonUserId & "'"            '-- ﾕｰｻﾞID
        xSql = xSql & " ,'" & afstrStartUpDateTime & "'"        '-- 更新日付
    	
	    xSql = xSql & " FROM [WTS_振替伝票MF_ﾒﾆｭｰ]"
	    xSql = xSql & " WHERE [WTS_振替伝票MF_ﾒﾆｭｰ].[SESSIONID] = '" & Session.SessionID & "'" 
	    xSql = xSql & " AND [WTS_振替伝票MF_ﾒﾆｭｰ].[企業CD] = " &  aflngLogonKigyoCd
	    xSql = xSql & " AND [WTS_振替伝票MF_ﾒﾆｭｰ].[作成日時] =  '" & afstrStartUpDateTime & "'"
        if Clng(fDenpyoNumber) = 0 then
		    '-- 新規登録時、振替数量が0のデータは登録しない
	        xSql = xSql & " AND [WTS_振替伝票MF_ﾒﾆｭｰ].[振替数量] > 0 "
		end if
	    xSql = xSql & " ORDER BY [WTS_振替伝票MF_ﾒﾆｭｰ].[行番号] ASC"
	    
	    'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asExecute_Furikae(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
		    Set xParameterList = Nothing
		    Exit Function        
        End If

        Call xParameterList.Clear()
	    
	End If
    '--------------------------------------------------
	' DB切断
	'--------------------------------------------------
	'cfCloseDatabase
	
	rStat = "SUCCESS"
	rDenpyouNo = afintMeisai_DenpyouBangou
	asExecute_Furikae = True

End function

function afGet_FurikaeDenpyouBangou(ByVal vlngLogonKigyoCd, ByRef rintMeisai_DenpyouBangou, ByRef rStat)
'************************************************************************
'*  関数名	    : afGet_FurikaeDenpyouBangou
'*  機能概要	: 最大振替伝票番号の取得処理
'*  備考		:
'*  更新履歴	: Rev 13.10.08 新規作成 by 成尾
'*              : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    
    Dim xSql
    Dim xMaxDenpyouBangouCnt
    Dim xMaxDenpyouBangouTbl()
    Dim xintResult
    Dim xintMaxDenpyouBangou
    Dim xResultCode
    
    Dim xParameterList
    Set xParameterList = New ParameterList
    
    
    afGet_FurikaeDenpyouBangou = False
    '--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	'If cfConnectDatabase = False Then
	'	Exit Function
	'End If

    ' ■■伝票番号（MAX値）取得■■
    xSql = ""	
	' SELECT
	xSql = xSql & " SELECT "
	xSql = xSql & " MAX([振替伝票番号])"
	' FROM
	xSql = xSql & " FROM "
	xSql = xSql & " [S_振替伝票HF]"
	' WHERE
	xSql = xSql & " WHERE "
	xSql = xSql & " [S_振替伝票HF].[企業CD] =  " & vlngLogonKigyoCd
	
	'SQL実行
    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,0, 5,0, xMaxDenpyouBangouCnt, xMaxDenpyouBangouTbl,"afGet_FurikaeDenpyouBangou(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT

    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGet_FurikaeDenpyouBangou(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
		rintMeisai_DenpyouBangou = 0
        Set xParameterList = Nothing
        afGet_FurikaeDenpyouBangou = True
        Exit Function
    Case SQL_DATA_DEL
        rStat = "SQL_DATA_DEL"
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    ' 最大行番号を取得
	If IsNull(xMaxDenpyouBangouTbl(0,0)) Then
	    rintMeisai_DenpyouBangou = 1
    Else
	    xintMaxDenpyouBangou = CLng(xMaxDenpyouBangouTbl(0,0))
	    rintMeisai_DenpyouBangou = xintMaxDenpyouBangou + 1
	End If

    Set xParameterList = Nothing

	afGet_FurikaeDenpyouBangou = True

End function



function afGet_FurikaeInsertBool(ByVal vlngLogonKigyoCd, ByVal vlngMaxDenpyouBangou, ByRef rStat)
'************************************************************************
'*  関数名	    : afGet_FurikaeInsertBool
'*  機能概要	: 最大番号が登録可能かどうか
'*  備考		:
'*  更新履歴	: Rev 13.10.08 新規作成 by 成尾
'*              : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

    Dim xSql
    Dim xDenpyouBangouCnt
    Dim xDenpyouBangouTbl()
    Dim xintResult
    Dim xDataExistBool   ''M_伝票管理に登録されているかどうか
    Dim xNowTime
    Dim xResultCode
    
    Dim xParameterList
    Set xParameterList = New ParameterList
    
    xNowTime = CStr(Now())
    
    
    afGet_FurikaeInsertBool = False
    xDataExistBool = False
	
	'#M_伝票管理 データ存在チェック
	xSql = ""	
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM "
	xSql = xSql & " [M_伝票管理]"
	xSql = xSql & " WHERE "
	xSql = xSql & " [M_伝票管理].[企業CD] =  " & vlngLogonKigyoCd

    xResultCode = cfSelectArrayData_CPT(xSql,xParameterList,xDenpyouBangouCnt,xDenpyouBangouTbl,"afGet_FurikaeInsertBool(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
	'検索データ無し
	    xDataExistBool = True    ''M_伝票管理に登録されていない
	    ''処理続行
    Case Else
	'エラー
		rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
		Exit Function
    End Select
	
	Call xParameterList.Clear()
	
	If xDataExistBool Then
	    'M_伝票管理に登録されていないときには登録を行う
	    xSql = ""
	    xSql = xSql & " INSERT INTO [M_伝票管理] ( "
	    xSql = xSql & " 企業CD "
	    xSql = xSql & " ,ユーザID "
	    xSql = xSql & " ,更新日付 "
	    xSql = xSql & " ) VALUES ( "
	    xSql = xSql & vlngLogonKigyoCd
	    xSql = xSql & ",'" & afstrLogonUserId & "'"
	    xSql = xSql & ",'" & xNowTime & "'"
	    xSql = xSql & " )"
	    
	    'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xDenpyouBangouCnt, "afGet_FurikaeInsertBool(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
	        Set xParameterList = Nothing
	        Exit Function
        End If

        Call xParameterList.Clear()
	    
	End If

    '#M_伝票管理 区間適合チェック
    xSql = ""	
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM "
	xSql = xSql & " [M_伝票管理]"
	xSql = xSql & " WHERE [M_伝票管理].[企業CD] =  " & vlngLogonKigyoCd
	xSql = xSql & " AND [M_伝票管理].[振替伝票番号最小値] <= " & vlngMaxDenpyouBangou
	xSql = xSql & " AND [M_伝票管理].[振替伝票番号最大値] >= " & vlngMaxDenpyouBangou

    xResultCode = cfSelectArrayData_CPT(xSql,xParameterList,xDenpyouBangouCnt,xDenpyouBangouTbl,"afGet_FurikaeInsertBool(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
	'検索データ無し
        rStat = "NUMBER_OVER_NG"
		Exit Function
    Case Else
	'エラー
		rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
		Exit Function
    End Select
	
	Call xParameterList.Clear()
	
	afGet_FurikaeInsertBool = True
    
End Function
%>

<%
function afUpdate(ByVal xSql, ByRef rStat)
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新
'*  引数　　　: ByVal xSql            : SQL文
'*            : ByRef rStat			  : 実行結果ステータス(OUT)
'*            :                       :   データ無し     ："SQL_DATA_NONE"  
'*            :                       :   SQLタイムアウト："SQL_NG"
'*            :                       :   更新日エラー   ："UPDATE_DATE_NG"
'*            :                       :   締日エラー     ："SHIMEBI_ERROR"
'*            :                       :   エラー         ："ERROR"
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/27 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:振替Ｆに振替単価更新処理追加 by宮本
'*            : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 
'*            :              関数化 by minenaga
'*            : Rev 15.7.21  振替元在庫F常時更新削除(バグ修正) by tamura
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim apobjCommand            'ｺﾏﾝﾄﾞ
    Dim apstrSQL                'SQL文
    Dim apstrErrDescription     'エラー情報
    Dim xResultCode

    afUpdate=false

	Dim xIdx
    Dim apintDataCnt				'データ件数
    Dim apstrDataTbl()				'データ
    Dim apintTempDataCnt			'データ件数
    Dim apstrTempDataTbl()			'データ

	Dim strDefaultNengetsu			'既定年月
	Dim MnyMaeFurikaeSuu            '変更前振替数量
	Dim MnyMaeFurikaeKingaku        '変更前振替金額
    Dim MnyFurikaeSuu_Sa			'振替数量
    Dim MnyFurikaeKingaku_Sa		'振替金額

	Dim lngWork                     'ワーク
	Dim strNengetsu                 '年月
	Dim strSaishinTanaoroshibi      '最新棚卸日
	Dim strTaisyouTsuki_Saishin     '処理対象月最新棚卸日
	Dim strFurikaeGetsudo           '振替月度
	Dim intTsukiKbn                 '月区分 (0:当月,1:翌月)
	Dim strGetsudoHanni_From        '月度範囲(From)
	Dim strGetsudoHanni_To          '月度範囲(To)
	
	'Rev 13.11.01
	Dim xintSakiKeihiKubun              '振替先経費区分
	Dim xintMotoKeihiKubun              '振替元経費区分
	Dim xlngforCount                    'ループカウント
	Dim xTouSyoniti					'当月初日
	Dim xTemp						'Temp

    Dim xTankaCnt                   '単価取得カウント
    Dim xstrTankaDataTbl()          '単価データテーブル
    Dim xTouSyoniti_Tanka           '当月初日を条件としたときの単価
    Dim xFurikaebi_Tanka            '振替日を条件としたときの単価
    
    Dim xIdx_Keihi                  '経費区分取得用インデックス(0：振替元/1：振替先)
    Dim xKeihi_KamokuCd             '経費区分取得用科目ワーク


	IF ISNULL(agstrShimeNengetsu) OR agstrShimeNengetsu = "" then
	    '在庫締年月が存在しない場合はシステム日付-1ヶ月度を使用する
		call csGetGetudo(DateAdd("m",-1,date()),agstrKessanbi,agintGetsudoFlg,strDefaultNengetsu)
	ELSE
	    '在庫締年月が存在する場合は在庫締年月+1ヶ月を使用する
		call csGetGetudo(DateAdd("m",1,agstrShimeNengetsu & "/01"),agstrKessanbi,agintGetsudoFlg,strDefaultNengetsu)
	end if

	call csGetGetudoDate(strDefaultNengetsu,agstrKessanbi,agintGetsudoFlg,xTouSyoniti,xTemp)

    '◆ワーク抽出
    
    ' Rev 13.11.01
    apstrSQL = xSql     ''引数SQLを格納
	
    xResultCode = cfSelectArrayData_CPT(apstrSQL, Nothing, apintDataCnt, apstrDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    '更新対象データ無し
        rStat = "SQL_DATA_NONE"
        exit function
    Case Else
    'エラー
        rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
        exit function
    End Select

	'件数分繰り返す
	for xIdx=0 to ubound(apstrDataTbl,2)
		
		'--------------------------------------------
		' ■経費区分を取得
		'--------------------------------------------
		apstrSQL = ""
		apstrSQL = apstrSQL & " SELECT "
		apstrSQL = apstrSQL & "    M_振替元.経費区分 "
		apstrSQL = apstrSQL & "   ,M_振替先.経費区分 "
		apstrSQL = apstrSQL & "   FROM "
		For xIdx_Keihi = 0 To 1
		    If xIdx_Keihi = 0 Then
		        xKeihi_KamokuCd = apstrDataTbl(20,xIdx)
		    Else
		        xKeihi_KamokuCd = apstrDataTbl(11,xIdx)
		    End If
		    apstrSQL = apstrSQL & "( SELECT M_科目.経費区分 "
		    If CInt(xKeihi_KamokuCd) <> 0 Then
			    '科目指定有りの場合
			    apstrSQL = apstrSQL & "  FROM M_科目 "
			    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
			    apstrSQL = apstrSQL & "   AND 科目CD = " & xKeihi_KamokuCd
		    Else
			    '食材の科目を取得
			    apstrSQL = apstrSQL & "  FROM M_企業食材 "
			    apstrSQL = apstrSQL & "  LEFT JOIN"
			    apstrSQL = apstrSQL & "       M_大分類"
			    apstrSQL = apstrSQL & "    ON M_企業食材.企業CD   = M_大分類.企業CD "
			    apstrSQL = apstrSQL & "   AND M_企業食材.大分類CD = M_大分類.大分類CD "
			    apstrSQL = apstrSQL & "  LEFT JOIN"
			    apstrSQL = apstrSQL & "       M_科目"
			    apstrSQL = apstrSQL & "    ON M_大分類.企業CD = M_科目.企業CD "
			    apstrSQL = apstrSQL & "   AND M_大分類.科目CD = M_科目.科目CD "
			    apstrSQL = apstrSQL & " WHERE M_企業食材.企業CD = " & aglngKigyoCd
			    apstrSQL = apstrSQL & "   AND M_企業食材.企業食材CD = " & apstrDataTbl(0,xIdx)
		    End If
		    If xIdx_Keihi = 0 Then
		        apstrSQL = apstrSQL & " ) AS M_振替元, "
		    Else
		        apstrSQL = apstrSQL & " ) AS M_振替先 "
		    End If
		Next
		'SQL実行
        xResultCode = cfSelectArrayData_CPT(apstrSQL, Nothing, apintTempDataCnt, apstrTempDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):SQL_DATA_NONE" & err.Description & "【SQL】" & apstrSQL, "Error", afstrLogName)
			rStat = "ERROR"
			exit function
        Case Else
            'SQL_NG
			rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
			exit function
        End Select

		'振替元経費区分
		xintMotoKeihiKubun = apstrTempDataTbl(0,0)
		'振替先経費区分
		xintSakiKeihiKubun = apstrTempDataTbl(1,0)
		
		'振替月度の設定
		call csGetGetudo(agstrFurikaebi,agstrKessanbi,agintGetsudoFlg,strFurikaeGetsudo)
		
		
		'****************************************************************
		' ◆◇◆◇◆ G_振替F 登録・更新 ◆◇◆◇◆
		'****************************************************************
		'振替IDが0の場合、新規データとなる
		lngWork = 0					'レコード件数
		MnyMaeFurikaeSuu = 0		'振替数量
		MnyMaeFurikaeKingaku = 0	'振替金額
		If CLng(apstrDataTbl(8,xIdx)) <> 0 then
			'◆振替ファイル存在チェック
			apstrSQL = ""
			apstrSQL = apstrSQL & "SELECT COUNT(*),ISNULL(SUM(振替数量),0),ISNULL(SUM(振替金額),0) "
			apstrSQL = apstrSQL & "  FROM G_振替F "
			apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd & " "
			apstrSQL = apstrSQL & " AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "
			apstrSQL = apstrSQL & " AND 振替元店舗CD = " & aglngMotoTenpoCd & " "
			apstrSQL = apstrSQL & " AND 振替元部門CD = " & aglngMotoBumonCd & " "
			apstrSQL = apstrSQL & " AND 振替先店舗CD = " & apstrDataTbl(1,xIdx) & " "
			apstrSQL = apstrSQL & " AND 振替先部門CD = " & apstrDataTbl(2,xIdx) & " "
			apstrSQL = apstrSQL & " AND 振替日 = '" & agstrFurikaebi & "' "
			apstrSQL = apstrSQL & " AND 科目CD = " & apstrDataTbl(11,xIdx) & " "
			apstrSQL = apstrSQL & " AND ID = " & apstrDataTbl(8,xIdx)
			apstrSQL = apstrSQL & " AND 振替伝票番号 = " & Clng(apstrDataTbl(21,xIdx))
			apstrSQL = apstrSQL & " AND 行番号 = " & Clng(apstrDataTbl(22,xIdx))
			apstrSQL = apstrSQL & " AND 枝番号 = " & Clng(apstrDataTbl(23,xIdx))
			'SQL実行
            xResultCode = cfSelectArrayData_CPT(apstrSQL, Nothing, apintTempDataCnt, apstrTempDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
            Case Else
                'SQL_NG
                rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
                Exit Function
            End Select

			
			lngWork = apstrTempDataTbl(0,0)					'レコード件数
			MnyMaeFurikaeSuu = apstrTempDataTbl(1,0)		'振替数量
			MnyMaeFurikaeKingaku = apstrTempDataTbl(2,0)	'振替金額
			
		end if

        Dim xParameterList

		'◆振替ファイル更新
		IF lngWork = 0 then		'振替ファイル未存在
		    Set xParameterList = New ParameterList
			apstrSQL = ""

			'振替数量が0以外の時
		    IF ccur(apstrDataTbl(3,xIdx)) <> 0 then
				apstrSQL = "INSERT INTO G_振替F(企業CD,振替元店舗CD,振替元部門CD,振替先店舗CD, "
				apstrSQL = apstrSQL & "振替先部門CD,振替日,納品日,振替区分,企業食材CD, "
				apstrSQL = apstrSQL & "確定日時,伝票発行区分,発注日,発注数量,振替数量, "
				apstrSQL = apstrSQL & "振替金額,振替単価,ﾕｰｻﾞID,更新日付, "
				apstrSQL = apstrSQL & "科目CD,管理番号,ﾋﾟｯｷﾝｸﾞ日 "
				apstrSQL = apstrSQL & ",配送パターンCD, 振替伝票番号 "
				apstrSQL = apstrSQL & ", 行番号, 枝番号 "
				apstrSQL = apstrSQL & ")VALUES( "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & aglngMotoTenpoCd & ", "
				apstrSQL = apstrSQL & aglngMotoBumonCd & "," & apstrDataTbl(1,xIdx) & ", "
				apstrSQL = apstrSQL & apstrDataTbl(2,xIdx) & ",'" & agstrFurikaebi & "', "
				apstrSQL = apstrSQL & "'" & apstrDataTbl(10,xIdx) & "'," & apstrDataTbl(12,xIdx) & ", "
				apstrSQL = apstrSQL & "'" & apstrDataTbl(0,xIdx) & "','" & agstrSysDate & "', "
				apstrSQL = apstrSQL & apstrDataTbl(13,xIdx) & ",'" & apstrDataTbl(6,xIdx) & "', "
				apstrSQL = apstrSQL & apstrDataTbl(14,xIdx) & "," & apstrDataTbl(3,xIdx) & ", "
				apstrSQL = apstrSQL & apstrDataTbl(5,xIdx) & "," & apstrDataTbl(4,xIdx) & ", "
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "', "
				apstrSQL = apstrSQL & apstrDataTbl(11,xIdx) & ","
				if isnull(apstrDataTbl(9,xIdx)) OR apstrDataTbl(9,xIdx)="" then
					apstrSQL = apstrSQL & "0"
				else
					apstrSQL = apstrSQL & apstrDataTbl(9,xIdx)
				end if
				apstrSQL = apstrSQL & ",'" & apstrDataTbl(16,xIdx) & "'"
				apstrSQL = apstrSQL & "," & apstrDataTbl(18,xIdx)   '配送パターンCD
				apstrSQL = apstrSQL & "," & apstrDataTbl(21,xIdx)   '振替伝票番号
				apstrSQL = apstrSQL & "," & apstrDataTbl(22,xIdx)   '行番号
				apstrSQL = apstrSQL & "," & apstrDataTbl(23,xIdx)   '枝番号
				apstrSQL = apstrSQL & ") "
			END if
		ELSE					'振替ファイル存在
		    Set xParameterList = New ParameterList
			apstrSQL = ""
			apstrSQL = "UPDATE G_振替F "
		    apstrSQL = apstrSQL & "SET 振替数量 =" & apstrDataTbl(3,xIdx) & ", "
		    apstrSQL = apstrSQL & "振替金額 =" & apstrDataTbl(5,xIdx) & ", "
		    apstrSQL = apstrSQL & "振替単価 =" & apstrDataTbl(4,xIdx) & ", "
			apstrSQL = apstrSQL & "配送パターンCD = " & apstrDataTbl(18,xIdx) & ", "
		    apstrSQL = apstrSQL & "ﾕｰｻﾞID ='" & Session("LogonID") & "', "
		    apstrSQL = apstrSQL & "更新日付 ='" & agstrSysDate & "' "
		    apstrSQL = apstrSQL & " WHERE 企業CD =" & aglngKigyoCd & " "
		    apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "
		    apstrSQL = apstrSQL & "AND 振替元店舗CD =" & aglngMotoTenpoCd & " "
		    apstrSQL = apstrSQL & "AND 振替元部門CD =" & aglngMotoBumonCd & " "
		    apstrSQL = apstrSQL & "AND 振替先店舗CD =" & apstrDataTbl(1,xIdx) & " "
		    apstrSQL = apstrSQL & "AND 振替先部門CD =" & apstrDataTbl(2,xIdx) & " "
		    apstrSQL = apstrSQL & "AND 科目CD =" & apstrDataTbl(11,xIdx) & " "
			if isnull(apstrDataTbl(9,xIdx)) OR apstrDataTbl(9,xIdx)="" then
				apstrSQL = apstrSQL & "AND 管理番号 = 0 "
			else
				apstrSQL = apstrSQL & " AND 管理番号 = " & apstrDataTbl(9,xIdx) & " "
			end if
			apstrSQL = apstrSQL & " AND ID = " & apstrDataTbl(8,xIdx)
		    apstrSQL = apstrSQL & " AND 振替伝票番号 = " & apstrDataTbl(21,xIdx)
			apstrSQL = apstrSQL & " AND 行番号 = " & apstrDataTbl(22,xIdx)
			apstrSQL = apstrSQL & " AND 枝番号 = " & apstrDataTbl(23,xIdx)
			
		END if
		
		Dim xRecCnt
		
		
		'SQL実行
        If apstrSQL <> "" Then
            xResultCode = cfExecuteSql_CPT(apstrSQL, xParameterList, xRecCnt, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
            If xResultCode <> SQL_SUCCESS Then
                rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
	            Set xParameterList = Nothing
	            Exit function
            End If
            
        End If
        
        Set xParameterList = Nothing
		
		'◆差分計算
		MnyFurikaeSuu_Sa = cdbl(apstrDataTbl(3,xIdx)) - cdbl(MnyMaeFurikaeSuu)
		MnyFurikaeKingaku_Sa = cdbl(apstrDataTbl(5,xIdx)) - cdbl(MnyMaeFurikaeKingaku)
		
		'****************************************************************
		' ◆◇◆◇◆ G_在庫F 登録・更新 （振替先店舗） ◆◇◆◇◆
		'****************************************************************
		'最新棚卸日の取得
		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "

		strSaishinTanaoroshibi = ""		'一旦初期化

        xResultCode = cfSelectArrayData_CPT(apstrSQL, Nothing, apintTempDataCnt, apstrTempDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
		'検索データ無し
			strSaishinTanaoroshibi = "1900/01/01"	'既定値セット
        Case Else
            'SQL_NG
            rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
            Exit Function
        End Select

		'strSaishinTanaoroshibiが空白の場合、データが存在するので抽出値セット ← MAXなのでNULLがありえる
		IF ISNULL(strSaishinTanaoroshibi) or strSaishinTanaoroshibi = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL対策
				strSaishinTanaoroshibi = "1900/01/01"	'既定値セット
			else
				strSaishinTanaoroshibi = apstrTempDataTbl(0,0)
			end if
		end if

		'◆処理対象月最新棚卸日の取得
		call csGetGetudoDate(strFurikaeGetsudo,agstrKessanbi,agintGetsudoFlg, _ 
								strGetsudoHanni_From,strGetsudoHanni_To)

		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND 年月日 BETWEEN '" & strGetsudoHanni_From & "' "
		apstrSQL = apstrSQL & "           AND '" & strGetsudoHanni_To & "' "

		strTaisyouTsuki_Saishin = ""	'一旦初期化
        xResultCode = cfSelectArrayData_CPT(apstrSQL, Nothing, apintTempDataCnt, apstrTempDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
		'検索データ無し
			strTaisyouTsuki_Saishin =  "1900/01/01"	'既定値セット
        Case Else
		'エラー
            rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
            exit function
        End Select

		'strTaisyouTsuki_Saishinが空白の場合、データが存在するので抽出値セット ← MAXなのでNULLがありえる
		IF ISNULL(strTaisyouTsuki_Saishin) or strTaisyouTsuki_Saishin = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL対策
				strTaisyouTsuki_Saishin =  "1900/01/01"	'既定値セット
			else
				strTaisyouTsuki_Saishin = apstrTempDataTbl(0,0)
			end if
		end if

		'◆在庫ファイル存在チェック
		apstrSQL = "SELECT 企業CD,年月 FROM G_在庫F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "

		lngWork = "Z"
		strNengetsu = "Z"

        xResultCode = cfSelectArrayData_CPT(apstrSQL, Nothing, apintTempDataCnt, apstrTempDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
		'検索データ無し
			'初期化
			lngWork = ""
			strNengetsu = ""
        Case Else
		'エラー
            rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
            exit function
        End Select

		'lngWorkがダミー値の場合、データが存在するので抽出値セット
		IF lngWork = "Z" then
			lngWork = apstrTempDataTbl(0,0)
			strNengetsu = apstrTempDataTbl(1,0)	
		end if

		'◆月区分の設定
		IF ISNULL(strNengetsu) or strNengetsu = "" then
		    strNengetsu = strDefaultNengetsu
		end if

		'更新可能年月か
		IF (strFurikaeGetsudo <> strNengetsu) AND _ 
		     (strFurikaeGetsudo <> left(DATEADD("m",1,strNengetsu & "/01"),7)) then
		    apstrErrDescription = strNengetsu
            agstrErrMsg = Left(apstrErrDescription,4) & "年"
            agstrErrMsg = agstrErrMsg & Right(apstrErrDescription,2) & "月度"
			if strFurikaeGetsudo<strNengetsu then
	            rStat = "SHIMEBI_ERROR"
			else
	            rStat = "UPDATE_DATE_NG"
			end if
		    exit function
		END if

		IF strFurikaeGetsudo <= strNengetsu then
		    intTsukiKbn = 0   '当月
		ELSE
		    intTsukiKbn = 1   '翌月
		end if
		
		IF ISNULL(lngWork) or lngWork = "" then
			'★★★★ G_在庫F 更新 ★★★★

            '---------------------------------------
            '　在庫更新用の単価を取得
            '---------------------------------------
            Dim xObjArgument
            '共通SQL関数用オブジェクト生成
            Set xObjArgument = New Argument_TenpoShiyoShokuzai

            xObjArgument.Select_KigyoItem = True
            xObjArgument.Select_ShiiresakiItem = True

            apstrSQL = " SELECT "
	        apstrSQL = apstrSQL & cfGetSqlJissekiTanka(xTouSyoniti,1,1) & " AS 当月初日,"          ''当月末最終仕入単価
			apstrSQL = apstrSQL & cfGetSqlJissekiTanka(agstrFurikaebi,1,1) & " AS 振替日 "
			apstrSQL = apstrSQL & "  FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
			apstrSQL = apstrSQL & " ) AS SYOKUZAI "
			apstrSQL = apstrSQL & "  LEFT JOIN"
			apstrSQL = apstrSQL & "       (SELECT TOP 1 CASE WHEN 年月='" & strFurikaeGetsudo & "' THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
			apstrSQL = apstrSQL & "             , CASE WHEN 年月='" & strFurikaeGetsudo & "' THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
			apstrSQL = apstrSQL & "             , 企業CD,店舗CD,部門CD,企業食材CD"
			apstrSQL = apstrSQL & "          FROM G_在庫F "
			apstrSQL = apstrSQL & "         WHERE 企業CD = " & aglngKigyoCd
			apstrSQL = apstrSQL & "           AND 店舗CD = " & apstrDataTbl(1,xIdx)
			apstrSQL = apstrSQL & "           AND 部門CD <> " & apstrDataTbl(2,xIdx) 
			apstrSQL = apstrSQL & "           AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "'"
			apstrSQL = apstrSQL & "  ) WK "
			apstrSQL = apstrSQL & "    ON SYOKUZAI.企業CD =  WK.企業CD "
			apstrSQL = apstrSQL & "   AND SYOKUZAI.店舗CD =  WK.店舗CD "
			apstrSQL = apstrSQL & "   AND SYOKUZAI.企業食材CD =  WK.企業食材CD "
			apstrSQL = apstrSQL & "  WHERE SYOKUZAI.企業CD = " &  aglngKigyoCd
			apstrSQL = apstrSQL &    " AND SYOKUZAI.店舗CD = " & aglngMotoTenpoCd
			apstrSQL = apstrSQL &    " AND SYOKUZAI.企業食材CD = '" & apstrDataTbl(0,xIdx) & "'"
			apstrSQL = apstrSQL &  "   AND SYOKUZAI.開始日 <= '" & agstrFurikaebi & "'"
			apstrSQL = apstrSQL &  "   AND SYOKUZAI.終了日 > '" & agstrFurikaebi & "'"

            xResultCode = cfSelectArrayData_CPT(apstrSQL, Nothing, xTankaCnt, xstrTankaDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
			    xTouSyoniti_Tanka = xstrTankaDataTbl(0,0)
			    xFurikaebi_Tanka = xstrTankaDataTbl(1,0)
            Case SQL_DATA_NONE
		    '検索データ無し
			    '初期化
			    xTouSyoniti_Tanka = "0"
			    xFurikaebi_Tanka = "0"
            Case Else
		    'エラー
                rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
                exit function
            End Select
			
		    Set xParameterList = New ParameterList
			apstrSQL = ""
			'振替数量が0以外の時
		    IF ccur(apstrDataTbl(3,xIdx)) <> 0 then
				apstrSQL = "INSERT INTO G_在庫F(企業CD,店舗CD,部門CD,企業食材CD,年月, "
				apstrSQL = apstrSQL & "現在庫数,現在庫金額,現移動平均単価,当月本部移動入庫数, "
				apstrSQL = apstrSQL & "当月本部移動入庫金額,当月移動入庫数,当月移動入庫金額, "
				apstrSQL = apstrSQL & "当月移動出庫数,当月移動出庫金額, "
				apstrSQL = apstrSQL & "翌月本部移動入庫数, "
				apstrSQL = apstrSQL & "翌月本部移動入庫金額,翌月移動入庫数,翌月移動入庫金額, "
				apstrSQL = apstrSQL & "翌月移動出庫数,翌月移動出庫金額, "
				if agstrKonSimeYMD < apstrDataTbl(19,xIdx) then     ''今回締日 < 振替日
			        apstrSQL = apstrSQL & "    当月末最終仕入単価,"
			        apstrSQL = apstrSQL & "    当月末本部最終仕入単価,"
			        apstrSQL = apstrSQL & "    翌月末最終仕入日,"
			        apstrSQL = apstrSQL & "    翌月末最終仕入単価,"
			        apstrSQL = apstrSQL & "    翌月末本部最終仕入単価,"
			    else
			        apstrSQL = apstrSQL & "    当月末最終仕入日,"
			        apstrSQL = apstrSQL & "    当月末最終仕入単価,"
			        apstrSQL = apstrSQL & "    当月末本部最終仕入単価,"
			        apstrSQL = apstrSQL & "    翌月末最終仕入日,"
			        apstrSQL = apstrSQL & "    翌月末最終仕入単価,"
			        apstrSQL = apstrSQL & "    翌月末本部最終仕入単価,"
			    end if
				apstrSQL = apstrSQL & "ﾕｰｻﾞID,更新日付 "
				apstrSQL = apstrSQL & ") SELECT  "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & apstrDataTbl(1,xIdx) & ","
				apstrSQL = apstrSQL & apstrDataTbl(2,xIdx) & ",'" & apstrDataTbl(0,xIdx) & "',"
				apstrSQL = apstrSQL & "'" & strNengetsu & "',"
				
				if cint(agintKKZKKubun) = 0 then                ''経費科目計上区分
                    if cint(xintSakiKeihiKubun) <> 1 then       ''振替先経費区分
                        apstrSQL = apstrSQL & apstrDataTbl(3,xIdx) & ","          '現在庫数
			            apstrSQL = apstrSQL & apstrDataTbl(5,xIdx) & ","          '現在庫金額
			            apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","          '現移動平均単価
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "  ''当月本部移動入庫数
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "  ''当月本部移動入庫金額
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "  ''当月移動入庫数
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "  ''当月移動入庫金額
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "  ''当月移動出庫数
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "  ''当月移動出庫金額
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn& "= 1 "   ''翌月本部移動入庫数
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn& "= 1 "   ''翌月本部移動入庫金額
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn& "= 1 "   ''翌月移動入庫数
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn& "= 1 "   ''翌月移動入庫金額
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn& "= 1 "   ''翌月移動出庫数
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn& "= 1 "   ''翌月移動出庫金額
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        
		            else
		                apstrSQL = apstrSQL & "0,"          '現在庫数
			            apstrSQL = apstrSQL & "0,"          '現在庫金額
			            apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '(10)
				        apstrSQL = apstrSQL & "0,"          '(11)
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
				        apstrSQL = apstrSQL & "0,"          '
                    end if
                else
                    apstrSQL = apstrSQL & apstrDataTbl(3,xIdx) & ","          '現在庫数
			        apstrSQL = apstrSQL & apstrDataTbl(5,xIdx) & ","          '現在庫金額
			        apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
			        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "

			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "
			        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn& "= 1 "
			        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
			        apstrSQL = apstrSQL & "     ELSE 0 END, "

                end if

				
				' Rev 13.11.01 当月末・翌月末最終仕入日を追加 by minenaga ---START
				if agstrKonSimeYMD < apstrDataTbl(19,xIdx) then     ''今回締日 < 振替日
			        apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","          ''当月末最終仕入単価
			        apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","          ''当月末本部最終仕入単価
			        apstrSQL = apstrSQL & "'" & apstrDataTbl(19,xIdx) & "',"  ''翌月末最終仕入日
			        apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","          ''翌月末最終仕入単価
			        apstrSQL = apstrSQL & apstrDataTbl(7,xIdx) & ","          ''翌月末本部最終仕入単価
			    else
			        apstrSQL = apstrSQL & "'" & apstrDataTbl(19,xIdx) & "',"  ''当月末最終仕入日
			        apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","          ''当月末最終仕入単価
			        apstrSQL = apstrSQL & apstrDataTbl(7,xIdx) & ","          ''当月末本部最終仕入単価
			        apstrSQL = apstrSQL & "'" & apstrDataTbl(19,xIdx) & "',"  ''翌月末最終仕入日
			        apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","          ''翌月末最終仕入単価
			        apstrSQL = apstrSQL & apstrDataTbl(7,xIdx) & ","          ''翌月末本部最終仕入単価
			    end if
				' Rev 13.11.01 当月末・翌月末最終仕入日を追加 by minenaga ---END
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "' "

				'SQL実行
                xResultCode = cfExecuteSql_CPT(apstrSQL, xParameterList, xRecCnt, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
                If xResultCode <> SQL_SUCCESS Then
                    rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
	                Set xParameterList = Nothing
	                Exit function                        
                End If

                Set xParameterList = Nothing
				
				
		    End If
		ELSE
			'★★★★ G_在庫F 更新 ★★★★
			
			'-------------------------------------------------------
			' ●○● 最終仕入日、単価更新 ●○●
			'-------------------------------------------------------
			Set xParameterList = New ParameterList
			apstrSQL = ""
			apstrSQL = apstrSQL & "UPDATE G_在庫F "
			apstrSQL = apstrSQL & "   SET 翌月末最終仕入日       = case when (翌月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & apstrDataTbl(19,xIdx) & "' else 翌月末最終仕入日 end"
			apstrSQL = apstrSQL & "     , 翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else 翌月末本部最終仕入単価 end"
			apstrSQL = apstrSQL & "     , 翌月末最終仕入単価     = case when (翌月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else 翌月末最終仕入単価 end"
            If agstrKonSimeYMD >= apstrDataTbl(19,xIdx) then     ''今回締日 >= 振替日
                apstrSQL = apstrSQL & "     , 当月末最終仕入日       = case when (当月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(当月末最終仕入日,'0') = '0') then '" & apstrDataTbl(19,xIdx) & "' else 当月末最終仕入日 end"
                apstrSQL = apstrSQL & "     , 当月末本部最終仕入単価 = case when (当月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(当月末最終仕入日,'0') = '0') then  " & apstrDataTbl(4,xIdx)  & "  else 当月末本部最終仕入単価 end"
                apstrSQL = apstrSQL & "     , 当月末最終仕入単価     = case when (当月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(当月末最終仕入日,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else 当月末最終仕入単価 end"
            End If
		    apstrSQL = apstrSQL & "     , ﾕｰｻﾞID   = '" & Session("LogonID") & "'"
		    apstrSQL = apstrSQL & "     , 更新日付 = '" & agstrSysDate & "'"
		    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
		    apstrSQL = apstrSQL & "   AND 店舗CD = " & apstrDataTbl(1,xIdx)
            if cint(agintTKKubun2) = 0 then
                apstrSQL = apstrSQL & "   AND 部門CD = " & apstrDataTbl(2,xIdx)
            end if
		    apstrSQL = apstrSQL & "   AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "'"
		    '●○● SQL実行 ●○●
            xResultCode = cfExecuteSql_CPT(apstrSQL, xParameterList, xRecCnt, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
            If xResultCode <> SQL_SUCCESS Then
                rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
	            Set xParameterList = Nothing
	            Exit function                        
            End If
			
		    '-------------------------------------------------------
			' ●○● 在庫数・金額更新 ●○●
			'-------------------------------------------------------
			'科目計上区分=0 AND 経費区分=1以外のとき更新する
			If (CInt(agintKKZKKubun) <> 0) Or (CInt(xintSakiKeihiKubun) <> 1) Then
				Set xParameterList = New ParameterList
				apstrSQL = ""
				apstrSQL = apstrSQL & "UPDATE G_在庫F"
				apstrSQL = apstrSQL & "   SET 現在庫数   = CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' THEN 現在庫数   + " & MnyFurikaeSuu_Sa     & " ELSE 現在庫数 END"
				apstrSQL = apstrSQL & "     , 現在庫金額 = CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' THEN 現在庫金額 + " & MnyFurikaeKingaku_Sa & " ELSE 現在庫金額 END"
				apstrSQL = apstrSQL & "     , 当月棚卸出庫数   = CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 THEN 当月棚卸出庫数   + " & MnyFurikaeSuu_Sa     & " ELSE 当月棚卸出庫数 END"
				apstrSQL = apstrSQL & "     , 当月棚卸出庫金額 = CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0  THEN 当月棚卸出庫金額 + " & MnyFurikaeKingaku_Sa & " ELSE 当月棚卸出庫金額 END"
				apstrSQL = apstrSQL & "     , 翌月棚卸出庫数   = CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') THEN 翌月棚卸出庫数   + " & MnyFurikaeSuu_Sa     & " ELSE 翌月棚卸出庫数 END"
				apstrSQL = apstrSQL & "     , 翌月棚卸出庫金額 = CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') THEN 翌月棚卸出庫金額 + " & MnyFurikaeKingaku_Sa & " ELSE 翌月棚卸出庫金額 END"
				apstrSQL = apstrSQL & "     , 当月本部移動入庫数   = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 THEN 当月本部移動入庫数   +  " & MnyFurikaeSuu_Sa     & "  ELSE 当月本部移動入庫数 END"
				apstrSQL = apstrSQL & "     , 当月本部移動入庫金額 = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 0 THEN 当月本部移動入庫金額 +  " & MnyFurikaeKingaku_Sa & "  ELSE 当月本部移動入庫金額 END"
				apstrSQL = apstrSQL & "     , 翌月本部移動入庫数   = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 1 THEN 翌月本部移動入庫数   +  " & MnyFurikaeSuu_Sa     & "  ELSE 翌月本部移動入庫数 END"
				apstrSQL = apstrSQL & "     , 翌月本部移動入庫金額 = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 1 AND " & intTsukiKbn & "= 1 THEN 翌月本部移動入庫金額 +  " & MnyFurikaeKingaku_Sa & "  ELSE 翌月本部移動入庫金額 END"
				apstrSQL = apstrSQL & "     , 当月移動入庫数       = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 THEN 当月移動入庫数       +  " & MnyFurikaeSuu_Sa     & "  ELSE 当月移動入庫数 END"
				apstrSQL = apstrSQL & "     , 当月移動入庫金額     = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 0 THEN 当月移動入庫金額     +  " & MnyFurikaeKingaku_Sa & "  ELSE 当月移動入庫金額 END"
				apstrSQL = apstrSQL & "     , 当月移動出庫数       = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 THEN 当月移動出庫数       - (" & MnyFurikaeSuu_Sa     & ") ELSE 当月移動出庫数 END"
				apstrSQL = apstrSQL & "     , 当月移動出庫金額     = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 THEN 当月移動出庫金額     - (" & MnyFurikaeKingaku_Sa & ") ELSE 当月移動出庫金額 END"
				apstrSQL = apstrSQL & "     , 翌月移動入庫数       = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 1 THEN 翌月移動入庫数       +  " & MnyFurikaeSuu_Sa     & "  ELSE 翌月移動入庫数 END"
				apstrSQL = apstrSQL & "     , 翌月移動入庫金額     = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 0 AND " & intTsukiKbn & "= 1 THEN 翌月移動入庫金額     +  " & MnyFurikaeKingaku_Sa & "  ELSE 翌月移動入庫金額 END"
				apstrSQL = apstrSQL & "     , 翌月移動出庫数       = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 THEN 翌月移動出庫数       - (" & MnyFurikaeSuu_Sa     & ") ELSE 翌月移動出庫数 END"
				apstrSQL = apstrSQL & "     , 翌月移動出庫金額     = CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 THEN 翌月移動出庫金額     - (" & MnyFurikaeKingaku_Sa & ") ELSE 翌月移動出庫金額 END"
				apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
				apstrSQL = apstrSQL & "   AND 店舗CD = " & apstrDataTbl(1,xIdx)
				apstrSQL = apstrSQL & "   AND 部門CD = " & apstrDataTbl(2,xIdx)
				apstrSQL = apstrSQL & "   AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "'"
				'●○● SQL実行 ●○●
                xResultCode = cfExecuteSql_CPT(apstrSQL, xParameterList, xRecCnt, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
                If xResultCode <> SQL_SUCCESS Then
                    rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
	                Set xParameterList = Nothing
	                Exit function                        
                End If
				
				Set xParameterList = Nothing
			End If
		END If
		
		
		if cint(agintTKKubun2) <> 0 then        '単価計算区分2 <> 0のとき
		
		    For xlngforCount = 0 To 1 step 1    '当月/翌月
		        Set xParameterList = New ParameterList
		        apstrSQL = "UPDATE G_在庫F SET "
		        if xlngforCount = 0 then
		            apstrSQL = apstrSQL & " 翌月末最終仕入日 = case when (翌月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_既存_在庫.仕入日 else 翌月末最終仕入日 end"
                    apstrSQL = apstrSQL & " ,翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_既存_在庫.単価 else 翌月末本部最終仕入単価 end"
                    apstrSQL = apstrSQL & " ,翌月末最終仕入単価 = case when (翌月末最終仕入日 <= TMP_既存_在庫.仕入日 OR ISNULL(翌月末最終仕入日,'0') = '0') then TMP_既存_在庫.単価 else 翌月末最終仕入単価 end"
		        else
		            apstrSQL = apstrSQL & " 当月末最終仕入日 = TMP_既存_在庫.仕入日"
                    apstrSQL = apstrSQL & " ,当月末本部最終仕入単価 = TMP_既存_在庫.単価"
                    apstrSQL = apstrSQL & " ,当月末最終仕入単価 = TMP_既存_在庫.単価"
                end if
                
                apstrSQL = apstrSQL & " FROM G_在庫F "
                apstrSQL = apstrSQL & " INNER JOIN ("
                
                apstrSQL = apstrSQL & " SELECT G_在庫F.企業CD,"
                apstrSQL = apstrSQL & "      G_在庫F.店舗CD,"
                apstrSQL = apstrSQL & "      G_在庫F.企業食材CD, "
                apstrSQL = apstrSQL & "      TMP_在庫.仕入日,"
                if xlngforCount = 0 then
                    apstrSQL = apstrSQL & "      MAX(G_在庫F.翌月末最終仕入単価) 単価"
                else
                    apstrSQL = apstrSQL & "      MAX(G_在庫F.当月末最終仕入単価) 単価"
                end if
                apstrSQL = apstrSQL & "      FROM G_在庫F"
                apstrSQL = apstrSQL & " INNER JOIN "
                apstrSQL = apstrSQL & " (SELECT 企業CD,"
                apstrSQL = apstrSQL & "      店舗CD,"
                apstrSQL = apstrSQL & "      企業食材CD, "
                if xlngforCount = 0 then
                    apstrSQL = apstrSQL & "      MAX(翌月末最終仕入日) AS 仕入日"
                else
                    apstrSQL = apstrSQL & "      MAX(当月末最終仕入日) AS 仕入日"
                end if
                apstrSQL = apstrSQL & "      FROM G_在庫F"
                apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
                apstrSQL = apstrSQL & " AND 店舗CD = " & apstrDataTbl(1,xIdx)
                apstrSQL = apstrSQL & " AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "'"
                if xlngforCount = 0 then
                    apstrSQL = apstrSQL & " AND 翌月末最終仕入日 BETWEEN '" & agstrJikaiYM & "/01' AND '" & agstrJikaiSimeYMD & "'"
                else
                    apstrSQL = apstrSQL & " AND 当月末最終仕入日 BETWEEN '" & agstrKonYM & "/01' AND '" & agstrKonSimeYMD & "'"
                end if
                apstrSQL = apstrSQL & " GROUP BY 企業CD,企業食材CD,店舗CD) TMP_在庫"
                apstrSQL = apstrSQL & " ON TMP_在庫.企業CD = G_在庫F.企業CD"
                apstrSQL = apstrSQL & " AND TMP_在庫.店舗CD = G_在庫F.店舗CD"
                apstrSQL = apstrSQL & " AND TMP_在庫.企業食材CD = G_在庫F.企業食材CD"
                if xlngforCount = 0 then
                    apstrSQL = apstrSQL & " AND TMP_在庫.仕入日 = G_在庫F.翌月末最終仕入日"
                else
                    apstrSQL = apstrSQL & " AND TMP_在庫.仕入日 = G_在庫F.当月末最終仕入日"
                end if
                apstrSQL = apstrSQL & " GROUP BY G_在庫F.企業CD,G_在庫F.店舗CD,G_在庫F.企業食材CD,TMP_在庫.仕入日"
                apstrSQL = apstrSQL & " ) TMP_既存_在庫"
                apstrSQL = apstrSQL & " ON G_在庫F.企業CD = TMP_既存_在庫.企業CD "
                apstrSQL = apstrSQL & " AND G_在庫F.店舗CD = TMP_既存_在庫.店舗CD "
                apstrSQL = apstrSQL & " AND G_在庫F.企業食材CD = TMP_既存_在庫.企業食材CD "
                'apstrSQL = apstrSQL & " AND G_在庫F.部門CD = " & objRS(4)
             
                'SQL実行
                xResultCode = cfExecuteSql_CPT(apstrSQL, xParameterList, xRecCnt, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
                If xResultCode <> SQL_SUCCESS Then
                    rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
	                Set xParameterList = Nothing
	                Exit function                        
                End If
        
                Set xParameterList = Nothing
	            
	        Next
	        
	    end if
		

'--削除コード復帰ここから

    	'****************************************************************
		' ◆◇◆◇◆ G_在庫F 登録・更新 （振替元店舗） ◆◇◆◇◆
		'****************************************************************
		'最新棚卸日の取得
        Set xParameterList = New ParameterList
		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD = " & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD = " & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "

		strSaishinTanaoroshibi = ""
        xResultCode = cfSelectArrayData_CPT(apstrSQL, xParameterList, apintTempDataCnt, apstrTempDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
	    '検索データ無し
			strSaishinTanaoroshibi = "1900/01/01"	'既定値セット
        Case Else
	    'エラー
		    rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
            Set xParameterList = Nothing
		    Exit Function
        End Select
        Set xParameterList = Nothing    

		'strSaishinTanaoroshibiが空白の場合、データが存在するので抽出値セット ← MAXなのでNULLがありえる
		IF ISNULL(strSaishinTanaoroshibi) or strSaishinTanaoroshibi = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL対策
				strSaishinTanaoroshibi = "1900/01/01"	'既定値セット
			else
				strSaishinTanaoroshibi = apstrTempDataTbl(0,0)
			end if
		end if

		'◆処理対象月最新棚卸日の取得
		call csGetGetudoDate(strFurikaeGetsudo, agstrKessanbi,agintGetsudoFlg, strGetsudoHanni_From, strGetsudoHanni_To)

        Set xParameterList = New ParameterList
		apstrSQL = "SELECT MAX(年月日) FROM G_棚卸F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND 年月日 BETWEEN '" & strGetsudoHanni_From & "' "
		apstrSQL = apstrSQL & "           AND '" & strGetsudoHanni_To & "' "

		strTaisyouTsuki_Saishin = ""	'一旦初期化
        xResultCode = cfSelectArrayData_CPT(apstrSQL, xParameterList, apintTempDataCnt, apstrTempDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
	    '検索データ無し
			strTaisyouTsuki_Saishin =  "1900/01/01"	'既定値セット
        Case Else
	    'エラー
		    rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
            Set xParameterList = Nothing
		    Exit Function
        End Select
        Set xParameterList = Nothing

		'strTaisyouTsuki_Saishinが空白の場合、データが存在するので抽出値セット ← MAXなのでNULLがありえる
		IF ISNULL(strTaisyouTsuki_Saishin) or strTaisyouTsuki_Saishin = "" then
			if isnull(apstrTempDataTbl(0,0)) OR apstrTempDataTbl(0,0)="" then	'NULL対策
				strTaisyouTsuki_Saishin =  "1900/01/01"	'既定値セット
			else
				strTaisyouTsuki_Saishin = apstrTempDataTbl(0,0)	
			end if
		end if

		'◆在庫ファイル存在チェック
        Set xParameterList = New ParameterList
		apstrSQL = "SELECT 企業CD,年月 FROM G_在庫F "
		apstrSQL = apstrSQL & "WHERE 企業CD =" & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND 店舗CD =" & aglngMotoTenpoCd & " "
		apstrSQL = apstrSQL & "AND 部門CD =" & aglngMotoBumonCd & " "
		apstrSQL = apstrSQL & "AND 企業食材CD ='" & apstrDataTbl(0,xIdx) & "' "

		lngWork = "Z"
		strNengetsu = "Z"
        xResultCode = cfSelectArrayData_CPT(apstrSQL, xParameterList, apintTempDataCnt, apstrTempDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
	    '検索データ無し
			lngWork = ""
			strNengetsu = ""
        Case Else
	    'エラー
		    rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
            Set xParameterList = Nothing
		    Exit Function
        End Select
        Set xParameterList = Nothing

		'lngWorkがダミー値の場合、データが存在するので抽出値セット
		IF lngWork = "Z" then
			lngWork = apstrTempDataTbl(0,0)
			strNengetsu = apstrTempDataTbl(1,0)	
		end if

 		'◆月区分の設定
		IF ISNULL(strNengetsu) or strNengetsu = "" then
		    strNengetsu = strDefaultNengetsu
		end if

		'更新可能年月か
		IF (strFurikaeGetsudo <> strNengetsu) AND _ 
		     (strFurikaeGetsudo <> left(DATEADD("m",1,strNengetsu & "/01"),7)) then
		    apstrErrDescription = strNengetsu
            agstrErrMsg = Left(apstrErrDescription,4) & "年"
            agstrErrMsg = agstrErrMsg & Right(apstrErrDescription,2) & "月度"
			if strFurikaeGetsudo<strNengetsu then
	            rStat = "SHIMEBI_ERROR"
			else
	            rStat = "UPDATE_DATE_NG"
			end if
		    exit function
		END if

		IF strFurikaeGetsudo <= strNengetsu then
		    intTsukiKbn = 0   '当月
		ELSE
		    intTsukiKbn = 1   '翌月
		end if
		
		
		IF ISNULL(lngWork) or lngWork = "" then
			'★★★★ G_在庫F 登録 ★★★★
            '---------------------------------------
            '　在庫更新用の単価を取得
            '---------------------------------------
            Dim xObjArgument2
            '共通SQL関数用オブジェクト生成
            Set xObjArgument2 = New Argument_TenpoShiyoShokuzai

            xObjArgument2.Select_KigyoItem = True
            xObjArgument2.Select_ShiiresakiItem = True
        
            Set xParameterList = New ParameterList
            apstrSQL = " SELECT "
	        apstrSQL = apstrSQL & cfGetSqlJissekiTanka(xTouSyoniti,1,1) & " AS 当月初日,"          ''当月末最終仕入単価
			apstrSQL = apstrSQL & cfGetSqlJissekiTanka(agstrFurikaebi,1,1) & " AS 振替日 "
			apstrSQL = apstrSQL & "  FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument2)
			apstrSQL = apstrSQL & " ) AS SYOKUZAI "
			apstrSQL = apstrSQL & "  LEFT JOIN"
			apstrSQL = apstrSQL & "       (SELECT TOP 1 CASE WHEN 年月='" & strFurikaeGetsudo & "' THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
			apstrSQL = apstrSQL & "             , CASE WHEN 年月='" & strFurikaeGetsudo & "' THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
			apstrSQL = apstrSQL & "             , 企業CD,店舗CD,部門CD,企業食材CD"
			apstrSQL = apstrSQL & "          FROM G_在庫F "
			apstrSQL = apstrSQL & "         WHERE 企業CD = " & aglngKigyoCd
			apstrSQL = apstrSQL & "           AND 店舗CD = " & aglngMotoTenpoCd
			apstrSQL = apstrSQL & "           AND 部門CD <> " & aglngMotoBumonCd 
			apstrSQL = apstrSQL & "           AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "'"
			apstrSQL = apstrSQL & "  ) WK "
			apstrSQL = apstrSQL & "    ON SYOKUZAI.企業CD =  WK.企業CD "
			apstrSQL = apstrSQL & "   AND SYOKUZAI.店舗CD =  WK.店舗CD "
			apstrSQL = apstrSQL & "   AND SYOKUZAI.企業食材CD =  WK.企業食材CD "
			apstrSQL = apstrSQL & "  WHERE SYOKUZAI.企業CD = " &  aglngKigyoCd
			apstrSQL = apstrSQL &    " AND SYOKUZAI.店舗CD = " & aglngMotoTenpoCd
			apstrSQL = apstrSQL &    " AND SYOKUZAI.企業食材CD = '" & apstrDataTbl(0,xIdx) & "'"
			apstrSQL = apstrSQL &  "   AND SYOKUZAI.開始日 <= '" & agstrFurikaebi & "'"
			apstrSQL = apstrSQL &  "   AND SYOKUZAI.終了日 > '" & agstrFurikaebi & "'"
            
            xResultCode = cfSelectArrayData_CPT(apstrSQL, xParameterList, xTankaCnt, xstrTankaDataTbl, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
                xTouSyoniti_Tanka = xstrTankaDataTbl(0,0)
			    xFurikaebi_Tanka = xstrTankaDataTbl(1,0)
            Case SQL_DATA_NONE
	        '検索データ無し
			    '初期化
			    xTouSyoniti_Tanka = "0"
			    xFurikaebi_Tanka = "0"
            Case Else
	        'エラー
		        rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
                Set xParameterList = Nothing
		        Exit Function
            End Select
            Set xParameterList = Nothing
            
			
		    Set xParameterList = New ParameterList
			apstrSQL = ""
			'振替数量が0以外の時
		    IF ccur(apstrDataTbl(3,xIdx)) <> 0  then
                Set xParameterList = New ParameterList
				apstrSQL = "INSERT INTO G_在庫F(企業CD,店舗CD,部門CD,企業食材CD,年月, "
				apstrSQL = apstrSQL & "現在庫数,現在庫金額,現移動平均単価,当月本部移動入庫数, "
				apstrSQL = apstrSQL & "当月本部移動入庫金額,当月移動出庫数,当月移動出庫金額, "
				apstrSQL = apstrSQL & "翌月本部移動入庫数,翌月本部移動入庫金額, "
				apstrSQL = apstrSQL & "翌月移動出庫数,翌月移動出庫金額,"
				apstrSQL = apstrSQL & "当月末最終仕入単価,当月末本部最終仕入単価,翌月末最終仕入単価,翌月末本部最終仕入単価,"
				apstrSQL = apstrSQL & "ﾕｰｻﾞID,更新日付 "
				apstrSQL = apstrSQL & ") SELECT "
				apstrSQL = apstrSQL & aglngKigyoCd & "," & aglngMotoTenpoCd & ","
				apstrSQL = apstrSQL & aglngMotoBumonCd & ",'" & apstrDataTbl(0,xIdx) & "',"
				apstrSQL = apstrSQL & "'" & strNengetsu & "',"
				
				if cint(agintKKZKKubun) = 0 then                ''経費科目計上区分
                    if cint(xintMotoKeihiKubun) <> 1 then       ''振替元経費区分
                        apstrSQL = apstrSQL & "-(" & apstrDataTbl(3,xIdx) & "),"          '現在庫数
				        apstrSQL = apstrSQL & "-(" & apstrDataTbl(5,xIdx) & "),"          '現在庫金額
				        apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
				        apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
				        apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
				        apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				        apstrSQL = apstrSQL & "     ELSE 0 END, "
		            else
		                apstrSQL = apstrSQL & "0,"          '現在庫数
			            apstrSQL = apstrSQL & "0,"          '現在庫金額
			            apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
				        apstrSQL = apstrSQL & "0,"
                    end if
                else
                    apstrSQL = apstrSQL & "-(" & apstrDataTbl(3,xIdx) & "),"          '現在庫数
				    apstrSQL = apstrSQL & "-(" & apstrDataTbl(5,xIdx) & "),"          '現在庫金額
				    apstrSQL = apstrSQL & apstrDataTbl(4,xIdx) & ","
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				    apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 0 "
				    apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
				    apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 "
				    apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
				    apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(3,xIdx) & ") "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "= 2 AND " & intTsukiKbn & "= 1 "
				    apstrSQL = apstrSQL & "     THEN -(" & apstrDataTbl(5,xIdx) & ") "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
				    apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(3,xIdx) & " "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
				    apstrSQL = apstrSQL & "CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 "
				    apstrSQL = apstrSQL & "     THEN " & apstrDataTbl(5,xIdx) & " "
				    apstrSQL = apstrSQL & "     ELSE 0 END, "
                end if

				
				'apstrSQL = apstrSQL & apstrDataTbl(7,xIdx) & ","
				if agstrKonSimeYMD < apstrDataTbl(19,xIdx) then     ''今回締日 < 振替日
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
					apstrSQL = apstrSQL & xFurikaebi_Tanka & ","
					apstrSQL = apstrSQL & xFurikaebi_Tanka & ","
				else
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
					apstrSQL = apstrSQL & xTouSyoniti_Tanka & ","
				end if
				apstrSQL = apstrSQL & "'" & Session("LogonID") & "','" & agstrSysDate & "' "
				
				'実行
                xResultCode = cfExecuteSql_CPT(apstrSQL, xParameterList, xRecCnt, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
                If xResultCode <> SQL_SUCCESS Then
                    rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
	                Set xParameterList = Nothing
	                Exit Function
                End If
				
		    END if
		ELSE
			'★★★★ G_在庫F 更新 ★★★★
			'-------------------------------------------------------
			' ●○● 最終仕入日、単価更新 ●○●
			'-------------------------------------------------------
            Set xParameterList = New ParameterList
			apstrSQL = ""
			apstrSQL = apstrSQL & "UPDATE G_在庫F "
			apstrSQL = apstrSQL & "   SET 翌月末最終仕入日       = case when (翌月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & apstrDataTbl(19,xIdx) & "' else 翌月末最終仕入日 end"
			apstrSQL = apstrSQL & "     , 翌月末本部最終仕入単価 = case when (翌月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else 翌月末本部最終仕入単価 end"
			apstrSQL = apstrSQL & "     , 翌月末最終仕入単価     = case when (翌月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(翌月末最終仕入日,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else 翌月末最終仕入単価 end"
			if agstrKonSimeYMD >= apstrDataTbl(19,xIdx) then     ''今回締日 >= 振替日
				apstrSQL = apstrSQL & "     , 当月末最終仕入日       = case when (当月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(当月末最終仕入日,'0') = '0') then '" & apstrDataTbl(19,xIdx) & "' else 当月末最終仕入日 end"
				apstrSQL = apstrSQL & "     , 当月末本部最終仕入単価 = case when (当月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(当月末最終仕入日,'0') = '0') then  " & apstrDataTbl(4,xIdx)  & "  else 当月末本部最終仕入単価 end"
				apstrSQL = apstrSQL & "     , 当月末最終仕入単価     = case when (当月末最終仕入日 <= '" & apstrDataTbl(19,xIdx) & "' OR ISNULL(当月末最終仕入日,'0') = '0') then '" & apstrDataTbl(4,xIdx)  & "' else 当月末最終仕入単価 end"
			end if
			apstrSQL = apstrSQL & "     , ﾕｰｻﾞID = '" & Session("LogonID") & "'"
			apstrSQL = apstrSQL & "     , 更新日付 = '" & agstrSysDate & "'"
			apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd & " "
			apstrSQL = apstrSQL & "   AND 店舗CD = " & aglngMotoTenpoCd & " "
		    '単価計算区分2=0のとき部門CDも条件に含める
            if cint(agintTKKubun2) = 0 then
                apstrSQL = apstrSQL & "AND 部門CD = " & aglngMotoBumonCd & " "
            end if
		    apstrSQL = apstrSQL & "AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "
		    '●○● SQL実行 ●○●
            '実行
            xResultCode = cfExecuteSql_CPT(apstrSQL, xParameterList, xRecCnt, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
            If xResultCode <> SQL_SUCCESS Then
                rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
	            Set xParameterList = Nothing
	            Exit Function
            End If
            
            '-------------------------------------------------------
			' ●○● 在庫数・金額更新 ●○●
			'-------------------------------------------------------
			'科目計上区分=0 AND 振替元経費区分=1以外のとき更新する
			If (CInt(agintKKZKKubun) <> 0) Or (CInt(xintMotoKeihiKubun) <> 1) Then
                Set xParameterList = New ParameterList
				apstrSQL = ""
				apstrSQL = apstrSQL & "UPDATE G_在庫F "
				apstrSQL = apstrSQL & "   SET 現在庫数   = CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' THEN 現在庫数   - (" & MnyFurikaeSuu_Sa     & ") ELSE 現在庫数 END"
				apstrSQL = apstrSQL & "     , 現在庫金額 = CASE WHEN '" & agstrFurikaebi & "'>'" & strSaishinTanaoroshibi & "' THEN 現在庫金額 - (" & MnyFurikaeKingaku_Sa & ") ELSE 現在庫金額 END"
				apstrSQL = apstrSQL & "     , 当月本部移動入庫数   = CASE WHEN " & apstrDataTbl(15,xIdx) & "=  2 AND " & intTsukiKbn & "= 0 THEN 当月本部移動入庫数   - (" & MnyFurikaeSuu_Sa     & ") ELSE 当月本部移動入庫数 END"
				apstrSQL = apstrSQL & "     , 当月本部移動入庫金額 = CASE WHEN " & apstrDataTbl(15,xIdx) & "=  2 AND " & intTsukiKbn & "= 0 THEN 当月本部移動入庫金額 - (" & MnyFurikaeKingaku_Sa & ") ELSE 当月本部移動入庫金額 END"
				apstrSQL = apstrSQL & "     , 翌月本部移動入庫数   = CASE WHEN " & apstrDataTbl(15,xIdx) & "=  2 AND " & intTsukiKbn & "= 1 THEN 翌月本部移動入庫数   - (" & MnyFurikaeSuu_Sa     & ") ELSE 翌月本部移動入庫数 END"
				apstrSQL = apstrSQL & "     , 翌月本部移動入庫金額 = CASE WHEN " & apstrDataTbl(15,xIdx) & "=  2 AND " & intTsukiKbn & "= 1 THEN 翌月本部移動入庫金額 - (" & MnyFurikaeKingaku_Sa & ") ELSE 翌月本部移動入庫金額 END"
				apstrSQL = apstrSQL & "     , 当月移動出庫数       = CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 THEN 当月移動出庫数       +  " & MnyFurikaeSuu_Sa     & "  ELSE 当月移動出庫数 END"
				apstrSQL = apstrSQL & "     , 当月移動出庫金額     = CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 0 THEN 当月移動出庫金額     +  " & MnyFurikaeKingaku_Sa & "  ELSE 当月移動出庫金額 END"
				apstrSQL = apstrSQL & "     , 翌月移動出庫数       = CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 THEN 翌月移動出庫数       +  " & MnyFurikaeSuu_Sa     & "  ELSE 翌月移動出庫数 END"
				apstrSQL = apstrSQL & "     , 翌月移動出庫金額     = CASE WHEN " & apstrDataTbl(15,xIdx) & "<> 2 AND " & intTsukiKbn & "= 1 THEN 翌月移動出庫金額     +  " & MnyFurikaeKingaku_Sa & "  ELSE 翌月移動出庫金額 END"
				apstrSQL = apstrSQL & "     , 当月棚卸出庫数   = CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 THEN 当月棚卸出庫数   - (" & MnyFurikaeSuu_Sa     & ") ELSE 当月棚卸出庫数 END"
				apstrSQL = apstrSQL & "     , 当月棚卸出庫金額 = CASE WHEN '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "' AND " & intTsukiKbn & "= 0 THEN 当月棚卸出庫金額 - (" & MnyFurikaeKingaku_Sa & ") ELSE 当月棚卸出庫金額 END"
				apstrSQL = apstrSQL & "     , 翌月棚卸出庫数   = CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') THEN 翌月棚卸出庫数   - (" & MnyFurikaeSuu_Sa     & ") ELSE 翌月棚卸出庫数 END"
				apstrSQL = apstrSQL & "     , 翌月棚卸出庫金額 = CASE WHEN (" & intTsukiKbn & "= 0 AND '" & strTaisyouTsuki_Saishin & "'<'" & agstrFurikaebi & "' AND '" & agstrFurikaebi & "'<='" & strSaishinTanaoroshibi & "') OR (" & intTsukiKbn & "= 1 AND '" & agstrFurikaebi & "'<='" & strTaisyouTsuki_Saishin & "') THEN 翌月棚卸出庫金額 - (" & MnyFurikaeKingaku_Sa & ") ELSE 翌月棚卸出庫金額 END"
				apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
				apstrSQL = apstrSQL & "   AND 店舗CD = " & aglngMotoTenpoCd
				apstrSQL = apstrSQL & "   AND 部門CD = " & aglngMotoBumonCd
				apstrSQL = apstrSQL & "   AND 企業食材CD = '" & apstrDataTbl(0,xIdx) & "'"
				'●○● SQL実行 ●○●
                xResultCode = cfExecuteSql_CPT(apstrSQL, xParameterList, xRecCnt, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
                If xResultCode <> SQL_SUCCESS Then
                    rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
	                Set xParameterList = Nothing
	                Exit Function
                End If
				
			End If
		END if

'--削除コード復帰ここまで
		
		'-------------------------------------------------------
		' ◆◇◆ G_入荷予定F 更新 ◆◇◆
		'-------------------------------------------------------
		apstrSQL = "UPDATE G_入荷予定F "
		apstrSQL = apstrSQL & "SET 振替ID = G_振替F.ID, "
		apstrSQL = apstrSQL & "振替確定ﾌﾗｸﾞ = 1, "
		apstrSQL = apstrSQL & "振替確定日時 = G_振替F.確定日時, "
		apstrSQL = apstrSQL & "出荷数量 =" & apstrDataTbl(3,xIdx) & ", "
		apstrSQL = apstrSQL & "出荷金額 =" & apstrDataTbl(5,xIdx) & ", "
		apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
		apstrSQL = apstrSQL & "更新日付 = '" & agstrSysDate & "' "
		apstrSQL = apstrSQL & "FROM G_入荷予定F INNER JOIN G_振替F "
		apstrSQL = apstrSQL & "ON G_入荷予定F.企業CD = G_振替F.企業CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.店舗CD = G_振替F.振替先店舗CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.部門CD = G_振替F.振替先部門CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = G_振替F.科目CD "
		apstrSQL = apstrSQL & "AND G_入荷予定F.納品日 = G_振替F.納品日 "
		apstrSQL = apstrSQL & "AND G_入荷予定F.企業食材CD = G_振替F.企業食材CD "
		apstrSQL = apstrSQL & "WHERE G_入荷予定F.企業CD = " & aglngKigyoCd & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.店舗CD = " & apstrDataTbl(1,xIdx) & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.部門CD = " & apstrDataTbl(2,xIdx) & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.科目CD = " & apstrDataTbl(11,xIdx) & " "
		apstrSQL = apstrSQL & "AND G_入荷予定F.納品日 = '" & apstrDataTbl(10,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.発注日 = '" & apstrDataTbl(6,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.企業食材CD = '" & apstrDataTbl(0,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.ID = '" & apstrDataTbl(17,xIdx) & "' "
		apstrSQL = apstrSQL & "AND G_入荷予定F.配送パターンCD = " & apstrDataTbl(18,xIdx) & " "
		'実行
        xResultCode = cfExecuteSql_CPT(apstrSQL, Nothing, xRecCnt, "afUpdate(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
            Exit Function
        End Select

		IF cfJidouSeisanFurikae(aglngKigyoCd,aglngMotoTenpoCd,aglngMotoBumonCd,     _
						        apstrDataTbl(1,xIdx),apstrDataTbl(2,xIdx),apstrDataTbl(19,xIdx),	    _
						        apstrDataTbl(11,xIdx),apstrDataTbl(9,xIdx),apstrDataTbl(0,xIdx),	_
						        apstrDataTbl(3,xIdx),afintKessanDay,afintGatsudoFlg,      _
						        strNengetsu,apstrDataTbl(21,xIdx),apstrDataTbl(22,xIdx),apstrDataTbl(23,xIdx),afblnConst_DebugMode	) = False Then
						        
		    rStat = cfIIf(apblnRetryPossible_tg, "SQL_NG", "ERROR")
            Exit Function
		End IF
		
	Next

    afUpdate = True

end function

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg, ByRef rStat)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*              : ByRef rStat          : 処理結果ステータス(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 成尾
'*              : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aflngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(ajax_execute_Furikae.asp)", afstrLogName, afblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
	'検索データ無し
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(ajax_execute_Furikae.asp):SQL_DATA_NONE", xSql, xParameterList)
        rStat = "ERROR"
        Exit Function
    Case Else
	'エラー
        rStat = cfIIf(cfSystemRetryPossible(xResultCode), "SQL_NG", "ERROR")
        Exit Function
    End Select

	Set xParameterList = Nothing
	
End Function

%>