<!-- common_vbscript.asp -->
<%
Function afGetSanshoKigyo(ByVal vintOutKbn, ByVal vlngSelCdList, ByVal vstrKiten, ByVal vstrPGID, ByVal vDbConnectFlag, ByRef rarrKigyoCd())
'************************************************************************
'*  関数名      : Function afGetSanshoKigyo()
'*  機能概要    : 対象企業を取得する
'*  引数        : ByVal vintOutKbn               : 出力区分(企業/地区/業態/店舗)(IN)
'*  　　        : ByVal vlngSelCdList            : 選択リスト(IN)
'*  　　        : ByVal vstrKiten                : 基点日(IN)
'*  　　        : ByVal vstrPGID                 : プログラムID(IN)
'*  　　        : ByVal vDbConnectFlag           : DB接続フラグ(IN)
'*  　　        : ByRef rarrKigyoCd()            : 企業CDリスト(OUT)
'*  戻り値      : SQL_SUCCESS                    : 成功
'*  　　　      : SQL_DATA_NONE                  : データ無し
'*  　　　      : SQL_NG                         : 失敗
'*  備考        : 
'*  更新履歴    : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
Dim xSql
Dim xCnt
Dim xResult

    '対象企業を取得
    If CLng(Right(vstrPGID,1)) = 0 Then
        '本部・店舗は企業コードはひとつのみ
        Redim rarrKigyoCd(0, 0)
        rarrKigyoCd(0, 0) = vlngSelCdList
    Else
        'FCｼﾞｰ、FCｻﾞｰ、SVR
        If CLng(vintOutKbn) = 0 Then
            '企業選択時
            If vlngSelCdList <> "0" Then
                Redim rarrKigyoCd(0, 0)
                rarrKigyoCd(0, 0) = vlngSelCdList
            Else
                '対象企業を取得
                xSql = ""
                xSql = xSql & " SELECT"
                xSql = xSql & "        M_店舗.企業CD"
                xSql = xSql & "   FROM M_店舗 WITH(NOLOCK)"
	            xSql = xSql & "  INNER JOIN ( "
	            xSql = xSql &      cfGetSelectedTenpoSubQuery(CLng(Right(vstrPGID,1)), Session("wk_ComCD"), Session("LOGONID"), 0, vstrKiten, vlngSelCdList, 0)
	            xSql = xSql & "  ) WK_選択店舗 "
	            xSql = xSql & "  ON "
	            xSql = xSql & "        M_店舗.企業CD = WK_選択店舗.企業CD"
	            xSql = xSql & "    AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
	            xSql = xSql & "  GROUP BY M_店舗.企業CD"

	            xResult = cfMkArraySearchData(xSql, xCnt, rarrKigyoCd, False)		
	            Select Case xResult
	            Case SQL_DATA_NONE,SQL_DATA_DEL
	            'データ無し処理
		            afGetSanshoKigyo = SQL_NG
                    Exit Function
	            Case SQL_NG
	            'Dbエラー時処理
		            afGetSanshoKigyo = SQL_NG
		            Call csOutputLogTxt(err.number, "(common_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", vstrPGID)
                    Exit Function
	            End Select
            End If
        Else
            '対象企業を取得
            Select Case CLng(vintOutKbn)
            Case 1
                '地区
                xSql = ""
                xSql = xSql & " SELECT"
                xSql = xSql & "        M_店舗.企業CD"
                xSql = xSql & "   FROM M_店舗 WITH(NOLOCK)"
	            xSql = xSql & "  INNER JOIN ( "
	            xSql = xSql &      cfGetSelectedTenpoSubQuery(CLng(Right(vstrPGID,1)), Session("wk_ComCD"), Session("LOGONID"), 0, vstrKiten, 0, 0)
	            xSql = xSql & "  ) WK_選択店舗 "
	            xSql = xSql & "  ON "
	            xSql = xSql & "        M_店舗.企業CD = WK_選択店舗.企業CD"
	            xSql = xSql & "    AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
	            xSql = xSql & "  INNER JOIN M_地区 WITH(NOLOCK)"
	            xSql = xSql & "  ON "
	            xSql = xSql & "        M_店舗.企業CD = M_地区.企業CD"
		        If vlngSelCdList <> "0" Then
			        xSql = xSql & "           AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+"
			        xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4)) IN (" & vlngSelCdList & ") "
		        End If
            Case 2
                '業態
                xSql = ""
                xSql = xSql & " SELECT"
                xSql = xSql & "        M_店舗.企業CD"
                xSql = xSql & "   FROM M_店舗 WITH(NOLOCK)"
	            xSql = xSql & "  INNER JOIN ( "
	            xSql = xSql &      cfGetSelectedTenpoSubQuery(CLng(Right(vstrPGID,1)), Session("wk_ComCD"), Session("LOGONID"), 0, vstrKiten, 0, 0)
	            xSql = xSql & "  ) WK_選択店舗 "
	            xSql = xSql & "  ON "
	            xSql = xSql & "        M_店舗.企業CD = WK_選択店舗.企業CD"
	            xSql = xSql & "    AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
	            xSql = xSql & "  INNER JOIN M_業態 WITH(NOLOCK)"
	            xSql = xSql & "  ON "
	            xSql = xSql & "        M_店舗.企業CD = M_業態.企業CD"
		        If vlngSelCdList <> "0" Then
			        xSql = xSql & "           AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8)+"
			        xSql = xSql & "RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4)) IN (" & vlngSelCdList & ") "
		        End If
            Case 3
                '店舗
                xSql = ""
                xSql = xSql & " SELECT"
                xSql = xSql & "        M_店舗.企業CD"
                xSql = xSql & "   FROM M_店舗 WITH(NOLOCK)"
	            xSql = xSql & "  INNER JOIN ( "
	            xSql = xSql &      cfGetSelectedTenpoSubQuery(CLng(Right(vstrPGID,1)), Session("wk_ComCD"), Session("LOGONID"), 0, vstrKiten, 0, vlngSelCdList)
	            xSql = xSql & "  ) WK_選択店舗 "
	            xSql = xSql & "  ON "
	            xSql = xSql & "        M_店舗.企業CD = WK_選択店舗.企業CD"
	            xSql = xSql & "    AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
            End Select
	        xSql = xSql & "  GROUP BY M_店舗.企業CD"

	        xResult = cfMkArraySearchData(xSql, xCnt, rarrKigyoCd, vDbConnectFlag)		
	        Select Case xResult
	        Case SQL_DATA_NONE,SQL_DATA_DEL
	        'データ無し処理
		        afGetSanshoKigyo = SQL_NG
                Exit Function
	        Case SQL_NG
	        'Dbエラー時処理
		        afGetSanshoKigyo = SQL_NG
		        Call csOutputLogTxt(err.number, "(common_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", vstrPGID)
                Exit Function
	        End Select
        End If
    End If

    '戻り値セット
    afGetSanshoKigyo = SQL_SUCCESS

End Function

Function afGetSanshoKikan(ByVal vlngKigyoCd, ByVal vstrPGID, ByVal vDbConnectFlag, _
                          ByRef rstrSanshoNendo, ByRef rstrSanshoGatudo, ByRef rstrSanshoDay, ByRef rstrSanshoSysNendo)
'************************************************************************
'*  関数名      : Function afGetSanshoKikan()
'*  機能概要    : 参照年度・参照月度・参照日付・参照年度比較用のシステム年度を取得する
'*  引数        : ByVal vlngKigyoCd              : 企業CD(IN)
'*  　　        : ByVal vstrPGID                 : プログラムID(IN)
'*  　　        : ByVal vDbConnectFlag           : DB接続フラグ(IN)
'*  　　        : ByRef rstrSanshoNendo          : 参照年度(OUT)
'*  　　        : ByRef rstrSanshoGatudo         : 参照月度(OUT)
'*  　　        : ByRef rstrSanshoDay            : 参照日(OUT)
'*  　　        : ByRef rstrSanshoSysNendo       : 参照年度と比較するためのSYS年度(OUT)
'*  戻り値      : SQL_SUCCESS                    : 成功
'*  　　　      : SQL_DATA_NONE                  : データ無し
'*  　　　      : SQL_NG                         : 失敗
'*  備考        : 
'*  更新履歴    : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
Dim xIndex
Dim xIndex_Table
Dim xArrayTable()
Dim xSql
Dim xTemp
Dim xData()
Dim xstrSysDate             'システム日付
Dim xstrSysNendo            'システム年度
Dim xstrSysGatudo           'システム月度
Dim xResult
Dim xTableDataChkFlg        'テーブルデータチェックフラグ

'--------------------------------------------------
'  参照期間から日付を取得するために必要な変数
'--------------------------------------------------
Dim xstrNendo                   '年度取得用
Dim xstrGatudo                  '月度取得用
Dim xDateF_F                    '月度・年度の開始日
Dim xDateF_T                    '月度・年度の終了日
Dim xCompDate                   '開始日比較用
Dim xstrKessanD                 '決算日
Dim xstrKessanM                 '決算月
Dim xintNendoFlg                '年度フラグ
Dim xintGetudoFlg               '月度フラグ
Dim xstrWhereTable              '条件Where文

    'システム日付取得
    xstrSysDate = Left(cfSetDatetime(), 10)

    '-----------------------------------------------
	'  引数の企業の決算月・決算日を抽出
    '-----------------------------------------------
    xSql = ""
	xSql = xSql & " SELECT"
    xSql = xSql & "        決算月"
    xSql = xSql & "       ,決算日"
    xSql = xSql & "       ,年度ﾌﾗｸﾞ"
    xSql = xSql & "       ,月度ﾌﾗｸﾞ"
    xSql = xSql & "   FROM M_企業"
	xSql = xSql & "   LEFT JOIN M_企業修正"
    xSql = xSql & "          ON M_企業.企業CD = M_企業修正.企業CD "
    xSql = xSql & "       WHERE M_企業.企業CD IN (" & vlngKigyoCd & ")"

    xResult = cfMkArraySearchData(xSql, xTemp, xData, vDbConnectFlag)
	Select Case xResult
	Case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetSanshoKikan(common_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", vstrPGID)
		afGetSanshoKikan = SQL_NG
		Exit Function
	Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		afGetSanshoKikan = SQL_NG
		Exit Function
	End Select

    xstrKessanD = right("00" & xData(1,0),2)
    xstrKessanM = right("00" & xData(0,0),2)
    xintNendoFlg = xData(2,0)
    xintGetudoFlg = xData(3,0)

    '-----------------------------------------------
	'  システム日付の月度・年度を検索
    '-----------------------------------------------
	Call csGetGetudo(xstrSysDate, xstrKessanD, xintGetudoFlg, xstrSysGatudo)
	xstrSysNendo = cfGetTaisyoNendo(xstrSysGatudo, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)

    '戻り値初期クリア(システム日付-売上表示年)
    rstrSanshoNendo = CLng(xstrSysNendo) - URIAGE_YEARRANGE_PREV
    rstrSanshoGatudo = Format(DateAdd("yyyy", URIAGE_YEARRANGE_PREV * (-1), Left(xstrSysGatudo, 4) & "/01/01"),"yyyy/mm")
    rstrSanshoDay = DateAdd("yyyy", URIAGE_YEARRANGE_PREV * (-1), Left(xstrSysDate, 4) & "/01/01")
    rstrSanshoSysNendo = xstrSysNendo

    xTableDataChkFlg = False
    '-----------------------------------------------
	'  テーブルごとの設定を取得
    '-----------------------------------------------
    '0：年度・月度、1：日
    For xIndex = 0 To 1
        If CLng(xIndex) = 0 Then
            xstrWhereTable = "'A_月別時間別ﾒﾆｭｰF','A_月別売上F'"
        Else
            xstrWhereTable = "'A_日別時間別ﾒﾆｭｰF','A_日別売上F'"
        End If

        '------------------------------------------------------
        '  参照期間取得
        '  M_ﾃｰﾌﾞﾙ保存企業別期間管理に設定がある場合、優先
        '------------------------------------------------------
        xSql = ""
	    xSql = xSql & " SELECT"
        xSql = xSql & "        ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙ名"
        xSql = xSql & "       ,ISNULL(ﾃｰﾌﾞﾙ保存企業別期間管理.参照区分, ﾃｰﾌﾞﾙ保存期間管理.参照区分) AS 参照区分"
        xSql = xSql & "       ,ISNULL(ﾃｰﾌﾞﾙ保存企業別期間管理.参照期間, ﾃｰﾌﾞﾙ保存期間管理.参照期間) AS 参照期間"
        xSql = xSql & "       ,'' AS 開始日"
        xSql = xSql & "   FROM"
        xSql = xSql & "             (SELECT * FROM M_ﾃｰﾌﾞﾙ保存期間管理 WITH(NOLOCK)) "
        xSql = xSql & "             ﾃｰﾌﾞﾙ保存期間管理"
        xSql = xSql & "   LEFT JOIN "
        xSql = xSql & "             (SELECT * FROM M_ﾃｰﾌﾞﾙ保存企業別期間管理 WITH(NOLOCK) WHERE M_ﾃｰﾌﾞﾙ保存企業別期間管理.参照期間 <> 0) "
        xSql = xSql & "             ﾃｰﾌﾞﾙ保存企業別期間管理"
        xSql = xSql & "          ON ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙID       = ﾃｰﾌﾞﾙ保存企業別期間管理.ﾃｰﾌﾞﾙID"
        xSql = xSql & "         AND ﾃｰﾌﾞﾙ保存企業別期間管理.企業CD  = " & vlngKigyoCd
        xSql = xSql & "       WHERE ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙ名      IN (" & xstrWhereTable & ")"
        xSql = xSql & "         AND ISNULL(ﾃｰﾌﾞﾙ保存企業別期間管理.参照期間, ﾃｰﾌﾞﾙ保存期間管理.参照期間) <> 0"

        xResult = cfMkArraySearchData(xSql, xTemp, xArrayTable, vDbConnectFlag)
	    Select Case xResult
        Case SQL_SUCCESS
            xTableDataChkFlg = True
	    Case SQL_NG
	    'ｴﾗｰ
		    Call csOutputLogTxt(err.number,"afGetSanshoKikan(common_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", vstrPGID)
		    afGetSanshoKikan = SQL_NG
		    Exit Function
	    Case SQL_DATA_NONE
	    '検索ﾃﾞｰﾀ無し
	    End Select

        'データが取得できたときのみ以降の処理を行う
        If CLng(xTemp) > 0 Then
            For xIndex_Table = 0 To UBound(xArrayTable, 2)
                '--------------------------------------
                '  参照期間から日付の範囲を取得
                '--------------------------------------
                Select Case CLng(xArrayTable(1, xIndex_Table))
                Case 0
                    '年
                    '対象年度
                    xstrNendo = CLng(xstrSysNendo) - CLng(xArrayTable(2, xIndex_Table))
                    '対象年度の年度開始日を取得(日付で比較するため)
                    Call csChangeNendo(xstrNendo, CLng(xstrKessanM), CLng(xstrKessanD), CLng(xintNendoFlg), CLng(xintGetudoFlg), xDateF_F, xDateF_T)
                    xArrayTable(3, xIndex_Table) = xDateF_F
                Case 1
                    '月
                    '対象月度
                    xstrGatudo = Format(DateAdd("m", CLng(xArrayTable(2, xIndex_Table)) * (-1), xstrSysGatudo & "/01"),"yyyy/mm")
                    '対象月度の年度を取得
                    xstrNendo = cfGetTaisyoNendo(xstrGatudo, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
                    '対象月度の開始日を設定(日付で比較するため)
                    Call csGetGetudoDate(xstrGatudo, CLng(xstrKessanD), CLng(xintGetudoFlg), xDateF_F, xDateF_T)
                    xArrayTable(3, xIndex_Table) = xDateF_F
                Case 2
                    '日
                    '対象日
                    xArrayTable(3, xIndex_Table) = DateAdd("d", CLng(xArrayTable(2, xIndex_Table)) * (-1), xstrSysDate)
                End Select

                '日付大小チェック
                If CLng(xIndex_Table) = 0 Then
                    xCompDate = xArrayTable(3, 0)
                Else
                    If DateDiff("d", xArrayTable(3, xIndex_Table), xCompDate) < 0 Then
                        xCompDate = xArrayTable(3, xIndex_Table)
                    End If
                End If

            Next

            '参照日付設定
            If xIndex = 0 Then
                '対象日の月度を設定
	            Call csGetGetudo(xCompDate, xstrKessanD, xintGetudoFlg, xstrGatudo)
                '---------------------
                '  対象年度を設定
                '---------------------
	            xstrNendo = cfGetTaisyoNendo(xstrGatudo, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
                '対象年度の年度開始日を取得
                Call csChangeNendo(xstrNendo, CLng(xstrKessanM), CLng(xstrKessanD), CLng(xintNendoFlg), CLng(xintGetudoFlg), xDateF_F, xDateF_T)
                '対象年度の年度開始日 < 開始日の場合、1年度後から参照できるようになる
                If DateDiff("d", xDateF_F, xCompDate) > 0 Then
                    xstrNendo = CLng(xstrNendo) + 1
                End If
                rstrSanshoNendo = xstrNendo
                '---------------------
                '  対象月度を設定
                '---------------------
                rstrSanshoGatudo = xstrGatudo
            Else
                rstrSanshoDay = xCompDate
            End If
        End If

    Next

    If xTableDataChkFlg Then
	    afGetSanshoKikan = SQL_SUCCESS
    Else
	    afGetSanshoKikan = SQL_DATA_NONE
    End If

End Function

Function afCompareSanshoKikan(ByVal varrKigyoCd(), ByVal vstrPGID, ByVal vDbConnectFlag, _
                              ByRef rstrSanshoNendo, ByRef rstrSanshoGatudo, ByRef rstrSanshoDay, ByRef rstrSanshoSysNendo)
'************************************************************************
'*  関数名      : Function afCompareSanshoKikan()
'*  機能概要    : 複数企業の参照期間から最も最近の日付を取得する
'*  　　        : afGetSanshoKikan()を企業ごとに呼び出す
'*  引数        : ByVal varrKigyoCd()            : 企業CD配列(IN)
'*  　　        : ByVal vstrPGID                 : プログラムID(IN)
'*  　　        : ByVal vDbConnectFlag           : DB接続フラグ(IN)
'*  　　        : ByRef rstrSanshoNendo          : 参照年度(OUT)
'*  　　        : ByRef rstrSanshoGatudo         : 参照月度(OUT)
'*  　　        : ByRef rstrSanshoDay            : 参照日(OUT)
'*  　　        : ByRef rstrSanshoSysNendo       : 参照年度と比較するためのSYS年度(OUT)
'*  戻り値      : SQL_SUCCESS                    : 成功
'*  　　　      : SQL_DATA_NONE                  : データ無し
'*  　　　      : SQL_NG                         : 失敗
'*  備考        : 
'*  更新履歴    : Rev 16.5.24   No.16_11 検索条件制御(売上一部機能) 新規作成 by 江崎
'************************************************************************
Dim xIndex
Dim xResult
Dim xTableDataChkFlg        'テーブルデータチェックフラグ

'企業CDから参照日付を取得するために必要な変数
Dim xstrSanshoNendo
Dim xstrSanshoGatudo
Dim xstrSanshoDay
Dim xstrSanshoSysDate

'取得した参照日付を比較するために必要な変数
Dim xstrCompSanshoNendo
Dim xstrCompSanshoGatudo
Dim xstrCompSanshoDay
Dim xstrCompSanshoSysNendo

    xTableDataChkFlg = False
    '-----------------------------
    ' 企業ごとのループ
    '-----------------------------
    For xIndex = 0 To UBound(varrKigyoCd, 2)
        '-----------------------------------------------
        ' 参照年度・参照月度・参照日付のチェック
        '-----------------------------------------------
        xResult = afGetSanshoKikan(varrKigyoCd(0, xIndex), vstrPGID, vDbConnectFlag, xstrSanshoNendo, xstrSanshoGatudo, xstrSanshoDay, xstrSanshoSysDate)
        Select Case xResult
        Case SQL_SUCCESS
            xTableDataChkFlg = True
        Case SQL_DATA_NONE
        Case SQL_NG
            afCompareSanshoKikan =  SQL_NG
            Exit Function  
        End Select

        If CLng(xIndex) = 0 Then
            xstrCompSanshoNendo = xstrSanshoNendo
            xstrCompSanshoGatudo = xstrSanshoGatudo
            xstrCompSanshoDay = xstrSanshoDay
            xstrCompSanshoSysNendo = xstrSanshoSysDate
        Else
            'とってある参照日付と取得した参照日付を比較
            'すべての企業が参照できる日付が参照日付となる
            If CLng(xstrCompSanshoNendo) < CLng(xstrSanshoNendo) Then
                xstrCompSanshoNendo = xstrSanshoNendo
                xstrCompSanshoSysNendo = xstrSanshoSysDate
            End If
            If DateDiff("d", xstrCompSanshoGatudo & "/01", xstrSanshoGatudo & "/01") > 0 Then
                xstrCompSanshoGatudo = xstrSanshoGatudo
            End If
            If DateDiff("d", xstrCompSanshoDay, xstrSanshoDay) > 0 Then
                xstrCompSanshoDay = xstrSanshoDay
            End If
        End If
    Next

    rstrSanshoNendo = xstrCompSanshoNendo
    rstrSanshoGatudo = xstrCompSanshoGatudo
    rstrSanshoDay = xstrCompSanshoDay
    rstrSanshoSysNendo = xstrCompSanshoSysNendo

    If xTableDataChkFlg Then
        afCompareSanshoKikan = SQL_SUCCESS
    Else
        afCompareSanshoKikan = SQL_DATA_NONE
    End If

End Function
%>
