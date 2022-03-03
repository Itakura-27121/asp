<!-- common_vbscript.asp -->
<%
Function afGetSanshoKigyo(ByRef rarrKigyoCd())
'************************************************************************
'*  関数名      : Function afGetSanshoKigyo()
'*  機能概要    : 対象企業を取得する
'*  引数        : ByRef rarrKigyoCd()            : 企業CDリスト(OUT)
'*  戻り値      : SQL_SUCCESS                    : 成功
'*  　　　      : SQL_DATA_NONE                  : データ無し
'*  　　　      : SQL_NG                         : 失敗
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode
Dim xParameterList

    '対象企業を取得
    If CLng(apintFcMode) = 0 Then
        '本部・店舗は企業コードはひとつのみ
        Redim rarrKigyoCd(0, 0)
        rarrKigyoCd(0, 0) = apstrLogonKigyoCd
    Else
        'FCｼﾞｰ、FCｻﾞｰ、SVR
        Set xParameterList = New ParameterList
        xSql = afGetTaishoTenpoSubQuery(apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,aplngKigyoCode _
                                       ,apstrTenpoCodeCsv,apstrGyotaiCodeCsv,apstrChikuCodeCsv,apstrBunsekiGroupCodeCsv,True,xParameterList)

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCnt, rarrKigyoCd, "afGetSanshoKigyo(common_vbscript.asp)", apstrPGID, apblnDebugMode)
	    Select Case xResultCode
	    Case SQL_DATA_NONE,SQL_DATA_DEL
	    'データ無し処理
		    afGetSanshoKigyo = SQL_DATA_NONE
            Exit Function
	    Case SQL_NG
	    'Dbエラー時処理
		    afGetSanshoKigyo = SQL_NG
		    Call csOutputLogTxt(err.number, "(common_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPGID)
            Exit Function
	    End Select
    End If

    '戻り値セット
    afGetSanshoKigyo = SQL_SUCCESS

End Function

Function afGetSanshoKikan(ByVal vlngKigyoCd, ByVal vstrDLViewName, _
                          ByRef rstrSanshoNendo, ByRef rstrSanshoGatudo, ByRef rstrSanshoShu, ByRef rstrSanshoDay, ByRef rstrSanshoSysNendo)
'************************************************************************
'*  関数名      : Function afGetSanshoKikan()
'*  機能概要    : 参照年度・参照月度・参照日付・参照年度比較用のシステム年度を取得する
'*  引数        : ByVal vlngKigyoCd              : 企業CD(IN)
'*  　　        : ByVal vstrDLViewName           : 対象View名称(IN)
'*  　　        : ByRef rstrSanshoNendo          : 参照年度(OUT)
'*  　　        : ByRef rstrSanshoGatudo         : 参照月度(OUT)
'*  　　        : ByRef rstrSanshoShu            : 参照週(OUT)
'*  　　        : ByRef rstrSanshoDay            : 参照日(OUT)
'*  　　        : ByRef rstrSanshoSysNendo       : 参照年度と比較するためのSYS年度(OUT)
'*  戻り値      : SQL_SUCCESS                    : 成功
'*  　　　      : SQL_DATA_NONE                  : データ無し
'*  　　　      : SQL_NG                         : 失敗
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'*              : Rev 22.3.3   No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by tamura
'************************************************************************
Dim xIndex
Dim xIndex_Table
Dim xIndex_Where
Dim xArrayTable()
Dim xSql
Dim xTempCnt
Dim xData()
Dim xParameterList
Dim xstrSysDate             'システム日付
Dim xstrSysNendo            'システム年度
Dim xstrSysGatudo           'システム月度
Dim xResultCode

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
Dim xintShoyobi                 '週初曜日
Dim xstrShonichi                '週初日
Dim xstrShuCd                   '週コード
Dim xCompShu                    '開始週比較用
Dim xCompShuDate                '開始週比較用(週コードを取得する日付)

    'システム日付取得
    xstrSysDate = Left(cfSetDatetime(), 10)

    Set xParameterList = New ParameterList

    '-----------------------------------------------
	'  引数の企業の決算月・決算日を抽出
    '-----------------------------------------------
    xSql = ""
	xSql = xSql & " SELECT"
    xSql = xSql & "        決算月"
    xSql = xSql & "       ,決算日"
    xSql = xSql & "       ,年度ﾌﾗｸﾞ"
    xSql = xSql & "       ,月度ﾌﾗｸﾞ"
    xSql = xSql & "       ,週初曜日"
    xSql = xSql & "       ,週初日"
    xSql = xSql & "   FROM M_企業"
	xSql = xSql & "   LEFT JOIN M_企業修正"
    xSql = xSql & "          ON M_企業.企業CD = M_企業修正.企業CD "
    xSql = xSql & "       WHERE M_企業.企業CD = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xData, "afGetSanshoKikan(common_vbscript.asp)", apstrPGID, apblnDebugMode)
	Select Case xResultCode
	Case SQL_NG
	'ｴﾗｰ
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
    xintShoyobi = xData(4,0)
    xstrShonichi = xData(5,0)

    '-----------------------------------------------
	'  システム日付の月度・年度を検索
    '-----------------------------------------------
	Call csGetGetudo(xstrSysDate, xstrKessanD, xintGetudoFlg, xstrSysGatudo)
	xstrSysNendo = cfGetTaisyoNendo(xstrSysGatudo, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)

    '戻り値初期クリア(システム日付-売上表示年)
    rstrSanshoNendo = CLng(Left(xstrSysDate, 4)) - URIAGE_YEARRANGE_PREV
    rstrSanshoGatudo = Left(DateAdd("yyyy", URIAGE_YEARRANGE_PREV * (-1), Left(xstrSysGatudo, 4) & "/01/01"), 7)
    rstrSanshoDay = DateAdd("yyyy", URIAGE_YEARRANGE_PREV * (-1), Left(xstrSysDate, 4) & "/01/01")
    rstrSanshoSysNendo = xstrSysNendo

    '------------------------------------------------------
    '  参照期間取得
    '  M_ﾃｰﾌﾞﾙ保存企業別期間管理に設定がある場合、優先
    '------------------------------------------------------
    xParameterList.Clear()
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
    xSql = xSql & "         AND ﾃｰﾌﾞﾙ保存企業別期間管理.企業CD  = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xSql = xSql & "       WHERE ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙ名      IN ("
	xSql = xSql & "                                                 SELECT"
    xSql = xSql & "                                                        ﾃｰﾌﾞﾙ名"
    xSql = xSql & "                                                   FROM MNT_DLﾊﾟﾀｰﾝ_参照期間取得"
    xSql = xSql & "                                                  WHERE 対象Viewﾃｰﾌﾞﾙ名 = ?"
    Call xParameterList.AddVarchar(vstrDLViewName, 50)
    xSql = xSql & "                                               )"
    xSql = xSql & "         AND ISNULL(ﾃｰﾌﾞﾙ保存企業別期間管理.参照期間, ﾃｰﾌﾞﾙ保存期間管理.参照期間) <> 0"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xArrayTable, "afGetSanshoKikan(common_vbscript.asp)", apstrPGID, apblnDebugMode)
	Select Case xResultCode
    Case SQL_SUCCESS
	Case SQL_NG
	'ｴﾗｰ
		afGetSanshoKikan = SQL_NG
        Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
	    afGetSanshoKikan = SQL_DATA_NONE
        Set xParameterList = Nothing
		Exit Function
	End Select

    'データが取得できたときのみ以降の処理を行う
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

    '---------------------
    '  参照日付設定
    '---------------------
    '対象日の月度を設定
	Call csGetGetudo(xCompDate, xstrKessanD, xintGetudoFlg, xstrGatudo)
    '月度の開始日、終了日を取得
    Call csGetGetudoDate(xstrGatudo, CLng(xstrKessanD), CLng(xintGetudoFlg), xDateF_F, xDateF_T)
    '対象月度の月度開始日 < 開始日の場合、1月度後から参照できるようになる
    If DateDiff("d", xDateF_F, xCompDate) > 0 Then
        xstrGatudo = Format(DateAdd("m", 1, xstrGatudo & "/01"),"yyyy/mm")
    End If
    '---------------------
    '  対象年度を設定
    '---------------------
	xstrNendo = cfGetTaisyoNendo(xstrGatudo, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	'週コードを取得
	xstrShuCd = cfGetWeekCd(xCompDate, xintShoyobi, xstrShonichi, xstrKessanD, xintNendoFlg, xintGetudoFlg)	
    '週コードは年度 + 週CDのため、編集
    xstrShuCd = xstrNendo & Right(xstrShuCd, 2)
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
    '---------------------
    '  対象週を設定
    '---------------------
    rstrSanshoShu = xstrShuCd
    '---------------------
    '  対象日を設定
    '---------------------
    rstrSanshoDay = xCompDate

	afGetSanshoKikan = SQL_SUCCESS

    Set xParameterList = Nothing

End Function

Function afCompareSanshoKikan(ByVal varrKigyoCd(), ByVal vstrDLViewName, _
                              ByRef rstrSanshoNendo, ByRef rstrSanshoGatudo, ByRef rstrSanshoShu, ByRef rstrSanshoDay, ByRef rstrSanshoSysNendo)
'************************************************************************
'*  関数名      : Function afCompareSanshoKikan()
'*  機能概要    : 複数企業の参照期間から最も最近の日付を取得する
'*  　　        : afGetSanshoKikan()を企業ごとに呼び出す
'*  引数        : ByVal varrKigyoCd()            : 企業CD配列(IN)
'*  　　        : ByVal vstrDLViewName           : 対象View名称(IN)
'*  　　        : ByRef rstrSanshoNendo          : 参照年度(OUT)
'*  　　        : ByRef rstrSanshoGatudo         : 参照月度(OUT)
'*  　　        : ByRef rstrSanshoShu            : 参照週(OUT)
'*  　　        : ByRef rstrSanshoDay            : 参照日(OUT)
'*  　　        : ByRef rstrSanshoSysNendo       : 参照年度と比較するためのSYS年度(OUT)
'*  戻り値      : SQL_SUCCESS                    : 成功
'*  　　　      : SQL_DATA_NONE                  : データ無し
'*  　　　      : SQL_NG                         : 失敗
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
Dim xIndex
Dim xResultCode
Dim xTableDataChkFlg        'テーブルデータチェックフラグ

'企業CDから参照日付を取得するために必要な変数
Dim xstrSanshoNendo
Dim xstrSanshoGatudo
Dim xstrSanshoDay
Dim xstrSanshoShu
Dim xstrSanshoSysDate

'取得した参照日付を比較するために必要な変数
Dim xstrCompSanshoNendo
Dim xstrCompSanshoGatudo
Dim xstrCompSanshoShu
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
        xResultCode = afGetSanshoKikan(varrKigyoCd(0, xIndex), vstrDLViewName, xstrSanshoNendo, xstrSanshoGatudo, xstrSanshoShu, xstrSanshoDay, xstrSanshoSysDate)
        Select Case xResultCode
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
            xstrCompSanshoShu = xstrSanshoShu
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
            If CLng(xstrCompSanshoShu) < CLng(xstrSanshoShu) Then
                xstrCompSanshoShu = xstrSanshoShu
            End If
            If DateDiff("d", xstrCompSanshoDay, xstrSanshoDay) > 0 Then
                xstrCompSanshoDay = xstrSanshoDay
            End If
        End If
    Next

    rstrSanshoNendo = xstrCompSanshoNendo
    rstrSanshoGatudo = xstrCompSanshoGatudo
    rstrSanshoShu = xstrCompSanshoShu
    rstrSanshoDay = xstrCompSanshoDay
    rstrSanshoSysNendo = xstrCompSanshoSysNendo

    If xTableDataChkFlg Then
        afCompareSanshoKikan = SQL_SUCCESS
    Else
        afCompareSanshoKikan = SQL_DATA_NONE
    End If

End Function
%>
