<!-- common.asp Rev 19.9.25 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名    : common.asp
'*  機能概要      : 初期画面を表示
'*  備考          :
'*  更新履歴      : Rev 16.10.7  新規作成 by 吉村み
'*                : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
         
    Dim apMeisaiDBResult_jikanbetu              '時間ごとのデータを取得
    Dim apMeisaiDBResult_meishoubetu            '名称ごとのデータを取得
    Dim apblnMeishoubetuFlg                     '時間名称ごとのデータのフラグ(True:データあり False:データなし)
    Dim aplngResultCode_tar030
    Dim aplngLogonKigyoCD_tar030                'ログオン企業CD
    Dim aplngKigyoCD_tar030                     '企業CD
    Dim aplngTenpoCD_tar030                     '店舗CD
    Dim apstrUriagebi_tar030                    '売上日
    Dim apstrTaishoujouken_tar030               '対象条件
    Dim apstrShuturyokujun_tar030               '出力順
    Dim aplngFcMode_tar030                      'FCモード
    Dim apstrWorkCreateDate_tar030              'WTA_売上速報の作成日時
    Dim apstrServerName_tar030                  'サーバー名
    apstrServerName_tar030 = cfGetServerName()
    aplngResultCode_tar030 = G_CON_RESULT_CODE_SUCCESSFUL

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afDeleteWork_MeisaiSearch = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " DELETE FROM [SVA_営業報告時間]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      '作成日時, varchar(19)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7  新規作成 by 吉村み
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xIdx_JikantaiList
    Dim xlngShuturyokujun           '出力順
    Dim xstrKaishiJikan             '開始時間
    Dim xstrShuuryouJikan           '終了時間
    Dim xstrJikantaiMeishou         '時間帯名称
    Dim xlngBunsekiJikan            '分析時間単位
    Dim xstrKaishi_Jikan            '開始時間
    Dim xstrShuuryou_Jikan          '終了時間
    Dim xMeisaiDBResult_jikantai    '企業別時間帯を取得

    Const IDX_SHUTURYOKUJUN    = 0
    Const IDX_KAISHI_JIKAN     = 1
    Const IDX_KAISHI_HUN       = 2
    Const IDX_SHUURYOU_JIKAN   = 3
    Const IDX_SHUURYOU_HUN     = 4
    Const IDX_JIKANTAI_MEISHOU = 5

    afInsertWork_MeisaiSearch = False

    If Not afCheckUriageKihonMaster() Then
        '売上基本マスタの設定なし
        Exit Function
    End If

    '売上基本マスタの設定あり
    '分析時間単位、開始時間、終了時間を取得
    xlngBunsekiJikan   = apMeisaiDBResult.RecordTbl(0,0)
    xstrKaishi_Jikan   = apMeisaiDBResult.RecordTbl(1,0)
    xstrShuuryou_Jikan = apMeisaiDBResult.RecordTbl(2,0)
    If Len(xstrKaishi_Jikan) = 4 Then
        xstrKaishi_Jikan = "0" & xstrKaishi_Jikan
    End If
    If Len(xstrShuuryou_Jikan) = 4 Then
        xstrShuuryou_Jikan = "0" & xstrShuuryou_Jikan
    End If
    xstrKaishi_Jikan   = Left(xstrKaishi_Jikan,2) & Right(xstrKaishi_Jikan,2)
    xstrShuuryou_Jikan = Left(xstrShuuryou_Jikan,2) & Right(xstrShuuryou_Jikan,2)  

    '①時間別のデータ作成       
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVA_営業報告時間] "
    xSql = xSql & "([SESSIONID]"'1
    xSql = xSql & ",[作成日時]"'2
    xSql = xSql & ",[企業CD]"'3
    xSql = xSql & ",[企業CDL]"'4
    xSql = xSql & ",[企業名称L]"'5
    xSql = xSql & ",[店舗CD]"'6
    xSql = xSql & ",[店舗名称]"'7
    xSql = xSql & ",[天候]"'8
    xSql = xSql & ",[時間帯ﾌﾗｸﾞ]"'9
    xSql = xSql & ",[時間出力順]"'10
    xSql = xSql & ",[時間名称]"'11
    xSql = xSql & ",[組数]"'12
    xSql = xSql & ",[客数]"'13
    xSql = xSql & ",[売上]"'14
    xSql = xSql & ",[日数]"'15
    xSql = xSql & ",[対象日]"'16
    xSql = xSql & ") "
    xSql = xSql & " SELECT"
    xSql = xSql & "  ? SESSIONID"'1
    xSql = xSql & "  , ? 作成日時"'2
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      '作成日時, varchar(19)
    xSql = xSql & "  , 企業CD"'3
    xSql = xSql & "  , 企業CD"'4
    xSql = xSql & "  , 企業名称L"'5
    xSql = xSql & "  , 店舗CD"'6
    xSql = xSql & "  , 店舗名称"'7
    xSql = xSql & "  , 天候"'8
    xSql = xSql & "  , 0 時間帯ﾌﾗｸﾞ"'9
    xSql = xSql & "  , 時間出力順"'10
    xSql = xSql & "  , 時間名称"'11
    xSql = xSql & "  , 組数"'12
    xSql = xSql & "  , 客数"'13
    xSql = xSql & "  , 金額"'14
    xSql = xSql & "  , 1 日数"'15
	xSql = xSql & ",CASE 天候 "'16
	xSql = xSql & "	WHEN 0 THEN ? + ' 天候：未入力'"
	xSql = xSql & "	WHEN 1 THEN ? + ' 天候：晴'"
	xSql = xSql & "	WHEN 2 THEN ? + ' 天候：曇'"
	xSql = xSql & "	WHEN 3 THEN ? + ' 天候：雨'"
	xSql = xSql & "	WHEN 4 THEN ? + ' 天候：雪'"
	xSql = xSql & "	ELSE ? + '　　天候：その他' END"
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80) 
    xSql = xSql & " FROM"
    xSql = xSql & " ("
    xSql = xSql & " SELECT SUB.企業CD"
    xSql = xSql & "	   , 企業名称 企業名称L"
    xSql = xSql & "       , SUB.店舗CD"
    xSql = xSql & "	   , 店舗名称"
    xSql = xSql & "       , SUB.売上日"
    xSql = xSql & "       , SUB.時間"
    xSql = xSql & "       , SUB.分"
    xSql = xSql & "       , SUM(SUB.客数) AS 客数" 
    xSql = xSql & "       , SUM(SUB.組数) AS 組数"
    xSql = xSql & "       , SUM(SUB.金額) AS 金額"
    xSql = xSql & ", ROW_NUMBER() OVER (PARTITION BY '' ORDER BY SUB.出力順) AS 時間出力順"
    If xlngBunsekiJikan = "0" Then
        xSql = xSql & ", CONVERT(VARCHAR, SUB.[時間]) + '時00分台'"
    Else    
        xSql = xSql & " ,CASE" 
        xSql = xSql & " WHEN SUB.[分] >= 0 AND SUB.[分] <= 29"
        xSql = xSql & " THEN CONVERT(VARCHAR, SUB.[時間]) + '時00分台'" 
        xSql = xSql & " ELSE CONVERT(VARCHAR, SUB.[時間]) + '時30分台'"
        xSql = xSql & " END"
    End If
    xSql = xSql & " 時間名称"
    xSql = xSql & ", [A_速報_日別売上F].[天候] AS 天候"
    xSql = xSql & " FROM ("
    xSql = xSql & " SELECT 企業CD"
    xSql = xSql & "       , 店舗CD"
    xSql = xSql & "       , 売上日"
    xSql = xSql & "       , 時間"
    If xlngBunsekiJikan = "0" Then
        xSql = xSql & "       , 0 AS 分"
    Else
        xSql = xSql & "       , CASE WHEN 分 < 30 THEN 0 ELSE 30 END AS 分"
    End If    
    If apstrTaishoujouken_tar030 = "来店時間" Then
        xSql = xSql & ", O客数 AS 客数" 
        xSql = xSql & ", O組数 AS 組数"
        xSql = xSql & ", O金額 AS 金額"
    ElseIf apstrTaishoujouken_tar030 = "精算時間" Then
        xSql = xSql & ", S客数 AS 客数"
        xSql = xSql & ", S組数 AS 組数"
        xSql = xSql & ", S金額 AS 金額"
    End If
    xSql = xSql & ", CASE WHEN RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishi_Jikan
    xSql = xSql & "       THEN '0' ELSE '1' END"
    xSql = xSql & "  + RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2)"
    If xlngBunsekiJikan = "1" Then
        xSql = xSql & " +RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2)"
    End If
    xSql = xSql & " 出力順"
    xSql = xSql & " FROM [A_速報_日別時間別売上F] MAIN"
    xSql = xSql & " WHERE MAIN.[企業CD] = ?"
    xSql = xSql & "   AND MAIN.[店舗CD] = ?"
    xSql = xSql & "   AND MAIN.[売上日] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD_tar030, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar030, 5, 0)      '店舗CD, numeric(5, 0)
    Call xParameterList.AddVarchar(apstrUriagebi_tar030, 19)       '売上日, varchar(19)
    If xstrKaishi_Jikan < xstrShuuryou_Jikan Then
        xSql = xSql & " AND RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishi_Jikan
        xSql = xSql & " AND RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) <  " & xstrShuuryou_Jikan
    ElseIf xstrKaishi_Jikan > xstrShuuryou_Jikan Then
        xSql = xSql & " AND (RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishi_Jikan
        xSql = xSql & "     OR RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryou_Jikan
        xSql = xSql & "     )"
    End If
    xSql = xSql & ") SUB"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "    [A_速報_日別売上F] WITH(NOLOCK)"
    xSql = xSql & " ON  SUB.[企業CD] = [A_速報_日別売上F].[企業CD]"
    xSql = xSql & " AND SUB.[店舗CD] = [A_速報_日別売上F].[店舗CD]"
    xSql = xSql & " AND SUB.[売上日] = [A_速報_日別売上F].[売上日]"
    xSql = xSql & " INNER JOIN M_企業"
    xSql = xSql & " ON SUB.[企業CD] = M_企業.[企業CD]"
    xSql = xSql & " INNER JOIN M_店舗"
    xSql = xSql & " ON  SUB.[企業CD] = M_店舗.[企業CD]"
    xSql = xSql & " AND SUB.[店舗CD] = M_店舗.[店舗CD]"
    xSql = xSql & "   GROUP BY" 
    xSql = xSql & "	   SUB.企業CD"
    xSql = xSql & "	   , 企業名称"
    xSql = xSql & "       , SUB.店舗CD"
    xSql = xSql & "	   , 店舗名称"
    xSql = xSql & "       , SUB.売上日"
    xSql = xSql & "       , SUB.時間"
    xSql = xSql & "	   , SUB.分"
    xSql = xSql & "	   , SUB.出力順"
    xSql = xSql & "	   , 天候"
    xSql = xSql & " ) WK"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    If xDBResult.RecordCnt = 0 Then
        aplngResultCode_tar030 = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    End If

    '②M_時間帯業態かM_時間帯からデータを取得
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " ISNULL(出力順,0)"
    xSql = xSql & ",ISNULL(開始時間,0)"
    xSql = xSql & ",ISNULL(開始分,0)"
    xSql = xSql & ",ISNULL(終了時間,0)"
    xSql = xSql & ",ISNULL(終了分,0)"
    xSql = xSql & ",ISNULL(時間帯名称,0)"
    xSql = xSql & " FROM ("
    xSql = xSql & " SELECT"
    xSql = xSql & " ISNULL(M_時間帯業態.出力順, M_時間帯.出力順) as 出力順"
    xSql = xSql & ",ISNULL(M_時間帯業態.開始時間, M_時間帯.開始時間) as 開始時間"
    xSql = xSql & ",ISNULL(M_時間帯業態.終了時間, M_時間帯.終了時間) as 終了時間"
    xSql = xSql & ",ISNULL(M_時間帯業態.開始分, M_時間帯.開始分) as 開始分"
    xSql = xSql & ",ISNULL(M_時間帯業態.終了分, M_時間帯.終了分) as 終了分"
    xSql = xSql & ",ISNULL(M_時間帯業態.時間帯名称, M_時間帯.時間帯名称) as 時間帯名称"
    xSql = xSql & " FROM WTA_売上速報"
    xSql = xSql & " LEFT JOIN M_店舗" 
    xSql = xSql & " ON M_店舗.企業CD = WTA_売上速報.企業CD" 
    xSql = xSql & " AND M_店舗.店舗CD = WTA_売上速報.店舗CD"
    xSql = xSql & " LEFT JOIN M_時間帯業態" 
    xSql = xSql & " ON M_時間帯業態.企業CD = M_店舗.企業CD"
    xSql = xSql & " AND M_時間帯業態.業態CD = M_店舗.業態CD"   
    xSql = xSql & " LEFT JOIN M_時間帯" 
    xSql = xSql & " ON M_時間帯.企業CD = WTA_売上速報.企業CD"
    xSql = xSql & " AND M_時間帯業態.企業CD is Null"
    xSql = xSql & " WHERE"
    xSql = xSql & " WTA_売上速報.SESSIONID = ?" 
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?" 
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"       
    xSql = xSql & " AND WTA_売上速報.企業CD = ?" 
    xSql = xSql & " AND WTA_売上速報.店舗CD = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar030, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar030, 20)          'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCD_tar030, 8, 0)           '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar030, 5, 0)           '店舗CD, numeric(5, 0)
    xSql = xSql & " ) WK"
    xSql = xSql & " ORDER BY 出力順"

    Set xMeisaiDBResult_jikantai = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")

    Select Case xMeisaiDBResult_jikantai.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xMeisaiDBResult_jikantai.IsSystemRetryPossible() Then
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    If xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUTURYOKUJUN,0) = "0" Then
        '時間名称別のデータなし
        apblnMeishoubetuFlg = False
        afInsertWork_MeisaiSearch = True
        Exit Function
    Else
        '時間名称別のデータあり
        apblnMeishoubetuFlg = True
    End If
    
    '③時間名称別のデータ作成
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVA_営業報告時間] "
    xSql = xSql & "([SESSIONID]"'1
    xSql = xSql & ",[作成日時]"'2
    xSql = xSql & ",[企業CD]"'3
    xSql = xSql & ",[店舗CD]"'4
    xSql = xSql & ",[時間帯ﾌﾗｸﾞ]"'5
    xSql = xSql & ",[時間出力順]"'6
    xSql = xSql & ",[時間名称]"'7
    xSql = xSql & ",[組数]"'8
    xSql = xSql & ",[客数]"'9
    xSql = xSql & ",[売上]"'10
    xSql = xSql & ",[日数]"'11
    xSql = xSql & ",[企業CDL]"'12
    xSql = xSql & ",[対象日]"'13
    xSql = xSql & ",[企業名称L]"'14
    xSql = xSql & ",[店舗名称]"'15
    xSql = xSql & ") "
    xSql = xSql & " SELECT"
    xSql = xSql & " ? SESSIONID"'1
    xSql = xSql & " ,? 作成日時"'2
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      '作成日時, varchar(19)
    xSql = xSql & " ,SUB.企業CD"'3
    xSql = xSql & " ,SUB.店舗CD"'4
    xSql = xSql & " ,1 時間帯ﾌﾗｸﾞ"'5
    xSql = xSql & " ,出力順"'6
    xSql = xSql & " ,時間帯名称"'7
    xSql = xSql & " ,SUM(組数) AS 組数"'8
    xSql = xSql & " ,SUM(客数) AS 客数"'9
    xSql = xSql & " ,SUM(金額) AS 金額"'10
    xSql = xSql & " ,1 日数"'11
    xSql = xSql & " ,SUB.企業CD 企業CDL"'12
	xSql = xSql & ",CASE 天候 "'13
	xSql = xSql & "	WHEN 0 THEN ? + ' 天候：未入力'"
	xSql = xSql & "	WHEN 1 THEN ? + ' 天候：晴'"
	xSql = xSql & "	WHEN 2 THEN ? + ' 天候：曇'"
	xSql = xSql & "	WHEN 3 THEN ? + ' 天候：雨'"
	xSql = xSql & "	WHEN 4 THEN ? + ' 天候：雪'"
	xSql = xSql & "	ELSE ? + '　　天候：その他' END"
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80) 
    xSql = xSql & " ,M_企業.企業略称"'14
    xSql = xSql & " ,M_店舗.店舗名称"'15
    xSql = xSql & " FROM ("
    xSql = xSql & " SELECT MAIN.企業CD"
    xSql = xSql & "        , MAIN.店舗CD"
    xSql = xSql & "        , MAIN.売上日"
    xSql = xSql & " 	   , 天候"
    xSql = xSql & "        , CASE"     
    For xIdx_JikantaiList = 0 To xMeisaiDBResult_jikantai.RecordCnt - 1   
        xlngShuturyokujun = xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUTURYOKUJUN,xIdx_JikantaiList)
        xstrKaishiJikan = Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_KAISHI_JIKAN,xIdx_JikantaiList),2) & Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_KAISHI_HUN,xIdx_JikantaiList),2)
        xstrShuuryouJikan = Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUURYOU_JIKAN,xIdx_JikantaiList),2) & Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUURYOU_HUN,xIdx_JikantaiList),2)
        xstrJikantaiMeishou = xMeisaiDBResult_jikantai.RecordTbl(IDX_JIKANTAI_MEISHOU,xIdx_JikantaiList)    
        If xstrKaishiJikan < xstrShuuryouJikan Then    
            xSql = xSql & " WHEN RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishiJikan & " AND RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryouJikan & " THEN " & xlngShuturyokujun     
        ElseIf xstrKaishiJikan >= xstrShuuryouJikan Then    
            xSql = xSql & " WHEN (RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishiJikan & " OR RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryouJikan & ") THEN " & xlngShuturyokujun
        End If
    Next    
    xSql = xSql & "               ELSE 0" 
    xSql = xSql & "               END AS 出力順"
    xSql = xSql & "        , CASE"     
    For xIdx_JikantaiList = 0 To xMeisaiDBResult_jikantai.RecordCnt - 1
        xlngShuturyokujun = xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUTURYOKUJUN,xIdx_JikantaiList)
        xstrKaishiJikan = Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_KAISHI_JIKAN,xIdx_JikantaiList),2) & Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_KAISHI_HUN,xIdx_JikantaiList),2)
        xstrShuuryouJikan = Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUURYOU_JIKAN,xIdx_JikantaiList),2) & Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUURYOU_HUN,xIdx_JikantaiList),2)
        xstrJikantaiMeishou = xMeisaiDBResult_jikantai.RecordTbl(IDX_JIKANTAI_MEISHOU,xIdx_JikantaiList)    
        If xstrKaishiJikan < xstrShuuryouJikan Then      
            xSql = xSql & " WHEN RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishiJikan & " AND RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryouJikan & " THEN '" & xstrJikantaiMeishou & "'"      
        ElseIf xstrKaishiJikan >= xstrShuuryouJikan Then
            xSql = xSql & " WHEN (RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishiJikan & " OR RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryouJikan & ") THEN '" & xstrJikantaiMeishou & "'"
        End If
    Next    
    xSql = xSql & "               ELSE ''"
    xSql = xSql & "               END AS 時間帯名称"
    If apstrTaishoujouken_tar030 = "来店時間" Then
        xSql = xSql & "     ,MAIN.O組数 AS 組数"
        xSql = xSql & "     ,MAIN.O客数 AS 客数"
        xSql = xSql & "     ,MAIN.O金額 AS 金額"
    ElseIf apstrTaishoujouken_tar030 = "精算時間" Then
        xSql = xSql & "     ,MAIN.S組数 AS 組数"
        xSql = xSql & "     ,MAIN.S客数 AS 客数"
        xSql = xSql & "     ,MAIN.S金額 AS 金額"
    End If
    xSql = xSql & "   FROM [A_速報_日別時間別売上F] MAIN" 
    xSql = xSql & "   INNER JOIN [A_速報_日別売上F] WITH (NOLOCK)" 
    xSql = xSql & "   ON MAIN.[企業CD] = [A_速報_日別売上F].[企業CD]"
    xSql = xSql & "   AND MAIN.[店舗CD] = [A_速報_日別売上F].[店舗CD]" 
    xSql = xSql & "   AND MAIN.[売上日] = [A_速報_日別売上F].[売上日]" 
    xSql = xSql & "  WHERE MAIN.[企業CD] = ?"
    xSql = xSql & "    AND MAIN.[店舗CD] = ?"
    xSql = xSql & "    AND MAIN.[売上日] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD_tar030, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar030, 5, 0)      '店舗CD, numeric(5, 0)
    Call xParameterList.AddVarchar(apstrUriagebi_tar030, 19)       '売上日, varchar(19)
    If xstrKaishi_Jikan < xstrShuuryou_Jikan Then
        xSql = xSql & " AND RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishi_Jikan
        xSql = xSql & " AND RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryou_Jikan
    ElseIf xstrKaishi_Jikan > xstrShuuryou_Jikan Then  
        xSql = xSql & " AND (RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishi_Jikan
        xSql = xSql & " OR RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryou_Jikan
        xSql = xSql & " )"
    End If
    xSql = xSql & " ) SUB"
    xSql = xSql & " INNER JOIN M_企業"
    xSql = xSql & " ON SUB.企業CD = M_企業.企業CD"
    xSql = xSql & " INNER JOIN M_店舗"
    xSql = xSql & " ON SUB.企業CD = M_店舗.企業CD"
    xSql = xSql & " AND SUB.店舗CD = M_店舗.店舗CD"
    xSql = xSql & " WHERE SUB.出力順 <> 0"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " SUB.企業CD"
    xSql = xSql & " , SUB.店舗CD"
    xSql = xSql & " , 売上日"
    xSql = xSql & " ,出力順"
    xSql = xSql & " ,時間帯名称"
    xSql = xSql & " ,天候"
    xSql = xSql & " ,M_企業.企業略称"
    xSql = xSql & " ,M_店舗.店舗名称"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    If xDBResult.RecordCnt = 0 Then
        apblnMeishoubetuFlg = False
    End If

End Function

Function afInsertWork_MeisaiSearch_Goukei()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Goukei
'*  機能概要    : 検索結果の合計をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7  新規作成 by 吉村み
'*              : Rev 19.9.25  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xIdx_JikantaiList
    Dim xlngShuturyokujun           '出力順
    Dim xstrKaishiJikan             '開始時間
    Dim xstrShuuryouJikan           '終了時間
    Dim xstrJikantaiMeishou         '時間帯名称
    Dim xlngBunsekiJikan            '分析時間単位
    Dim xstrKaishi_Jikan            '開始時間
    Dim xstrShuuryou_Jikan          '終了時間
    Dim xMeisaiDBResult_jikantai    '企業別時間帯を取得

    Const IDX_SHUTURYOKUJUN    = 0
    Const IDX_KAISHI_JIKAN     = 1
    Const IDX_KAISHI_HUN       = 2
    Const IDX_SHUURYOU_JIKAN   = 3
    Const IDX_SHUURYOU_HUN     = 4
    Const IDX_JIKANTAI_MEISHOU = 5

    afInsertWork_MeisaiSearch_Goukei = False

    Set xParameterList = Nothing

    If Not afCheckUriageKihonMaster() Then
        '売上基本マスタの設定なし
        Exit Function
    End If

    '売上基本マスタの設定あり
    '分析時間単位、開始時間、終了時間を取得
    xlngBunsekiJikan   = apMeisaiDBResult.RecordTbl(0,0)
    xstrKaishi_Jikan   = apMeisaiDBResult.RecordTbl(1,0)
    xstrShuuryou_Jikan = apMeisaiDBResult.RecordTbl(2,0)
    If Len(xstrKaishi_Jikan) = 4 Then
        xstrKaishi_Jikan = "0" & xstrKaishi_Jikan
    End If
    If Len(xstrShuuryou_Jikan) = 4 Then
        xstrShuuryou_Jikan = "0" & xstrShuuryou_Jikan
    End If
    xstrKaishi_Jikan   = Left(xstrKaishi_Jikan,2) & Right(xstrKaishi_Jikan,2)
    xstrShuuryou_Jikan = Left(xstrShuuryou_Jikan,2) & Right(xstrShuuryou_Jikan,2)

    '①時間別のデータ作成       
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVA_営業報告時間] "
    xSql = xSql & "([SESSIONID]"'1
    xSql = xSql & ",[作成日時]"'2
    xSql = xSql & ",[企業CD]"'3
    xSql = xSql & ",[企業CDL]"'4
    xSql = xSql & ",[企業名称L]"'5
    xSql = xSql & ",[店舗CD]"'6
    xSql = xSql & ",[店舗名称]"'7
    xSql = xSql & ",[企業名称R]"'8
    xSql = xSql & ",[時間帯ﾌﾗｸﾞ]"'10
    xSql = xSql & ",[時間出力順]"'11
    xSql = xSql & ",[時間名称]"'12
    xSql = xSql & ",[組数]"'13
    xSql = xSql & ",[客数]"'14
    xSql = xSql & ",[売上]"'15
    xSql = xSql & ",[日数]"'16
    xSql = xSql & ",[対象日]"'17
    xSql = xSql & ") "
    xSql = xSql & " SELECT"
    xSql = xSql & "  ? SESSIONID"'1
    xSql = xSql & "  , ? 作成日時"'2
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      '作成日時, varchar(19)
    xSql = xSql & "  , 99999999 企業CD"'3
    xSql = xSql & "  , 99999999 企業CD"'4
    xSql = xSql & "  , '総合計' 企業名称L"'5
    xSql = xSql & "  , 99999 店舗CD"'6
    xSql = xSql & "  , '' 店舗名称"'7
    xSql = xSql & "  , ''"'8
    xSql = xSql & "  , 0 時間帯ﾌﾗｸﾞ"'10
    xSql = xSql & "  , 時間出力順"'11
    xSql = xSql & "  , 時間名称"'12
    xSql = xSql & "  , 組数"'13
    xSql = xSql & "  , 客数"'14
    xSql = xSql & "  , 金額"'15
    xSql = xSql & ",(SELECT COUNT(*)"
    xSql = xSql & " FROM WTA_売上速報"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 店舗CD <> 99999"
    xSql = xSql & " AND 速報時間別存在ﾌﾗｸﾞ = 1"
    xSql = xSql & " ) 日数"'16
    Call xParameterList.AddVarchar(Session.SessionID, 20)                               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar030, 19)                      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar030, 20)                          'サーバー名, varchar(20)
	xSql = xSql & ",?"'17
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    xSql = xSql & " FROM"
    xSql = xSql & " ("
    xSql = xSql & " SELECT"
    xSql = xSql & "        SUB.売上日"
    xSql = xSql & "       , SUB.時間"
    xSql = xSql & "       , SUB.分"
    xSql = xSql & "       , SUM(SUB.客数) AS 客数" 
    xSql = xSql & "       , SUM(SUB.組数) AS 組数"
    xSql = xSql & "       , SUM(SUB.金額) AS 金額"
    xSql = xSql & ", ROW_NUMBER() OVER (PARTITION BY '' ORDER BY SUB.出力順) AS 時間出力順"
    If xlngBunsekiJikan = "0" Then
        xSql = xSql & ", CONVERT(VARCHAR, SUB.[時間]) + '時00分台'"
    Else    
        xSql = xSql & " ,CASE" 
        xSql = xSql & " WHEN SUB.[分] >= 0 AND SUB.[分] <= 29"
        xSql = xSql & " THEN CONVERT(VARCHAR, SUB.[時間]) + '時00分台'" 
        xSql = xSql & " ELSE CONVERT(VARCHAR, SUB.[時間]) + '時30分台'"
        xSql = xSql & " END"
    End If
    xSql = xSql & " 時間名称"
    xSql = xSql & " FROM ("
    xSql = xSql & " SELECT MAIN.企業CD"
    xSql = xSql & "       , MAIN.店舗CD"
    xSql = xSql & "       , 売上日"
    xSql = xSql & "       , 時間"
    If xlngBunsekiJikan = "0" Then
        xSql = xSql & "       , 0 AS 分"
    Else
        xSql = xSql & "       , CASE WHEN 分 < 30 THEN 0 ELSE 30 END AS 分"
    End If
    If apstrTaishoujouken_tar030 = "来店時間" Then
        xSql = xSql & ", O客数 AS 客数" 
        xSql = xSql & ", O組数 AS 組数"
        xSql = xSql & ", O金額 AS 金額"
    ElseIf apstrTaishoujouken_tar030 = "精算時間" Then
        xSql = xSql & ", S客数 AS 客数"
        xSql = xSql & ", S組数 AS 組数"
        xSql = xSql & ", S金額 AS 金額"
    End If
    xSql = xSql & ", CASE WHEN RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishi_Jikan
    xSql = xSql & "       THEN '0' ELSE '1' END"
    xSql = xSql & "  + RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2)"
    If xlngBunsekiJikan = "1" Then
        xSql = xSql & " +RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2)"
    End If
    xSql = xSql & " 出力順"
    xSql = xSql & " FROM [A_速報_日別時間別売上F] MAIN"

    xSql = xSql & " INNER JOIN WTA_売上速報"
    xSql = xSql & " ON MAIN.企業CD = WTA_売上速報.企業CD"
    xSql = xSql & " AND MAIN.店舗CD = WTA_売上速報.店舗CD"
    xSql = xSql & " AND MAIN.売上日 = ?"
    xSql = xSql & " AND WTA_売上速報.SESSIONID = ?"
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?"
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"
    Call xParameterList.AddVarchar(apstrUriagebi_tar030, 19)            '売上日, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar030, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar030, 20)          'サーバー名, varchar(20)
    If xstrKaishi_Jikan < xstrShuuryou_Jikan Then
        xSql = xSql & " WHERE RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishi_Jikan
        xSql = xSql & " AND RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) <  " & xstrShuuryou_Jikan
    ElseIf xstrKaishi_Jikan > xstrShuuryou_Jikan Then
        xSql = xSql & " WHERE (RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishi_Jikan
        xSql = xSql & "     OR RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryou_Jikan
        xSql = xSql & "     )"
    End If
    xSql = xSql & ") SUB"
    xSql = xSql & " INNER JOIN M_企業"
    xSql = xSql & " ON SUB.[企業CD] = M_企業.[企業CD]"
    xSql = xSql & " INNER JOIN M_店舗"
    xSql = xSql & " ON  SUB.[企業CD] = M_店舗.[企業CD]"
    xSql = xSql & " AND SUB.[店舗CD] = M_店舗.[店舗CD]"
    xSql = xSql & "   GROUP BY" 
    xSql = xSql & "        SUB.売上日"
    xSql = xSql & "       , SUB.時間"
    xSql = xSql & "	   , SUB.分"
    xSql = xSql & "	   , SUB.出力順"
    xSql = xSql & " ) WK"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Goukei(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    If xDBResult.RecordCnt = 0 Then
        aplngResultCode_tar030 = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    End If

    '②M_時間帯業態かM_時間帯からデータを取得
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " ISNULL(出力順,0)"
    xSql = xSql & ",ISNULL(開始時間,0)"
    xSql = xSql & ",ISNULL(開始分,0)"
    xSql = xSql & ",ISNULL(終了時間,0)"
    xSql = xSql & ",ISNULL(終了分,0)"
    xSql = xSql & ",ISNULL(時間帯名称,0)"
    xSql = xSql & " FROM ("
    xSql = xSql & " SELECT"
    xSql = xSql & " ISNULL(M_時間帯業態.出力順, M_時間帯.出力順) as 出力順"
    xSql = xSql & ",ISNULL(M_時間帯業態.開始時間, M_時間帯.開始時間) as 開始時間"
    xSql = xSql & ",ISNULL(M_時間帯業態.終了時間, M_時間帯.終了時間) as 終了時間"
    xSql = xSql & ",ISNULL(M_時間帯業態.開始分, M_時間帯.開始分) as 開始分"
    xSql = xSql & ",ISNULL(M_時間帯業態.終了分, M_時間帯.終了分) as 終了分"
    xSql = xSql & ",ISNULL(M_時間帯業態.時間帯名称, M_時間帯.時間帯名称) as 時間帯名称"
    xSql = xSql & " FROM WTA_売上速報"
    xSql = xSql & " LEFT JOIN M_店舗" 
    xSql = xSql & " ON M_店舗.企業CD = WTA_売上速報.企業CD" 
    xSql = xSql & " AND M_店舗.店舗CD = WTA_売上速報.店舗CD"
    xSql = xSql & " LEFT JOIN M_時間帯業態" 
    xSql = xSql & " ON M_時間帯業態.企業CD = M_店舗.企業CD"
    xSql = xSql & " AND M_時間帯業態.業態CD = M_店舗.業態CD"   
    xSql = xSql & " LEFT JOIN M_時間帯" 
    xSql = xSql & " ON M_時間帯.企業CD = WTA_売上速報.企業CD"
    xSql = xSql & " AND M_時間帯業態.企業CD is Null"
    xSql = xSql & " WHERE"
    xSql = xSql & " WTA_売上速報.SESSIONID = ?" 
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?" 
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar030, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar030, 20)          'サーバー名, varchar(20)     
    xSql = xSql & " AND WTA_売上速報.店舗CD <> 99999" 
    xSql = xSql & " AND 速報時間別存在ﾌﾗｸﾞ = 1"
    xSql = xSql & " ) WK"
    xSql = xSql & " GROUP BY 出力順"
    xSql = xSql & ",開始時間"
    xSql = xSql & ",開始分"
    xSql = xSql & ",終了時間"
    xSql = xSql & ",終了分"
    xSql = xSql & ",時間帯名称"
    xSql = xSql & " ORDER BY 出力順"

    Set xMeisaiDBResult_jikantai = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")

    Select Case xMeisaiDBResult_jikantai.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xMeisaiDBResult_jikantai.IsSystemRetryPossible() Then
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    If xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUTURYOKUJUN,0) = "0" Then
        '時間名称別のデータなし
        apblnMeishoubetuFlg = False
        afInsertWork_MeisaiSearch_Goukei = True
        Exit Function
    Else
        '時間名称別のデータあり
        apblnMeishoubetuFlg = True
    End If
   
    '③時間名称別のデータ作成
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVA_営業報告時間] "
    xSql = xSql & "([SESSIONID]"'1
    xSql = xSql & ",[作成日時]"'2
    xSql = xSql & ",[企業CD]"'3
    xSql = xSql & ",[店舗CD]"'4
    xSql = xSql & ",[時間帯ﾌﾗｸﾞ]"'5
    xSql = xSql & ",[時間出力順]"'6
    xSql = xSql & ",[時間名称]"'7
    xSql = xSql & ",[組数]"'8
    xSql = xSql & ",[客数]"'9
    xSql = xSql & ",[売上]"'10
    xSql = xSql & ",[日数]"'11
    xSql = xSql & ",[企業CDL]"'12
    xSql = xSql & ",[対象日]"'13
    xSql = xSql & ",[企業名称L]"'14
    xSql = xSql & ") "
    xSql = xSql & " SELECT"
    xSql = xSql & " ? SESSIONID"'1
    xSql = xSql & ", ? 作成日時"'2
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      '作成日時, varchar(19)
    xSql = xSql & ", 99999999 企業CD"'3
    xSql = xSql & ", 99999 店舗CD"'4
    xSql = xSql & ", 1 時間帯ﾌﾗｸﾞ"'5
    xSql = xSql & ", 出力順"'6
    xSql = xSql & ", 時間帯名称"'7
    xSql = xSql & ", SUM(組数) AS 組数"'8
    xSql = xSql & ", SUM(客数) AS 客数"'9
    xSql = xSql & ", SUM(金額) AS 金額"'10
    xSql = xSql & ",(SELECT COUNT(*)"
    xSql = xSql & " FROM WTA_売上速報"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 店舗CD <> 99999"
    xSql = xSql & " AND 速報時間別存在ﾌﾗｸﾞ = 1"
    xSql = xSql & " ) 日数"'11
    Call xParameterList.AddVarchar(Session.SessionID, 20)                               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar030, 19)                      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar030, 20)                          'サーバー名, varchar(20)
    xSql = xSql & "   , 0 企業CDL"'12
    xSql = xSql & "   , ? 対象日"'13
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar030), 80)       '売上日, varchar(80)
    xSql = xSql & "   , '' 企業名称L"'14
    xSql = xSql & " FROM"
    xSql = xSql & "   ("
    xSql = xSql & " SELECT"
    xSql = xSql & "         CASE"     
    For xIdx_JikantaiList = 0 To xMeisaiDBResult_jikantai.RecordCnt - 1   
        xlngShuturyokujun = xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUTURYOKUJUN,xIdx_JikantaiList)
        xstrKaishiJikan = Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_KAISHI_JIKAN,xIdx_JikantaiList),2) & Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_KAISHI_HUN,xIdx_JikantaiList),2)
        xstrShuuryouJikan = Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUURYOU_JIKAN,xIdx_JikantaiList),2) & Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUURYOU_HUN,xIdx_JikantaiList),2)
        xstrJikantaiMeishou = xMeisaiDBResult_jikantai.RecordTbl(IDX_JIKANTAI_MEISHOU,xIdx_JikantaiList)
        If xstrKaishiJikan < xstrShuuryouJikan Then
            xSql = xSql & " WHEN RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishiJikan & " AND RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryouJikan & " THEN " & xlngShuturyokujun
        ElseIf xstrKaishiJikan >= xstrShuuryouJikan Then
            xSql = xSql & " WHEN (RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishiJikan & " OR RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryouJikan & ") THEN " & xlngShuturyokujun
        End If
    Next    
    xSql = xSql & "               ELSE 0" 
    xSql = xSql & "               END AS 出力順"
    xSql = xSql & "        , CASE"     
    For xIdx_JikantaiList = 0 To xMeisaiDBResult_jikantai.RecordCnt - 1
        xlngShuturyokujun = xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUTURYOKUJUN,xIdx_JikantaiList)
        xstrKaishiJikan = Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_KAISHI_JIKAN,xIdx_JikantaiList),2) & Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_KAISHI_HUN,xIdx_JikantaiList),2)
        xstrShuuryouJikan = Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUURYOU_JIKAN,xIdx_JikantaiList),2) & Right("00" & xMeisaiDBResult_jikantai.RecordTbl(IDX_SHUURYOU_HUN,xIdx_JikantaiList),2)
        xstrJikantaiMeishou = xMeisaiDBResult_jikantai.RecordTbl(IDX_JIKANTAI_MEISHOU,xIdx_JikantaiList)
        If xstrKaishiJikan < xstrShuuryouJikan Then
            xSql = xSql & " WHEN RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishiJikan & " AND RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryouJikan & " THEN '" & xstrJikantaiMeishou & "'"      
        ElseIf xstrKaishiJikan >= xstrShuuryouJikan Then
            xSql = xSql & " WHEN (RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishiJikan & " OR RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryouJikan & ") THEN '" & xstrJikantaiMeishou & "'"      
        End If
    Next    
    xSql = xSql & "               ELSE ''"
    xSql = xSql & "               END AS 時間帯名称"
    If apstrTaishoujouken_tar030 = "来店時間" Then
        xSql = xSql & "       , MAIN.O組数 AS 組数"
        xSql = xSql & "       , MAIN.O客数 AS 客数"
        xSql = xSql & "       , MAIN.O金額 AS 金額"
    ElseIf apstrTaishoujouken_tar030 = "精算時間" Then
        xSql = xSql & "       , MAIN.S組数 AS 組数"
        xSql = xSql & "       , MAIN.S客数 AS 客数"
        xSql = xSql & "       , MAIN.S金額 AS 金額"
    End If
    xSql = xSql & "     FROM"
    xSql = xSql & "       [A_速報_日別時間別売上F] MAIN" 
    xSql = xSql & "       INNER JOIN WTA_売上速報 WITH (NOLOCK)" 
    xSql = xSql & "       ON MAIN.[企業CD] = WTA_売上速報.[企業CD]" 
    xSql = xSql & "       AND MAIN.[店舗CD] = WTA_売上速報.[店舗CD]" 
    xSql = xSql & "       AND MAIN.[売上日] = ?"
    xSql = xSql & "       AND WTA_売上速報.SESSIONID = ?"
    xSql = xSql & "       AND WTA_売上速報.作成日時 = ?"
    xSql = xSql & "       AND WTA_売上速報.サーバー名 = ?"
    Call xParameterList.AddVarchar(apstrUriagebi_tar030, 19)            '売上日, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar030, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar030, 20)          'サーバー名, varchar(20)
    If xstrKaishi_Jikan < xstrShuuryou_Jikan Then
        xSql = xSql & " WHERE RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishi_Jikan
        xSql = xSql & " AND RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) <  " & xstrShuuryou_Jikan
    ElseIf xstrKaishi_Jikan > xstrShuuryou_Jikan Then
        xSql = xSql & " WHERE (RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) >= " & xstrKaishi_Jikan
        xSql = xSql & "     OR RIGHT('00' + CONVERT(VARCHAR, MAIN.時間), 2) + RIGHT('00' + CONVERT(VARCHAR, MAIN.分), 2) < " & xstrShuuryou_Jikan
        xSql = xSql & "     )"
    End If
    xSql = xSql & "   ) SUB" 
    xSql = xSql & " WHERE"
    xSql = xSql & "   SUB.出力順 <> 0" 
    xSql = xSql & " GROUP BY"
    xSql = xSql & "    出力順"
    xSql = xSql & "   , 時間帯名称"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Goukei(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Goukei = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    If xDBResult.RecordCnt = 0 Then
        apblnMeishoubetuFlg = False
    End If

End Function

Function afGetWorkDataList(ByRef rDBResult,ByVal vJikantaiFlg)
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : rDBResult   ：結果が格納される配列
'*              : vJikantaiFlg：時間帯フラグ
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetWorkDataList = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SVA_営業報告時間].[時間名称]"'0
    xSql = xSql & ",[SVA_営業報告時間].[組数]"'1
    xSql = xSql & ",CASE WHEN [SVA_営業報告時間].[日数] = 0 THEN 0"'2
    xSql = xSql & " ELSE [SVA_営業報告時間].[組数]/[SVA_営業報告時間].[日数] END"
    xSql = xSql & ",[SVA_営業報告時間].[客数]"'3
    xSql = xSql & ",CASE WHEN [SVA_営業報告時間].[日数] = 0 THEN 0"'4 
    xSql = xSql & " ELSE [SVA_営業報告時間].[客数]/[SVA_営業報告時間].[日数] END"
    xSql = xSql & ",CASE WHEN"'5
    xSql = xSql & " ("
    xSql = xSql & " SELECT SUM([SVA_営業報告時間].[客数])"   
    xSql = xSql & " FROM [SVA_営業報告時間] WITH (NOLOCK)" 
    xSql = xSql & " WHERE [SVA_営業報告時間].[SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND [SVA_営業報告時間].[作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND [SVA_営業報告時間].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD_tar030, 8, 0)       '企業CD, numeric(8, 0)
    If aplngTenpoCD_tar030 <> 99999 Then
        xSql = xSql & " AND [SVA_営業報告時間].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngTenpoCD_tar030, 5, 0)   '店舗CD, numeric(5, 0)
    End If
    xSql = xSql & " AND [SVA_営業報告時間].[時間帯ﾌﾗｸﾞ] = ?"        
    Call xParameterList.AddNumeric(vJikantaiFlg, 1, 0)              '時間帯ﾌﾗｸﾞ, numeric(1, 0)
    xSql = xSql & " )"  
    xSql = xSql & " = 0 THEN 0" 
    xSql = xSql & " ELSE [SVA_営業報告時間].[客数]/"
    xSql = xSql & " ("
    xSql = xSql & " SELECT SUM([SVA_営業報告時間].[客数])"   
    xSql = xSql & " FROM [SVA_営業報告時間] WITH (NOLOCK)" 
    xSql = xSql & " WHERE [SVA_営業報告時間].[SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND [SVA_営業報告時間].[作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND [SVA_営業報告時間].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD_tar030, 8, 0)       '企業CD, numeric(8, 0)
    If aplngTenpoCD_tar030 <> 99999 Then
        xSql = xSql & " AND [SVA_営業報告時間].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngTenpoCD_tar030, 5, 0)   '店舗CD, numeric(5, 0)
    End If
    xSql = xSql & " AND [SVA_営業報告時間].[時間帯ﾌﾗｸﾞ] = ?"        
    Call xParameterList.AddNumeric(vJikantaiFlg, 1, 0)              '時間帯ﾌﾗｸﾞ, numeric(1, 0)
    xSql = xSql & " ) * 100 END"
    xSql = xSql & ",CASE WHEN [SVA_営業報告時間].[組数] = 0 THEN 0"'6 
    xSql = xSql & " ELSE [SVA_営業報告時間].[売上]/[SVA_営業報告時間].[組数] END"
    xSql = xSql & ",CASE WHEN [SVA_営業報告時間].[客数] = 0 THEN 0"'7 
    xSql = xSql & " ELSE [SVA_営業報告時間].[売上]/[SVA_営業報告時間].[客数] END"
    xSql = xSql & ",[SVA_営業報告時間].[売上]"'8
    xSql = xSql & ",CASE WHEN"'9 
    xSql = xSql & " ("
    xSql = xSql & " SELECT SUM([SVA_営業報告時間].[売上])"   
    xSql = xSql & " FROM [SVA_営業報告時間] WITH (NOLOCK)" 
    xSql = xSql & " WHERE [SVA_営業報告時間].[SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND [SVA_営業報告時間].[作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND [SVA_営業報告時間].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD_tar030, 8, 0)       '企業CD, numeric(8, 0)
    If aplngTenpoCD_tar030 <> 99999 Then
        xSql = xSql & " AND [SVA_営業報告時間].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngTenpoCD_tar030, 5, 0)   '店舗CD, numeric(5, 0)
    End If
    xSql = xSql & " AND [SVA_営業報告時間].[時間帯ﾌﾗｸﾞ] = ?"        
    Call xParameterList.AddNumeric(vJikantaiFlg, 1, 0)              '時間帯ﾌﾗｸﾞ, numeric(1, 0)
    xSql = xSql & " )" 
    xSql = xSql & " = 0 THEN 0" 
    xSql = xSql & " ELSE [SVA_営業報告時間].[売上]/" 
    xSql = xSql & " ("
    xSql = xSql & " SELECT SUM([SVA_営業報告時間].[売上])"   
    xSql = xSql & " FROM [SVA_営業報告時間] WITH (NOLOCK)" 
    xSql = xSql & " WHERE [SVA_営業報告時間].[SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND [SVA_営業報告時間].[作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND [SVA_営業報告時間].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD_tar030, 8, 0)       '企業CD, numeric(8, 0)
    If aplngTenpoCD_tar030 <> 99999 Then
        xSql = xSql & " AND [SVA_営業報告時間].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngTenpoCD_tar030, 5, 0)   '店舗CD, numeric(5, 0)
    End If
    xSql = xSql & " AND [SVA_営業報告時間].[時間帯ﾌﾗｸﾞ] = ?"        
    Call xParameterList.AddNumeric(vJikantaiFlg, 1, 0)              '時間帯ﾌﾗｸﾞ, numeric(1, 0)
    xSql = xSql & " ) * 100 END"
    xSql = xSql & ",[SVA_営業報告時間].[店舗名称]"'10
    If aplngTenpoCD_tar030 <> 99999 Then
        xSql = xSql & ",[A_速報_日別売上F].[速報ﾃﾞｰﾀ作成日時]"'11
    Else
        xSql = xSql & ",''"'11
    End If
    xSql = xSql & ",[SVA_営業報告時間].[企業CD]"'12
    xSql = xSql & ",[SVA_営業報告時間].[時間出力順]"'13
    xSql = xSql & ",[SVA_営業報告時間].[対象日]"'14
    xSql = xSql & ",[SVA_営業報告時間].[企業名称L]"'15
    xSql = xSql & " FROM [SVA_営業報告時間] WITH (NOLOCK)" 
    If aplngTenpoCD_tar030 <> 99999 Then
        xSql = xSql & " INNER JOIN [A_速報_日別売上F]"
        xSql = xSql & " ON [A_速報_日別売上F].[企業CD] = [SVA_営業報告時間].[企業CD]"
        xSql = xSql & " AND [A_速報_日別売上F].[店舗CD] = [SVA_営業報告時間].[店舗CD]"
        xSql = xSql & " AND [A_速報_日別売上F].[売上日] = ?"
        Call xParameterList.AddVarchar(apstrUriagebi_tar030, 19)    '売上日, varchar(19)
    End If
    xSql = xSql & " WHERE [SVA_営業報告時間].[SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND [SVA_営業報告時間].[作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND [SVA_営業報告時間].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD_tar030, 8, 0)       '企業CD, numeric(8, 0)
    If aplngTenpoCD_tar030 <> 99999 Then
        xSql = xSql & " AND [SVA_営業報告時間].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngTenpoCD_tar030, 5, 0)   '店舗CD, numeric(5, 0)
    End If
    xSql = xSql & " AND [SVA_営業報告時間].[時間帯ﾌﾗｸﾞ] = ?"        
    Call xParameterList.AddNumeric(vJikantaiFlg, 1, 0)              '時間帯ﾌﾗｸﾞ, numeric(1, 0)  
    xSql = xSql & " UNION ALL("
    xSql = xSql & " SELECT"
    xSql = xSql & " '合計'"'0
    xSql = xSql & ",SUM([SVA_営業報告時間].[組数])"'1
    xSql = xSql & ",0"'2
    xSql = xSql & ",SUM([SVA_営業報告時間].[客数]) AS 客数"'3
    xSql = xSql & ",0"'4
    xSql = xSql & ",0"'5
    xSql = xSql & ",CASE WHEN SUM([SVA_営業報告時間].[組数]) = 0 THEN 0"'6
    xSql = xSql & " ELSE SUM([SVA_営業報告時間].[売上]) / SUM([SVA_営業報告時間].[組数]) END"
    xSql = xSql & ",CASE WHEN SUM([SVA_営業報告時間].[客数]) = 0 THEN 0"'7
    xSql = xSql & " ELSE SUM([SVA_営業報告時間].[売上]) / SUM([SVA_営業報告時間].[客数]) END"
    xSql = xSql & ",SUM([SVA_営業報告時間].[売上]) AS 売上"'8
    xSql = xSql & ",0"'9
    xSql = xSql & ",''"'10
    xSql = xSql & ",''"'11
    xSql = xSql & ",999999999 AS 企業CD"'12
    xSql = xSql & ",9999 AS 時間出力順"'13
    xSql = xSql & ",[SVA_営業報告時間].[対象日]"'14
    xSql = xSql & ",[SVA_営業報告時間].[企業名称L]"'15
    xSql = xSql & " FROM [SVA_営業報告時間] WITH (NOLOCK)" 
    xSql = xSql & " WHERE [SVA_営業報告時間].[SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND [SVA_営業報告時間].[作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND [SVA_営業報告時間].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD_tar030, 8, 0)       '企業CD, numeric(8, 0)
    If aplngTenpoCD_tar030 <> 99999 Then
        xSql = xSql & " AND [SVA_営業報告時間].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngTenpoCD_tar030, 5, 0)   '店舗CD, numeric(5, 0)
    End If
    xSql = xSql & " AND [SVA_営業報告時間].[時間帯ﾌﾗｸﾞ] = ?"        
    Call xParameterList.AddNumeric(vJikantaiFlg, 1, 0)              '時間帯ﾌﾗｸﾞ, numeric(1, 0) 
    xSql = xSql & " GROUP BY 対象日"
    xSql = xSql & "         ,企業名称L"        
    xSql = xSql & " )"
    xSql = xSql & " ORDER BY 企業CD"
    If apstrShuturyokujun_tar030 = "客数順" Then
        xSql = xSql & ",客数 DESC,時間出力順"
    ElseIf apstrShuturyokujun_tar030 = "金額順" Then
        xSql = xSql & ",売上 DESC,時間出力順"
    ElseIf apstrShuturyokujun_tar030 = "時間順" Then
        xSql = xSql & ",時間出力順"    
    End If

    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")

    Select Case rDBResult.Code
    Case SQL_SUCCESS
        afGetWorkDataList = True
    Case Else
        'SQL_NG
        If rDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
   
End Function

Function afUpdateWork_Kigyo()
'************************************************************************
'*  関数名      : Function afUpdateWork_Kigyo
'*  機能概要    : 企業情報を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xstrJoinSql
    Dim xstrItemKigyoCD_L
    Dim xstrItemKigyoNM_L
    Dim xstrItemKigyoDisp_R
    Dim xstrItemTenpoNM

    afUpdateWork_Kigyo = False

	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngLogonKigyoCD_tar030, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_営業報告時間", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
        Call csOutputLogTxt(err.number, "afUpdateWork_Kigyo(common.asp):帳票表示設定取得エラー:" , "Error", "tafb60")
        aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
		Exit Function
	End If
    
    Set xParameterList = New ParameterList        
    'SQL文
	xSql = ""
	xSql = xSql & "UPDATE SVA_営業報告時間"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
    If aplngTenpoCD_tar030 <> 99999 Then
	    xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	    xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
    End If
	xSql = xSql & "  FROM SVA_営業報告時間"
    If aplngTenpoCD_tar030 <> 99999 Then
        xSql = xSql & xstrJoinSql 
    Else
        xSql = xSql & " LEFT JOIN M_企業 WK_企業_L" 
        xSql = xSql & " ON WK_企業_L.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCD_tar030, 8, 0)      'ログオン企業CD, numeric(8, 0)
    End If	
    xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrWorkCreateDate & "'"

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Kigyo(common.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Kigyo = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afCheckUriageKihonMaster()
'************************************************************************
'*  関数名      : Function afCheckUriageKihonMaster
'*  機能概要    : 売上基本マスタに設定があるかチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afCheckUriageKihonMaster = False

    '売上基本マスタ相違判断
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT distinct"
    xSql = xSql & " isnull(isnull(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位), 9) AS 分析時間単位"
    xSql = xSql & ",isnull(isnull(M_売上業態基本.開始時間,M_売上基本.開始時間), '99:99') AS 開始時間"
    xSql = xSql & ",isnull(isnull(M_売上業態基本.終了時間,M_売上基本.終了時間), '99:99') AS 終了時間"
    xSql = xSql & " FROM WTA_売上速報"
    xSql = xSql & " LEFT JOIN M_売上基本"
    xSql = xSql & " ON M_売上基本.企業CD = WTA_売上速報.企業CD" 
    xSql = xSql & " LEFT JOIN M_店舗"
    xSql = xSql & " ON M_店舗.企業CD = WTA_売上速報.企業CD" 
    xSql = xSql & " AND M_店舗.店舗CD = WTA_売上速報.店舗CD" 
    xSql = xSql & " LEFT JOIN M_売上業態基本" 
    xSql = xSql & " ON M_売上業態基本.企業CD = M_店舗.企業CD" 
    xSql = xSql & " AND M_売上業態基本.業態CD = M_店舗.業態CD" 
    xSql = xSql & " WHERE WTA_売上速報.SESSIONID = ?"
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?"
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"
    If aplngTenpoCD_tar030 = 99999 Then
        xSql = xSql & " AND WTA_売上速報.企業CD <> ?"
        xSql = xSql & " AND WTA_売上速報.店舗CD <> ?"
    Else
        xSql = xSql & " AND WTA_売上速報.企業CD = ?"
        xSql = xSql & " AND WTA_売上速報.店舗CD = ?"
    End If
    xSql = xSql & " AND 速報時間別存在ﾌﾗｸﾞ = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar030, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar030, 20)          'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCD_tar030, 8, 0)           '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar030, 5, 0)           '店舗CD, numeric(5, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckUriageKihonMaster(common.asp)")

    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '売上基本マスタの設定なし   
        aplngResultCode_tar030 = P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar030 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    If apMeisaiDBResult.RecordTbl(0,0) = "9" Then
        '売上基本マスタの設定なし
        aplngResultCode_tar030 = P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE
        Set xParameterList = Nothing
        Exit Function
    End If

    afCheckUriageKihonMaster = True

End Function
%>