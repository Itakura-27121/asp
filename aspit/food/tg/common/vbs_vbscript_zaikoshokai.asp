<!-- vbs_vbscript_zaikoshokai.asp -->
<%
'************************************************************************
'*  モジュール名 : vbScript汎用関数
'*  機能概要     : 在庫照会処理共通
'*  備考         : 指定日時点の理論在庫算出を共通処理化(旧食材中間マスタ利用時)
'*               : ※このファイルを修正する場合は、vbs_vbscript_zaikotenposhokai.aspへの修正も必要
'*  更新履歴     : Rev 15.4.8 新規作成 by 鈴木
'*               : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*               : Rev 17.7.3  No.17_015 【タイムアウト・内部エラー改善⑩】棚卸記入表(s-667) By 藤本
'*               : Rev 22.2.21  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*               : Rev 23.2.1   V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 by 吉村
'************************************************************************
%>

<%
'**************************************************************
'共通変数定義
'**************************************************************
Dim apblnRetryPossible_ZaikoShokai 'SQLリトライ可能フラグ
apblnRetryPossible_ZaikoShokai = False

Const G_CON_SQL_TIMEOUT_ZAIKOSHOKAI = 60

%>

<%
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
'　振替時自動生産専用共通モジュール
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
%>

<%

Function cfCalcRironZan(ByVal vSessionId, ByVal vCreateDate, ByVal vServerName, ByVal vKigyoCode, ByVal vTargetDate, ByVal vLogName, ByVal vDebugFlg)
'************************************************************************
'*  関数名    : Function cfCalcRironZan() 
'*  機能概要  : 理論残計算処理（計算対象日時点の理論残を算出）
'*  引数      : vSessionId     ：セッションID
'*            : vCreateDate    ：作成日時
'*            : vServerName    ：サーバー名
'*            : vKigyoCode     ：企業CD
'*            : vTargetDate    ：計算対象日(YYYY/MM/DD)
'*            : vLogName       ：ログファイル名
'*            : vDebugFlg      ：デバッグフラグ
'*  戻り値    : True:正常終了、False:異常終了
'*  備考      : 在庫データの集計結果を『WTG_在庫照会_実績』テーブルに登録する
'*            : この関数を呼び出す前に以下のワークテーブルに計算対象の食材・店舗部門を登録しておくこと
'*            :   ・WTG_在庫照会_食材     ⇒ キー項目の登録必須
'*            :   ・WTG_在庫照会_店舗部門 ⇒ キー項目+店舗区分の登録必須
'*            : 対象日月度のG_在庫FまたはG_在庫履歴Fが存在しない店舗部門・食材の場合は実績データは作成されない
'*  更新履歴  : Rev 15.4.8 新規作成 by 鈴木
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xTempCnt
    Dim xTempTbl()
    Dim xGatsdoStartDate
    Dim xResultCode
    
    cfCalcRironZan = False
    
    '**************************************************************
    ' 対象日の月度開始日を取得
    '**************************************************************
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT LEFT(dbo.fn_GetGetsudoHanni2(dbo.fn_GetGetsudo(?, M_企業.決算日, M_企業.月度ﾌﾗｸﾞ), M_企業.決算日, M_企業.月度ﾌﾗｸﾞ), 10)"
    xSql = xSql & "  FROM M_企業 WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddVarchar(vTargetDate, 10)     '対象日:Varchar(10)
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)    '企業CD:Numeric(8, 0)
    'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "cfCalcRironZan(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
        xGatsdoStartDate = xTempTbl(0, 0)
    Case SQL_DATA_NONE
        Exit Function
    Case Else
        'SQL_NG
        apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
        Exit Function
    End Select
    
    '範囲指定の共通関数を呼出し
    cfCalcRironZan = cfCalcRironZanRange(vSessionId, vCreateDate, vServerName, vKigyoCode, "", vTargetDate, vLogName, vDebugFlg)
    
End Function



Function cfCalcRironZanRange(ByVal vSessionId, ByVal vCreateDate, ByVal vServerName, ByVal vKigyoCode, ByVal vTargetDateFrom, ByVal vTargetDateTo, ByVal vLogName, ByVal vDebugFlg)
'************************************************************************
'*  関数名    : Function cfCalcRironZanRange() 
'*  機能概要  : 理論残計算処理（対象期間To時点の理論残を算出）
'*  引数      : vSessionId       ：セッションID
'*            : vCreateDate      ：作成日時
'*            : vServerName      ：サーバー名
'*            : vKigyoCode       ：企業CD
'*            : vTargetDateFrom  ：対象期間From(YYYY/MM/DD) ※省略可（指定時は期間Toと同じ月度である必要あり）
'*            : vTargetDateTo    ：対象期間To(YYYY/MM/DD)
'*            : vLogName         ：ログファイル名
'*            : vDebugFlg        ：デバッグフラグ
'*  戻り値    : True:正常終了、False:異常終了
'*  備考      : この関数はtgf480から呼ばれる。
'*            : 在庫データの集計結果を『WTG_在庫照会_実績』テーブルに登録する
'*            : この関数を呼び出す前に以下のワークテーブルに計算対象の食材・店舗部門を登録しておくこと
'*            :   ・WTG_在庫照会_食材     ⇒ キー項目の登録必須
'*            :   ・WTG_在庫照会_店舗部門 ⇒ キー項目+店舗区分の登録必須
'*            : 対象日月度のG_在庫FまたはG_在庫履歴Fが存在しない店舗部門・食材の場合は実績データは作成されない
'*  更新履歴  : Rev ??.??.?? ？？？
'*            : Rev 23.2.1   V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 by 吉村
'************************************************************************
    Dim xParameterList
    Dim xSql
    Dim xTempCnt
    Dim xTempTbl()
    Dim xstrTanka
    Dim xObjArgument
    Dim xCnt
    Dim xStrSet
    Dim xTempTableName
    Dim xResultCode
    
    '在庫ｺﾝﾄﾛｰﾙﾏｽﾀ設定値
    Dim xintTanaoroshiJisshiKbn '棚卸実施区分(1:部門単位、2:店舗単位)
    Dim xintKeihiKamokuKbn      '経費科目在庫計上区分(0:計上しない、1:計上する)
    Dim xintTankaKeisanKbn      '単価計算区分(0:最終仕入単価、1:月別総平均単価、2:マスタ単価)
    Dim xintTankaKeisanKbn2     '単価計算区分2(0:部門単位、1:店舗単位)
    Dim xintTankaKeisanKbn_Han  '単価計算区分_半製品(1:食材の設定に準拠する、2:マスタ単価)
    Dim xintTaxIncludedDisplay  '税込食材単価金額表示区分(1:税込のまま表示 2:税抜にして表示)
    
    '月度・日付情報
    Dim xTargetMonth                        '対象期間月度
    Dim xTargetMonthStartDate               '対象期間月度開始日
    Dim xTargetMonthEndDate                 '対象期間月度最終日
    Dim xPreviousDate_TargetMonthStartDate  '対象期間月度開始日の前日
    Dim xPreviousDate_TargetDateFrom        '対象期間From日の前日
    Dim xPreviousDate_TargetDateTo          '対象期間To日の前日
    
    'フラグ、区分
    Dim xintGatsdoKbn           '月度区分（1:締済、2:当月、3:翌月)
    Dim xblnCalcFlg_Jisseki     '実績ﾃﾞｰﾀ参照ﾌﾗｸﾞ
    Dim xblnCalcFlg_MaeRiron    '指定期間前理論残計算ﾌﾗｸﾞ
    Dim xblnCalcFlg_AtoRiron    '指定期間終了時理論残計算ﾌﾗｸﾞ
    Dim xblnCalcFlg_TanaMoney   '棚卸金額計算ﾌﾗｸﾞ
    
    cfCalcRironZanRange = False
    
    Set xParameterList = New ParameterList
    
    
    '-----------------------------------------------------
    ' 企業情報を取得、各変数を設定
    '-----------------------------------------------------
    xParameterList.Clear
    xSql = ""
    xSql = xSql & "SELECT dbo.fn_GetGetsudo(?, M_企業.決算日, M_企業.月度ﾌﾗｸﾞ) AS 月度"
    xSql = xSql & "     , dbo.fn_GetGetsudoHanni2(dbo.fn_GetGetsudo(?, M_企業.決算日, M_企業.月度ﾌﾗｸﾞ), M_企業.決算日, M_企業.月度ﾌﾗｸﾞ) AS 月度範囲"
    xSql = xSql & "     , M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分"
    xSql = xSql & "     , M_在庫ｺﾝﾄﾛｰﾙ.経費科目在庫計上区分"
    xSql = xSql & "     , M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分"
    xSql = xSql & "     , M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分2"
    xSql = xSql & "     , M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分_半製品"
    xSql = xSql & "     , CASE WHEN                                         ? <= VG_企業在庫管理期間.前月終了日 THEN 1"
    xSql = xSql & "            WHEN ? >= VG_企業在庫管理期間.当月開始日 AND ? <= VG_企業在庫管理期間.当月終了日 THEN 2"
    xSql = xSql & "            WHEN ? >= VG_企業在庫管理期間.翌月開始日 AND ? <= VG_企業在庫管理期間.翌月終了日 THEN 3"
    xSql = xSql & "            ELSE 0"
    xSql = xSql & "        END AS 在庫管理月度区分"
	xSql = xSql & "     , M_在庫ｺﾝﾄﾛｰﾙ.税込食材単価金額表示区分"
    xSql = xSql & "  FROM M_企業 WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & "    ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD = M_企業.企業CD"
    xSql = xSql & " INNER JOIN VG_企業在庫管理期間"
    xSql = xSql & "    ON VG_企業在庫管理期間.企業CD = M_企業.企業CD"
    xSql = xSql & " WHERE M_企業.企業CD = ?"
    Call xParameterList.AddVarchar(vTargetDateTo, 10)   '対象期間To :Varchar(10)
    Call xParameterList.AddVarchar(vTargetDateTo, 10)   '対象期間To :Varchar(10)
    Call xParameterList.AddVarchar(vTargetDateTo, 10)   '対象期間To :Varchar(10)
    Call xParameterList.AddVarchar(vTargetDateTo, 10)   '対象期間To :Varchar(10)
    Call xParameterList.AddVarchar(vTargetDateTo, 10)   '対象期間To :Varchar(10)
    Call xParameterList.AddVarchar(vTargetDateTo, 10)   '対象期間To :Varchar(10)
    Call xParameterList.AddVarchar(vTargetDateTo, 10)   '対象期間To :Varchar(10)
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)    '企業CD     :Numeric(8, 0)
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "cfCalcRironZan(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
        '対象月度範囲
        xTargetMonth            = xTempTbl(0, 0)
        xTargetMonthStartDate   = Left(xTempTbl(1, 0), 10)
        xTargetMonthEndDate     = Right(xTempTbl(1, 0), 10)
        '在庫ｺﾝﾄﾛｰﾙﾏｽﾀ情報
        xintTanaoroshiJisshiKbn = CInt(xTempTbl(2, 0))
        xintKeihiKamokuKbn      = CInt(xTempTbl(3, 0))
        xintTankaKeisanKbn      = CInt(xTempTbl(4, 0))
        xintTankaKeisanKbn2     = CInt(xTempTbl(5, 0))
        xintTankaKeisanKbn_Han  = CInt(xTempTbl(6, 0))
        xintTaxIncludedDisplay  = CInt(xTempTbl(8, 0))
        '在庫管理月度区分
        xintGatsdoKbn           = CInt(xTempTbl(7, 0))
        If xintGatsdoKbn = 0 Then
            '在庫管理対象期間よりも未来の場合はエラー
            Set xParameterList = Nothing
            Exit Function
        End If
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
        Set xParameterList = Nothing
        Exit Function
    End Select

    '対象期間Fromが未指定の場合、対象月度開始日をセット
    If vTargetDateFrom = "" Then
        vTargetDateFrom = xTargetMonthStartDate
    End If
    
    '前日をセット
    xPreviousDate_TargetMonthStartDate = FormatDateTime(DateAdd("d", -1, xTargetMonthStartDate))
    xPreviousDate_TargetDateFrom       = FormatDateTime(DateAdd("d", -1, vTargetDateFrom))
    xPreviousDate_TargetDateTo         = FormatDateTime(DateAdd("d", -1, vTargetDateTo))
    
    '各区分セット
    xblnCalcFlg_Jisseki   = (vTargetDateFrom <> xTargetMonthStartDate) Or (vTargetDateTo <> xTargetMonthEndDate)
    xblnCalcFlg_MaeRiron  = (vTargetDateFrom <> xTargetMonthStartDate)
    xblnCalcFlg_AtoRiron  = (xintGatsdoKbn <> 1) Or (vTargetDateFrom <> xTargetMonthStartDate) Or (vTargetDateTo <> xTargetMonthEndDate)
    xblnCalcFlg_TanaMoney = (xintGatsdoKbn <> 1)
    
    
    '-----------------------------------------------------
    ' 実績ワークテーブルの事前削除
    '-----------------------------------------------------
    xParameterList.Clear
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WTG_在庫照会_実績"
    xSql = xSql & " WHERE SESSIONID  = ?"
    xSql = xSql & "   AND 作成日時   = ?"
    xSql = xSql & "   AND サーバー名 = ?"
    xSql = xSql & "   AND 企業CD     = ?"
    Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
    Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
    Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0) '企業CD    :Numeric(8, 0)
    xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
    If xResultCode <> SQL_SUCCESS Then
        apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    '-----------------------------------------------------
    ' 実績ワークテーブルにデータを登録
    '-----------------------------------------------------
    xParameterList.Clear
    xSql = ""
    xSql = xSql & "INSERT INTO WTG_在庫照会_実績 "
    xSql = xSql & "( [SESSIONID]"
    xSql = xSql & ", [作成日時]"
    xSql = xSql & ", [サーバー名]"
    xSql = xSql & ", [企業CD]"
    xSql = xSql & ", [店舗CD]"
    xSql = xSql & ", [部門CD]"
    xSql = xSql & ", [企業食材CD]"
    xSql = xSql & ", [科目CD]"
    xSql = xSql & ", [経費区分]"
    xSql = xSql & ", [単価]"
    xSql = xSql & ", [指定期間前理論在庫数]"
    xSql = xSql & ", [指定期間前理論在庫金額]"
    xSql = xSql & ", [棚卸数]"
    xSql = xSql & ", [棚卸金額]"
    xSql = xSql & ", [指定期間終了時理論在庫数]"
    xSql = xSql & ", [指定期間終了時理論在庫金額]"
    xSql = xSql & ", [仕入入庫数]"
    xSql = xSql & ", [仕入入庫金額]"
    xSql = xSql & ", [振替入庫数]"
    xSql = xSql & ", [振替入庫金額]"
    xSql = xSql & ", [生産入庫数]"
    xSql = xSql & ", [生産入庫金額]"
    xSql = xSql & ", [振替出庫数]"
    xSql = xSql & ", [振替出庫金額]"
    xSql = xSql & ", [売上出庫数]"
    xSql = xSql & ", [売上出庫金額]"
    xSql = xSql & ", [生産出庫数]"
    xSql = xSql & ", [生産出庫金額]"
    xSql = xSql & ", [廃棄出庫数]"
    xSql = xSql & ", [廃棄出庫金額]"
    xSql = xSql & ", [在庫回転期間]"
    xSql = xSql & ", [指定期間開始日直近棚卸日]"
    xSql = xSql & ", [指定期間開始日直近棚卸数]"
    xSql = xSql & ", [指定期間終了日直近棚卸日]"
    xSql = xSql & ", [指定期間終了日直近棚卸数]"
    xSql = xSql & ", [指定月度前月末棚卸数]"
    xSql = xSql & ", [指定月度前月末棚卸金額]"
    xSql = xSql & ", [消費税率区分]"
    xSql = xSql & ", [消費税区分]"
    xSql = xSql & ", [新消費税区分]"
    xSql = xSql & ", [新消費税区分開始日]"
    xSql = xSql & ", [消費税端数処理区分]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & "  ? AS [SESSIONID]"
    xSql = xSql & ", ? AS [作成日時]"
    xSql = xSql & ", ? AS [サーバー名]"
    Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
    Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
    Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
    xSql = xSql & ", TMP_在庫情報.[企業CD]"
    xSql = xSql & ", TMP_在庫情報.[店舗CD]"
    xSql = xSql & ", TMP_在庫情報.[部門CD]"
    xSql = xSql & ", TMP_在庫情報.[企業食材CD]"
    '科目情報をJOIN（経費科目を在庫計上しない場合のみ）
    If xintKeihiKamokuKbn = 0 Then
        xSql = xSql & ", IsNull(M_科目.科目CD, 0) AS 科目CD"
        xSql = xSql & ", IsNull(M_科目.経費区分, 0) AS 経費区分"
    Else
        xSql = xSql & ", 0 AS 科目CD"
        xSql = xSql & ", 0 AS 経費区分"
    End If
    
    '★単価取得SQLを生成★
    xstrTanka = ""
    Select Case xintGatsdoKbn
        Case 1
            '在庫締済の場合 ⇒ 在庫Fの単価を利用
            xstrTanka = " TMP_在庫情報.[当月末棚卸単価] "
        
        Case 2
            '当月の場合
            Select Case xintTankaKeisanKbn
                Case 0
                    '最終仕入単価
                    xstrTanka = " TMP_在庫情報.[当月末最終仕入単価] "
                Case 1
                    '仕入総平均単価
                    If xintTankaKeisanKbn2 = 0 Then
                        '部門単位
                        xstrTanka = xstrTanka & "ROUND(CASE WHEN (    (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫金額 + TMP_在庫情報.当月本部移動入庫金額 ELSE 0 END + TMP_在庫情報.当月仕入入庫金額 + TMP_在庫情報.当月生産入庫金額) > 0"
                        xstrTanka = xstrTanka & "                 AND (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫数   + TMP_在庫情報.当月本部移動入庫数   ELSE 0 END + TMP_在庫情報.当月仕入入庫数   + TMP_在庫情報.当月生産入庫数) > 0"
                        xstrTanka = xstrTanka & "                )"
                        xstrTanka = xstrTanka & "           THEN   (CASE WHEN TMP_在庫情報.前月末棚卸金額 > 0 THEN TMP_在庫情報.前月末棚卸金額 ELSE 0 END + CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫金額 + TMP_在庫情報.当月本部移動入庫金額 ELSE 0 END + TMP_在庫情報.当月仕入入庫金額 + TMP_在庫情報.当月生産入庫金額)"
                        xstrTanka = xstrTanka & "                / (CASE WHEN TMP_在庫情報.前月末棚卸数   > 0 THEN TMP_在庫情報.前月末棚卸数   ELSE 0 END + CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫数   + TMP_在庫情報.当月本部移動入庫数   ELSE 0 END + TMP_在庫情報.当月仕入入庫数   + TMP_在庫情報.当月生産入庫数)"
                        xstrTanka = xstrTanka & "           ELSE TMP_在庫情報.前月末月別総平均単価"
                        xstrTanka = xstrTanka & "       END"
                        xstrTanka = xstrTanka & "      , 2)"
                    Else
                        '店舗単位
                        xstrTanka = " TMP_在庫評価単価.[単価] "
                    End If
                Case Else
                    'マスタ単価
            End Select
        
        Case 3
            '翌月の場合
            Select Case xintTankaKeisanKbn
                Case 0
                    '最終仕入単価
                    xstrTanka = " TMP_在庫情報.[翌月末最終仕入単価] "
                Case 1
                    '仕入総平均単価
                    If xintTankaKeisanKbn2 = 0 Then
                        '部門単位
                        xstrTanka = xstrTanka & "ROUND(CASE WHEN (    (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.翌月移動入庫金額 + TMP_在庫情報.翌月本部移動入庫金額 ELSE 0 END + TMP_在庫情報.翌月仕入入庫金額 + TMP_在庫情報.翌月生産入庫金額) > 0"
                        xstrTanka = xstrTanka & "                 AND (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.翌月移動入庫数   + TMP_在庫情報.翌月本部移動入庫数 ELSE 0 END   + TMP_在庫情報.翌月仕入入庫数   + TMP_在庫情報.翌月生産入庫数) > 0"
                        xstrTanka = xstrTanka & "                )"
                        xstrTanka = xstrTanka & "           THEN "
                        '                                        ▼▼▼ 分子（金額） ▼▼▼
                        xstrTanka = xstrTanka & "                ("
                        '                                         ▽▽▽ 当月末棚卸金額 ▽▽▽
                        xstrTanka = xstrTanka & "                 ROUND(CASE WHEN (     (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫金額 + TMP_在庫情報.当月本部移動入庫金額 ELSE 0 END + TMP_在庫情報.当月仕入入庫金額 + TMP_在庫情報.当月生産入庫金額) > 0"
                        xstrTanka = xstrTanka & "                                   AND (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫数   + TMP_在庫情報.当月本部移動入庫数   ELSE 0 END + TMP_在庫情報.当月仕入入庫数   + TMP_在庫情報.当月生産入庫数) > 0"
                        xstrTanka = xstrTanka & "                                 )"
                        xstrTanka = xstrTanka & "                            THEN   (CASE WHEN TMP_在庫情報.前月末棚卸金額 > 0 THEN TMP_在庫情報.前月末棚卸金額 ELSE 0 END + CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫金額 + TMP_在庫情報.当月本部移動入庫金額 ELSE 0 END + TMP_在庫情報.当月仕入入庫金額 + TMP_在庫情報.当月生産入庫金額)"
                        xstrTanka = xstrTanka & "                                 / (CASE WHEN TMP_在庫情報.前月末棚卸数   > 0 THEN TMP_在庫情報.前月末棚卸数   ELSE 0 END + CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫数   + TMP_在庫情報.当月本部移動入庫数   ELSE 0 END + TMP_在庫情報.当月仕入入庫数   + TMP_在庫情報.当月生産入庫数)"
                        xstrTanka = xstrTanka & "                            ELSE TMP_在庫情報.前月末月別総平均単価 END"
                        xstrTanka = xstrTanka & "                        * "
                        xstrTanka = xstrTanka & "                      (CASE WHEN (TMP_在庫情報.前月末棚卸数 + (当月仕入入庫数 + 当月本部移動入庫数 + 当月移動入庫数 + 当月生産入庫数) - (当月移動出庫数 + 当月売上出庫数 + 当月入力出庫数 + 当月ﾒﾆｭｰ廃棄数 + 当月食材廃棄数 + 当月棚卸出庫数 + 当月生産出庫数)) > 0"
                        xstrTanka = xstrTanka & "                            THEN (TMP_在庫情報.前月末棚卸数 + (当月仕入入庫数 + 当月本部移動入庫数 + 当月移動入庫数 + 当月生産入庫数) - (当月移動出庫数 + 当月売上出庫数 + 当月入力出庫数 + 当月ﾒﾆｭｰ廃棄数 + 当月食材廃棄数 + 当月棚卸出庫数 + 当月生産出庫数))"
                        xstrTanka = xstrTanka & "                            ELSE 0 END"
                        xstrTanka = xstrTanka & "                       + (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.翌月移動入庫数 + TMP_在庫情報.翌月本部移動入庫数 ELSE 0 END + TMP_在庫情報.翌月仕入入庫数 + TMP_在庫情報.翌月生産入庫数)) "
                        xstrTanka = xstrTanka & "                      , 0)"
                        xstrTanka = xstrTanka & "                  + "
                        '                                         ▽▽▽ 翌月入庫金額 ▽▽▽
                        xstrTanka = xstrTanka & "                 (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.翌月移動入庫金額 + TMP_在庫情報.翌月本部移動入庫金額 ELSE 0 END + TMP_在庫情報.翌月仕入入庫金額 + TMP_在庫情報.翌月生産入庫金額)"
                        xstrTanka = xstrTanka & "                ) "
                        xstrTanka = xstrTanka & "                / "
                        '                                        ▼▼▼ 分母（数量） ▼▼▼
                        xstrTanka = xstrTanka & "                ("
                        '                                         ▽▽▽ 当月末棚卸数 ▽▽▽
                        xstrTanka = xstrTanka & "                 (CASE WHEN (TMP_在庫情報.前月末棚卸数 + (当月仕入入庫数 + 当月本部移動入庫数 + 当月移動入庫数 + 当月生産入庫数) - (当月移動出庫数 + 当月売上出庫数 + 当月入力出庫数 + 当月ﾒﾆｭｰ廃棄数 + 当月食材廃棄数 + 当月棚卸出庫数 + 当月生産出庫数)) > 0"
                        xstrTanka = xstrTanka & "                       THEN (TMP_在庫情報.前月末棚卸数 + (当月仕入入庫数 + 当月本部移動入庫数 + 当月移動入庫数 + 当月生産入庫数) - (当月移動出庫数 + 当月売上出庫数 + 当月入力出庫数 + 当月ﾒﾆｭｰ廃棄数 + 当月食材廃棄数 + 当月棚卸出庫数 + 当月生産出庫数))"
                        xstrTanka = xstrTanka & "                       ELSE 0 END)"
                        xstrTanka = xstrTanka & "                  + "
                        '                                         ▽▽▽ 翌月末棚卸数 ▽▽▽
                        xstrTanka = xstrTanka & "                 (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.翌月移動入庫数 + TMP_在庫情報.翌月本部移動入庫数 ELSE 0 END + TMP_在庫情報.翌月仕入入庫数 + TMP_在庫情報.翌月生産入庫数)"
                        xstrTanka = xstrTanka & "                )"
                        xstrTanka = xstrTanka & "           ELSE CASE WHEN (    (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫金額 + TMP_在庫情報.当月本部移動入庫金額 ELSE 0 END + TMP_在庫情報.当月仕入入庫金額 + TMP_在庫情報.当月生産入庫金額) > 0"
                        xstrTanka = xstrTanka & "                           AND (CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫数   + TMP_在庫情報.当月本部移動入庫数   ELSE 0 END + TMP_在庫情報.当月仕入入庫数   + TMP_在庫情報.当月生産入庫数) > 0"
                        xstrTanka = xstrTanka & "                          )"
                        xstrTanka = xstrTanka & "                     THEN   (CASE WHEN TMP_在庫情報.前月末棚卸金額 > 0 THEN TMP_在庫情報.前月末棚卸金額 ELSE 0 END + CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫金額 + TMP_在庫情報.当月本部移動入庫金額 ELSE 0 END + TMP_在庫情報.当月仕入入庫金額 + TMP_在庫情報.当月生産入庫金額)"
                        xstrTanka = xstrTanka & "                          / (CASE WHEN TMP_在庫情報.前月末棚卸数   > 0 THEN TMP_在庫情報.前月末棚卸数   ELSE 0 END + CASE WHEN WTG_在庫照会_店舗部門.店舗区分 <> 2 THEN TMP_在庫情報.当月移動入庫数   + TMP_在庫情報.当月本部移動入庫数   ELSE 0 END + TMP_在庫情報.当月仕入入庫数   + TMP_在庫情報.当月生産入庫数)"
                        xstrTanka = xstrTanka & "                     ELSE TMP_在庫情報.前月末月別総平均単価"
                        xstrTanka = xstrTanka & "                 END "
                        xstrTanka = xstrTanka & "             END "
                        xstrTanka = xstrTanka & "      , 2)"
                    Else
                        '店舗単位
                        xstrTanka = " TMP_在庫評価単価.[単価] "
                    End If
                Case Else
                    'マスタ単価
            End Select
            
    End Select
    '注意：cfGetMasterTankaSQLのCALLは１回だけにすること（パラーメータ指定の回数が変わるため）
    If xstrTanka = "" Then
        xstrTanka = " IsNull(" & cfGetMasterTankaSQL("店舗使用食材", xParameterList, vTargetDateFrom) & ", 0) "
    Else
        If xintTankaKeisanKbn <> 2 And xintTankaKeisanKbn_Han = 2 Then
            xstrTanka = " IsNull(CASE WHEN 店舗使用食材.半製品区分 = 0 THEN " & xstrTanka & " ELSE NULL END, IsNull(" & cfGetMasterTankaSQL("店舗使用食材", xParameterList, vTargetDateFrom) & ", 0) )"
        Else
            xstrTanka = " IsNull(" & xstrTanka & ", IsNull(" & cfGetMasterTankaSQL("店舗使用食材", xParameterList, vTargetDateFrom) & ", 0) ) "
        End If
    End If
    xSql = xSql & "," & xstrTanka & " AS 単価"
    
    '指定期間前理論在庫数・金額
    If xblnCalcFlg_MaeRiron Then
        xSql = xSql & ", 0 AS 指定期間前理論在庫数"
        xSql = xSql & ", 0 AS 指定期間前理論在庫金額"
    Else
        If xintGatsdoKbn <> 3 Then
            xSql = xSql & ", ROUND(前月末棚卸数, 3) AS 指定期間前理論在庫数"
            xSql = xSql & ", 前月末棚卸金額 AS 指定期間前理論在庫金額"
        Else
            xSql = xSql & ", ROUND(前月末棚卸数   + ISNULL(当月仕入入庫数  , 0) + ISNULL(当月本部移動入庫数  , 0) + ISNULL(当月移動入庫数  , 0) + ISNULL(当月生産入庫数  , 0) - ISNULL(当月移動出庫数  , 0) - ISNULL(当月売上出庫数  , 0) - ISNULL(当月入力出庫数  , 0) - ISNULL(当月ﾒﾆｭｰ廃棄数  ,0) - ISNULL(当月食材廃棄数  , 0) - ISNULL(当月生産出庫数  , 0) - ISNULL(当月棚卸出庫数  , 0), 3) AS 指定期間前理論在庫数"
            xSql = xSql & ", 前月末棚卸金額 + ISNULL(当月仕入入庫金額, 0) + ISNULL(当月本部移動入庫金額, 0) + ISNULL(当月移動入庫金額, 0) + ISNULL(当月生産入庫金額, 0) - ISNULL(当月移動出庫金額, 0) - ISNULL(当月売上出庫金額, 0) - ISNULL(当月入力出庫金額, 0) - ISNULL(当月ﾒﾆｭｰ廃棄金額,0) - ISNULL(当月食材廃棄金額, 0) - ISNULL(当月生産出庫金額, 0) - ISNULL(当月棚卸出庫金額, 0) AS 指定期間前理論在庫金額"
        End If
    End If
    '棚卸数・金額
    xSql = xSql & ", TMP_指定期間終了日棚卸.[棚卸数] AS 棚卸数"
    If xblnCalcFlg_TanaMoney Then
        xSql = xSql & ", NULL AS 棚卸金額"
    Else
        xSql = xSql & ", TMP_指定期間終了日棚卸.[棚卸金額] AS 棚卸金額"
    End If
    '指定期間終了時理論在庫数・金額
    If xblnCalcFlg_AtoRiron Then
        xSql = xSql & ", 0 AS 指定期間終了時理論在庫数"
        xSql = xSql & ", 0 AS 指定期間終了時理論在庫金額"
    Else
        xSql = xSql & ", ROUND(ISNULL(当月末棚卸数  , 0) + ISNULL(当月棚卸出庫数  , 0), 3) AS 指定期間終了時理論在庫数"
        xSql = xSql & ", ISNULL(当月末棚卸金額, 0) + ISNULL(当月棚卸出庫金額, 0) AS 指定期間終了時理論在庫金額"
    End If
    '入出庫数・金額
    If xblnCalcFlg_Jisseki Then
        xSql = xSql & ", 0 AS 仕入入庫数"
        xSql = xSql & ", 0 AS 仕入入庫金額"
        xSql = xSql & ", 0 AS 振替入庫数"
        xSql = xSql & ", 0 AS 振替入庫金額"
        xSql = xSql & ", 0 AS 生産入庫数"
        xSql = xSql & ", 0 AS 生産入庫金額"
        xSql = xSql & ", 0 AS 振替出庫数"
        xSql = xSql & ", 0 AS 振替出庫金額"
        xSql = xSql & ", 0 AS 売上出庫数"
        xSql = xSql & ", 0 AS 売上出庫金額"
        xSql = xSql & ", 0 AS 生産出庫数"
        xSql = xSql & ", 0 AS 生産出庫金額"	
        xSql = xSql & ", 0 AS 廃棄出庫数"
        xSql = xSql & ", 0 AS 廃棄出庫金額"
    Else
        If xintGatsdoKbn = 3 Then
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月仕入入庫数]  ,0) AS 仕入入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月仕入入庫金額],0) AS 仕入入庫金額"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月移動入庫数]  ,0) + ISNULL(TMP_在庫情報.[翌月本部移動入庫数],0) AS 振替入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月移動入庫金額],0) + ISNULL(TMP_在庫情報.[翌月本部移動入庫金額],0) AS 振替入庫金額"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月生産入庫数]  ,0) AS 生産入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月生産入庫金額],0) AS 生産入庫金額"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月移動出庫数]  ,0) AS 振替出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月移動出庫金額],0) AS 振替出庫金額"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月売上出庫数]  ,0) AS 売上出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月売上出庫金額],0) AS 売上出庫金額"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月生産出庫数]  ,0) AS 生産出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月生産出庫金額],0) AS 生産出庫金額"	
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月ﾒﾆｭｰ廃棄数]  ,0) + ISNULL(TMP_在庫情報.[翌月食材廃棄数],0) AS 廃棄出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[翌月ﾒﾆｭｰ廃棄金額],0) + ISNULL(TMP_在庫情報.[翌月食材廃棄金額],0) AS 廃棄出庫金額"
        Else
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月仕入入庫数]  ,0) AS 仕入入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月仕入入庫金額],0) AS 仕入入庫金額"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月移動入庫数]  ,0) + ISNULL(TMP_在庫情報.[当月本部移動入庫数],0) AS 振替入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月移動入庫金額],0) + ISNULL(TMP_在庫情報.[当月本部移動入庫金額],0) AS 振替入庫金額"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月生産入庫数]  ,0) AS 生産入庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月生産入庫金額],0) AS 生産入庫金額"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月移動出庫数]  ,0) AS 振替出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月移動出庫金額],0) AS 振替出庫金額"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月売上出庫数]  ,0) AS 売上出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月売上出庫金額],0) AS 売上出庫金額"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月生産出庫数]  ,0) AS 生産出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月生産出庫金額],0) AS 生産出庫金額"	
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月ﾒﾆｭｰ廃棄数]  ,0) + ISNULL(TMP_在庫情報.[当月食材廃棄数],0) AS 廃棄出庫数"
            xSql = xSql & ", ISNULL(TMP_在庫情報.[当月ﾒﾆｭｰ廃棄金額],0) + ISNULL(TMP_在庫情報.[当月食材廃棄金額],0) AS 廃棄出庫金額"
        End If
    End If

    '棚卸出庫数・金額
    xSql = xSql & ", 0 AS 在庫回転期間"
    If vTargetDateFrom <> xTargetMonthStartDate Then
        xSql = xSql & ", TMP_指定期間開始日直近棚卸日.[年月日]"
        xSql = xSql & ", TMP_指定期間開始日直近棚卸.[棚卸数]"
    Else
        xSql = xSql & ", NULL"
        xSql = xSql & ", NULL"
    End If
    xSql = xSql & ", TMP_指定期間終了日直近棚卸日.[年月日]"
    xSql = xSql & ", TMP_指定期間終了日直近棚卸.[棚卸数]"
    If xintGatsdoKbn = 3 Then
        xSql = xSql & ", ROUND(前月末棚卸数 + ISNULL(当月仕入入庫数, 0) + ISNULL(当月本部移動入庫数, 0) + ISNULL(当月移動入庫数, 0) + ISNULL(当月生産入庫数, 0) - ISNULL(当月移動出庫数, 0) - ISNULL(当月売上出庫数, 0) - ISNULL(当月入力出庫数, 0) - ISNULL(当月ﾒﾆｭｰ廃棄数, 0) - ISNULL(当月食材廃棄数, 0) - ISNULL(当月生産出庫数, 0) - ISNULL(当月棚卸出庫数, 0), 3) AS 指定月度前月末棚卸数"
        xSql = xSql & ", ROUND(前月末棚卸数 + ISNULL(当月仕入入庫数, 0) + ISNULL(当月本部移動入庫数, 0) + ISNULL(当月移動入庫数, 0) + ISNULL(当月生産入庫数, 0) - ISNULL(当月移動出庫数, 0) - ISNULL(当月売上出庫数, 0) - ISNULL(当月入力出庫数, 0) - ISNULL(当月ﾒﾆｭｰ廃棄数, 0) - ISNULL(当月食材廃棄数, 0) - ISNULL(当月生産出庫数, 0) - ISNULL(当月棚卸出庫数, 0), 3) * " & xstrTanka & " AS 指定月度前月末棚卸金額"
        Call xParameterList.AddVarchar(vTargetDateFrom, 10)     '指定期間From日, varchar(10)
        Call xParameterList.AddVarchar(vTargetDateFrom, 10)     '指定期間From日, varchar(10)
        Call xParameterList.AddVarchar(vTargetDateFrom, 10)     '指定期間From日, varchar(10)
        Call xParameterList.AddVarchar(vTargetDateFrom, 10)     '指定期間From日, varchar(10)
    Else
        xSql = xSql & ", ROUND(TMP_在庫情報.前月末棚卸数, 3)   AS 指定月度前月末棚卸数"
        xSql = xSql & ", TMP_在庫情報.前月末棚卸金額 AS 指定月度前月末棚卸金額"
    End If
    xSql = xSql & ", 店舗使用食材.[消費税率区分]"
    xSql = xSql & ", 店舗使用食材.[消費税区分]"
    xSql = xSql & ", 店舗使用食材.[新消費税区分]"
    xSql = xSql & ", 店舗使用食材.[新消費税区分開始日]"
    xSql = xSql & ", [M_企業仕入先].[消費税端数処理区分]"
    'FROM句
    If xintGatsdoKbn = 1 Then
        xSql = xSql & "  FROM [G_在庫履歴F] AS TMP_在庫情報 WITH (NOLOCK, INDEX(PK_G_在庫履歴F)) "
    Else
        xSql = xSql & "  FROM [G_在庫F] AS TMP_在庫情報 WITH (NOLOCK, INDEX(PK_G_在庫F)) "
    End If
    
    'INNER JOIN WTG_在庫照会_店舗部門
    xSql = xSql & " INNER JOIN [WTG_在庫照会_店舗部門] WITH(NOLOCK, INDEX(PK_WTG_在庫照会_店舗部門)) "
    xSql = xSql & "    ON [WTG_在庫照会_店舗部門].[SESSIONID] = ?"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[作成日時] = ?"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[サーバー名] = ?"
    Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
    Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
    Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[企業CD] = [TMP_在庫情報].[企業CD]"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[店舗CD] = [TMP_在庫情報].[店舗CD]"
    xSql = xSql & "   AND [WTG_在庫照会_店舗部門].[部門CD] = [TMP_在庫情報].[部門CD]"
    
    'INNER JOIN WTG_在庫照会_食材
    xSql = xSql & " INNER JOIN [WTG_在庫照会_食材] WITH(NOLOCK, INDEX(PK_WTG_在庫照会_食材)) "
    xSql = xSql & "    ON [WTG_在庫照会_食材].[SESSIONID] = ?"
    xSql = xSql & "   AND [WTG_在庫照会_食材].[作成日時] = ?"
    xSql = xSql & "   AND [WTG_在庫照会_食材].[サーバー名] = ?"
    Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
    Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
    Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
    xSql = xSql & "   AND [WTG_在庫照会_食材].[企業CD] = [TMP_在庫情報].[企業CD]"
    xSql = xSql & "   AND [WTG_在庫照会_食材].[企業食材CD] = [TMP_在庫情報].[企業食材CD]"
    
    '科目情報をJOIN（経費科目を在庫計上しない場合のみ）
    If xintKeihiKamokuKbn = 0 Then
        xSql = xSql & "  LEFT JOIN M_企業食材 WITH (NOLOCK, INDEX(IDX_M_企業食材1)) "
        xSql = xSql & "    ON M_企業食材.企業CD = TMP_在庫情報.企業CD"
        xSql = xSql & "   AND M_企業食材.企業食材CD = TMP_在庫情報.企業食材CD"
        xSql = xSql & "  LEFT JOIN M_大分類 WITH (NOLOCK, INDEX(IDX_M_大分類2)) "
        xSql = xSql & "    ON M_大分類.企業CD = M_企業食材.企業CD"
        xSql = xSql & "   AND M_大分類.大分類CD = M_企業食材.大分類CD"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_科目変換設定 TBL_科目変換設定_優先順1 WITH (NOLOCK)"
        xSql = xSql & "    ON TBL_科目変換設定_優先順1.企業CD   = TMP_在庫情報.企業CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順1.店舗CD   = TMP_在庫情報.店舗CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順1.部門CD   = TMP_在庫情報.部門CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順1.大分類CD = M_企業食材.大分類CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順1.中分類CD = M_企業食材.中分類CD"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_科目変換設定 TBL_科目変換設定_優先順2 WITH (NOLOCK)"
        xSql = xSql & "    ON TBL_科目変換設定_優先順2.企業CD   = TMP_在庫情報.企業CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順2.店舗CD   = TMP_在庫情報.店舗CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順2.部門CD   = TMP_在庫情報.部門CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順2.大分類CD = M_企業食材.大分類CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順2.中分類CD = 0"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_科目変換設定 TBL_科目変換設定_優先順3 WITH (NOLOCK)"
        xSql = xSql & "    ON TBL_科目変換設定_優先順3.企業CD   = TMP_在庫情報.企業CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順3.店舗CD   = 0"
        xSql = xSql & "   AND TBL_科目変換設定_優先順3.部門CD   = TMP_在庫情報.部門CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順3.大分類CD = M_企業食材.大分類CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順3.中分類CD = M_企業食材.中分類CD"
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       M_科目変換設定 TBL_科目変換設定_優先順4 WITH (NOLOCK)"
        xSql = xSql & "    ON TBL_科目変換設定_優先順4.企業CD   = TMP_在庫情報.企業CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順4.店舗CD   = 0"
        xSql = xSql & "   AND TBL_科目変換設定_優先順4.部門CD   = TMP_在庫情報.部門CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順4.大分類CD = M_企業食材.大分類CD"
        xSql = xSql & "   AND TBL_科目変換設定_優先順4.中分類CD = 0"
        xSql = xSql & "  LEFT JOIN M_科目 WITH (NOLOCK, INDEX(IDX_M_科目1)) "
        xSql = xSql & "    ON M_科目.企業CD = TMP_在庫情報.企業CD"
        xSql = xSql & "   AND M_科目.科目CD = IsNull(TBL_科目変換設定_優先順1.変換後科目CD, IsNull(TBL_科目変換設定_優先順2.変換後科目CD, IsNull(TBL_科目変換設定_優先順3.変換後科目CD, IsNull(TBL_科目変換設定_優先順4.変換後科目CD, M_大分類.科目CD))))"
    End If
    
    'LEFT JOIN TMP_棚卸開始日 (開始前直近棚卸情報)
    If (vTargetDateFrom <> xTargetMonthStartDate) Then
        xSql = xSql & "  LEFT JOIN ( "
        xSql = xSql & "        SELECT [G_棚卸F].[企業CD]"
        xSql = xSql & "             , [G_棚卸F].[店舗CD]"
        xSql = xSql & "             , [G_棚卸F].[部門CD]"
        xSql = xSql & "             , [G_棚卸F].[企業食材CD]"
        xSql = xSql & "             , MAX([G_棚卸F].[年月日]) AS [年月日]"
        xSql = xSql & "          FROM [G_棚卸F] WITH (NOLOCK, INDEX(PK_G_棚卸F))"
        xSql = xSql & "         WHERE [G_棚卸F].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)         '対象期間月度開始日  : varchar(10)
        Call xParameterList.AddVarchar(xPreviousDate_TargetDateFrom, 10)  '対象期間From日の前日: varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [G_棚卸F].[企業CD]"
        xSql = xSql & "             , [G_棚卸F].[店舗CD]"
        xSql = xSql & "             , [G_棚卸F].[部門CD]"
        xSql = xSql & "             , [G_棚卸F].[企業食材CD]"
        xSql = xSql & "       ) AS TMP_指定期間開始日直近棚卸日 "
        xSql = xSql & "    ON TMP_指定期間開始日直近棚卸日.[企業CD] = TMP_在庫情報.[企業CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸日.[店舗CD] = TMP_在庫情報.[店舗CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸日.[部門CD] = TMP_在庫情報.[部門CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸日.[企業食材CD] = TMP_在庫情報.[企業食材CD]"
        xSql = xSql & "  LEFT JOIN G_棚卸F AS TMP_指定期間開始日直近棚卸 WITH(NOLOCK, INDEX(PK_G_棚卸F)) "
        xSql = xSql & "    ON TMP_指定期間開始日直近棚卸.[企業CD] = TMP_在庫情報.[企業CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸.[店舗CD] = TMP_在庫情報.[店舗CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸.[部門CD] = TMP_在庫情報.[部門CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸.[企業食材CD] = TMP_在庫情報.[企業食材CD]"
        xSql = xSql & "   AND TMP_指定期間開始日直近棚卸.[年月日] = TMP_指定期間開始日直近棚卸日.[年月日]"
    End If
    'LEFT JOIN TMP_棚卸最終日 (終了前直近棚卸情報)
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "        SELECT [G_棚卸F].[企業CD]"
    xSql = xSql & "             , [G_棚卸F].[店舗CD]"
    xSql = xSql & "             , [G_棚卸F].[部門CD]"
    xSql = xSql & "             , [G_棚卸F].[企業食材CD]"
    xSql = xSql & "             , MAX([G_棚卸F].[年月日]) AS [年月日]"
    xSql = xSql & "          FROM [G_棚卸F] WITH(NOLOCK, INDEX(PK_G_棚卸F)) "
    xSql = xSql & "         WHERE [G_棚卸F].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)       '対象期間月度開始日  : varchar(10)
    Call xParameterList.AddVarchar(xPreviousDate_TargetDateTo, 10)  '対象期間To日の前日: varchar(10)
    xSql = xSql & "         GROUP BY"
    xSql = xSql & "               [G_棚卸F].[企業CD]"
    xSql = xSql & "             , [G_棚卸F].[店舗CD]"
    xSql = xSql & "             , [G_棚卸F].[部門CD]"
    xSql = xSql & "             , [G_棚卸F].[企業食材CD]"
    xSql = xSql & "       ) AS TMP_指定期間終了日直近棚卸日 "
    xSql = xSql & "    ON TMP_指定期間終了日直近棚卸日.[企業CD] = TMP_在庫情報.[企業CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸日.[店舗CD] = TMP_在庫情報.[店舗CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸日.[部門CD] = TMP_在庫情報.[部門CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸日.[企業食材CD] = TMP_在庫情報.[企業食材CD]"	
    xSql = xSql & "  LEFT JOIN G_棚卸F AS TMP_指定期間終了日直近棚卸 WITH(NOLOCK, INDEX(PK_G_棚卸F)) "
    xSql = xSql & "    ON TMP_指定期間終了日直近棚卸.[企業CD] = TMP_在庫情報.[企業CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸.[店舗CD] = TMP_在庫情報.[店舗CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸.[部門CD] = TMP_在庫情報.[部門CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸.[企業食材CD] = TMP_在庫情報.[企業食材CD]"
    xSql = xSql & "   AND TMP_指定期間終了日直近棚卸.[年月日] = TMP_指定期間終了日直近棚卸日.[年月日]"
    xSql = xSql & "  LEFT JOIN G_棚卸F AS TMP_指定期間終了日棚卸 WITH(NOLOCK, INDEX(PK_G_棚卸F)) "
    xSql = xSql & "    ON TMP_指定期間終了日棚卸.[企業CD] = TMP_在庫情報.[企業CD]"
    xSql = xSql & "   AND TMP_指定期間終了日棚卸.[店舗CD] = TMP_在庫情報.[店舗CD]"
    xSql = xSql & "   AND TMP_指定期間終了日棚卸.[部門CD] = TMP_在庫情報.[部門CD]"
    xSql = xSql & "   AND TMP_指定期間終了日棚卸.[企業食材CD] = TMP_在庫情報.[企業食材CD]"
    xSql = xSql & "   AND TMP_指定期間終了日棚卸.[年月日] = ?"
    Call xParameterList.AddVarchar(vTargetDateTo, 10)         '指定期間To, varchar(10)

    If (xintGatsdoKbn <> 1) And (xintTankaKeisanKbn = 1) And (xintTankaKeisanKbn2 = 1) Then
        '未締 かつ 総平均 かつ 店舗単位 の場合、サブクエリでの単価計算が必要
        xSql = xSql & "  LEFT JOIN ("
        If xintGatsdoKbn = 2 Then
            '当月
            xSql = xSql & "SELECT G_在庫F.企業CD"
            xSql = xSql & "     , G_在庫F.店舗CD"
            xSql = xSql & "     , G_在庫F.企業食材CD"
            xSql = xSql & "     , ROUND(CASE WHEN (   SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫金額 + G_在庫F.当月本部移動入庫金額 ELSE 0 END + G_在庫F.当月仕入入庫金額 + G_在庫F.当月生産入庫金額) > 0"
            xSql = xSql & "                       AND SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫数 + G_在庫F.当月本部移動入庫数 ELSE 0 END + G_在庫F.当月仕入入庫数 + G_在庫F.当月生産入庫数) > 0"
            xSql = xSql & "                       )"
            xSql = xSql & "                  THEN   SUM(CASE WHEN G_在庫F.前月末棚卸金額 > 0 THEN G_在庫F.前月末棚卸金額 ELSE 0 END + CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫金額 + G_在庫F.当月本部移動入庫金額 ELSE 0 END + G_在庫F.当月仕入入庫金額 + G_在庫F.当月生産入庫金額)"
            xSql = xSql & "                       / SUM(CASE WHEN G_在庫F.前月末棚卸数   > 0 THEN G_在庫F.前月末棚卸数   ELSE 0 END + CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫数   + G_在庫F.当月本部移動入庫数   ELSE 0 END + G_在庫F.当月仕入入庫数   + G_在庫F.当月生産入庫数)"
            xSql = xSql & "                  ELSE CASE WHEN MAX(CASE WHEN G_在庫F.前月末棚卸数 > 0 THEN G_在庫F.前月末月別総平均単価 ELSE 0 END) = MIN(CASE WHEN G_在庫F.前月末棚卸数 > 0 THEN G_在庫F.前月末月別総平均単価 ELSE 99999999 END)"
            xSql = xSql & "                            THEN MAX(CASE WHEN G_在庫F.前月末棚卸数 > 0 THEN G_在庫F.前月末月別総平均単価 ELSE 0 END)"
            xSql = xSql & "                            WHEN SUM(G_在庫F.前月末棚卸数) > 0 AND SUM(G_在庫F.前月末棚卸金額) >= 0"
            xSql = xSql & "                            THEN SUM(G_在庫F.前月末棚卸金額) / SUM(G_在庫F.前月末棚卸数)"
            xSql = xSql & "                            ELSE MAX(G_在庫F.前月末月別総平均単価) END"
            xSql = xSql & "               END , 2 ) AS 単価"
            xSql = xSql & "  FROM G_在庫F"
            xSql = xSql & "  LEFT JOIN M_店舗"
            xSql = xSql & "    ON M_店舗.企業CD = G_在庫F.企業CD"
            xSql = xSql & "   AND M_店舗.店舗CD = G_在庫F.店舗CD"
            xSql = xSql & "  LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ"
            xSql = xSql & "    ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD = G_在庫F.企業CD"
            xSql = xSql & "  GROUP BY"
            xSql = xSql & "        G_在庫F.企業CD"
            xSql = xSql & "      , G_在庫F.店舗CD"
            xSql = xSql & "      , G_在庫F.企業食材CD"
        ElseIf xintGatsdoKbn = 3 Then
            '翌月
            xSql = xSql & "SELECT G_在庫F.企業CD"
            xSql = xSql & "     , G_在庫F.店舗CD"
            xSql = xSql & "     , G_在庫F.企業食材CD"
            xSql = xSql & "     , ROUND(CASE WHEN (    SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.翌月移動入庫金額 + G_在庫F.翌月本部移動入庫金額 ELSE 0 END + G_在庫F.翌月仕入入庫金額 + G_在庫F.翌月生産入庫金額) > 0"
            xSql = xSql & "                        AND SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.翌月移動入庫数   + G_在庫F.翌月本部移動入庫数   ELSE 0 END + G_在庫F.翌月仕入入庫数   + G_在庫F.翌月生産入庫数) > 0"
            xSql = xSql & "                       )"
            xSql = xSql & "                  THEN "
            '                                     ▼▼▼ 分子（金額） ▼▼▼
            xSql = xSql & "                       ("
            '                                      ▽▽▽ 当月末棚卸金額 ▽▽▽
            xSql = xSql & "                        ROUND(CASE WHEN (    SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫金額 + G_在庫F.当月本部移動入庫金額 ELSE 0 END + G_在庫F.当月仕入入庫金額 + G_在庫F.当月生産入庫金額) > 0"
            xSql = xSql & "                                          AND SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫数   + G_在庫F.当月本部移動入庫数   ELSE 0 END + G_在庫F.当月仕入入庫数   + G_在庫F.当月生産入庫数) > 0"
            xSql = xSql & "                                        )"
            xSql = xSql & "                                   THEN   SUM(CASE WHEN G_在庫F.前月末棚卸金額 > 0 THEN G_在庫F.前月末棚卸金額 ELSE 0 END + CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫金額 + G_在庫F.当月本部移動入庫金額 ELSE 0 END + G_在庫F.当月仕入入庫金額 + G_在庫F.当月生産入庫金額)"
            xSql = xSql & "                                        / SUM(CASE WHEN G_在庫F.前月末棚卸数   > 0 THEN G_在庫F.前月末棚卸数   ELSE 0 END + CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫数   + G_在庫F.当月本部移動入庫数   ELSE 0 END + G_在庫F.当月仕入入庫数   + G_在庫F.当月生産入庫数)"
            xSql = xSql & "                                   ELSE CASE WHEN MAX(CASE WHEN G_在庫F.前月末棚卸数 > 0 THEN G_在庫F.前月末月別総平均単価 ELSE 0 END) = MIN(CASE WHEN G_在庫F.前月末棚卸数 > 0 THEN G_在庫F.前月末月別総平均単価 ELSE 99999999 END)"
            xSql = xSql & "                                             THEN MAX(CASE WHEN G_在庫F.前月末棚卸数 > 0 THEN G_在庫F.前月末月別総平均単価 ELSE 0 END)"
            xSql = xSql & "                                             WHEN SUM(G_在庫F.前月末棚卸数) > 0 AND SUM(G_在庫F.前月末棚卸金額) >= 0"
            xSql = xSql & "                                             THEN SUM(G_在庫F.前月末棚卸金額) / SUM(G_在庫F.前月末棚卸数)"
            xSql = xSql & "                                             ELSE MAX(G_在庫F.前月末月別総平均単価)"
            xSql = xSql & "                                         END "
            xSql = xSql & "                               END "
            xSql = xSql & "                                *"
            xSql = xSql & "                             (CASE WHEN SUM(G_在庫F.前月末棚卸数 + (当月仕入入庫数 + 当月本部移動入庫数 + 当月移動入庫数 + 当月生産入庫数) - (当月移動出庫数 + 当月売上出庫数 + 当月入力出庫数 + 当月ﾒﾆｭｰ廃棄数 + 当月食材廃棄数 + 当月棚卸出庫数 + 当月生産出庫数)) > 0"
            xSql = xSql & "                                   THEN SUM(G_在庫F.前月末棚卸数 + (当月仕入入庫数 + 当月本部移動入庫数 + 当月移動入庫数 + 当月生産入庫数) - (当月移動出庫数 + 当月売上出庫数 + 当月入力出庫数 + 当月ﾒﾆｭｰ廃棄数 + 当月食材廃棄数 + 当月棚卸出庫数 + 当月生産出庫数))"
            xSql = xSql & "                                   ELSE 0"
            xSql = xSql & "                               END "
            xSql = xSql & "                              + SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.翌月移動入庫数   + G_在庫F.翌月本部移動入庫数 ELSE 0 END + G_在庫F.翌月仕入入庫数 + G_在庫F.翌月生産入庫数))"
            xSql = xSql & "                             , 0)"
            xSql = xSql & "                         +"
            '                                      ▽▽▽ 当月末棚卸金額 ▽▽▽
            xSql = xSql & "                        SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.翌月移動入庫金額 + G_在庫F.翌月本部移動入庫金額 ELSE 0 END + G_在庫F.翌月仕入入庫金額 + G_在庫F.翌月生産入庫金額)"
            xSql = xSql & "                       )"
            xSql = xSql & "                       /"
            '                                     ▼▼▼ 分母（数量） ▼▼▼
            xSql = xSql & "                       ("
            '                                      ▽▽▽ 当月末棚卸数 ▽▽▽
            xSql = xSql & "                        (CASE WHEN SUM(G_在庫F.前月末棚卸数 + (当月仕入入庫数 + 当月本部移動入庫数 + 当月移動入庫数 + 当月生産入庫数) - (当月移動出庫数 + 当月売上出庫数 + 当月入力出庫数 + 当月ﾒﾆｭｰ廃棄数 + 当月食材廃棄数 + 当月棚卸出庫数 + 当月生産出庫数)) > 0"
            xSql = xSql & "                              THEN SUM(G_在庫F.前月末棚卸数 + (当月仕入入庫数 + 当月本部移動入庫数 + 当月移動入庫数 + 当月生産入庫数) - (当月移動出庫数 + 当月売上出庫数 + 当月入力出庫数 + 当月ﾒﾆｭｰ廃棄数 + 当月食材廃棄数 + 当月棚卸出庫数 + 当月生産出庫数))"
            xSql = xSql & "                              ELSE 0 END )"
            xSql = xSql & "                         + "
            '                                      ▽▽▽ 翌月末棚卸数 ▽▽▽
            xSql = xSql & "                        SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.翌月移動入庫数   + G_在庫F.翌月本部移動入庫数 ELSE 0 END + G_在庫F.翌月仕入入庫数 + G_在庫F.翌月生産入庫数)"
            xSql = xSql & "                       )"
            xSql = xSql & "                  ELSE CASE WHEN (    SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫金額 + G_在庫F.当月本部移動入庫金額 ELSE 0 END + G_在庫F.当月仕入入庫金額 + G_在庫F.当月生産入庫金額) > 0"
            xSql = xSql & "                                  AND SUM(CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫数   + G_在庫F.当月本部移動入庫数   ELSE 0 END + G_在庫F.当月仕入入庫数   + G_在庫F.当月生産入庫数) > 0"
            xSql = xSql & "                                 )"
            xSql = xSql & "                            THEN   SUM(CASE WHEN G_在庫F.前月末棚卸金額 > 0 THEN G_在庫F.前月末棚卸金額 ELSE 0 END + CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫金額 + G_在庫F.当月本部移動入庫金額 ELSE 0 END + G_在庫F.当月仕入入庫金額 + G_在庫F.当月生産入庫金額)"
            xSql = xSql & "                                 / SUM(CASE WHEN G_在庫F.前月末棚卸数   > 0 THEN G_在庫F.前月末棚卸数   ELSE 0 END + CASE WHEN M_店舗.店舗区分 <> 2 THEN G_在庫F.当月移動入庫数   + G_在庫F.当月本部移動入庫数   ELSE 0 END + G_在庫F.当月仕入入庫数   + G_在庫F.当月生産入庫数)"
            xSql = xSql & "                            ELSE CASE WHEN MAX(CASE WHEN G_在庫F.前月末棚卸数 > 0 THEN G_在庫F.前月末月別総平均単価 ELSE 0 END) = MIN(CASE WHEN G_在庫F.前月末棚卸数 > 0 THEN G_在庫F.前月末月別総平均単価 ELSE 99999999 END)"
            xSql = xSql & "                                      THEN MAX(CASE WHEN G_在庫F.前月末棚卸数 > 0 THEN G_在庫F.前月末月別総平均単価 ELSE 0 END)"
            xSql = xSql & "                                      WHEN SUM(G_在庫F.前月末棚卸数) > 0 AND SUM(G_在庫F.前月末棚卸金額) >= 0"
            xSql = xSql & "                                      THEN SUM(G_在庫F.前月末棚卸金額) / SUM(G_在庫F.前月末棚卸数)"
            xSql = xSql & "                                      ELSE MAX(G_在庫F.前月末月別総平均単価)"
            xSql = xSql & "                                  END "
            xSql = xSql & "                              END "
            xSql = xSql & "              END , 2) AS 単価"
            xSql = xSql & "  FROM G_在庫F"
            xSql = xSql & "  LEFT JOIN M_店舗"
            xSql = xSql & "    ON M_店舗.企業CD = G_在庫F.企業CD"
            xSql = xSql & "   AND M_店舗.店舗CD = G_在庫F.店舗CD"
            xSql = xSql & "  LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ"
            xSql = xSql & "    ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD = G_在庫F.企業CD"
            xSql = xSql & " GROUP BY"
            xSql = xSql & "       G_在庫F.企業CD"
            xSql = xSql & "     , G_在庫F.店舗CD"
            xSql = xSql & "     , G_在庫F.企業食材CD"
        End If
        xSql = xSql & "       ) AS TMP_在庫評価単価"
        xSql = xSql & "    ON [TMP_在庫評価単価].[企業CD] = TMP_在庫情報.[企業CD]"
        xSql = xSql & "   AND [TMP_在庫評価単価].[店舗CD] = TMP_在庫情報.[店舗CD]"
        xSql = xSql & "   AND [TMP_在庫評価単価].[企業食材CD] = TMP_在庫情報.[企業食材CD]"
    End If
    
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True
    'LEFT JOIN 店舗使用食材
    xSql = xSql & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 店舗使用食材"
    Set xObjArgument = Nothing
    xSql = xSql & " ON 店舗使用食材.[企業CD] = TMP_在庫情報.企業CD"
    xSql = xSql & " AND 店舗使用食材.[店舗CD] = TMP_在庫情報.店舗CD"
    xSql = xSql & " AND 店舗使用食材.[企業食材CD] = TMP_在庫情報.企業食材CD"
    xSql = xSql & " AND 店舗使用食材.[開始日] <= ?"
    xSql = xSql & " AND 店舗使用食材.[終了日] > ?"
    Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日: varchar(10)
    Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間To日  : varchar(10)
    'LEFT JOIN [M_企業仕入先]
    xSql = xSql & " LEFT JOIN [M_企業仕入先]"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = 店舗使用食材.企業CD"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = 店舗使用食材.仕入先CD"
    'WHERE句
    xSql = xSql & " WHERE [TMP_在庫情報].[企業CD] = ?"
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)   '企業CD, numeric(8,0)
    
    If xintGatsdoKbn = 1 Then
        xSql = xSql & " AND [TMP_在庫情報].[年月] = ?"
        Call xParameterList.AddVarchar(xTargetMonth, 7)   '指定期間の月度, varchar(7)
    End If
    '動きがあるデータのみ登録
    If xintGatsdoKbn = 3 Then
        xSql = xSql & "   AND (  (TMP_在庫情報.前月末棚卸数 "
        xSql = xSql & "           + TMP_在庫情報.当月仕入入庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月本部移動入庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月移動入庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月生産入庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月移動出庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月売上出庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月入力出庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月ﾒﾆｭｰ廃棄数 "
        xSql = xSql & "           + TMP_在庫情報.当月食材廃棄数 "
        xSql = xSql & "           + TMP_在庫情報.当月棚卸出庫数 "
        xSql = xSql & "           + TMP_在庫情報.当月生産出庫数 ) <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月仕入入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月本部移動入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月移動入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月生産入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月移動出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月売上出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月入力出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月ﾒﾆｭｰ廃棄数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月食材廃棄数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月棚卸出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.翌月生産出庫数 <> 0"
        xSql = xSql & "       )"
    Else
        xSql = xSql & "   AND (   TMP_在庫情報.前月末棚卸数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月仕入入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月本部移動入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月移動入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月生産入庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月移動出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月売上出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月入力出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月ﾒﾆｭｰ廃棄数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月食材廃棄数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月棚卸出庫数 <> 0"
        xSql = xSql & "        OR TMP_在庫情報.当月生産出庫数 <> 0"
        xSql = xSql & "       )"
    End If
    
    xSql = xSql & " OPTION(RECOMPILE)"
    xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
    If xResultCode <> SQL_SUCCESS Then
        apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
        Set xParameterList = Nothing
        Exit Function
    End If    
    
    '-----------------------------------------------------
    ' 実績テーブルの参照
    '-----------------------------------------------------
    If xblnCalcFlg_Jisseki Or xblnCalcFlg_MaeRiron Or xblnCalcFlg_AtoRiron Then
    
        '-----------------------------------------------------
        ' ●G_出庫Fからデータ取得
        '-----------------------------------------------------
        xParameterList.Clear
        xTempTableName = "#temp_tgf480_UriSeiOUT"
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "SELECT * INTO " & xTempTableName
        xSql = xSql & "  FROM (SELECT [G_出庫F].[企業CD]"
        xSql = xSql & "             , [G_出庫F].[店舗CD]"
        xSql = xSql & "             , [G_出庫F].[部門CD]"
        xSql = xSql & "             , [G_出庫F].[企業食材CD]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN [G_出庫F].[出庫日] >= ? AND [G_出庫F].[出庫区分] = 0 THEN [G_出庫F].[出庫数量] ELSE 0 END), 3) AS 数量_売上"
            xSql = xSql & "             ,       SUM(CASE WHEN [G_出庫F].[出庫日] >= ? AND [G_出庫F].[出庫区分] = 0 THEN [G_出庫F].[出庫金額] ELSE 0 END)     AS 金額_売上"
            xSql = xSql & "             , ROUND(SUM(CASE WHEN [G_出庫F].[出庫日] >= ? AND [G_出庫F].[出庫区分] = 2 THEN [G_出庫F].[出庫数量] ELSE 0 END), 3) AS 数量_生産"
            xSql = xSql & "             ,       SUM(CASE WHEN [G_出庫F].[出庫日] >= ? AND [G_出庫F].[出庫区分] = 2 THEN [G_出庫F].[出庫金額] ELSE 0 END)     AS 金額_生産"
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN [G_出庫F].[出庫日] > ISNULL([WTG_在庫照会_実績].[指定期間開始日直近棚卸日], ?) AND [G_出庫F].[出庫日] < ? THEN [出庫数量] ELSE 0 END), 3) AS 数量_開始"
            xSql = xSql & "             ,       SUM(CASE WHEN [G_出庫F].[出庫日] > ISNULL([WTG_在庫照会_実績].[指定期間開始日直近棚卸日], ?) AND [G_出庫F].[出庫日] < ? THEN [出庫金額] ELSE 0 END)     AS 金額_開始"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN [G_出庫F].[出庫日] > ISNULL([WTG_在庫照会_実績].[指定期間終了日直近棚卸日], ?) THEN [出庫数量] ELSE 0 END), 3) AS 数量_終了"
            xSql = xSql & "             ,       SUM(CASE WHEN [G_出庫F].[出庫日] > ISNULL([WTG_在庫照会_実績].[指定期間終了日直近棚卸日], ?) THEN [出庫金額] ELSE 0 END)     AS 金額_終了"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
        End If
        xSql = xSql & "          FROM [G_出庫F] WITH(NOLOCK, INDEX(IDX_G_出庫F3))"
        xSql = xSql & "         INNER JOIN [WTG_在庫照会_実績] WITH(NOLOCK, INDEX(IDX_WTG_在庫照会_実績1))"
        xSql = xSql & "            ON [WTG_在庫照会_実績].[SESSIONID]  = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[作成日時]   = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業CD] = [G_出庫F].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[店舗CD] = [G_出庫F].[店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[部門CD] = [G_出庫F].[部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業食材CD] = [G_出庫F].[企業食材CD]"
        xSql = xSql & "         WHERE [G_出庫F].[企業CD] = ?"
        xSql = xSql & "           AND [G_出庫F].[出庫日] BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
        Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
        Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [G_出庫F].[企業CD]"
        xSql = xSql & "             , [G_出庫F].[店舗CD]"
        xSql = xSql & "             , [G_出庫F].[部門CD]"
        xSql = xSql & "             , [G_出庫F].[企業食材CD]"
        xSql = xSql & "       ) WK"
        xSql = xSql & " OPTION(RECOMPILE)"
        xSql = xSql & ";"
        xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 売上出庫数                 = ISNULL(TMP_売上生産出庫F.[数量_売上],0)"
            xSql = xSql & "     , 売上出庫金額               = ISNULL(TMP_売上生産出庫F.[金額_売上],0)"
            xSql = xSql & "     , 生産出庫数                 = ISNULL(TMP_売上生産出庫F.[数量_生産],0)"
            xSql = xSql & "     , 生産出庫金額               = ISNULL(TMP_売上生産出庫F.[金額_生産],0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 - ISNULL(TMP_売上生産出庫F.数量_開始,0)"
            xSql = xSql & "     , 指定期間前理論在庫金額     = 指定期間前理論在庫金額 - ISNULL(TMP_売上生産出庫F.金額_開始,0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 - ISNULL(TMP_売上生産出庫F.数量_終了,0)"
            xSql = xSql & "     , 指定期間終了時理論在庫金額 = 指定期間終了時理論在庫金額 - ISNULL(TMP_売上生産出庫F.金額_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績]"
        xSql = xSql & " INNER JOIN " & xTempTableName & " AS TMP_売上生産出庫F"
        xSql = xSql & "    ON [TMP_売上生産出庫F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
        xSql = xSql & "   AND [TMP_売上生産出庫F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
        xSql = xSql & "   AND [TMP_売上生産出庫F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
        xSql = xSql & "   AND [TMP_売上生産出庫F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績].[SESSIONID] = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[作成日時] = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
        If xResultCode <> SQL_SUCCESS Then
            apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
            Set xParameterList = Nothing
            Exit Function
        End If
        
        '-----------------------------------------------------
        ' ●G_振替Fからデータ取得  ※振替元分のみ
        '   【経費区分の判別方法】
        '     ・振替伝票が存在する場合
        '       ⇒伝票の振替元科目CDから判定、0の場合は食材の科目を利用
        '     ・振替伝票が存在しない場合
        '       ⇒G_振替Fの科目CDから判定
        '   ・振替元が店舗 かつ 振替先が本部orCKの場合は入出庫を逆にする
        '-----------------------------------------------------
        xParameterList.Clear
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 振替入庫数                 = ISNULL(TMP_振替F.入庫数量,0)"
            xSql = xSql & "     , 振替入庫金額               = ISNULL(TMP_振替F.入庫金額,0)"
            xSql = xSql & "     , 振替出庫数                 = ISNULL(TMP_振替F.出庫数量,0)"
            xSql = xSql & "     , 振替出庫金額               = ISNULL(TMP_振替F.出庫金額,0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 + ISNULL(TMP_振替F.入庫数量_開始,0) - ISNULL(TMP_振替F.出庫数量_開始,0)"
            xSql = xSql & "     , 指定期間前理論在庫金額     = 指定期間前理論在庫金額 + ISNULL(TMP_振替F.入庫金額_開始,0) - ISNULL(TMP_振替F.出庫金額_開始,0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 + ISNULL(TMP_振替F.入庫数量_終了,0) - ISNULL(TMP_振替F.出庫数量_終了,0)"
            xSql = xSql & "     , 指定期間終了時理論在庫金額 = 指定期間終了時理論在庫金額 + ISNULL(TMP_振替F.入庫金額_終了,0) - ISNULL(TMP_振替F.出庫金額_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績]"
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & "        SELECT G_振替F.企業CD"
        xSql = xSql & "             , G_振替F.振替元店舗CD AS 店舗CD"
        xSql = xSql & "             , G_振替F.振替元部門CD AS 部門CD"
        xSql = xSql & "             , G_振替F.企業食材CD"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "             , -1 * ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND G_振替F.振替日 >= ? THEN [G_振替F].[振替数量] ELSE 0 END), 3) AS 入庫数量"
            xSql = xSql & "             , -1 *       SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND G_振替F.振替日 >= ? THEN [G_振替F].[振替金額] ELSE 0 END)     AS 入庫金額"
            xSql = xSql & "             ,      ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND G_振替F.振替日 >= ? THEN [G_振替F].[振替数量] ELSE 0 END), 3) AS 出庫数量"
            xSql = xSql & "             ,            SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND G_振替F.振替日 >= ? THEN [G_振替F].[振替金額] ELSE 0 END)     AS 出庫金額"
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , -1 * ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間開始日直近棚卸日], ?) AND [G_振替F].[振替日] < ? THEN [G_振替F].[振替数量] ELSE 0 END), 3) AS 入庫数量_開始"
            xSql = xSql & "             , -1 *       SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間開始日直近棚卸日], ?) AND [G_振替F].[振替日] < ? THEN [G_振替F].[振替金額] ELSE 0 END)     AS 入庫金額_開始"
            xSql = xSql & "             ,      ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間開始日直近棚卸日], ?) AND [G_振替F].[振替日] < ? THEN [G_振替F].[振替数量] ELSE 0 END), 3) AS 出庫数量_開始"
            xSql = xSql & "             ,            SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間開始日直近棚卸日], ?) AND [G_振替F].[振替日] < ? THEN [G_振替F].[振替金額] ELSE 0 END)     AS 出庫金額_開始"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , -1 * ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間終了日直近棚卸日], ?) THEN [G_振替F].[振替数量] ELSE 0 END), 3) AS 入庫数量_終了"
            xSql = xSql & "             , -1 *       SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間終了日直近棚卸日], ?) THEN [G_振替F].[振替金額] ELSE 0 END)     AS 入庫金額_終了"
            xSql = xSql & "             ,      ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間終了日直近棚卸日], ?) THEN [G_振替F].[振替数量] ELSE 0 END), 3) AS 出庫数量_終了"
            xSql = xSql & "             ,            SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間終了日直近棚卸日], ?) THEN [G_振替F].[振替金額] ELSE 0 END)     AS 出庫金額_終了"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
        End If
        xSql = xSql & "          FROM [G_振替F] WITH (NOLOCK, INDEX(IDX_G_振替F7))"
        xSql = xSql & "         INNER JOIN [WTG_在庫照会_実績] WITH(NOLOCK, INDEX(IDX_WTG_在庫照会_実績1))"
        xSql = xSql & "            ON [WTG_在庫照会_実績].[SESSIONID] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[作成日時] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[店舗CD] = [G_振替F].[振替元店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[部門CD] = [G_振替F].[振替元部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業食材CD] = [G_振替F].[企業食材CD]"
        xSql = xSql & "          LEFT JOIN M_店舗 M_振替先店舗 WITH (NOLOCK)"
        xSql = xSql & "            ON M_振替先店舗.企業CD = G_振替F.企業CD"
        xSql = xSql & "           AND M_振替先店舗.店舗CD = G_振替F.振替先店舗CD"
        xSql = xSql & "          LEFT JOIN M_店舗 M_振替元店舗 WITH (NOLOCK)"
        xSql = xSql & "            ON M_振替元店舗.企業CD = G_振替F.企業CD"
        xSql = xSql & "           AND M_振替元店舗.店舗CD = G_振替F.振替元店舗CD"
        If xintKeihiKamokuKbn = 0 Then
            xSql = xSql & "          LEFT JOIN S_振替伝票HF WITH (NOLOCK, INDEX(IDX_S_振替伝票HF1)) "
            xSql = xSql & "            ON S_振替伝票HF.企業CD = G_振替F.企業CD"
            xSql = xSql & "           AND S_振替伝票HF.振替伝票番号 = G_振替F.振替伝票番号"
            xSql = xSql & "         INNER JOIN M_科目 WITH (NOLOCK, INDEX(IDX_M_科目1)) "
            xSql = xSql & "            ON M_科目.企業CD = G_振替F.企業CD"
            xSql = xSql & "           AND M_科目.科目CD = CASE WHEN S_振替伝票HF.振替元科目CD = 0"
            xSql = xSql & "                                    THEN WTG_在庫照会_実績.科目CD"
            xSql = xSql & "                                    ELSE ISNULL(S_振替伝票HF.振替元科目CD, G_振替F.科目CD)"
            xSql = xSql & "                                END "
            xSql = xSql & "           AND M_科目.経費区分 <> 1"
        End If
        xSql = xSql & "         WHERE [G_振替F].[企業CD] = ?"
        xSql = xSql & "           AND [G_振替F].[振替日] BETWEEN ? AND ? "
        Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
        Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
        Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               G_振替F.企業CD"
        xSql = xSql & "             , G_振替F.振替元店舗CD"
        xSql = xSql & "             , G_振替F.振替元部門CD"
        xSql = xSql & "             , G_振替F.企業食材CD"
        xSql = xSql & "       ) AS TMP_振替F"
        xSql = xSql & "    ON TMP_振替F.[企業CD] = [WTG_在庫照会_実績].[企業CD]"
        xSql = xSql & "   AND TMP_振替F.[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
        xSql = xSql & "   AND TMP_振替F.[部門CD] = [WTG_在庫照会_実績].[部門CD]"
        xSql = xSql & "   AND TMP_振替F.[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
        'UPDATE実行
        If xResultCode <> SQL_SUCCESS Then
            apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
            Set xParameterList = Nothing
            Exit Function
        End If

        '-----------------------------------------------------
        ' ●G_振替Fからデータ取得  ※振替先分のみ
        '   ・G_振替Fの科目CDから経費区分を判定
        '   ・振替元が店舗 かつ 振替先が本部orCKの場合は入出庫を逆にする
        '-----------------------------------------------------
        xParameterList.Clear
        Dim xSqlKamokuJyoken
        xSqlKamokuJyoken = ""
        If xintKeihiKamokuKbn = 0 Then
            xSqlKamokuJyoken = " M_科目.経費区分 <> 1 AND "
        End If
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 振替入庫数                 = 振替入庫数   + ISNULL(TMP_振替F.入庫数量,0)"
            xSql = xSql & "     , 振替入庫金額               = 振替入庫金額 + ISNULL(TMP_振替F.入庫金額,0)"
            xSql = xSql & "     , 振替出庫数                 = 振替出庫数   + ISNULL(TMP_振替F.出庫数量,0)"
            xSql = xSql & "     , 振替出庫金額               = 振替出庫金額 + ISNULL(TMP_振替F.出庫金額,0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 + ISNULL(TMP_振替F.入庫数量_開始,0) - ISNULL(TMP_振替F.出庫数量_開始,0)"
            xSql = xSql & "     , 指定期間前理論在庫金額     = 指定期間前理論在庫金額 + ISNULL(TMP_振替F.入庫金額_開始,0) - ISNULL(TMP_振替F.出庫金額_開始,0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 + ISNULL(TMP_振替F.入庫数量_終了,0) - ISNULL(TMP_振替F.出庫数量_終了,0)"
            xSql = xSql & "     , 指定期間終了時理論在庫金額 = 指定期間終了時理論在庫金額 + ISNULL(TMP_振替F.入庫金額_終了,0) - ISNULL(TMP_振替F.出庫金額_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績]"
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & "        SELECT [G_振替F].[企業CD]"
        xSql = xSql & "             , [G_振替F].[振替先店舗CD] AS 店舗CD"
        xSql = xSql & "             , [G_振替F].[振替先部門CD] AS 部門CD"
        xSql = xSql & "             , [G_振替F].[企業食材CD]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "             , -1 * ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 >= ? THEN G_振替F.振替数量 ELSE 0 END), 3) AS 出庫数量"
            xSql = xSql & "             , -1 *       SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 >= ? THEN G_振替F.振替金額 ELSE 0 END)     AS 出庫金額"
            xSql = xSql & "             ,      ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 >= ? THEN G_振替F.振替数量 ELSE 0 END), 3) AS 入庫数量"
            xSql = xSql & "             ,            SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 >= ? THEN G_振替F.振替金額 ELSE 0 END)     AS 入庫金額"
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , -1 * ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_振替F.振替日 < ? THEN G_振替F.振替数量 ELSE 0 END), 3) AS 出庫数量_開始"
            xSql = xSql & "             , -1 *       SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_振替F.振替日 < ? THEN G_振替F.振替金額 ELSE 0 END)     AS 出庫金額_開始"
            xSql = xSql & "             ,      ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_振替F.振替日 < ? THEN G_振替F.振替数量 ELSE 0 END), 3) AS 入庫数量_開始"
            xSql = xSql & "             ,            SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_振替F.振替日 < ? THEN G_振替F.振替金額 ELSE 0 END)     AS 入庫金額_開始"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , -1 * ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?) THEN G_振替F.振替数量 ELSE 0 END), 3) AS 出庫数量_終了"
            xSql = xSql & "             , -1 *       SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?) THEN G_振替F.振替金額 ELSE 0 END)     AS 出庫金額_終了"
            xSql = xSql & "             ,      ROUND(SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?) THEN G_振替F.振替数量 ELSE 0 END), 3) AS 入庫数量_終了"
            xSql = xSql & "             ,            SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?) THEN G_振替F.振替金額 ELSE 0 END)     AS 入庫金額_終了"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
        End If
        xSql = xSql & "          FROM [G_振替F] WITH (NOLOCK, INDEX(IDX_G_振替F6))"
        xSql = xSql & "         INNER JOIN [WTG_在庫照会_実績] WITH(NOLOCK, INDEX(IDX_WTG_在庫照会_実績1))"
        xSql = xSql & "            ON [WTG_在庫照会_実績].[SESSIONID] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[作成日時] = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[店舗CD] = [G_振替F].[振替先店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[部門CD] = [G_振替F].[振替先部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業食材CD] = [G_振替F].[企業食材CD]"
        xSql = xSql & "          LEFT JOIN M_店舗 M_振替先店舗 WITH (NOLOCK)"
        xSql = xSql & "            ON M_振替先店舗.企業CD = G_振替F.企業CD"
        xSql = xSql & "           AND M_振替先店舗.店舗CD = G_振替F.振替先店舗CD"
        xSql = xSql & "          LEFT JOIN M_店舗 M_振替元店舗 WITH (NOLOCK)"
        xSql = xSql & "            ON M_振替元店舗.企業CD = G_振替F.企業CD"
        xSql = xSql & "           AND M_振替元店舗.店舗CD = G_振替F.振替元店舗CD"
        If xintKeihiKamokuKbn = 0 Then
            xSql = xSql & "          LEFT JOIN M_科目 WITH (NOLOCK, INDEX(IDX_M_科目1)) "
            xSql = xSql & "            ON M_科目.企業CD = G_振替F.企業CD"
            xSql = xSql & "           AND M_科目.科目CD = G_振替F.科目CD"
        End If
        xSql = xSql & "         WHERE G_振替F.企業CD = ?"
        xSql = xSql & "           AND G_振替F.振替日 BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
        Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
        Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               G_振替F.企業CD"
        xSql = xSql & "             , G_振替F.振替先店舗CD"
        xSql = xSql & "             , G_振替F.振替先部門CD"
        xSql = xSql & "             , G_振替F.企業食材CD"
        xSql = xSql & "        ) AS TMP_振替F"
        xSql = xSql & "    ON [TMP_振替F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
        xSql = xSql & "   AND [TMP_振替F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
        xSql = xSql & "   AND [TMP_振替F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
        xSql = xSql & "   AND [TMP_振替F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
        If xResultCode <> SQL_SUCCESS Then
            apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
            Set xParameterList = Nothing
            Exit Function
        End If
        
        '-----------------------------------------------------
        ' ●S_仕入伝票からデータ取得
        '   ・S_仕入伝票HFの科目CDから経費区分を判定
        '   ・伝票区分が"1"の場合は数量、金額の正負を逆にする
        '-----------------------------------------------------
        xParameterList.Clear
        xTempTableName = "#temp_tgf480_ShiireIN"
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "SELECT * INTO " & xTempTableName
        xSql = xSql & "  FROM (SELECT [S_仕入伝票HF].[企業CD]"
        xSql = xSql & "             , [S_仕入伝票HF].[店舗CD]"
        xSql = xSql & "             , [S_仕入伝票HF].[部門CD]" 
        xSql = xSql & "             , [S_仕入伝票MF].[企業食材CD]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN S_仕入伝票HF.精算仕入日 >= ? THEN 係数 * S_仕入伝票MF.仕入数量     ELSE 0 END), 3) AS 数量"
            xSql = xSql & "             ,       SUM(CASE WHEN S_仕入伝票HF.精算仕入日 >= ? THEN 係数 * S_仕入伝票MF.店舗仕入金額 ELSE 0 END)     AS 金額"
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN S_仕入伝票HF.精算仕入日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND S_仕入伝票HF.精算仕入日 < ? THEN 係数 * S_仕入伝票MF.仕入数量     ELSE 0 END), 3) AS 数量_開始"
            xSql = xSql & "             ,       SUM(CASE WHEN S_仕入伝票HF.精算仕入日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND S_仕入伝票HF.精算仕入日 < ? THEN 係数 * S_仕入伝票MF.店舗仕入金額 ELSE 0 END)     AS 金額_開始"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN S_仕入伝票HF.精算仕入日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?) THEN 係数 * S_仕入伝票MF.仕入数量     ELSE 0 END), 3) AS 数量_終了"
            xSql = xSql & "             ,       SUM(CASE WHEN S_仕入伝票HF.精算仕入日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?) THEN 係数 * S_仕入伝票MF.店舗仕入金額 ELSE 0 END)     AS 金額_終了"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
        End If
        xSql = xSql & "          FROM (SELECT S_仕入伝票HF.企業CD"
        xSql = xSql & "                     , S_仕入伝票HF.店舗CD"
        xSql = xSql & "                     , S_仕入伝票HF.部門CD"
        xSql = xSql & "                     , S_仕入伝票HF.精算仕入日"
        xSql = xSql & "                     , S_仕入伝票HF.企業伝票番号"
        xSql = xSql & "                     , CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END AS 係数"
        xSql = xSql & "                  FROM S_仕入伝票HF WITH (NOLOCK, INDEX(IDX_S_仕入伝票HF8))"
        xSql = xSql & "                 INNER JOIN WTG_在庫照会_店舗部門 WITH (NOLOCK)"
        xSql = xSql & "                    ON WTG_在庫照会_店舗部門.SESSIONID  = ?"
        xSql = xSql & "                   AND WTG_在庫照会_店舗部門.作成日時   = ?"
        xSql = xSql & "                   AND WTG_在庫照会_店舗部門.サーバー名 = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & "                   AND WTG_在庫照会_店舗部門.企業CD     = S_仕入伝票HF.企業CD"
        xSql = xSql & "                   AND WTG_在庫照会_店舗部門.店舗CD     = S_仕入伝票HF.店舗CD"
        xSql = xSql & "                   AND WTG_在庫照会_店舗部門.部門CD     = S_仕入伝票HF.部門CD"
        If xintKeihiKamokuKbn = 0 Then
            xSql = xSql & "                 INNER JOIN M_科目 WITH (NOLOCK, INDEX(IDX_M_科目1))"
            xSql = xSql & "                    ON M_科目.企業CD   = S_仕入伝票HF.企業CD"
            xSql = xSql & "                   AND M_科目.科目CD   = S_仕入伝票HF.科目CD"
            xSql = xSql & "                   AND M_科目.経費区分 <> 1"
        End If
        xSql = xSql & "                 WHERE S_仕入伝票HF.企業CD = ? "
        xSql = xSql & "                   AND S_仕入伝票HF.精算仕入日 between ? and ? "
        Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
        Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
        Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
        xSql = xSql & "               ) S_仕入伝票HF"
        xSql = xSql & "          LEFT JOIN [S_仕入伝票MF] WITH (NOLOCK, INDEX(ID_2_S_仕入伝票MF))"
        xSql = xSql & "            ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD"
        xSql = xSql & "           AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
        xSql = xSql & "         INNER JOIN WTG_在庫照会_食材 WITH (NOLOCK)"
        xSql = xSql & "            ON WTG_在庫照会_食材.SESSIONID  = ?"
        xSql = xSql & "           AND WTG_在庫照会_食材.作成日時   = ?"
        xSql = xSql & "           AND WTG_在庫照会_食材.サーバー名 = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & "           AND WTG_在庫照会_食材.企業CD     = S_仕入伝票MF.企業CD"
        xSql = xSql & "           AND WTG_在庫照会_食材.企業食材CD = S_仕入伝票MF.企業食材CD"
        xSql = xSql & "          LEFT JOIN [WTG_在庫照会_実績] WITH(NOLOCK, INDEX(IDX_WTG_在庫照会_実績1))"
        xSql = xSql & "            ON [WTG_在庫照会_実績].[SESSIONID]  = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[作成日時]   = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業CD]     = [S_仕入伝票HF].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[店舗CD]     = [S_仕入伝票HF].[店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[部門CD]     = [S_仕入伝票HF].[部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業食材CD] = [S_仕入伝票MF].[企業食材CD]"	
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [S_仕入伝票HF].[企業CD]"
        xSql = xSql & "             , [S_仕入伝票HF].[店舗CD]"
        xSql = xSql & "             , [S_仕入伝票HF].[部門CD]"
        xSql = xSql & "             , [S_仕入伝票MF].[企業食材CD]"
        xSql = xSql & "       ) WK"
        xSql = xSql & " OPTION(RECOMPILE)"
        xSql = xSql & ";"
        xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 仕入入庫数                 = ISNULL(TMP_仕入入庫F.[数量],0)"
            xSql = xSql & "     , 仕入入庫金額               = ISNULL(TMP_仕入入庫F.[金額],0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 + ISNULL(TMP_仕入入庫F.数量_開始,0)"
            xSql = xSql & "     , 指定期間前理論在庫金額     = 指定期間前理論在庫金額 + ISNULL(TMP_仕入入庫F.金額_開始,0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 + ISNULL(TMP_仕入入庫F.数量_終了,0)"
            xSql = xSql & "     , 指定期間終了時理論在庫金額 = 指定期間終了時理論在庫金額 + ISNULL(TMP_仕入入庫F.金額_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績]"
        xSql = xSql & " INNER JOIN " & xTempTableName & " AS TMP_仕入入庫F"
        xSql = xSql & "    ON [TMP_仕入入庫F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
        xSql = xSql & "   AND [TMP_仕入入庫F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
        xSql = xSql & "   AND [TMP_仕入入庫F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
        xSql = xSql & "   AND [TMP_仕入入庫F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
        If xResultCode <> SQL_SUCCESS Then
            apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
            Set xParameterList = Nothing
            Exit Function
        End If
        
        '-----------------------------------------------------
        ' ●G_生産入庫Fからデータ取得
        '-----------------------------------------------------
        xParameterList.Clear
        xTempTableName = "#temp_tgf480_SeisanIN"
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "SELECT * INTO " & xTempTableName
        xSql = xSql & "  FROM (SELECT [G_生産入庫F].[企業CD]"
        xSql = xSql & "             , [G_生産入庫F].[店舗CD]"
        xSql = xSql & "             , [G_生産入庫F].[部門CD]"
        xSql = xSql & "             , [G_生産入庫F].[企業食材CD]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN G_生産入庫F.生産日 >= ? THEN G_生産入庫F.入庫数量 ELSE 0 END), 3) AS 数量"
            xSql = xSql & "             ,       SUM(CASE WHEN G_生産入庫F.生産日 >= ? THEN G_生産入庫F.入庫金額 ELSE 0 END) AS 金額"
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN G_生産入庫F.生産日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_生産入庫F.生産日 < ? THEN G_生産入庫F.入庫数量 ELSE 0 END), 3) AS 数量_開始"
            xSql = xSql & "             ,       SUM(CASE WHEN G_生産入庫F.生産日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_生産入庫F.生産日 < ? THEN G_生産入庫F.入庫金額 ELSE 0 END)     AS 金額_開始"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN G_生産入庫F.生産日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?) THEN G_生産入庫F.入庫数量 ELSE 0 END), 3) AS 数量_終了"
            xSql = xSql & "             ,       SUM(CASE WHEN G_生産入庫F.生産日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?) THEN G_生産入庫F.入庫金額 ELSE 0 END)     AS 金額_終了"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
        End If
        xSql = xSql & "          FROM [G_生産入庫F] WITH (NOLOCK, INDEX(IDX_G_生産入庫F1))"
        xSql = xSql & "         INNER JOIN [WTG_在庫照会_実績] WITH(NOLOCK, INDEX(IDX_WTG_在庫照会_実績1))"
        xSql = xSql & "            ON [WTG_在庫照会_実績].[SESSIONID]  = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[作成日時]   = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業CD] = [G_生産入庫F].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[店舗CD] = [G_生産入庫F].[店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[部門CD] = [G_生産入庫F].[部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業食材CD] = [G_生産入庫F].[企業食材CD]"
        xSql = xSql & "         WHERE [G_生産入庫F].[企業CD] = ?"
        xSql = xSql & "           AND [G_生産入庫F].[生産日] BETWEEN ? AND ? "
        Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
        Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
        Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [G_生産入庫F].[企業CD]"
        xSql = xSql & "             , [G_生産入庫F].[店舗CD]"
        xSql = xSql & "             , [G_生産入庫F].[部門CD]"
        xSql = xSql & "             , [G_生産入庫F].[企業食材CD]"
        xSql = xSql & "       ) WK"
        xSql = xSql & " OPTION(RECOMPILE)"
        xSql = xSql & ";"
        xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 生産入庫数                 = ISNULL(TMP_生産入庫F.[数量],0)"
            xSql = xSql & "     , 生産入庫金額               = ISNULL(TMP_生産入庫F.[金額],0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 + ISNULL(TMP_生産入庫F.数量_開始,0)"
            xSql = xSql & "     , 指定期間前理論在庫金額     = 指定期間前理論在庫金額 + ISNULL(TMP_生産入庫F.金額_開始,0)"
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 + ISNULL(TMP_生産入庫F.数量_終了,0)"
            xSql = xSql & "     , 指定期間終了時理論在庫金額 = 指定期間終了時理論在庫金額 + ISNULL(TMP_生産入庫F.金額_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績]"
        xSql = xSql & " INNER JOIN " & xTempTableName & " AS TMP_生産入庫F "
        xSql = xSql & "    ON [TMP_生産入庫F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
        xSql = xSql & "   AND [TMP_生産入庫F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
        xSql = xSql & "   AND [TMP_生産入庫F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
        xSql = xSql & "   AND [TMP_生産入庫F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
        If xResultCode <> SQL_SUCCESS Then
            apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
            Set xParameterList = Nothing
            Exit Function
        End If
        
        '-----------------------------------------------------
        ' ●G_食材廃棄Fからデータ取得
        '-----------------------------------------------------
        xParameterList.Clear
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "   SET 廃棄出庫数                 = ISNULL(TMP_廃棄出庫F.[数量],0)"
            xSql = xSql & "     , 廃棄出庫金額               = ISNULL(TMP_廃棄出庫F.[金額],0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数       = 指定期間前理論在庫数 - ISNULL(TMP_廃棄出庫F.数量_開始,0)"
            xSql = xSql & "     , 指定期間前理論在庫金額     = 指定期間前理論在庫金額 - ISNULL(TMP_廃棄出庫F.金額_開始,0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数 - ISNULL(TMP_廃棄出庫F.数量_終了,0)"
            xSql = xSql & "     , 指定期間終了時理論在庫金額 = 指定期間終了時理論在庫金額 - ISNULL(TMP_廃棄出庫F.金額_終了,0)"
        End If
        xSql = xSql & "  FROM [WTG_在庫照会_実績]"
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & "        SELECT [G_食材廃棄F].[企業CD]"
        xSql = xSql & "             , [G_食材廃棄F].[店舗CD]"
        xSql = xSql & "             , [G_食材廃棄F].[部門CD]"
        xSql = xSql & "             , [G_食材廃棄F].[企業食材CD]"
        If xblnCalcFlg_Jisseki Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN G_食材廃棄F.廃棄日 >= ? THEN G_食材廃棄F.廃棄数量 ELSE 0 END), 3) AS 数量"
            xSql = xSql & "             ,       SUM(CASE WHEN G_食材廃棄F.廃棄日 >= ? THEN G_食材廃棄F.廃棄金額 ELSE 0 END)     AS 金額"
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN G_食材廃棄F.廃棄日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_食材廃棄F.廃棄日 < ? THEN G_食材廃棄F.廃棄数量 ELSE 0 END), 3) AS 数量_開始"
            xSql = xSql & "             ,       SUM(CASE WHEN G_食材廃棄F.廃棄日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_食材廃棄F.廃棄日 < ? THEN G_食材廃棄F.廃棄金額 ELSE 0 END)     AS 金額_開始"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & "             , ROUND(SUM(CASE WHEN G_食材廃棄F.廃棄日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?) THEN G_食材廃棄F.廃棄数量 ELSE 0 END), 3) AS 数量_終了"
            xSql = xSql & "             ,       SUM(CASE WHEN G_食材廃棄F.廃棄日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?) THEN G_食材廃棄F.廃棄金額 ELSE 0 END)     AS 金額_終了"
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
        End If
        xSql = xSql & "          FROM [G_食材廃棄F] WITH(NOLOCK, INDEX(IDX_G_食材廃棄F3))"
        xSql = xSql & "         INNER JOIN [WTG_在庫照会_実績] WITH(NOLOCK, INDEX(IDX_WTG_在庫照会_実績1))"
        xSql = xSql & "            ON [WTG_在庫照会_実績].[SESSIONID]  = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[作成日時]   = ?"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業CD] = [G_食材廃棄F].[企業CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[店舗CD] = [G_食材廃棄F].[店舗CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[部門CD] = [G_食材廃棄F].[部門CD]"
        xSql = xSql & "           AND [WTG_在庫照会_実績].[企業食材CD] = [G_食材廃棄F].[企業食材CD]"	
        xSql = xSql & "         WHERE [G_食材廃棄F].[企業CD] = ?"
        xSql = xSql & "           AND [G_食材廃棄F].[廃棄日] BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
        Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
        Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
        xSql = xSql & "         GROUP BY"
        xSql = xSql & "               [G_食材廃棄F].[企業CD]"
        xSql = xSql & "             , [G_食材廃棄F].[店舗CD]"
        xSql = xSql & "             , [G_食材廃棄F].[部門CD]"
        xSql = xSql & "             , [G_食材廃棄F].[企業食材CD]"
        xSql = xSql & "       ) AS TMP_廃棄出庫F "
        xSql = xSql & "    ON [TMP_廃棄出庫F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
        xSql = xSql & "   AND [TMP_廃棄出庫F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
        xSql = xSql & "   AND [TMP_廃棄出庫F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
        xSql = xSql & "   AND [TMP_廃棄出庫F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
        If xResultCode <> SQL_SUCCESS Then
            apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
            Set xParameterList = Nothing
            Exit Function
        End If
        
    End If
    
    
    '-----------------------------------------------------
    ' 理論在庫、棚卸金額更新
    '-----------------------------------------------------
    If xblnCalcFlg_MaeRiron Or xblnCalcFlg_AtoRiron Or xblnCalcFlg_TanaMoney Then
        xParameterList.Clear
        xStrSet = " SET "
        xSql = ""
        xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
        If xblnCalcFlg_TanaMoney Then
            xSql = xSql & "   SET 棚卸金額 = ROUND(棚卸数 * 単価, 0)"
            xStrSet = ","
        End If
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & xStrSet & " 指定期間前理論在庫数   = 指定期間前理論在庫数   + IsNull(指定期間開始日直近棚卸数, 指定月度前月末棚卸数)"
            xSql = xSql & "     , 指定期間前理論在庫金額 = 指定期間前理論在庫金額 + IsNull(指定期間開始日直近棚卸数 * 単価, 指定月度前月末棚卸金額)"
            xStrSet = ","
        End If
        If xblnCalcFlg_AtoRiron Then
            xSql = xSql & xStrSet & " 指定期間終了時理論在庫数   = 指定期間終了時理論在庫数   + IsNull(指定期間終了日直近棚卸数, 指定月度前月末棚卸数)"
            xSql = xSql & "     , 指定期間終了時理論在庫金額 = 指定期間終了時理論在庫金額 + IsNull(指定期間終了日直近棚卸数 * 単価, 指定月度前月末棚卸金額)"
        End If
        xSql = xSql & " WHERE [WTG_在庫照会_実績].[SESSIONID]  = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[作成日時]   = ?"
        xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & " OPTION(RECOMPILE)"
        xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
        If xResultCode <> SQL_SUCCESS Then
            apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
            Set xParameterList = Nothing
            Exit Function
        End If
    End If
    
    '-----------------------------------------------------
    ' "～_出力用"項目の更新
    '-----------------------------------------------------
    If xintTaxIncludedDisplay = 2 Then
        ' 税込食材単価金額表示区分＝2の場合、内税食材ならば税抜計算する
        xParameterList.Clear
        xSql = ""
        xSql = xSql & "UPDATE [WTG_在庫照会_実績] SET"
        xSql = xSql & " [単価_出力用] = TMP.単価_出力用"
        xSql = xSql & ",[指定期間前理論在庫金額_出力用] = TMP.指定期間前理論在庫金額_出力用"
        xSql = xSql & ",[仕入入庫金額_出力用] = TMP.仕入入庫金額_出力用"
        xSql = xSql & ",[振替入庫金額_出力用] = TMP.振替入庫金額_出力用"
        xSql = xSql & ",[生産入庫金額_出力用] = TMP.生産入庫金額_出力用"
        xSql = xSql & ",[振替出庫金額_出力用] = TMP.振替出庫金額_出力用"
        xSql = xSql & ",[売上出庫金額_出力用] = TMP.売上出庫金額_出力用"
        xSql = xSql & ",[生産出庫金額_出力用] = TMP.生産出庫金額_出力用"
        xSql = xSql & ",[廃棄出庫金額_出力用] = TMP.廃棄出庫金額_出力用"
        xSql = xSql & ",[棚卸金額_出力用] = TMP.棚卸金額_出力用"
        xSql = xSql & ",[指定期間終了時理論在庫金額_出力用] = TMP.指定期間終了時理論在庫金額_出力用"
        If xintGatsdoKbn = 3 Then
            xSql = xSql & ",[指定月度前月末棚卸金額_出力用] = ROUND([WTG_在庫照会_実績].[指定月度前月末棚卸数] * TMP.単価_出力用, 0)"
        Else
            xSql = xSql & ",[指定月度前月末棚卸金額_出力用] = TMP.指定月度前月末棚卸金額_出力用"
        End If
        xSql = xSql & " FROM ("
        xSql = xSql & "SELECT"
        xSql = xSql & " [WTG_在庫照会_実績].[作成日時]"
        xSql = xSql & ",[WTG_在庫照会_実績].[SESSIONID]"
        xSql = xSql & ",[WTG_在庫照会_実績].[サーバー名]"
        xSql = xSql & ",[WTG_在庫照会_実績].[企業CD]"
        xSql = xSql & ",[WTG_在庫照会_実績].[店舗CD]"
        xSql = xSql & ",[WTG_在庫照会_実績].[部門CD]"
        xSql = xSql & ",[WTG_在庫照会_実績].[企業食材CD]"
        xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
        xSql = xSql & " THEN dbo.fn_金額計算_小数端数処理(([単価] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [消費税端数処理区分])"
        xSql = xSql & " ELSE [単価]"
        xSql = xSql & " END AS 単価_出力用"
        Call xParameterList.AddVarchar(vTargetDateFrom, 10) '指定期間From日 : varchar(10)
        Call xParameterList.AddVarchar(vTargetDateFrom, 10) '指定期間From日 : varchar(10)
        Call xParameterList.AddVarchar(vTargetDateFrom, 10) '指定期間From日 : varchar(10)
        If xblnCalcFlg_MaeRiron Then
            xSql = xSql & ",0 AS 指定期間前理論在庫金額_出力用"
        Else
            xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN CONVERT(numeric, ROUND(([指定期間前理論在庫金額] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 0))"
            xSql = xSql & " ELSE [指定期間前理論在庫金額]"
            xSql = xSql & " END AS 指定期間前理論在庫金額_出力用"
            Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
            Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
            Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
        End If
        If xblnCalcFlg_Jisseki Then
            '別途税抜金額を求める
            xSql = xSql & ",0 AS [仕入入庫金額_出力用]"
            xSql = xSql & ",0 AS [振替入庫金額_出力用]"
            xSql = xSql & ",0 AS [生産入庫金額_出力用]"
            xSql = xSql & ",0 AS [振替出庫金額_出力用]"
            xSql = xSql & ",0 AS [売上出庫金額_出力用]"
            xSql = xSql & ",0 AS [生産出庫金額_出力用]"
            xSql = xSql & ",0 AS [廃棄出庫金額_出力用]"
        Else
            xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN CONVERT(numeric, ROUND(([仕入入庫金額] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 0))"
            xSql = xSql & " ELSE [仕入入庫金額]"
            xSql = xSql & " END AS 仕入入庫金額_出力用"
            xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN CONVERT(numeric, ROUND(([振替入庫金額] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 0))"
            xSql = xSql & " ELSE [振替入庫金額]"
            xSql = xSql & " END AS 振替入庫金額_出力用"
            xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN CONVERT(numeric, ROUND(([生産入庫金額] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 0))"
            xSql = xSql & " ELSE [生産入庫金額]"
            xSql = xSql & " END AS 生産入庫金額_出力用"
            xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN CONVERT(numeric, ROUND(([振替出庫金額] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 0))"
            xSql = xSql & " ELSE [振替出庫金額]"
            xSql = xSql & " END AS 振替出庫金額_出力用"
            xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN CONVERT(numeric, ROUND(([売上出庫金額] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 0))"
            xSql = xSql & " ELSE [売上出庫金額]"
            xSql = xSql & " END AS 売上出庫金額_出力用"
            xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN CONVERT(numeric, ROUND(([生産出庫金額] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 0))"
            xSql = xSql & " ELSE [生産出庫金額]"
            xSql = xSql & " END AS 生産出庫金額_出力用"
            xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN CONVERT(numeric, ROUND(([廃棄出庫金額] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 0))"
            xSql = xSql & " ELSE [廃棄出庫金額]"
            xSql = xSql & " END AS 廃棄出庫金額_出力用"
            Dim xIdx
            For xIdx = 1 To 7
                Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
                Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
                Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
            Next
        End If
        If xblnCalcFlg_TanaMoney Then
            '別途税抜金額を求める
            xSql = xSql & ",NULL AS [棚卸金額_出力用]"
        Else
            xSql = xSql & ",CASE WHEN (CASE WHEN TMP_指定期間終了日棚卸.[年月日] >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN ROUND(dbo.fn_金額計算_小数端数処理((TMP_指定期間終了日棚卸.[棚卸単価] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN TMP_指定期間終了日棚卸.[年月日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN TMP_指定期間終了日棚卸.[年月日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [消費税端数処理区分]) * TMP_指定期間終了日棚卸.[棚卸数], 0)"
            xSql = xSql & " ELSE [WTG_在庫照会_実績].[棚卸金額]"
            xSql = xSql & " END AS 棚卸金額_出力用"
        End If
        If xblnCalcFlg_AtoRiron Then
            '別途税抜金額を求める
            xSql = xSql & ",0 AS [指定期間終了時理論在庫金額_出力用]"
        Else
            xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN CONVERT(numeric, ROUND(([指定期間終了時理論在庫金額] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 0))"
            xSql = xSql & " ELSE [指定期間終了時理論在庫金額]"
            xSql = xSql & " END AS 指定期間終了時理論在庫金額_出力用"
            Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
            Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
            Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
        End If
        If xintGatsdoKbn <> 3 Then
            xSql = xSql & ",CASE WHEN (CASE WHEN ? >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
            xSql = xSql & " THEN CONVERT(numeric, ROUND(([指定月度前月末棚卸金額] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 0))"
            xSql = xSql & " ELSE [指定月度前月末棚卸金額]"
            xSql = xSql & " END AS 指定月度前月末棚卸金額_出力用"
            Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
            Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
            Call xParameterList.AddVarchar(xTargetMonthEndDate, 10) '月度終了日 : varchar(10)
        End If
        xSql = xSql & " FROM [WTG_在庫照会_実績] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
        xSql = xSql & " ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1"
        If Not(xblnCalcFlg_TanaMoney) Then
            xSql = xSql & " LEFT JOIN G_棚卸F AS TMP_指定期間終了日棚卸 WITH(NOLOCK)"
            xSql = xSql & " ON TMP_指定期間終了日棚卸.[企業CD] = [WTG_在庫照会_実績].[企業CD]"
            xSql = xSql & " AND TMP_指定期間終了日棚卸.[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
            xSql = xSql & " AND TMP_指定期間終了日棚卸.[部門CD] = [WTG_在庫照会_実績].[部門CD]"
            xSql = xSql & " AND TMP_指定期間終了日棚卸.[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
            xSql = xSql & " AND TMP_指定期間終了日棚卸.[年月日] = ?"
            Call xParameterList.AddVarchar(vTargetDateTo, 10)   '指定期間To, varchar(10)
        End If
        xSql = xSql & " WHERE [WTG_在庫照会_実績].[作成日時] = ?"
        xSql = xSql & " AND [WTG_在庫照会_実績].[SESSIONID] = ?"
        xSql = xSql & " AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        xSql = xSql & ") AS TMP"
        xSql = xSql & " WHERE [WTG_在庫照会_実績].[作成日時] = TMP.[作成日時]"
        xSql = xSql & " AND [WTG_在庫照会_実績].[SESSIONID] = TMP.[SESSIONID]"
        xSql = xSql & " AND [WTG_在庫照会_実績].[サーバー名] = TMP.[サーバー名]"
        xSql = xSql & " AND [WTG_在庫照会_実績].[企業CD] = TMP.[企業CD]"
        xSql = xSql & " AND [WTG_在庫照会_実績].[店舗CD] = TMP.[店舗CD]"
        xSql = xSql & " AND [WTG_在庫照会_実績].[部門CD] = TMP.[部門CD]"
        xSql = xSql & " AND [WTG_在庫照会_実績].[企業食材CD] = TMP.[企業食材CD]"
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
        If xResultCode <> SQL_SUCCESS Then
            apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
            Set xParameterList = Nothing
            Exit Function
        End If
        
        '実績テーブルの参照
        If xblnCalcFlg_Jisseki Or xblnCalcFlg_MaeRiron Or xblnCalcFlg_AtoRiron Then
            '●G_出庫Fからデータ取得
            xParameterList.Clear
            xTempTableName = "#temp_tgf480_UriSeiOUT"
            xSql = ""
            xSql = xSql & "SELECT * INTO " & xTempTableName
            xSql = xSql & " FROM"
            xSql = xSql & " (SELECT"
            xSql = xSql & "       [G_出庫F].[企業CD]"
            xSql = xSql & "     , [G_出庫F].[店舗CD]"
            xSql = xSql & "     , [G_出庫F].[部門CD]"
            xSql = xSql & "     , [G_出庫F].[企業食材CD]"
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & " , SUM(CASE WHEN [G_出庫F].[出庫日] >= ? AND [G_出庫F].[出庫区分] = 0"
                xSql = xSql & "       THEN (CASE WHEN (CASE WHEN [G_出庫F].[出庫日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_出庫F].[出庫単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_出庫F].[出庫数量], 0) ELSE [G_出庫F].[出庫金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額_売上"
                xSql = xSql & " , SUM(CASE WHEN [G_出庫F].[出庫日] >= ? AND [G_出庫F].[出庫区分] = 2"
                xSql = xSql & "       THEN (CASE WHEN (CASE WHEN [G_出庫F].[出庫日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_出庫F].[出庫単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_出庫F].[出庫数量], 0) ELSE [G_出庫F].[出庫金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額_生産"
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & " , SUM(CASE WHEN [G_出庫F].[出庫日] > ISNULL([WTG_在庫照会_実績].[指定期間開始日直近棚卸日], ?) AND [G_出庫F].[出庫日] < ?"
                xSql = xSql & "       THEN (CASE WHEN (CASE WHEN [G_出庫F].[出庫日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_出庫F].[出庫単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_出庫F].[出庫数量], 0) ELSE [G_出庫F].[出庫金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額_開始"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & " , SUM(CASE WHEN [G_出庫F].[出庫日] > ISNULL([WTG_在庫照会_実績].[指定期間終了日直近棚卸日], ?)"
                xSql = xSql & "       THEN (CASE WHEN (CASE WHEN [G_出庫F].[出庫日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_出庫F].[出庫単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_出庫F].[出庫数量], 0) ELSE [G_出庫F].[出庫金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額_終了"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            End If
            xSql = xSql & "  FROM [G_出庫F] WITH(NOLOCK, INDEX(IDX_G_出庫F3))"
            xSql = xSql & " INNER JOIN [WTG_在庫照会_実績] WITH(NOLOCK)"
            xSql = xSql & "    ON [WTG_在庫照会_実績].[作成日時]   = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID]  = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業CD] = [G_出庫F].[企業CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[店舗CD] = [G_出庫F].[店舗CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[部門CD] = [G_出庫F].[部門CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業食材CD] = [G_出庫F].[企業食材CD]"
            xSql = xSql & "  LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
            xSql = xSql & "    ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1"
            xSql = xSql & " WHERE [G_出庫F].[企業CD] = ?"
            xSql = xSql & "   AND [G_出庫F].[出庫日] BETWEEN ? AND ?"
            Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
            Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
            xSql = xSql & " GROUP BY"
            xSql = xSql & "       [G_出庫F].[企業CD]"
            xSql = xSql & "     , [G_出庫F].[店舗CD]"
            xSql = xSql & "     , [G_出庫F].[部門CD]"
            xSql = xSql & "     , [G_出庫F].[企業食材CD]"
            xSql = xSql & " ) WK"
            xSql = xSql & " OPTION(RECOMPILE)"
            xSql = xSql & ";"
            xSql = xSql & "UPDATE [WTG_在庫照会_実績] "
            xSql = xSql & " SET [消費税率区分] = [WTG_在庫照会_実績].[消費税率区分]" 'ダミー更新
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & ",[売上出庫金額_出力用] = ISNULL(TMP_売上生産出庫F.[金額_売上],0)"
                xSql = xSql & ",[生産出庫金額_出力用] = ISNULL(TMP_売上生産出庫F.[金額_生産],0)"
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & ",[指定期間前理論在庫金額_出力用] = [指定期間前理論在庫金額_出力用] - ISNULL(TMP_売上生産出庫F.金額_開始,0)"
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & ",[指定期間終了時理論在庫金額_出力用] = [指定期間終了時理論在庫金額_出力用] - ISNULL(TMP_売上生産出庫F.金額_終了,0)"
            End If
            xSql = xSql & "  FROM [WTG_在庫照会_実績]"
            xSql = xSql & " INNER JOIN " & xTempTableName & " AS TMP_売上生産出庫F"
            xSql = xSql & "    ON [TMP_売上生産出庫F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
            xSql = xSql & "   AND [TMP_売上生産出庫F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
            xSql = xSql & "   AND [TMP_売上生産出庫F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
            xSql = xSql & "   AND [TMP_売上生産出庫F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
            xSql = xSql & " WHERE [WTG_在庫照会_実績].[作成日時] = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID] = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & " OPTION(RECOMPILE)"
            xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
            'UPDATE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
            If xResultCode <> SQL_SUCCESS Then
                apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
                Set xParameterList = Nothing
                Exit Function
            End If
            
            
            '●G_振替Fからデータ取得  ※振替元分のみ
            xParameterList.Clear
            xSql = ""
            xSql = xSql & "UPDATE [WTG_在庫照会_実績] "
            xSql = xSql & " SET [消費税率区分] = [WTG_在庫照会_実績].[消費税率区分]" 'ダミー更新
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & ",[振替入庫金額_出力用] = ISNULL(TMP_振替F.入庫金額,0)"
                xSql = xSql & ",[振替出庫金額_出力用] = ISNULL(TMP_振替F.出庫金額,0)"
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & ",[指定期間前理論在庫金額_出力用] = [指定期間前理論在庫金額_出力用] + ISNULL(TMP_振替F.入庫金額_開始,0) - ISNULL(TMP_振替F.出庫金額_開始,0)"
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & ",[指定期間終了時理論在庫金額_出力用] = [指定期間終了時理論在庫金額_出力用] + ISNULL(TMP_振替F.入庫金額_終了,0) - ISNULL(TMP_振替F.出庫金額_終了,0)"
            End If
            xSql = xSql & "  FROM [WTG_在庫照会_実績]"
            xSql = xSql & " INNER JOIN ("
            xSql = xSql & " SELECT"
            xSql = xSql & "       [G_振替F].[企業CD]"
            xSql = xSql & "     , [G_振替F].[振替元店舗CD] AS 店舗CD"
            xSql = xSql & "     , [G_振替F].[振替元部門CD] AS 部門CD"
            xSql = xSql & "     , [G_振替F].[企業食材CD]"
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & " , -1 * SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND G_振替F.振替日 >= ?"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 入庫金額"
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
                xSql = xSql & " ,      SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND G_振替F.振替日 >= ?"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 出庫金額"
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & " , -1 * SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間開始日直近棚卸日], ?) AND [G_振替F].[振替日] < ?"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 入庫金額_開始"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
                xSql = xSql & " ,      SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間開始日直近棚卸日], ?) AND [G_振替F].[振替日] < ?"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 出庫金額_開始"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & " , -1 * SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間終了日直近棚卸日], ?)"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 入庫金額_終了"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
                xSql = xSql & " ,      SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND [G_振替F].[振替日] > ISNULL([WTG_在庫照会_実績].[指定期間終了日直近棚卸日], ?)"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 出庫金額_終了"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            End If
            xSql = xSql & "  FROM [G_振替F] WITH (NOLOCK, INDEX(IDX_G_振替F7))"
            xSql = xSql & " INNER JOIN [WTG_在庫照会_実績] WITH(NOLOCK)"
            xSql = xSql & "    ON [WTG_在庫照会_実績].[作成日時] = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID] = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業CD] = [G_振替F].[企業CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[店舗CD] = [G_振替F].[振替先店舗CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[部門CD] = [G_振替F].[振替先部門CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業食材CD] = [G_振替F].[企業食材CD]"
            xSql = xSql & "  LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
            xSql = xSql & "    ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1"
            xSql = xSql & "  LEFT JOIN M_店舗 M_振替先店舗 WITH (NOLOCK)"
            xSql = xSql & "    ON M_振替先店舗.企業CD = G_振替F.企業CD"
            xSql = xSql & "   AND M_振替先店舗.店舗CD = G_振替F.振替先店舗CD"
            xSql = xSql & "  LEFT JOIN M_店舗 M_振替元店舗 WITH (NOLOCK)"
            xSql = xSql & "    ON M_振替元店舗.企業CD = G_振替F.企業CD"
            xSql = xSql & "   AND M_振替元店舗.店舗CD = G_振替F.振替元店舗CD"
            If xintKeihiKamokuKbn = 0 Then
                xSql = xSql & "  LEFT JOIN S_振替伝票HF WITH (NOLOCK, INDEX(IDX_S_振替伝票HF1)) "
                xSql = xSql & "    ON S_振替伝票HF.企業CD = G_振替F.企業CD"
                xSql = xSql & "   AND S_振替伝票HF.振替伝票番号 = G_振替F.振替伝票番号"
                xSql = xSql & " INNER JOIN M_科目 WITH (NOLOCK, INDEX(IDX_M_科目1)) "
                xSql = xSql & "    ON M_科目.企業CD = G_振替F.企業CD"
                xSql = xSql & "   AND M_科目.科目CD = CASE WHEN S_振替伝票HF.振替元科目CD = 0 THEN WTG_在庫照会_実績.科目CD ELSE ISNULL(S_振替伝票HF.振替元科目CD, G_振替F.科目CD) END "
                xSql = xSql & "   AND M_科目.経費区分 <> 1"
            End If
            xSql = xSql & " WHERE G_振替F.企業CD = ?"
            xSql = xSql & "   AND G_振替F.振替日 BETWEEN ? AND ?"
            Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
            Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
            xSql = xSql & " GROUP BY"
            xSql = xSql & "       [G_振替F].[企業CD]"
            xSql = xSql & "     , [G_振替F].[振替元店舗CD]"
            xSql = xSql & "     , [G_振替F].[振替元部門CD]"
            xSql = xSql & "     , [G_振替F].[企業食材CD]"
            xSql = xSql & ") AS TMP_振替F"
            xSql = xSql & "    ON [TMP_振替F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
            xSql = xSql & "   AND [TMP_振替F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
            xSql = xSql & "   AND [TMP_振替F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
            xSql = xSql & "   AND [TMP_振替F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
            xSql = xSql & " WHERE [WTG_在庫照会_実績].[作成日時] = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID] = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & " OPTION(RECOMPILE)"
            xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
            'UPDATE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
            If xResultCode <> SQL_SUCCESS Then
                apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
                Set xParameterList = Nothing
                Exit Function
            End If
            
            
            '●G_振替Fからデータ取得  ※振替先分のみ
            xParameterList.Clear
            xSql = ""
            xSql = xSql & "UPDATE [WTG_在庫照会_実績] "
            xSql = xSql & " SET [消費税率区分] = [WTG_在庫照会_実績].[消費税率区分]" 'ダミー更新
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & ",[振替入庫金額_出力用] = [振替入庫金額_出力用] + ISNULL(TMP_振替F.入庫金額,0)"
                xSql = xSql & ",[振替出庫金額_出力用] = [振替出庫金額_出力用] + ISNULL(TMP_振替F.出庫金額,0)"
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & ",[指定期間前理論在庫金額_出力用] = [指定期間前理論在庫金額_出力用] + ISNULL(TMP_振替F.入庫金額_開始,0) - ISNULL(TMP_振替F.出庫金額_開始,0)"
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & ",[指定期間終了時理論在庫金額_出力用] = [指定期間終了時理論在庫金額_出力用] + ISNULL(TMP_振替F.入庫金額_終了,0) - ISNULL(TMP_振替F.出庫金額_終了,0)"
            End If
            xSql = xSql & "  FROM [WTG_在庫照会_実績]"
            xSql = xSql & " INNER JOIN ("
            xSql = xSql & " SELECT"
            xSql = xSql & "       [G_振替F].[企業CD]"
            xSql = xSql & "     , [G_振替F].[振替先店舗CD] AS 店舗CD"
            xSql = xSql & "     , [G_振替F].[振替先部門CD] AS 部門CD"
            xSql = xSql & "     , [G_振替F].[企業食材CD]"
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & " , -1 * SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 >= ?"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 出庫金額"
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
                xSql = xSql & " ,      SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 >= ?"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 入庫金額"
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & " , -1 * SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_振替F.振替日 < ?"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 出庫金額_開始"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
                xSql = xSql & " ,      SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_振替F.振替日 < ?"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 入庫金額_開始"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & " , -1 * SUM(CASE WHEN (M_振替元店舗.店舗区分 =  0 AND M_振替先店舗.店舗区分 <> 0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?)"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 出庫金額_終了"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
                xSql = xSql & " ,      SUM(CASE WHEN (M_振替元店舗.店舗区分 <> 0 OR  M_振替先店舗.店舗区分 =  0) AND " & xSqlKamokuJyoken & " G_振替F.振替日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?)"
                xSql = xSql & "            THEN (CASE WHEN (CASE WHEN [G_振替F].[振替日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_振替F].[振替数量], 0) ELSE [G_振替F].[振替金額] END)"
                xSql = xSql & "            ELSE 0"
                xSql = xSql & "            END) AS 入庫金額_終了"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            End If
            xSql = xSql & "  FROM [G_振替F] WITH (NOLOCK, INDEX(IDX_G_振替F6))"
            xSql = xSql & " INNER JOIN [WTG_在庫照会_実績] WITH(NOLOCK)"
            xSql = xSql & "    ON [WTG_在庫照会_実績].[作成日時] = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID] = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業CD] = [G_振替F].[企業CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[店舗CD] = [G_振替F].[振替先店舗CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[部門CD] = [G_振替F].[振替先部門CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業食材CD] = [G_振替F].[企業食材CD]"
            xSql = xSql & "  LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
            xSql = xSql & "    ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1"
            xSql = xSql & "  LEFT JOIN M_店舗 M_振替先店舗 WITH (NOLOCK)"
            xSql = xSql & "    ON M_振替先店舗.企業CD = G_振替F.企業CD"
            xSql = xSql & "   AND M_振替先店舗.店舗CD = G_振替F.振替先店舗CD"
            xSql = xSql & "  LEFT JOIN M_店舗 M_振替元店舗 WITH (NOLOCK)"
            xSql = xSql & "    ON M_振替元店舗.企業CD = G_振替F.企業CD"
            xSql = xSql & "   AND M_振替元店舗.店舗CD = G_振替F.振替元店舗CD"
            If xintKeihiKamokuKbn = 0 Then
                xSql = xSql & " LEFT JOIN M_科目 WITH (NOLOCK, INDEX(IDX_M_科目1)) "
                xSql = xSql & "   ON M_科目.企業CD = G_振替F.企業CD"
                xSql = xSql & "  AND M_科目.科目CD = G_振替F.科目CD"
            End If
            xSql = xSql & " WHERE G_振替F.企業CD = ?"
            xSql = xSql & "   AND G_振替F.振替日 BETWEEN ? AND ?"
            Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
            Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
            xSql = xSql & " GROUP BY"
            xSql = xSql & "       [G_振替F].[企業CD]"
            xSql = xSql & "     , [G_振替F].[振替先店舗CD]"
            xSql = xSql & "     , [G_振替F].[振替先部門CD]"
            xSql = xSql & "     , [G_振替F].[企業食材CD]"
            xSql = xSql & ") AS TMP_振替F"
            xSql = xSql & "    ON [TMP_振替F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
            xSql = xSql & "   AND [TMP_振替F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
            xSql = xSql & "   AND [TMP_振替F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
            xSql = xSql & "   AND [TMP_振替F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
            xSql = xSql & " WHERE [WTG_在庫照会_実績].[作成日時] = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID] = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & " OPTION(RECOMPILE)"
            xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
            'UPDATE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
            If xResultCode <> SQL_SUCCESS Then
                apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
                Set xParameterList = Nothing
                Exit Function
            End If
            
            
            '●S_仕入伝票からデータ取得
            xParameterList.Clear
            xTempTableName = "#temp_tgf480_ShiireIN"
            xStrSet = " SET "
            xSql = ""
            xSql = xSql & "SELECT * INTO " & xTempTableName
            xSql = xSql & "  FROM"
            xSql = xSql & " (SELECT"
            xSql = xSql & "       [S_仕入伝票HF].[企業CD]"
            xSql = xSql & "     , [S_仕入伝票HF].[店舗CD]"
            xSql = xSql & "     , [S_仕入伝票HF].[部門CD]" 
            xSql = xSql & "     , [S_仕入伝票MF].[企業食材CD]"
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & " , SUM(CASE WHEN S_仕入伝票HF.精算仕入日 >= ?"
                xSql = xSql & "       THEN 係数 * (CASE WHEN (CASE WHEN [S_仕入伝票HF].[精算仕入日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN dbo.fn_金額計算_整数端数処理([S_仕入伝票MF].[店舗税抜単価] * [S_仕入伝票MF].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) ELSE [S_仕入伝票MF].[店舗仕入金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額"
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & " , SUM(CASE WHEN S_仕入伝票HF.精算仕入日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND S_仕入伝票HF.精算仕入日 < ?"
                xSql = xSql & "       THEN 係数 * (CASE WHEN (CASE WHEN [S_仕入伝票HF].[精算仕入日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN dbo.fn_金額計算_整数端数処理([S_仕入伝票MF].[店舗税抜単価] * [S_仕入伝票MF].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) ELSE [S_仕入伝票MF].[店舗仕入金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額_開始"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & " , SUM(CASE WHEN S_仕入伝票HF.精算仕入日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?)"
                xSql = xSql & "       THEN 係数 * (CASE WHEN (CASE WHEN [S_仕入伝票HF].[精算仕入日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN dbo.fn_金額計算_整数端数処理([S_仕入伝票MF].[店舗税抜単価] * [S_仕入伝票MF].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) ELSE [S_仕入伝票MF].[店舗仕入金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額_終了"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            End If
            xSql = xSql & "  FROM"
            xSql = xSql & "     (SELECT"
            xSql = xSql & "           S_仕入伝票HF.企業CD"
            xSql = xSql & "         , S_仕入伝票HF.店舗CD"
            xSql = xSql & "         , S_仕入伝票HF.部門CD"
            xSql = xSql & "         , S_仕入伝票HF.精算仕入日"
            xSql = xSql & "         , S_仕入伝票HF.企業伝票番号"
            xSql = xSql & "         , S_仕入伝票HF.仕入先CD"
            xSql = xSql & "         , CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END AS 係数"
            xSql = xSql & "      FROM S_仕入伝票HF WITH (NOLOCK, INDEX(IDX_S_仕入伝票HF8))"
            xSql = xSql & "     INNER JOIN WTG_在庫照会_店舗部門 WITH (NOLOCK)"
            xSql = xSql & "        ON WTG_在庫照会_店舗部門.作成日時   = ?"
            xSql = xSql & "       AND WTG_在庫照会_店舗部門.SESSIONID  = ?"
            xSql = xSql & "       AND WTG_在庫照会_店舗部門.サーバー名 = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & "       AND WTG_在庫照会_店舗部門.企業CD = S_仕入伝票HF.企業CD"
            xSql = xSql & "       AND WTG_在庫照会_店舗部門.店舗CD = S_仕入伝票HF.店舗CD"
            xSql = xSql & "       AND WTG_在庫照会_店舗部門.部門CD = S_仕入伝票HF.部門CD"
            If xintKeihiKamokuKbn = 0 Then
                xSql = xSql & " INNER JOIN M_科目 WITH (NOLOCK, INDEX(IDX_M_科目1))"
                xSql = xSql & "    ON M_科目.企業CD   = S_仕入伝票HF.企業CD"
                xSql = xSql & "   AND M_科目.科目CD   = S_仕入伝票HF.科目CD"
                xSql = xSql & "   AND M_科目.経費区分 <> 1"
            End If
            xSql = xSql & "     WHERE S_仕入伝票HF.企業CD = ? "
            xSql = xSql & "       AND S_仕入伝票HF.精算仕入日 between ? and ? "
            Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
            Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
            xSql = xSql & ") S_仕入伝票HF"
            xSql = xSql & "  LEFT JOIN [S_仕入伝票MF] WITH (NOLOCK, INDEX(ID_2_S_仕入伝票MF))"
            xSql = xSql & "    ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD"
            xSql = xSql & "   AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
            xSql = xSql & " INNER JOIN WTG_在庫照会_食材 WITH (NOLOCK)"
            xSql = xSql & "    ON WTG_在庫照会_食材.作成日時   = ?"
            xSql = xSql & "   AND WTG_在庫照会_食材.SESSIONID  = ?"
            xSql = xSql & "   AND WTG_在庫照会_食材.サーバー名 = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & "   AND WTG_在庫照会_食材.企業CD     = S_仕入伝票MF.企業CD"
            xSql = xSql & "   AND WTG_在庫照会_食材.企業食材CD = S_仕入伝票MF.企業食材CD"
            xSql = xSql & "  LEFT JOIN [WTG_在庫照会_実績] WITH(NOLOCK)"
            xSql = xSql & "    ON [WTG_在庫照会_実績].[作成日時]   = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID]  = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業CD]     = [S_仕入伝票HF].[企業CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[店舗CD]     = [S_仕入伝票HF].[店舗CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[部門CD]     = [S_仕入伝票HF].[部門CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業食材CD] = [S_仕入伝票MF].[企業食材CD]"
            xSql = xSql & "  LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
            xSql = xSql & "    ON [M_企業仕入先].[企業CD]   = [S_仕入伝票HF].[企業CD]"
            xSql = xSql & "   AND [M_企業仕入先].[仕入先CD] = [S_仕入伝票HF].[仕入先CD]"
            xSql = xSql & " GROUP BY"
            xSql = xSql & "       [S_仕入伝票HF].[企業CD]"
            xSql = xSql & "     , [S_仕入伝票HF].[店舗CD]"
            xSql = xSql & "     , [S_仕入伝票HF].[部門CD]" 
            xSql = xSql & "     , [S_仕入伝票MF].[企業食材CD]"
            xSql = xSql & ") WK"
            xSql = xSql & " OPTION(RECOMPILE)"
            xSql = xSql & ";"
            xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
            xSql = xSql & " SET [消費税率区分] = [WTG_在庫照会_実績].[消費税率区分]" 'ダミー更新
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & ",[仕入入庫金額_出力用] = ISNULL(TMP_仕入入庫F.[金額],0)"
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & ",[指定期間前理論在庫金額_出力用] = [指定期間前理論在庫金額_出力用] + ISNULL(TMP_仕入入庫F.金額_開始,0)"
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & ",[指定期間終了時理論在庫金額_出力用] = [指定期間終了時理論在庫金額_出力用] + ISNULL(TMP_仕入入庫F.金額_終了,0)"
            End If
            xSql = xSql & "  FROM [WTG_在庫照会_実績]"
            xSql = xSql & " INNER JOIN " & xTempTableName & " AS TMP_仕入入庫F"
            xSql = xSql & "    ON [TMP_仕入入庫F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
            xSql = xSql & "   AND [TMP_仕入入庫F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
            xSql = xSql & "   AND [TMP_仕入入庫F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
            xSql = xSql & "   AND [TMP_仕入入庫F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
            xSql = xSql & " WHERE [WTG_在庫照会_実績].[作成日時]   = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID]  = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & " OPTION(RECOMPILE)"
            xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
            'UPDATE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
            If xResultCode <> SQL_SUCCESS Then
                apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
                Set xParameterList = Nothing
                Exit Function
            End If
            
            
            '●G_生産入庫Fからデータ取得
            xParameterList.Clear
            xTempTableName = "#temp_tgf480_SeisanIN"
            xSql = ""
            xSql = xSql & "SELECT * INTO " & xTempTableName
            xSql = xSql & "  FROM"
            xSql = xSql & " (SELECT"
            xSql = xSql & "       [G_生産入庫F].[企業CD]"
            xSql = xSql & "     , [G_生産入庫F].[店舗CD]"
            xSql = xSql & "     , [G_生産入庫F].[部門CD]"
            xSql = xSql & "     , [G_生産入庫F].[企業食材CD]"
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & " , SUM(CASE WHEN G_生産入庫F.生産日 >= ?"
                xSql = xSql & "       THEN (CASE WHEN (CASE WHEN [G_生産入庫F].[生産日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_生産入庫F].[入庫単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_生産入庫F].[生産日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_生産入庫F].[生産日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_生産入庫F].[入庫数量], 0) ELSE [G_生産入庫F].[入庫金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額"
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & " , SUM(CASE WHEN G_生産入庫F.生産日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_生産入庫F.生産日 < ?"
                xSql = xSql & "       THEN (CASE WHEN (CASE WHEN [G_生産入庫F].[生産日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_生産入庫F].[入庫単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_生産入庫F].[生産日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_生産入庫F].[生産日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_生産入庫F].[入庫数量], 0) ELSE [G_生産入庫F].[入庫金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額_開始"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & " , SUM(CASE WHEN G_生産入庫F.生産日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?)"
                xSql = xSql & "       THEN (CASE WHEN (CASE WHEN [G_生産入庫F].[生産日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_生産入庫F].[入庫単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_生産入庫F].[生産日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_生産入庫F].[生産日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_生産入庫F].[入庫数量], 0) ELSE [G_生産入庫F].[入庫金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額_終了"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            End If
            xSql = xSql & "  FROM [G_生産入庫F] WITH (NOLOCK, INDEX(IDX_G_生産入庫F1))"
            xSql = xSql & " INNER JOIN [WTG_在庫照会_実績] WITH(NOLOCK)"
            xSql = xSql & "    ON [WTG_在庫照会_実績].[作成日時]   = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID]  = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業CD] = [G_生産入庫F].[企業CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[店舗CD] = [G_生産入庫F].[店舗CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[部門CD] = [G_生産入庫F].[部門CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業食材CD] = [G_生産入庫F].[企業食材CD]"
            xSql = xSql & "  LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
            xSql = xSql & "    ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1"
            xSql = xSql & " WHERE [G_生産入庫F].[企業CD] = ?"
            xSql = xSql & "   AND [G_生産入庫F].[生産日] BETWEEN ? AND ? "
            Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
            Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
            xSql = xSql & " GROUP BY"
            xSql = xSql & "       [G_生産入庫F].[企業CD]"
            xSql = xSql & "     , [G_生産入庫F].[店舗CD]"
            xSql = xSql & "     , [G_生産入庫F].[部門CD]"
            xSql = xSql & "     , [G_生産入庫F].[企業食材CD]"
            xSql = xSql & ") WK"
            xSql = xSql & " OPTION(RECOMPILE)"
            xSql = xSql & ";"
            xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
            xSql = xSql & " SET [消費税率区分] = [WTG_在庫照会_実績].[消費税率区分]" 'ダミー更新
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & ",[生産入庫金額_出力用] = ISNULL(TMP_生産入庫F.[金額],0)"
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & ",[指定期間前理論在庫金額_出力用] = [指定期間前理論在庫金額_出力用] + ISNULL(TMP_生産入庫F.金額_開始,0)"
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & ",[指定期間終了時理論在庫金額_出力用] = [指定期間終了時理論在庫金額_出力用] + ISNULL(TMP_生産入庫F.金額_終了,0)"
            End If
            xSql = xSql & "  FROM [WTG_在庫照会_実績]"
            xSql = xSql & " INNER JOIN " & xTempTableName & " AS TMP_生産入庫F "
            xSql = xSql & "    ON [TMP_生産入庫F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
            xSql = xSql & "   AND [TMP_生産入庫F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
            xSql = xSql & "   AND [TMP_生産入庫F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
            xSql = xSql & "   AND [TMP_生産入庫F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
            xSql = xSql & " WHERE [WTG_在庫照会_実績].[SESSIONID]  = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[作成日時]   = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & " OPTION(RECOMPILE)"
            xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
            'UPDATE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
            If xResultCode <> SQL_SUCCESS Then
                apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
                Set xParameterList = Nothing
                Exit Function
            End If
            
            
            '●G_食材廃棄Fからデータ取得
            xParameterList.Clear
            xSql = ""
            xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
            xSql = xSql & " SET [消費税率区分] = [WTG_在庫照会_実績].[消費税率区分]" 'ダミー更新
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & ",[廃棄出庫金額_出力用] = ISNULL(TMP_廃棄出庫F.[金額],0)"
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & ",[指定期間前理論在庫金額_出力用] = [指定期間前理論在庫金額_出力用] - ISNULL(TMP_廃棄出庫F.金額_開始,0)"
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & ",[指定期間終了時理論在庫金額_出力用] = [指定期間終了時理論在庫金額_出力用] - ISNULL(TMP_廃棄出庫F.金額_終了,0)"
            End If
            xSql = xSql & "  FROM [WTG_在庫照会_実績]"
            xSql = xSql & " INNER JOIN ("
            xSql = xSql & " SELECT"
            xSql = xSql & "       [G_食材廃棄F].[企業CD]"
            xSql = xSql & "     , [G_食材廃棄F].[店舗CD]"
            xSql = xSql & "     , [G_食材廃棄F].[部門CD]"
            xSql = xSql & "     , [G_食材廃棄F].[企業食材CD]"
            If xblnCalcFlg_Jisseki Then
                xSql = xSql & " , SUM(CASE WHEN G_食材廃棄F.廃棄日 >= ?"
                xSql = xSql & "       THEN (CASE WHEN (CASE WHEN [G_食材廃棄F].[廃棄日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_食材廃棄F].[廃棄単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_食材廃棄F].[廃棄日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_食材廃棄F].[廃棄日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_食材廃棄F].[廃棄数量], 0) ELSE [G_食材廃棄F].[廃棄金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額"
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)   '指定期間From日 : varchar(10)
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & " , SUM(CASE WHEN G_食材廃棄F.廃棄日 > ISNULL(WTG_在庫照会_実績.指定期間開始日直近棚卸日, ?) AND G_食材廃棄F.廃棄日 < ?"
                xSql = xSql & "       THEN (CASE WHEN (CASE WHEN [G_食材廃棄F].[廃棄日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_食材廃棄F].[廃棄単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_食材廃棄F].[廃棄日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_食材廃棄F].[廃棄日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_食材廃棄F].[廃棄数量], 0) ELSE [G_食材廃棄F].[廃棄金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額_開始"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
                Call xParameterList.AddVarchar(vTargetDateFrom, 10)                     '指定期間From日        : varchar(10)
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & " , SUM(CASE WHEN G_食材廃棄F.廃棄日 > ISNULL(WTG_在庫照会_実績.指定期間終了日直近棚卸日, ?)"
                xSql = xSql & "       THEN (CASE WHEN (CASE WHEN [G_食材廃棄F].[廃棄日] >= [WTG_在庫照会_実績].[新消費税区分開始日] THEN [WTG_在庫照会_実績].[新消費税区分] ELSE [WTG_在庫照会_実績].[消費税区分] END) = 1 THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_食材廃棄F].[廃棄単価] * 100) / (100 + (CASE WHEN [WTG_在庫照会_実績].[消費税率区分] = 1 THEN (CASE WHEN [G_食材廃棄F].[廃棄日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END) ELSE (CASE WHEN [G_食材廃棄F].[廃棄日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END) END)), 3, [WTG_在庫照会_実績].[消費税端数処理区分]) * [G_食材廃棄F].[廃棄数量], 0) ELSE [G_食材廃棄F].[廃棄金額] END)"
                xSql = xSql & "       ELSE 0"
                xSql = xSql & "       END) AS 金額_終了"
                Call xParameterList.AddVarchar(xPreviousDate_TargetMonthStartDate, 10)  '指定期間前月度最終日  : varchar(10)
            End If
            xSql = xSql & "  FROM [G_食材廃棄F] WITH(NOLOCK, INDEX(IDX_G_食材廃棄F3))"
            xSql = xSql & " INNER JOIN [WTG_在庫照会_実績] WITH(NOLOCK, INDEX(IDX_WTG_在庫照会_実績1))"
            xSql = xSql & "    ON [WTG_在庫照会_実績].[作成日時]   = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID]  = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業CD] = [G_食材廃棄F].[企業CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[店舗CD] = [G_食材廃棄F].[店舗CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[部門CD] = [G_食材廃棄F].[部門CD]"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[企業食材CD] = [G_食材廃棄F].[企業食材CD]"
            xSql = xSql & "  LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
            xSql = xSql & "    ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1"
            xSql = xSql & " WHERE [G_食材廃棄F].[企業CD] = ?"
            xSql = xSql & "   AND [G_食材廃棄F].[廃棄日] BETWEEN ? AND ?"
            Call xParameterList.AddNumeric(vKigyoCode, 8, 0)           '企業CD             : numeric(8,0)
            Call xParameterList.AddVarchar(xTargetMonthStartDate, 10)  '指定期間月度開始日 : varchar(10)
            Call xParameterList.AddVarchar(vTargetDateTo, 10)          '指定期間To日       : varchar(10)
            xSql = xSql & " GROUP BY"
            xSql = xSql & "       [G_食材廃棄F].[企業CD]"
            xSql = xSql & "     , [G_食材廃棄F].[店舗CD]"
            xSql = xSql & "     , [G_食材廃棄F].[部門CD]"
            xSql = xSql & "     , [G_食材廃棄F].[企業食材CD]"
            xSql = xSql & ") AS TMP_廃棄出庫F "
            xSql = xSql & "    ON [TMP_廃棄出庫F].[企業CD] = [WTG_在庫照会_実績].[企業CD]"
            xSql = xSql & "   AND [TMP_廃棄出庫F].[店舗CD] = [WTG_在庫照会_実績].[店舗CD]"
            xSql = xSql & "   AND [TMP_廃棄出庫F].[部門CD] = [WTG_在庫照会_実績].[部門CD]"
            xSql = xSql & "   AND [TMP_廃棄出庫F].[企業食材CD] = [WTG_在庫照会_実績].[企業食材CD]"
            xSql = xSql & " WHERE [WTG_在庫照会_実績].[作成日時]   = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID]  = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & " OPTION(RECOMPILE)"
            xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
            'UPDATE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
            If xResultCode <> SQL_SUCCESS Then
                apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
                Set xParameterList = Nothing
                Exit Function
            End If
        End If
        
        '●理論在庫、棚卸金額更新
        If xblnCalcFlg_MaeRiron Or xblnCalcFlg_AtoRiron Or xblnCalcFlg_TanaMoney Then
            xParameterList.Clear
            xSql = ""
            xSql = xSql & "UPDATE [WTG_在庫照会_実績]"
            xSql = xSql & " SET [消費税率区分] = [WTG_在庫照会_実績].[消費税率区分]" 'ダミー更新
            If xblnCalcFlg_TanaMoney Then
                xSql = xSql & ",[棚卸金額_出力用] = ROUND(棚卸数 * [単価_出力用], 0)"
            End If
            If xblnCalcFlg_MaeRiron Then
                xSql = xSql & ",[指定期間前理論在庫金額_出力用] = [指定期間前理論在庫金額_出力用] + IsNull(指定期間開始日直近棚卸数 * [単価_出力用], [指定月度前月末棚卸金額_出力用])"
            End If
            If xblnCalcFlg_AtoRiron Then
                xSql = xSql & ",[指定期間終了時理論在庫金額_出力用] = [指定期間終了時理論在庫金額_出力用] + IsNull(指定期間終了日直近棚卸数 * [単価_出力用], [指定月度前月末棚卸金額_出力用])"
            End If
            xSql = xSql & " WHERE [WTG_在庫照会_実績].[作成日時]   = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[SESSIONID]  = ?"
            xSql = xSql & "   AND [WTG_在庫照会_実績].[サーバー名] = ?"
            Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
            Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
            Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
            xSql = xSql & " OPTION(RECOMPILE)"
            xParameterList.CommandTimeout = G_CON_SQL_TIMEOUT_ZAIKOSHOKAI
            'UPDATE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
            If xResultCode <> SQL_SUCCESS Then
                apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
                Set xParameterList = Nothing
                Exit Function
            End If
        End If
    Else
        ' 税込食材単価金額表示区分＝1の場合、通常と同じ
        xParameterList.Clear
        xSql = ""
        xSql = xSql & "UPDATE [WTG_在庫照会_実績] SET"
        xSql = xSql & " [単価_出力用] = [単価]"
        xSql = xSql & ",[指定期間前理論在庫金額_出力用] = [指定期間前理論在庫金額]"
        xSql = xSql & ",[仕入入庫金額_出力用] = [仕入入庫金額]"
        xSql = xSql & ",[振替入庫金額_出力用] = [振替入庫金額]"
        xSql = xSql & ",[生産入庫金額_出力用] = [生産入庫金額]"
        xSql = xSql & ",[振替出庫金額_出力用] = [振替出庫金額]"
        xSql = xSql & ",[売上出庫金額_出力用] = [売上出庫金額]"
        xSql = xSql & ",[生産出庫金額_出力用] = [生産出庫金額]"
        xSql = xSql & ",[廃棄出庫金額_出力用] = [廃棄出庫金額]"
        xSql = xSql & ",[棚卸金額_出力用] = [棚卸金額]"
        xSql = xSql & ",[指定期間終了時理論在庫金額_出力用] = [指定期間終了時理論在庫金額]"
        xSql = xSql & " WHERE [WTG_在庫照会_実績].[作成日時] = ?"
        xSql = xSql & " AND [WTG_在庫照会_実績].[SESSIONID] = ?"
        xSql = xSql & " AND [WTG_在庫照会_実績].[サーバー名] = ?"
        Call xParameterList.AddVarchar(vCreateDate, 19)  '作成日時   : varchar(19)
        Call xParameterList.AddVarchar(vSessionId, 20)   'SESSIONID  : varchar(20)
        Call xParameterList.AddVarchar(vServerName, 20)  'サーバー名 : varchar(20)
        'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "cfCalcRironZanRange(vbs_vbscript_zaikoshokai.asp)", vLogName, vDebugFlg)
        If xResultCode <> SQL_SUCCESS Then
            apblnRetryPossible_ZaikoShokai = cfSystemRetryPossible(xResultCode)
            Set xParameterList = Nothing
            Exit Function
        End If
    End If
    Set xParameterList = Nothing
    
    '正常終了
    cfCalcRironZanRange = True
    
End Function


Function cfGetMasterTankaSQL(ByVal vTableName, ByRef rParameterList, ByVal vKijunDate)
'************************************************************************
'*  関数名      : Function cfGetMasterTankaSQL
'*  機能概要    : マスタ単価を求めるSQL文字列を取得
'*  引数        : vTableName     : 項目取得元テーブル名
'*              : rParameterList : SQLパラメータ設定オブジェクト
'*              : vKijunDate     : 基準日
'*  戻り値      : SQL文字列
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    Dim xSql

    xSql = ""
    xSql = xSql & " CASE __TABLENAME__.[半製品区分]"
    xSql = xSql & "      WHEN 0"
    xSql = xSql & "      THEN CASE WHEN __TABLENAME__.[配送部門CD] = 0"
    xSql = xSql & "                THEN __TABLENAME__.[店舗売価]"
    xSql = xSql & "                ELSE CASE WHEN __TABLENAME__.[新振替単価開始日] <= ?"
    xSql = xSql & "                          THEN CASE __TABLENAME__.[新振替単価適用区分]"
    xSql = xSql & "                                    WHEN 0 THEN ROUND(__TABLENAME__.[店舗売価] * (1 + __TABLENAME__.[新振替単価] * 0.01), 2)"
    xSql = xSql & "                                    WHEN 1 THEN __TABLENAME__.[店舗売価] + __TABLENAME__.[新振替単価]"
    xSql = xSql & "                                    WHEN 2 THEN __TABLENAME__.[新振替単価]"
    xSql = xSql & "                                END "
    xSql = xSql & "                           ELSE CASE __TABLENAME__.[振替単価適用区分]"
    xSql = xSql & "                                     WHEN 0 THEN ROUND(__TABLENAME__.[店舗売価] * (1 + __TABLENAME__.[振替単価] * 0.01), 2)"
    xSql = xSql & "                                     WHEN 1 THEN __TABLENAME__.[店舗売価] + __TABLENAME__.[振替単価]"
    xSql = xSql & "                                     WHEN 2 THEN __TABLENAME__.[振替単価]"
    xSql = xSql & "                                 END "
    xSql = xSql & "                       END "
    xSql = xSql & "            END "
    xSql = xSql & "      WHEN 1"
    xSql = xSql & "      THEN CASE WHEN __TABLENAME__.[新半製品開始日] <= ?"
    xSql = xSql & "                THEN CASE WHEN __TABLENAME__.[配送部門CD] = 0"
    xSql = xSql & "                          THEN __TABLENAME__.[新半製品原価]"
    xSql = xSql & "                          ELSE CASE WHEN __TABLENAME__.[新振替単価開始日] <= ?"
    xSql = xSql & "                                    THEN CASE __TABLENAME__.[新振替単価適用区分]"
    xSql = xSql & "                                              WHEN 0 THEN ROUND(__TABLENAME__.[新半製品原価] * (1 + __TABLENAME__.[新振替単価] * 0.01), 2)"
    xSql = xSql & "                                              WHEN 1 THEN __TABLENAME__.[新半製品原価] + __TABLENAME__.[新振替単価]"
    xSql = xSql & "                                              WHEN 2 THEN __TABLENAME__.[新振替単価]"
    xSql = xSql & "                                          END "
    xSql = xSql & "                                    ELSE CASE __TABLENAME__.[振替単価適用区分]"
    xSql = xSql & "                                              WHEN 0 THEN ROUND(__TABLENAME__.[新半製品原価] * (1 + __TABLENAME__.[振替単価] * 0.01), 2)"
    xSql = xSql & "                                              WHEN 1 THEN __TABLENAME__.[新半製品原価] + __TABLENAME__.[振替単価]"
    xSql = xSql & "                                              WHEN 2 THEN __TABLENAME__.[振替単価]"
    xSql = xSql & "                                          END "
    xSql = xSql & "                                END "
    xSql = xSql & "                      END "
    xSql = xSql & "                ELSE CASE WHEN __TABLENAME__.[配送部門CD] = 0"
    xSql = xSql & "                          THEN __TABLENAME__.[半製品原価]"
    xSql = xSql & "                          ELSE CASE WHEN __TABLENAME__.[新振替単価開始日] <= ?"
    xSql = xSql & "                                    THEN CASE __TABLENAME__.[新振替単価適用区分]"
    xSql = xSql & "                                              WHEN 0 THEN ROUND(__TABLENAME__.[半製品原価] * (1 + __TABLENAME__.[新振替単価] * 0.01), 2)"
    xSql = xSql & "                                              WHEN 1 THEN __TABLENAME__.[半製品原価] + __TABLENAME__.[新振替単価]"
    xSql = xSql & "                                              WHEN 2 THEN __TABLENAME__.[新振替単価]"
    xSql = xSql & "                                          END "
    xSql = xSql & "                                    ELSE CASE __TABLENAME__.[振替単価適用区分]"
    xSql = xSql & "                                              WHEN 0 THEN ROUND(__TABLENAME__.[半製品原価] * (1 + __TABLENAME__.[振替単価] * 0.01), 2)"
    xSql = xSql & "                                              WHEN 1 THEN __TABLENAME__.[半製品原価] + __TABLENAME__.[振替単価]"
    xSql = xSql & "                                              WHEN 2 THEN __TABLENAME__.[振替単価]"
    xSql = xSql & "                                          END "
    xSql = xSql & "                                END "
    xSql = xSql & "                      END "
    xSql = xSql & "            END "
    xSql = xSql & "  END "
    
    'パラメータ設定
    Call rParameterList.AddVarchar(vKijunDate, 10)
    Call rParameterList.AddVarchar(vKijunDate, 10)
    Call rParameterList.AddVarchar(vKijunDate, 10)
    Call rParameterList.AddVarchar(vKijunDate, 10)
    
    'テーブル名を置換してSQLを返却
    cfGetMasterTankaSQL = Replace(xSql, "__TABLENAME__", vTableName)
    
End Function




%>


