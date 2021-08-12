<!-- vbs_order_cpt.asp Rev 21.8.11 -->
<%
'************************************************************************
'*  ファイル名  : vbs_order_cpt.asp
'*  機能概要    : 発注入力全般用
'*  備考        : vbs_order.asp(Rev 15.1.28)を元に作成
'*              : 一部の関数で外部ファイルの実装に依存している箇所あり（vbs_sql_shokuzai.asp、vbs_sql_tenposhokuzai.asp、vbs_vbscript_sub.asp、format.asp等）
'*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
'*              : Rev 16.2.16  入力済み検索のレスポンス対応 by 森川
'*              :              食材取得のSQL修正(レスポンス改善対応) by 土井
'*              : Rev 16.9.1   週間発注の確定入力納品日判断修正対応 by 森川
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 仕入先グループ追加対応 by 吉村
'*              : Rev 16.10.27 No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ) by 力久
'*              : Rev 17.4.21  No.17_010 【タイムアウト・内部エラー改善①、③】取扱終了日が'9999/12/31'の場合にオーバーフローエラーとなっていた問題に対応 by 吉村
'*              : Rev 17.10.4  No.17_052 食材マスタの中間テーブル構築(s-768) by 鈴木
'*              : Rev 18.2.2   Rev 17.10.4のバグ対応 by 吉村
'*              : Rev 18.9.18 【保守対応】タイムアウト対応(loop joinパラメーター追加 help-3135) by tamura
'*              : Rev 19.9.30 【保守対応】 タイムアウト時間延長対応（30s→150s）(help-4615) by 末永
'*              : Rev 20.2.12  No.87 小数発注制御の改修（s-1043） By 川浪
'*              : Rev 21.8.11  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************

'************************************************************************
'*  クラス名    : vbs_order_cpt
'*  機能概要    : 発注入力関連の共通関数
'*  備考        : 旧版Classのvbs_order(Rev 15.1.28)を元に作成
'*              : エラー検知機能対応版
'*              : エラーが発生すると、IsSystemRetryPossibleの値が変わる可能性がある。
'*              : 呼出元はIsSystemRetryPossibleの値を参照して後続のエラー時処理の制御を行うこと。
'*              : ※Rev 16.2.16 発注入力済み検索のレスポンス対応
'*              :   IsEnteredSearchの値によって"cfGetShokuzaiData"の動作を変更する。
'*              :   IsEnteredSearchが"True"の場合、[H_発注F]の実績で食材の絞り込みを行う。
'*              :   →発注入力済み検索の場合は呼出元でIsEnteredSearchを"True"にすること。
'*              :     →IsEnteredSearchが"True"になっているのは2017/11/14現在で
'*              :       ・thf110（週間発注入力）      ：発注入力済み検索の場合
'*              :       ・thf430（ソフメリ用発注入力）：発注入力済み検索かつ発注想定日指定の場合
'*              :       thf020やthf040、thf100、thf420ではIsEnteredSearchを使用していない。
'*              :       thf430では納品日指定の場合、正しく抽出できない。
'*              :       IsEnteredSearchが"True"にする場合注意が必要。
'*              : ※このクラスはvbs_orderからI/Fを変更していないため、
'*              :   vbs_orderのI/F上の問題をそのまま内包している。
'*              :   Rev 15.10.20現在このクラスに実装されているI/Fを安易に真似しない事。
'*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
'*              : Rev 16.2.16  入力済み検索のレスポンス対応 by 森川
'*              : Rev 17.10.4  No.17_052 食材マスタの中間テーブル構築(s-768) by 鈴木
'************************************************************************
Class vbs_order_cpt
    Public IsSystemRetryPossible
    Public IsEnteredSearch                   '発注入力済み検索ﾌﾗｸﾞ(True:発注入力済み検索 False：通常検索)
    Private ProgramID                        'ログファイル名   '必須 コンストラクタで設定
    Private DebugFlag                        'デバッグフラグ   '必須 コンストラクタで設定
  '----------------------------------------------------------------------

    ' コンストラクタ
    Private Sub Class_Initialize
        IsSystemRetryPossible = False
        IsEnteredSearch = False
    End Sub

    ' デストラクタ
    Private Sub Class_Terminate

    End Sub

    '************************************************************************
    '*  関数名      : SetRequiredItem
    '*  機能概要    : 必須項目をセットする
    '*  引数        : ByVal vProgramID：プログラムID
    '*              : ByVal vDebugFlag：デバッグフラグ(True：ON、False：OFF)
    '*  備考        : インスタンス化直後、必ず呼び出す(vbscriptではコンストラクタに引数を取れないので。)
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Public Sub SetRequiredItem(ByVal vProgramID,ByVal vDebugFlag)
        ProgramID    = vProgramID
        DebugFlag    = vDebugFlag
    End Sub

    '************************************************************************
    '*  関数名      : cfGetHatchuSoteibi
    '*  機能概要    : 発注想定日を取得する
    '*  引数        : 無し
    '*  戻り値      : 発注想定日(YYYY/MM/DD)：正常
    '*              : ""(ブランク)          ：異常
    '*  備考        : 発注日切替時間と比較し、関数呼び出し時点の発注想定日を返す
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Public Function cfGetHatchuSoteibi()
        Dim xSql
        Dim xHatchuSoteibi

        cfGetHatchuSoteibi = ""

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      CASE  "
        xSql = xSql & "        WHEN M.発注日切替時間 <= CONVERT(CHAR (5), GETDATE(), 108)  "
        xSql = xSql & "        THEN CONVERT(VARCHAR, GETDATE(), 111)  "
        xSql = xSql & "        ELSE CONVERT(VARCHAR, DATEADD(DD, - 1, GETDATE()), 111)  "
        xSql = xSql & "        END  AS 発注想定日  "
        xSql = xSql & "FROM "
        xSql = xSql & "    M_ｺﾝﾄﾛｰﾙ AS M  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    M.ID = 1 "

        Select Case afSelectFirstData_CPT(xSql, Nothing, xHatchuSoteibi, "cfGetHatchuSoteibi(vbs_order_cpt.asp)",ProgramID,DebugFlag)
        Case SQL_SUCCESS
            cfGetHatchuSoteibi = xHatchuSoteibi
        End Select

    End Function

    '************************************************************************
    '*  関数名      : cfGetNowTimeOfKirikaeTime
    '*  機能概要    : 発注日切替時間と比較し、現在日時を返す
    '*  引数        : 日時(YYYY/MM/DD HH:MM:SS)
    '*  戻り値      : 現在日時(YYYY/MM/DD HH:MM:SS)：正常
    '*              : ""(ブランク)                 ：異常
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Public Function cfGetNowTimeOfKirikaeTime(vDateTime)
        Dim xSql
        Dim xTempDateTime

        cfGetNowTimeOfKirikaeTime = ""

        Dim xParameterList
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      CASE  "
        xSql = xSql & "        WHEN M.発注日切替時間 >= ? "
        xSql = xSql & "        THEN CONVERT(VARCHAR, DATEADD(DD, - 1, ?), 111) "
        xSql = xSql & "             + ' ' + CONVERT(VARCHAR,DATEPART(HH, ?) + 24) + ? "
        xSql = xSql & "        ELSE ? "
        xSql = xSql & "        END  AS 発注想定日  "
        xSql = xSql & "FROM "
        xSql = xSql & "    M_ｺﾝﾄﾛｰﾙ AS M  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    M.ID = 1 "

        Call xParameterList.AddVarchar(Mid(vDateTime,12,5), 5)  '日時(時:分)
        Call xParameterList.AddVarchar(vDateTime, 19)           '日時
        Call xParameterList.AddVarchar(vDateTime, 19)           '日時
        Call xParameterList.AddVarchar(Mid(vDateTime,14,6), 6)  '日時(:分:秒)
        Call xParameterList.AddVarchar(vDateTime, 19)           '日時

        Select Case afSelectFirstData_CPT(xSql, xParameterList, xTempDateTime, "cfGetNowTimeOfKirikaeTime(vbs_order_cpt.asp)",ProgramID,DebugFlag)
        Case SQL_SUCCESS
            cfGetNowTimeOfKirikaeTime = xTempDateTime
        End Select

        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfCheckDateOver
    '*  機能概要    : 日付跨ぎチェック
    '*  引数        : vDate：チェック対象日付(YYYY/MM/DD HH:MM:SS)
    '*  戻り値      : True ：日付を跨いでいない
    '*              : False：日付を跨いでいる
    '*  備考        : チェック対象日付と現在時刻の発注想定日を比較
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Public Function cfCheckDateOver(ByVal vDateTime)
        If Left(cfGetNowTimeOfKirikaeTime(vDateTime),10) = cfGetHatchuSoteibi() Then
            cfCheckDateOver = True
        Else
            cfCheckDateOver = False
        End If
    End Function

    '************************************************************************
    '*  関数名      : cfCheckShimeTimeOver
    '*  機能概要    : 締時間を跨いでいるかチェックする
    '*  引数        : vShimeJikan    ：締時間(HH:MM)
    '*              : vCreateDateTime：作成日時
    '*              : vUpdateDateTime：更新日時
    '*  戻り値      : True ：締時間跨ぎ無し
    '*              : False：締時間跨ぎ有り
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Public Function cfCheckShimeTimeOver(ByVal vShimeJikan _
                                        ,ByVal vCreateDateTime _
                                        ,ByVal vUpdateDateTime)
        Dim xTempDateTimeForCheck   'チェック用締日時

        'チェック用締日時をセット
        If vShimeJikan < Mid(vCreateDateTime,12,5) Then
            'ワーク作成日時が締時間を過ぎている場合
            '翌日の締日時をチェック用締日時にセット
            xTempDateTimeForCheck = Format(DateAdd("d",1,vCreateDateTime),"yyyy/mm/dd") & " " & vShimeJikan
        Else
            'ワーク作成日時が締時間を過ぎていない場合
            '同日の締日時をチェック用締日時にセット
            xTempDateTimeForCheck = Format(vCreateDateTime,"yyyy/mm/dd") & " " & vShimeJikan
        End If

        '締時間跨ぎチェック実施
        If xTempDateTimeForCheck > vCreateDateTime And xTempDateTimeForCheck <= vUpdateDateTime Then
            '更新日時がチェック用締日時を過ぎている場合、締時間を跨いでいる
            cfCheckShimeTimeOver = False
        Else
            '更新日時がチェック用締日時を過ぎていない場合、締時間を跨いでいない
            cfCheckShimeTimeOver = True
        End If
    End Function

    '************************************************************************
    '*  関数名      : cfCheckShimeZumi
    '*  機能概要    : 締済みデータの存在チェックを行う
    '*  引数        : vCreateDateTime   ：作成日時
    '*              : vTenpoCD          ：店舗CD
    '*              : vBumonCD          ：部門CD
    '*              : vZenBumonFlag     ：全部門フラグ
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vNohimbi          ：納品日(基点日：THF110の場合)
    '*              : vUpdateDateTime   ：更新日時
    '*  戻り値      :   0：締済みデータ無し
    '*              :   1：締済みデータ有り
    '*              : -99：処理エラー
    '*  備考        : H_発注Fに存在し、今回更新対象となったデータの中で、締処理されているデータがないかチェック
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '*              : Rev 14. 6. 4 マルチ発注(THF170)対応 by 安田
    '*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】[WH_発注入力更新2014]にNOLOCKヒント追加 by 吉村
    '*              : Rev 21.8.5   No.253 SESSIONID削除 AspitID追加 by 横尾  
    '************************************************************************
    Public Function cfCheckShimeZumi(ByVal vCreateDateTime _
                                    ,ByVal vTenpoCD _
                                    ,ByVal vBumonCD _
                                    ,ByVal vZenBumonFlag _
                                    ,ByVal vShiiresakiCD _
                                    ,ByVal vHaisoBumonCD _
                                    ,ByVal vHaisoPatternCD _
                                    ,ByVal vNohimbi _
                                    ,ByVal vUpdateDateTime _
                                    )
        Dim xSql
        Dim xParameterList
        Set xParameterList = New ParameterList

        Select Case ProgramID
        Case "THF020", "THF170", "THF040_DebugMode", "THF040"
            xSql = ""
            xSql = xSql & "SELECT "
            xSql = xSql & "      'X'  "
            xSql = xSql & "FROM "
            xSql = xSql & "    H_発注F AS H  "
            xSql = xSql & "WHERE "
            xSql = xSql & "    H.企業CD = ? "
            xSql = xSql & "    AND H.店舗CD = ? "
            If vZenBumonFlag = 0 Then
                xSql = xSql & "    AND H.部門CD = ? "
            End If
            xSql = xSql & "    AND H.仕入先CD = ? "
            xSql = xSql & "    AND H.本部配送部門CD = ? "
            xSql = xSql & "    AND H.配送ﾊﾟﾀｰﾝCD = ? "
            xSql = xSql & "    AND H.納品日 = ? "
            xSql = xSql & "    AND H.締日時 <> '' "
            xSql = xSql & "    AND EXISTS (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              'X'  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            WH_発注入力更新2014 AS W WITH(NOLOCK)"
            xSql = xSql & "        WHERE "
            xSql = xSql & "            W.作成日時 = ? "
            xSql = xSql & "            AND W.AspitID = ? "
            xSql = xSql & "            AND (W.更新ﾌﾗｸﾞ = 1 OR (W.摘要更新ﾌﾗｸﾞ = 1 AND W.発注量 > 0))  "
            xSql = xSql & "            AND W.ID = CONVERT(VARCHAR, H.ID) "
            xSql = xSql & "    )  "

            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
            If vZenBumonFlag = 0 Then
                Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
            End If
            Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
            Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)         '配送部門CD
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
            Call xParameterList.AddVarchar(vNohimbi, 10)                '納品日

            Call xParameterList.AddVarchar(vCreateDateTime, 19)         '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
        Case "THF110"
            xSql = ""
            xSql = xSql & "SELECT "
            xSql = xSql & "      'X'  "
            xSql = xSql & "FROM "
            xSql = xSql & "    H_発注F AS H  "
            xSql = xSql & "WHERE "
            xSql = xSql & "    H.企業CD = ? "
            xSql = xSql & "    AND H.店舗CD = ? "
            xSql = xSql & "    AND H.部門CD = ? "
            xSql = xSql & "    AND H.仕入先CD = ? "
            xSql = xSql & "    AND H.本部配送部門CD = ? "
            xSql = xSql & "    AND H.配送ﾊﾟﾀｰﾝCD = ? "
            xSql = xSql & "    AND H.納品日 BETWEEN ? AND ? "
            xSql = xSql & "    AND H.締日時 BETWEEN ? AND ? "
            xSql = xSql & "    AND EXISTS (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              'X'  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            WH_週間発注入力2014 AS W WITH(NOLOCK)"
            xSql = xSql & "        WHERE "
            xSql = xSql & "            W.作成日時 = ? "
            xSql = xSql & "            AND W.AspitID = ? "
            xSql = xSql & "            AND (W.更新ﾌﾗｸﾞ = 1 OR (W.摘要更新ﾌﾗｸﾞ = 1 AND (W.発注量0 + W.発注量1 + W.発注量2 + W.発注量3 + W.発注量4 + W.発注量5 + W.発注量6) > 0))  "
            xSql = xSql & "            AND W.企業CD = H.企業CD "
            xSql = xSql & "            AND W.店舗CD = H.店舗CD "
            xSql = xSql & "            AND W.部門CD = H.部門CD "
            xSql = xSql & "            AND W.仕入先CD = H.仕入先CD "
            xSql = xSql & "            AND W.配送部門CD = H.本部配送部門CD "
            xSql = xSql & "            AND W.配送ﾊﾟﾀｰﾝCD = H.配送ﾊﾟﾀｰﾝCD "
            xSql = xSql & "            AND W.指定科目CD = H.科目CD "
            xSql = xSql & "            AND W.食材CD = H.企業食材CD "
            xSql = xSql & "    )  "

            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                           '企業CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                                      '店舗CD
            Call xParameterList.AddNumeric(vBumonCD, 4, 0)                                      '部門CD
            Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)                                 '仕入先CD
            Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)                                 '配送部門CD
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)                               '配送ﾊﾟﾀｰﾝCD
            Call xParameterList.AddVarchar(vNohimbi, 10)                                        '基点日
            Call xParameterList.AddVarchar(Format(DateAdd("d",6,vNohimbi),"yyyy/mm/dd"), 10)    '基点日 + 6
            Call xParameterList.AddVarchar(vCreateDateTime, 19)                                 '作成日時
            Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                 '更新日時

            Call xParameterList.AddVarchar(vCreateDateTime, 19)                                 '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                              'AspitID

        End Select

        Select Case afIsExistData_CPT(xSql, xParameterList,"cfCheckShimeZumi(vbs_order_cpt.asp)",ProgramID,DebugFlag)
        Case SQL_NG
            cfCheckShimeZumi = -99
        Case SQL_SUCCESS
            cfCheckShimeZumi = 1
        Case Else
            'SQL_DATA_NONE
            cfCheckShimeZumi = 0
        End Select
        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfCheckUpdateAnotherUser
    '*  機能概要    : 他ユーザ更新チェック処理を行う 
    '*  引数        : vCreateDateTime   ：作成日時
    '*              : vTenpoCD          ：店舗CD
    '*              : vBumonCD          ：部門CD
    '*              : vZenBumonFlag     ：全部門フラグ
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vNohimbi          ：納品日(基点日)※発注入力の場合は「納品日」、週間発注入力の場合は「基点日」が渡ってくる
    '*              : vShukanHatchuFlag ：週間発注フラグ(False：発注入力、True：週間発注入力)
    '*  戻り値      :   0：他ユーザ更新無し
    '*              :   1：他ユーザ更新有り
    '*              : -99：処理エラー
    '*  備考        : 検索実行日時以降に、今回更新対象の食材がH_発注Fに更新されていないかチェック
    '*              : 「＠ワーク検索日時 < H_発注F．更新日時」 の場合、同食材に対して他ユーザが更新処理を行ったとみなす。
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '*              : Rev 21.8.5   No.253 SESSIONID削除 AspitID追加 by 横尾  
    '************************************************************************
    Public Function cfCheckUpdateAnotherUser(ByVal vCreateDateTime _
                                            ,ByVal vTenpoCD _
                                            ,ByVal vBumonCD _
                                            ,ByVal vZenBumonFlag _
                                            ,ByVal vShiiresakiCD _
                                            ,ByVal vHaisoBumonCD _
                                            ,ByVal vHaisoPatternCD _
                                            ,ByVal vNohimbi _
                                            ,ByVal vShukanHatchuFlag)
        Dim xSql
        Dim xParameterList
        Set xParameterList = New ParameterList

        If vShukanHatchuFlag Then
            '週間発注入力の場合
            xSql = ""
            xSql = xSql & "SELECT "
            xSql = xSql & "      'X'  "
            xSql = xSql & "FROM "
            xSql = xSql & "    H_発注F AS H  "
            xSql = xSql & "WHERE "
            xSql = xSql & "    H.企業CD = ? "
            xSql = xSql & "    AND H.店舗CD = ? "
            xSql = xSql & "    AND H.部門CD = ? "
            xSql = xSql & "    AND H.仕入先CD = ? "
            xSql = xSql & "    AND H.本部配送部門CD = ? "
            xSql = xSql & "    AND H.配送ﾊﾟﾀｰﾝCD = ? "
            xSql = xSql & "    AND H.納品日 BETWEEN ? AND ? "
            xSql = xSql & "    AND H.発注締ﾌﾗｸﾞ = 0  "
            xSql = xSql & "    AND H.更新日付 > ? "
            xSql = xSql & "    AND EXISTS (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              'X'  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            WH_週間発注入力2014 AS W  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            W.作成日時 = ? "
            xSql = xSql & "            AND W.AspitID = ? "
            xSql = xSql & "            AND (W.更新ﾌﾗｸﾞ = 1 OR (W.摘要更新ﾌﾗｸﾞ = 1 AND (W.発注量0 + W.発注量1 + W.発注量2 + W.発注量3 + W.発注量4 + W.発注量5 + W.発注量6) > 0))  "
            xSql = xSql & "            AND W.企業CD = H.企業CD  "
            xSql = xSql & "            AND W.店舗CD = H.店舗CD  "
            xSql = xSql & "            AND W.部門CD = H.部門CD  "
            xSql = xSql & "            AND W.仕入先CD = H.仕入先CD  "
            xSql = xSql & "            AND W.配送部門CD = H.本部配送部門CD  "
            xSql = xSql & "            AND W.配送ﾊﾟﾀｰﾝCD = H.配送ﾊﾟﾀｰﾝCD  "
            xSql = xSql & "            AND W.指定科目CD = H.科目CD "
            xSql = xSql & "            AND W.食材CD = H.企業食材CD "
            xSql = xSql & "    )  "

            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                           '企業CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                                      '店舗CD
            Call xParameterList.AddNumeric(vBumonCD, 4, 0)                                      '部門CD
            Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)                                 '仕入先CD
            Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)                                 '配送部門CD
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)                               '配送ﾊﾟﾀｰﾝCD
            Call xParameterList.AddVarchar(vNohimbi, 10)                                        '基点日
            Call xParameterList.AddVarchar(Format(DateAdd("d",6,vNohimbi),"yyyy/mm/dd"), 10)    '基点日 + 6
            Call xParameterList.AddVarchar(vCreateDateTime, 19)                                 '更新日付

            Call xParameterList.AddVarchar(vCreateDateTime, 19)                                 '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                              'AspitID
        Else
            '発注入力の場合
            xSql = ""
            xSql = xSql & "SELECT "
            xSql = xSql & "      'X'  "
            xSql = xSql & "FROM "
            xSql = xSql & "    H_発注F AS H  "
            xSql = xSql & "WHERE "
            xSql = xSql & "    H.企業CD = ? "
            xSql = xSql & "    AND H.店舗CD = ? "
            If vZenBumonFlag = 0 Then
                xSql = xSql & "    AND H.部門CD = ? "
            End If
            xSql = xSql & "    AND H.仕入先CD = ? "
            xSql = xSql & "    AND H.本部配送部門CD = ? "
            xSql = xSql & "    AND H.配送ﾊﾟﾀｰﾝCD = ? "
            xSql = xSql & "    AND H.納品日 = ? "
            xSql = xSql & "    AND H.発注締ﾌﾗｸﾞ = 0  "
            xSql = xSql & "    AND H.更新日付 > ? "
            xSql = xSql & "    AND EXISTS (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              'X'  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            WH_発注入力更新2014 AS W  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            W.作成日時 = ? "
            xSql = xSql & "            AND W.AspitID = ? "
            xSql = xSql & "            AND (W.更新ﾌﾗｸﾞ = 1 OR (W.摘要更新ﾌﾗｸﾞ = 1 AND W.発注量 > 0))  "
            xSql = xSql & "            AND W.企業CD = H.企業CD  "
            xSql = xSql & "            AND W.店舗CD = H.店舗CD  "
            xSql = xSql & "            AND W.部門CD = H.部門CD  "
            xSql = xSql & "            AND W.仕入先CD = H.仕入先CD  "
            xSql = xSql & "            AND W.配送部門CD = H.本部配送部門CD  "
            xSql = xSql & "            AND W.配送ﾊﾟﾀｰﾝCD = H.配送ﾊﾟﾀｰﾝCD  "
            xSql = xSql & "            AND W.納品日 = H.納品日  "
            xSql = xSql & "            AND W.食材CD = H.企業食材CD "
            xSql = xSql & "    )  "

            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
            If vZenBumonFlag = 0 Then
                Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
            End If
            Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
            Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)         '配送部門CD
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
            Call xParameterList.AddVarchar(vNohimbi, 10)                '納品日
            Call xParameterList.AddVarchar(vCreateDateTime, 19)         '更新日付

            Call xParameterList.AddVarchar(vCreateDateTime, 19)         '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
        End If

        Select Case afIsExistData_CPT(xSql, xParameterList,"cfCheckUpdateAnotherUser(vbs_order_cpt.asp)",ProgramID,DebugFlag)
        Case SQL_NG
            cfCheckUpdateAnotherUser = -99
        Case SQL_SUCCESS
            cfCheckUpdateAnotherUser = 1
        Case Else
            'SQL_DATA_NONE
            cfCheckUpdateAnotherUser = 0
        End Select
        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfGetShokuzaiData
    '*  機能概要    : 食材データを取得
    '*  引数        : ByVal vTenpoCD                        ：店舗CD
    '*              : ByVal vBumonCD                        ：部門CD
    '*              : ByVal vHatchuSoteibi                  ：発注日
    '*              : ByVal vNohimbi                        ：納品日
    '*              : ByVal vMeisaiHyojiKomoku()            ：明細表示項目（配列）
    '*              : ByVal vHatchuBunrui_TempoGyotaiKubun  ：発注分類店舗業態区分
    '*              : ByVal vHatchuBunruiCD                 ：発注分類CD
    '*              : ByVal vDaiBunruiCD                    ：大分類CD
    '*              : ByVal vChubunruiCD                    ：中分類CD
    '*              : ByVal vShiiresakiCD                   ：仕入先CD
    '*              : ByVal vHaisoBumonCD                   ：配送部門CD
    '*              : ByVal vHaisoPatternCD                 ：配送パターンCD
    '*              : ByVal vKigyoShokuzaiCD_From           ：企業食材CDFrom
    '*              : ByVal vKigyoShokuzaiCD_To             ：企業食材CDTo
    '*              : ByVal vKigyoShokuzaiCD_Multi          ：企業食材CDMulti
    '*              : ByVal vShokuzaiCD_ShiteiKubun         ：食材CD指定区分
    '*              : ByVal vShokuzaiMeisho                 ：食材名称
    '*              : ByVal vMaxDisplayCount                ：最大表示件数
    '*              : ByRef rArrShokuzaiData()              ：食材データ（配列）
    '*  戻り値      : 取得件数
    '*              :   0:データ無し
    '*              : -99：SQLエラー
    '*  備考        : 当関数使用時は"/common_t/vbs_sql_shokuzai.asp"または"/common_t/vbs_sql_tenposhokuzai.asp"を呼び出し元でincludeすること
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '*              : Rev 16.2.16  入力済み検索のレスポンス対応 by 森川
    '*              :              食材取得のSQL修正(レスポンス改善対応) by 土井
    '*              : Rev 17.4.21  No.17_010 【タイムアウト・内部エラー改善①、③】取扱終了日が'9999/12/31'の場合にオーバーフローエラーとなっていた問題に対応・SQLチューニング by 吉村
    '*              : Rev 17.10.4  中間テーブル利用の新食材SQLに対応 by 鈴木
    '*              : Rev 18.2.2   「xObjArgument.Select_HacchuAmountLimit = True」を追加（バグ対応） by 吉村
    '*              : Rev 18.9.18 【保守対応】タイムアウト対応(loop joinパラメーター追加 help-3135) by tamura
    '*              : Rev 19.9.30 【保守対応】 タイムアウト時間延長対応（30s→150s）(help-4615) by 末永
    '*              : Rev 20.2.12  No.87 小数発注制御の改修（s-1043） By 川浪
    '************************************************************************
    Public Function cfGetShokuzaiData(ByVal vTenpoCD _
                                     ,ByVal vBumonCD _
                                     ,ByVal vZenBumonFlag _
                                     ,ByVal vHatchuSoteibi _
                                     ,ByVal vNohimbi _
                                     ,ByVal vMeisaiHyojiKomoku() _
                                     ,ByVal vHatchuBunrui_TempoGyotaiKubun _
                                     ,ByVal vHatchuBunruiCD _
                                     ,ByVal vDaiBunruiCD _
                                     ,ByVal vChubunruiCD _
                                     ,ByVal vShiiresakiCD _
                                     ,ByVal vHaisoBumonCD _
                                     ,ByVal vHaisoPatternCD _
                                     ,ByVal vKigyoShokuzaiCD_From _
                                     ,ByVal vKigyoShokuzaiCD_To _
                                     ,ByVal vKigyoShokuzaiCD_Multi _
                                     ,ByVal vShokuzaiCD_ShiteiKubun _
                                     ,ByVal vShokuzaiMeisho _
                                     ,ByVal vMaxDisplayCount _
                                     ,ByRef rArrShokuzaiData())
        Const CON_HATCHUBUNRUI_TENPO  = 0       '店舗発注分類
        Const CON_HATCHUBUNRUI_GYOTAI = 1       '業態発注分類

        Const CON_JOIN_CHUBUNRUI_ID   = "25,75" 'M_中分類をJOINするMNT_発注表示項目.項目ID
        Const CON_JOIN_HATCHUTANI_ID  = "12,63" 'M_単位(発注単位名称)をJOINするMNT_発注表示項目.項目ID
        Const CON_JOIN_TANKATANI_ID   = "27,66" 'M_単位(単価単位名称)をJOINするMNT_発注表示項目.項目ID

        Dim xSql
        Dim xTempCnt
        Dim xTempTbl()
        Dim xHacchuIsRestricted                     'M_発注ｺﾝﾄﾛｰﾙ.発注入力制限機能
        Dim xExistsKamokuConvert_AllTenpo_AllChu    'M_科目変換設定有無(全店舗全中分類)
        Dim xExistsKamokuConvert_AllTenpo_SpeChu    'M_科目変換設定有無(全店舗指定中分類)
        Dim xExistsKamokuConvert_SpeTenpo_AllChu    'M_科目変換設定有無(指定店舗全中分類)
        Dim xExistsKamokuConvert_SpeTenpo_SpeChu    'M_科目変換設定有無(指定店舗指定中分類)

        'パラメータクエリ用
        Dim xParameterList
        Set xParameterList = New ParameterList

        '[M_発注ｺﾝﾄﾛｰﾙ]の情報を先行取得
        xSql = "SELECT [発注入力制限機能] FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        'SQL実行
        Select Case afSelectFirstData_CPT(xSql, xParameterList, xHacchuIsRestricted, "cfGetShokuzaiData(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_SUCCESS
            'OK
        Case Else
            'SQL_NG,SQL_DATA_NONE
            cfGetShokuzaiData = -99
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear

        '[M_科目変換設定]の有無情報を先行取得
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " (CASE WHEN EXISTS (SELECT * FROM M_科目変換設定 WITH (NOLOCK) WHERE 企業CD = ? AND 部門CD = ? AND 店舗CD = 0 AND 中分類CD = 0) THEN 1 ELSE 0 END) AS 全店舗全中分類"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_科目変換設定 WITH (NOLOCK) WHERE 企業CD = ? AND 部門CD = ? AND 店舗CD = 0 AND 中分類CD > 0) THEN 1 ELSE 0 END) AS 全店舗指定中分類"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_科目変換設定 WITH (NOLOCK) WHERE 企業CD = ? AND 部門CD = ? AND 店舗CD > 0 AND 中分類CD = 0) THEN 1 ELSE 0 END) AS 指定店舗全中分類"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_科目変換設定 WITH (NOLOCK) WHERE 企業CD = ? AND 部門CD = ? AND 店舗CD > 0 AND 中分類CD > 0) THEN 1 ELSE 0 END) AS 指定店舗指定中分類"
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "cfGetShokuzaiData(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_SUCCESS
            'OK
            xExistsKamokuConvert_AllTenpo_AllChu = (xTempTbl(0, 0) = 1) '全店舗全中分類
            xExistsKamokuConvert_AllTenpo_SpeChu = (xTempTbl(1, 0) = 1) '全店舗指定中分類
            xExistsKamokuConvert_SpeTenpo_AllChu = (xTempTbl(2, 0) = 1) '指定店舗全中分類
            xExistsKamokuConvert_SpeTenpo_SpeChu = (xTempTbl(3, 0) = 1) '指定店舗指定中分類
        Case Else
            'SQL_NG,SQL_DATA_NONE
            cfGetShokuzaiData = -99
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear


        '食材共通関数用
        Dim xObjArgument
        Set xObjArgument = New Argument_TenpoShiyoShokuzai
        xObjArgument.Select_KigyoItem = True
        xObjArgument.Select_ShiiresakiItem = True
        xObjArgument.Select_HaisoPatternCd = True
        xObjArgument.Select_BaikaItem = True
        xObjArgument.Select_HacchuAmountLimit = True
        If xObjArgument.IsUseTmpTable Then
            '新共通（中間テーブル利用する）の場合のみ、LOOP JOIN 追加の事前セット
        	xObjArgument.Hint_LoopJoinAdd = True
        Else
            '旧共通（中間テーブル利用しない）の場合のみ、店舗CDの事前セット
            xObjArgument.Condition_TenpoCd = vTenpoCD
        End If
        
        xSql = ""
        xSql = xSql & "SELECT TOP " & vMaxDisplayCount + 1
        xSql = xSql & "      TEMP_食材.企業食材CD "                                                     ' 0
        xSql = xSql & "    , CASE TEMP_食材.半製品区分 "
        xSql = xSql & "          WHEN 0 THEN TEMP_食材.業者食材CD "
        xSql = xSql & "          WHEN 1 THEN '' "
        xSql = xSql & "      END AS 業者食材CD "                                                        ' 1
        xSql = xSql & "    , TEMP_食材.企業食材名称 "                                                   ' 2
        xSql = xSql & "    , TEMP_食材.企業食材ｶﾅ名称 "                                                 ' 3
        xSql = xSql & "    , TEMP_食材.規格 "                                                           ' 4
        xSql = xSql & "    , CASE TEMP_食材.配送部門CD "
        xSql = xSql & "         WHEN 0 THEN TEMP_食材.発注入数"
        xSql = xSql & "         ELSE        TEMP_食材.本部入数"
        xSql = xSql & "      END AS 入数"                                                               ' 5
        xSql = xSql & "    , CASE TEMP_食材.半製品区分 "
        xSql = xSql & "         WHEN 0 THEN TEMP_食材.小数発注 "
        xSql = xSql & "         WHEN 1 THEN 1 "
        xSql = xSql & "      END AS 小数発注 "                                                      ' 6

        '発注単位JOIN判断
        If afIsJoin(vMeisaiHyojiKomoku,CON_JOIN_HATCHUTANI_ID) Then
            xSql = xSql & "    , (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              M_単位.単位名称  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            M_単位 WITH (NOLOCK)  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            M_単位.単位CD = CASE TEMP_食材.配送部門CD "
            xSql = xSql & "                                WHEN 0 THEN TEMP_食材.発注単位  "
            xSql = xSql & "                                ELSE        TEMP_食材.本部発注単位  "
            xSql = xSql & "                            END "
            xSql = xSql & "    ) AS 発注単位 "                                                          ' 7
        Else
            xSql = xSql & "    , '' AS 発注単位 "                                                       ' 7
        End If

        '単価単位JOIN判断
        If afIsJoin(vMeisaiHyojiKomoku,CON_JOIN_TANKATANI_ID) Then
            xSql = xSql & "    , (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              M_単位.単位名称  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            M_単位 WITH (NOLOCK)  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            M_単位.単位CD = CASE TEMP_食材.配送部門CD "
            xSql = xSql & "                                WHEN 0 THEN TEMP_食材.単価単位  "
            xSql = xSql & "                                ELSE        TEMP_食材.本部在庫単位  "
            xSql = xSql & "                            END "
            xSql = xSql & "    ) AS 単価単位 "                                                          ' 8
        Else
            xSql = xSql & "    , '' AS 単価単位 "                                                       ' 8
        End If
        xSql = xSql & "    , ISNULL(  "
        xSql = xSql & "        CASE TEMP_食材.半製品区分 "
        xSql = xSql & "            WHEN 0 THEN "
        xSql = xSql & "            ROUND(CASE TEMP_食材.配送部門CD  "
        xSql = xSql & "                    WHEN 0 THEN CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ  "
        xSql = xSql & "                        WHEN 1 THEN TEMP_食材.店舗売価  "
        xSql = xSql & "                        ELSE TEMP_食材.本部売価  "
        xSql = xSql & "                        END  "
        xSql = xSql & "                    ELSE CASE  "
        xSql = xSql & "                            WHEN ? < TEMP_食材.新振替単価開始日  "
        Call xParameterList.AddVarchar(vHatchuSoteibi,10)
        xSql = xSql & "                            THEN "
        xSql = xSql & "                                CASE TEMP_食材.振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ  "
        xSql = xSql & "                                                    WHEN 1 THEN TEMP_食材.店舗売価  "
        xSql = xSql & "                                                    ELSE TEMP_食材.本部売価  "
        xSql = xSql & "                                                END * (1 + TEMP_食材.振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ  "
        xSql = xSql & "                                                    WHEN 1 THEN TEMP_食材.店舗売価  "
        xSql = xSql & "                                                    ELSE TEMP_食材.本部売価  "
        xSql = xSql & "                                                END + TEMP_食材.振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                            ELSE  "
        xSql = xSql & "                                CASE TEMP_食材.新振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ  "
        xSql = xSql & "                                                    WHEN 1 THEN TEMP_食材.店舗売価  "
        xSql = xSql & "                                                    ELSE TEMP_食材.本部売価   "
        xSql = xSql & "                                                END * (1 + TEMP_食材.新振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ  "
        xSql = xSql & "                                                    WHEN 1 THEN TEMP_食材.店舗売価  "
        xSql = xSql & "                                                    ELSE TEMP_食材.本部売価   "
        xSql = xSql & "                                                END + TEMP_食材.新振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.新振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                         END  "
        xSql = xSql & "                END,2) * TEMP_食材.発注入数 "
        xSql = xSql & "            WHEN 1 THEN "
        xSql = xSql & "                ROUND(CASE WHEN ? < TEMP_食材.新半製品開始日 "
        Call xParameterList.AddVarchar(vHatchuSoteibi,10)
        xSql = xSql & "                     THEN "
        xSql = xSql & "                        CASE "
        xSql = xSql & "                            WHEN ? < TEMP_食材.新振替単価開始日  "
        Call xParameterList.AddVarchar(vHatchuSoteibi,10)
        xSql = xSql & "                            THEN "
        xSql = xSql & "                                CASE TEMP_食材.振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN TEMP_食材.半製品原価 * (1 + TEMP_食材.振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN TEMP_食材.半製品原価 + TEMP_食材.振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                            ELSE  "
        xSql = xSql & "                                CASE TEMP_食材.新振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN TEMP_食材.半製品原価 * (1 + TEMP_食材.新振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN TEMP_食材.半製品原価 + TEMP_食材.新振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.新振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                         END  "
        xSql = xSql & "                     ELSE "
        xSql = xSql & "                        CASE "
        xSql = xSql & "                            WHEN ? < TEMP_食材.新振替単価開始日  "
        Call xParameterList.AddVarchar(vHatchuSoteibi,10)
        xSql = xSql & "                            THEN "
        xSql = xSql & "                                CASE TEMP_食材.振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN TEMP_食材.新半製品原価 * (1 + TEMP_食材.振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN TEMP_食材.新半製品原価 + TEMP_食材.振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                            ELSE  "
        xSql = xSql & "                                CASE TEMP_食材.新振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN TEMP_食材.新半製品原価 * (1 + TEMP_食材.新振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN TEMP_食材.新半製品原価 + TEMP_食材.新振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.新振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                         END  "
        xSql = xSql & "                END,2) * TEMP_食材.本部入数 "
        xSql = xSql & "        END "
        xSql = xSql & "        , 0 "
        xSql = xSql & "    )                                                           AS 発注単価 "    ' 9    
        xSql = xSql & "    , ROUND(ISNULL(  "
        xSql = xSql & "        CASE TEMP_食材.半製品区分 "
        xSql = xSql & "            WHEN 0 THEN "
        xSql = xSql & "                CASE TEMP_食材.配送部門CD  "
        xSql = xSql & "                    WHEN 0 THEN CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ  "
        xSql = xSql & "                        WHEN 1 THEN TEMP_食材.店舗売価  "
        xSql = xSql & "                        ELSE TEMP_食材.本部売価  "
        xSql = xSql & "                        END  "
        xSql = xSql & "                    ELSE CASE  "
        xSql = xSql & "                            WHEN ? < TEMP_食材.新振替単価開始日  "
        Call xParameterList.AddVarchar(vHatchuSoteibi,10)
        xSql = xSql & "                            THEN "
        xSql = xSql & "                                CASE TEMP_食材.振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ  "
        xSql = xSql & "                                                    WHEN 1 THEN TEMP_食材.店舗売価  "
        xSql = xSql & "                                                    ELSE TEMP_食材.本部売価  "
        xSql = xSql & "                                                END * (1 + TEMP_食材.振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ  "
        xSql = xSql & "                                                    WHEN 1 THEN TEMP_食材.店舗売価  "
        xSql = xSql & "                                                    ELSE TEMP_食材.本部売価  "
        xSql = xSql & "                                                END + TEMP_食材.振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                            ELSE  "
        xSql = xSql & "                                CASE TEMP_食材.新振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ  "
        xSql = xSql & "                                                    WHEN 1 THEN TEMP_食材.店舗売価  "
        xSql = xSql & "                                                    ELSE TEMP_食材.本部売価   "
        xSql = xSql & "                                                END * (1 + TEMP_食材.新振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN CASE TEMP_食材.店舗単価適用ﾌﾗｸﾞ  "
        xSql = xSql & "                                                    WHEN 1 THEN TEMP_食材.店舗売価  "
        xSql = xSql & "                                                    ELSE TEMP_食材.本部売価   "
        xSql = xSql & "                                                END + TEMP_食材.新振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.新振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                         END  "
        xSql = xSql & "                END "
        xSql = xSql & "            WHEN 1 THEN "
        xSql = xSql & "                CASE WHEN ? < TEMP_食材.新半製品開始日 "
        Call xParameterList.AddVarchar(vHatchuSoteibi,10)
        xSql = xSql & "                     THEN "
        xSql = xSql & "                        CASE "
        xSql = xSql & "                            WHEN ? < TEMP_食材.新振替単価開始日  "
        Call xParameterList.AddVarchar(vHatchuSoteibi,10)
        xSql = xSql & "                            THEN "
        xSql = xSql & "                                CASE TEMP_食材.振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN TEMP_食材.半製品原価 * (1 + TEMP_食材.振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN TEMP_食材.半製品原価 + TEMP_食材.振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                            ELSE  "
        xSql = xSql & "                                CASE TEMP_食材.新振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN TEMP_食材.半製品原価 * (1 + TEMP_食材.新振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN TEMP_食材.半製品原価 + TEMP_食材.新振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.新振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                         END  "
        xSql = xSql & "                     ELSE "
        xSql = xSql & "                        CASE "
        xSql = xSql & "                            WHEN ? < TEMP_食材.新振替単価開始日  "
        Call xParameterList.AddVarchar(vHatchuSoteibi,10)
        xSql = xSql & "                            THEN "
        xSql = xSql & "                                CASE TEMP_食材.振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN TEMP_食材.新半製品原価 * (1 + TEMP_食材.振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN TEMP_食材.新半製品原価 + TEMP_食材.振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                            ELSE  "
        xSql = xSql & "                                CASE TEMP_食材.新振替単価適用区分  "
        xSql = xSql & "                                    WHEN 0 THEN TEMP_食材.新半製品原価 * (1 + TEMP_食材.新振替単価 * 0.01) "
        xSql = xSql & "                                    WHEN 1 THEN TEMP_食材.新半製品原価 + TEMP_食材.新振替単価 "
        xSql = xSql & "                                    WHEN 2 THEN TEMP_食材.新振替単価  "
        xSql = xSql & "                                END  "
        xSql = xSql & "                         END  "
        xSql = xSql & "                END "
        xSql = xSql & "        END "
        xSql = xSql & "        , 0 "
        xSql = xSql & "    ),2)                                                        AS 単価 "        '10
        xSql = xSql & "    , ISNULL(CONVERT(VARCHAR, TEMP_食材.仕入先CD), '999999999') AS 仕入先CD "    '11

        xSql = xSql & "    , CASE WHEN TEMP_食材.配送部門CD = ? "
        xSql = xSql & "            THEN 0 "
        xSql = xSql & "            ELSE TEMP_食材.配送部門CD "
        xSql = xSql & "      END AS 配送部門CD"                                                         '12
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                          '店舗CD

        'エラー表示で仕入先(配送部門)名を表示するため、MNT_発注表示項目.項目IDによる仕入先名称JOIN判断なし
        xSql = xSql & "    , CASE TEMP_食材.配送部門CD  "
        xSql = xSql & "        WHEN 0 THEN M_仕入先.仕入先略称  "
        xSql = xSql & "        ELSE TEMP_食材.配送部門名称  "
        xSql = xSql & "        END                                                     AS 仕入先名 "    '13

        xSql = xSql & "    , TEMP_食材.大分類CD "                                                       '14
        xSql = xSql & "    , M_大分類.大分類名称 "                                                      '15
        xSql = xSql & "    , "
        If xExistsKamokuConvert_SpeTenpo_SpeChu Then
            xSql = xSql & "ISNULL(M_科目変換設定_指定店舗指定中分類.変換後科目CD, "
        End If
        If xExistsKamokuConvert_SpeTenpo_AllChu Then
            xSql = xSql & "ISNULL(M_科目変換設定_指定店舗全中分類.変換後科目CD, "
        End If
        If xExistsKamokuConvert_AllTenpo_SpeChu Then
            xSql = xSql & "ISNULL(M_科目変換設定_全店舗指定中分類.変換後科目CD, "
        End If
        If xExistsKamokuConvert_AllTenpo_AllChu Then
            xSql = xSql & "ISNULL(M_科目変換設定_全店舗全中分類.変換後科目CD, "
        End If
        xSql = xSql & "M_大分類.科目CD"
        If xExistsKamokuConvert_AllTenpo_AllChu Then
            xSql = xSql & ")"
        End If
        If xExistsKamokuConvert_AllTenpo_SpeChu Then
            xSql = xSql & ")"
        End If
        If xExistsKamokuConvert_SpeTenpo_AllChu Then
            xSql = xSql & ")"
        End If
        If xExistsKamokuConvert_SpeTenpo_SpeChu Then
            xSql = xSql & ")"
        End If
        xSql = xSql & "    AS 科目CD "                                                                  '16
        xSql = xSql & "    , TEMP_食材.中分類CD "                                                       '17

        '中分類名称JOIN判断
        If afIsJoin(vMeisaiHyojiKomoku,CON_JOIN_CHUBUNRUI_ID) Then
            xSql = xSql & "    , M_中分類.中分類名称 "                                                  '18
        Else
            xSql = xSql & "    , '' AS 中分類名称 "                                                     '18
        End If
        If CLng(vHatchuBunruiCD) = 0 Or CLng(vHatchuBunruiCD) = 99998 Or CLng(vHatchuBunruiCD) = 99999 Then
            '発注分類(選択無し)
            xSql = xSql & "    , 0 AS 発注分類CD"                                                       '19
            xSql = xSql & "    , 0 AS 優先順位"                                                         '20
            xSql = xSql & "    , '' AS 食材表示指定色 "                                                 '21
        ElseIf CInt(vHatchuBunrui_TempoGyotaiKubun) = CON_HATCHUBUNRUI_TENPO Then
            '発注分類(店舗発注分類)
            xSql = xSql & "    , M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"                                                 '19
            xSql = xSql & "    , ISNULL(M_ｵｰﾀﾞﾌﾞｯｸ.優先順位,0)     AS 優先順位 "                        '20
            xSql = xSql & "    , ISNULL(MNT_OB色設定.色ｺｰﾄﾞ,'')    AS 食材表示指定色 "                  '21
        ElseIf CInt(vHatchuBunrui_TempoGyotaiKubun) = CON_HATCHUBUNRUI_GYOTAI Then
            '発注分類(業態発注分類)
            xSql = xSql & "    , M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"                                             '19
            xSql = xSql & "    , ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位,0) AS 優先順位 "                        '20
            xSql = xSql & "    , ISNULL(MNT_OB色設定.色ｺｰﾄﾞ,'')    AS 食材表示指定色 "                  '21
        End If
        xSql = xSql & "    , TEMP_食材.配送ﾊﾟﾀｰﾝCD "                                                    '22
        xSql = xSql & "    , TEMP_食材.配送ﾊﾟﾀｰﾝ名称 "                                                  '23
        xSql = xSql & "    , CASE  "
        xSql = xSql & "        WHEN TEMP_食材.開始日 < TEMP_食材.取扱開始日  "
        xSql = xSql & "        THEN TEMP_食材.取扱開始日  "
        xSql = xSql & "        ELSE TEMP_食材.開始日  "
        xSql = xSql & "        END                                                     AS 開始日 "      '24
        xSql = xSql & "    , CASE  "
        xSql = xSql & "        WHEN TEMP_食材.終了日 <= TEMP_食材.取扱終了日 OR ISDATE(TEMP_食材.取扱終了日) = 0 OR TEMP_食材.取扱終了日 > '2099/12/31'"
        xSql = xSql & "        THEN TEMP_食材.終了日  "
        xSql = xSql & "        ELSE CONVERT(VARCHAR,DATEADD(DAY, 1, TEMP_食材.取扱終了日),111) "
        xSql = xSql & "        END                                                     AS 終了日 "      '25

        '単価計算用
        xSql = xSql & "    , TEMP_食材.半製品区分 "
        xSql = xSql & "    , TEMP_食材.店舗単価適用ﾌﾗｸﾞ "
        xSql = xSql & "    , ISNULL(TEMP_食材.店舗売価,0) "
        xSql = xSql & "    , ISNULL(TEMP_食材.本部売価,0) "
        xSql = xSql & "    , TEMP_食材.新振替単価開始日 "                                               '30
        xSql = xSql & "    , TEMP_食材.振替単価適用区分 "
        xSql = xSql & "    , TEMP_食材.振替単価 "
        xSql = xSql & "    , TEMP_食材.新振替単価適用区分 "
        xSql = xSql & "    , TEMP_食材.新振替単価 "
        xSql = xSql & "    , TEMP_食材.新半製品開始日 "                                                 '35
        xSql = xSql & "    , TEMP_食材.半製品原価 "
        xSql = xSql & "    , ISNULL(TEMP_食材.新半製品原価,0) "
        xSql = xSql & "    , TEMP_食材.発注量制限数 "
        xSql = xSql & "    , TEMP_食材.週間発注量制限数 "

        xSql = xSql & "FROM "
        If xObjArgument.IsUseTmpTable Then
            '新共通（中間テーブル利用する）
            xSql = xSql &       "(" & cfGetSubQuery_TenpoShiyoShokuzai(Session("Wk_ComCd"), vTenpoCD, xObjArgument) & ") AS TEMP_食材 "
        Else
            '旧共通（中間テーブル利用しない）
            xSql = xSql &       "(" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TEMP_食材 "
        End If
        

        If CLng(vHatchuBunruiCD) = 0 Or CLng(vHatchuBunruiCD) = 99998 Or CLng(vHatchuBunruiCD) = 99999 Then
            '発注分類(選択無し)
        ElseIf CInt(vHatchuBunrui_TempoGyotaiKubun) = CON_HATCHUBUNRUI_TENPO Then
            '発注分類(店舗発注分類)
            xSql = xSql & "    INNER JOIN M_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
            xSql = xSql & "        ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = TEMP_食材.企業CD "
            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = TEMP_食材.店舗CD "
            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = TEMP_食材.企業食材CD "
            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
            Call xParameterList.AddNumeric(vHatchuBunruiCD, 4, 0)                      '発注分類CD
            xSql = xSql & "    LEFT JOIN MNT_OB色設定 WITH (NOLOCK) "
            xSql = xSql & "        ON MNT_OB色設定.色ID = M_ｵｰﾀﾞﾌﾞｯｸ.表示色 "
        ElseIf CInt(vHatchuBunrui_TempoGyotaiKubun) = CON_HATCHUBUNRUI_GYOTAI Then
            '発注分類(業態発注分類)
            xSql = xSql & "    INNER JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ  "
            xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = TEMP_食材.企業CD  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = (  "
            xSql = xSql & "            SELECT "
            xSql = xSql & "                  M_店舗.業態CD  "
            xSql = xSql & "            FROM "
            xSql = xSql & "                M_店舗 WITH (NOLOCK)  "
            xSql = xSql & "            WHERE "
            xSql = xSql & "                M_店舗.企業CD = TEMP_食材.企業CD  "
            xSql = xSql & "                AND M_店舗.店舗CD = TEMP_食材.店舗CD "
            xSql = xSql & "        )  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = TEMP_食材.企業食材CD  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
            Call xParameterList.AddNumeric(vHatchuBunruiCD, 4, 0)                      '発注分類CD
            xSql = xSql & "    LEFT JOIN MNT_OB色設定 WITH (NOLOCK) "
            xSql = xSql & "        ON MNT_OB色設定.色ID = M_業態ｵｰﾀﾞﾌﾞｯｸ.表示色 "
        End If

        'エラー表示で仕入先(配送部門)名を表示するため、MNT_発注表示項目.項目IDによる仕入先名称JOIN判断なし
        xSql = xSql & "    LEFT JOIN M_仕入先 WITH (NOLOCK) "
        xSql = xSql & "        ON M_仕入先.仕入先CD = TEMP_食材.仕入先CD "

        xSql = xSql & "    LEFT JOIN M_大分類 WITH (NOLOCK) "
        xSql = xSql & "        ON M_大分類.企業CD = TEMP_食材.企業CD "
        xSql = xSql & "        AND M_大分類.大分類CD = TEMP_食材.大分類CD "

        If xExistsKamokuConvert_AllTenpo_AllChu Then
            xSql = xSql & "    LEFT JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              *  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            M_科目変換設定 WITH (NOLOCK)  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            部門CD = ? "
            xSql = xSql & "            AND 店舗CD = 0  "
            xSql = xSql & "            AND 中分類CD = 0 "
            xSql = xSql & "    ) M_科目変換設定_全店舗全中分類  "
            xSql = xSql & "        ON TEMP_食材.企業CD = M_科目変換設定_全店舗全中分類.企業CD  "
            xSql = xSql & "        AND TEMP_食材.大分類CD = M_科目変換設定_全店舗全中分類.大分類CD  "
            Call xParameterList.AddNumeric(vBumonCD, 4, 0)                                          '部門CD
        End If

        If xExistsKamokuConvert_AllTenpo_SpeChu Then
            xSql = xSql & "    LEFT JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              *  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            M_科目変換設定 WITH (NOLOCK)  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            部門CD = ? "
            xSql = xSql & "            AND 店舗CD = 0 "
            xSql = xSql & "    ) M_科目変換設定_全店舗指定中分類  "
            xSql = xSql & "        ON TEMP_食材.企業CD = M_科目変換設定_全店舗指定中分類.企業CD  "
            xSql = xSql & "        AND TEMP_食材.大分類CD = M_科目変換設定_全店舗指定中分類.大分類CD  "
            xSql = xSql & "        AND TEMP_食材.中分類CD = M_科目変換設定_全店舗指定中分類.中分類CD  "
            Call xParameterList.AddNumeric(vBumonCD, 4, 0)                                          '部門CD
        End If

        If xExistsKamokuConvert_SpeTenpo_AllChu Then
            xSql = xSql & "    LEFT JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              *  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            M_科目変換設定 WITH (NOLOCK)  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            部門CD = ? "
            xSql = xSql & "            AND 中分類CD = 0 "
            xSql = xSql & "    ) M_科目変換設定_指定店舗全中分類  "
            xSql = xSql & "        ON TEMP_食材.企業CD = M_科目変換設定_指定店舗全中分類.企業CD  "
            xSql = xSql & "        AND TEMP_食材.大分類CD = M_科目変換設定_指定店舗全中分類.大分類CD  "
            xSql = xSql & "        AND TEMP_食材.店舗CD = M_科目変換設定_指定店舗全中分類.店舗CD  "
            Call xParameterList.AddNumeric(vBumonCD, 4, 0)                                          '部門CD
        End If

        If xExistsKamokuConvert_SpeTenpo_SpeChu Then
            xSql = xSql & "    LEFT JOIN (SELECT * FROM M_科目変換設定 WITH (NOLOCK) WHERE 部門CD = ?) M_科目変換設定_指定店舗指定中分類  "
            xSql = xSql & "        ON TEMP_食材.企業CD = M_科目変換設定_指定店舗指定中分類.企業CD  "
            xSql = xSql & "        AND TEMP_食材.大分類CD = M_科目変換設定_指定店舗指定中分類.大分類CD  "
            xSql = xSql & "        AND TEMP_食材.店舗CD = M_科目変換設定_指定店舗指定中分類.店舗CD  "
            xSql = xSql & "        AND TEMP_食材.中分類CD = M_科目変換設定_指定店舗指定中分類.中分類CD "
            Call xParameterList.AddNumeric(vBumonCD, 4, 0)                                          '部門CD
        End If

        '中分類名称JOIN判断
        If afIsJoin(vMeisaiHyojiKomoku,CON_JOIN_CHUBUNRUI_ID) Then
            xSql = xSql & "    LEFT JOIN M_中分類 WITH (NOLOCK) "
            xSql = xSql & "        ON M_中分類.企業CD = TEMP_食材.企業CD "
            xSql = xSql & "        AND M_中分類.大分類CD = TEMP_食材.大分類CD "
            xSql = xSql & "        AND M_中分類.中分類CD = TEMP_食材.中分類CD "
        End If

        xSql = xSql & "WHERE "
        xSql = xSql & "    TEMP_食材.企業CD = ? "
        xSql = xSql & "    AND TEMP_食材.店舗CD = ? "
        xSql = xSql & "    AND (TEMP_食材.半製品区分 = 0 OR (TEMP_食材.半製品区分 = 1 AND (TEMP_食材.配送部門CD <> 0 OR TEMP_食材.配送区分 <> 0 ))) "
        xSql = xSql & "    AND TEMP_食材.終了日 > ? "
        xSql = xSql & "    AND TEMP_食材.取扱終了日 >= ? "
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                               '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                                          '店舗CD
        Call xParameterList.AddVarchar(vHatchuSoteibi,10)
        Call xParameterList.AddVarchar(vHatchuSoteibi,10)
        '※[M_大分類]が削除された場合、締処理時に科目CDが取得できなくなるので[M_大分類]が存在する食材のみ取得する
        xSql = xSql & "    AND ISNULL(M_大分類.大分類CD,0) <> 0 "
        '※▼週間発注入力(thf110)にて、取扱開始日と新単価開始日が同じ食材を検索した際に
        '    [WH_週間発注入力2014]のPKEY違反が起こるので
        '　　開始日と終了日が同じ日になる食材を取得しないことで、
        '    取扱開始日と新単価開始日が同じ食材が1レコードしか取得されないようにする。
        xSql = xSql & "    AND CASE "
        xSql = xSql & "      WHEN TEMP_食材.開始日 < TEMP_食材.取扱開始日 "
        xSql = xSql & "      THEN TEMP_食材.取扱開始日 "
        xSql = xSql & "      ELSE TEMP_食材.開始日 "
        xSql = xSql & "      END <> CASE "
        xSql = xSql & "      WHEN TEMP_食材.終了日 <= TEMP_食材.取扱終了日 OR ISDATE(TEMP_食材.取扱終了日) = 0 OR TEMP_食材.取扱終了日 > '2099/12/31'"
        xSql = xSql & "      THEN TEMP_食材.終了日 "
        xSql = xSql & "      ELSE CONVERT(VARCHAR, DATEADD(DAY, 1, TEMP_食材.取扱終了日), 111) "
        xSql = xSql & "      END"
        

        '発注分類(ｵｰﾀﾞｰﾌﾞｯｸに未登録の食材を抽出Orｵｰﾀﾞｰﾌﾞｯｸに登録済みの全食材を抽出)
        If CLng(vHatchuBunruiCD) = 99998 Or CLng(vHatchuBunruiCD) = 99999 Then
            xSql = xSql & "    AND "
            If vHatchuBunruiCD = 99998 Then
                'ｵｰﾀﾞｰﾌﾞｯｸに登録済みの全食材を抽出
                xSql = xSql & "    NOT "
            End If
            xSql = xSql & "    EXISTS (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              *  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            M_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = TEMP_食材.企業CD  "
            xSql = xSql & "            AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = TEMP_食材.店舗CD  "
            xSql = xSql & "            AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = TEMP_食材.企業食材CD  "
            xSql = xSql & "        UNION ALL "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              *  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = TEMP_食材.企業CD  "
            xSql = xSql & "            AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = (  "
            xSql = xSql & "                SELECT "
            xSql = xSql & "                      M_店舗.業態CD  "
            xSql = xSql & "                FROM "
            xSql = xSql & "                    M_店舗 WITH (NOLOCK)  "
            xSql = xSql & "                WHERE "
            xSql = xSql & "                    M_店舗.企業CD = TEMP_食材.企業CD  "
            xSql = xSql & "                    AND M_店舗.店舗CD = TEMP_食材.店舗CD "
            xSql = xSql & "            )  "
            xSql = xSql & "            AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = TEMP_食材.企業食材CD "
            xSql = xSql & "    ) "
        End If

        '仕入先CD
        If vShiiresakiCD <> 0 And vHaisoBumonCD = 0 Then
            xSql = xSql & "    AND TEMP_食材.仕入先CD = ? "
            Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)                                  '仕入先CD
            xSql = xSql & "    AND TEMP_食材.発注配送部門CD IN (0, ?) "
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                                       '店舗CD
        End If

        '配送部門CD
        If vHaisoBumonCD <> 0 Then
            xSql = xSql & "    AND TEMP_食材.配送部門CD = ? "
            Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)                                 '配送部門CD
        End If

        '配送パターンCD
        If vHaisoPatternCD <> "" Then
            xSql = xSql & "    AND TEMP_食材.配送パターンCD = ? "
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)                               '配送パターンCD
        End If

        '大分類CD
        If vDaiBunruiCD <> 0 Then
            xSql = xSql & "    AND TEMP_食材.大分類CD = ? "
            Call xParameterList.AddNumeric(vDaiBunruiCD, 4, 0)                                  '大分類CD
        End If

        '中分類CD
        If vChubunruiCD <> 0 Then
            xSql = xSql & "    AND TEMP_食材.中分類CD = ? "
            Call xParameterList.AddNumeric(vChubunruiCD, 4, 0)                                  '中分類CD
        End If

        '企業食材CD
        Select Case CInt(vShokuzaiCD_ShiteiKubun)
        Case 0  '値指定
            If vKigyoShokuzaiCD_From <> "" Then
                xSql = xSql & "    AND TEMP_食材.企業食材CD = ? "
                Call xParameterList.AddVarchar(vKigyoShokuzaiCD_From,13)                        '企業食材CD_From
            End If
        Case 1  '複数指定
            If vKigyoShokuzaiCD_Multi <> "" Then
                Dim xIdx
                Dim xKigyoShokuzaiCD
                xKigyoShokuzaiCD = Split(vKigyoShokuzaiCD_Multi,",")
                xSql = xSql & "    AND TEMP_食材.企業食材CD IN ("
                For xIdx = 0 To Ubound(xKigyoShokuzaiCD)
                    If xIdx > 0 Then
                        xSql = xSql & "    , "
                    End If
                    xSql = xSql & "    ? "
                    Call xParameterList.AddVarchar(xKigyoShokuzaiCD(xIdx),13)                   '企業食材CD_Multi
                Next
                xSql = xSql & "    ) "
            End If
        Case 2  '前方一致
            If vKigyoShokuzaiCD_From <> "" Then
                xSql = xSql & "    AND TEMP_食材.企業食材CD LIKE ? "
                Call xParameterList.AddVarchar(vKigyoShokuzaiCD_From & "%",14)                  '企業食材CD_From
            End If
        Case 3  '範囲指定
            If vKigyoShokuzaiCD_From <> "" And vKigyoShokuzaiCD_To = "" Then
                'Fromのみ指定の場合
                xSql = xSql & "    AND TEMP_食材.企業食材CD >= ? "
                Call xParameterList.AddVarchar(vKigyoShokuzaiCD_From ,13)                       '企業食材CD_From
            ElseIf vKigyoShokuzaiCD_From = "" And vKigyoShokuzaiCD_To <> "" Then
                'Toのみ指定の場合
                xSql = xSql & "    AND TEMP_食材.企業食材CD <= ? "
                Call xParameterList.AddVarchar(vKigyoShokuzaiCD_To   ,13)                       '企業食材CD_To
            ElseIf vKigyoShokuzaiCD_From <> "" And vKigyoShokuzaiCD_To <> "" Then
                'From,To指定の場合
                xSql = xSql & "    AND TEMP_食材.企業食材CD BETWEEN ? AND ? "
                Call xParameterList.AddVarchar(vKigyoShokuzaiCD_From ,13)                       '企業食材CD_From
                Call xParameterList.AddVarchar(vKigyoShokuzaiCD_To   ,13)                       '企業食材CD_To
            End If
        End Select

        '食材名称
        If vShokuzaiMeisho <> "" Then
            xSql = xSql & "    AND (TEMP_食材.企業食材名称 LIKE ? OR TEMP_食材.企業食材ｶﾅ名称 LIKE ? ) "
            Call xParameterList.AddVarchar("%" & vShokuzaiMeisho & "%", 52)                     '企業食材名称
            Call xParameterList.AddVarchar("%" & cfConvertToHanKana(vShokuzaiMeisho) & "%", 52) '企業食材名称(ひらがな・カタカナを半角カタカナに変換)
        End If
        If IsEnteredSearch Then
            xSql = xSql & "    AND EXISTS ( "
            xSql = xSql & "     SELECT * FROM H_発注F WITH(NOLOCK) "
            xSql = xSql & "         WHERE H_発注F.企業CD = ?"
            xSql = xSql & "         AND  H_発注F.店舗CD = ?"
            xSql = xSql & "         AND  H_発注F.部門CD = ?"
            xSql = xSql & "         AND  H_発注F.納品日 BETWEEN ? AND ? "
            xSql = xSql & "         AND  H_発注F.企業食材CD = TEMP_食材.企業食材CD"
            xSql = xSql & "         AND  H_発注F.発注数量 > 0 "
            xSql = xSql & "    ) "
            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                               '企業CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                                          '店舗CD
            Call xParameterList.AddNumeric(vBumonCD, 4, 0)                                          '部門CD
            Call xParameterList.AddVarchar(vHatchuSoteibi,10)                                       '基点日
            Call xParameterList.AddVarchar(cfFormatDateYMD(Dateadd("d",6,vHatchuSoteibi)),10)       '基点日+6日
            
        End If
		xParameterList.CommandTimeout = 150
        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rArrShokuzaiData, "cfGetShokuzaiData(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetShokuzaiData = -99
        Case SQL_DATA_NONE,SQL_SUCCESS
            cfGetShokuzaiData = xTempCnt
            '※取得件数 > 引数．表示件数 の場合、ログに出力する
            If xTempCnt > CLng(vMaxDisplayCount) Then
                Call csOutputSqlLog_Param(0, "最大表示件数：" & vMaxDisplayCount, "cfGetShokuzaiData(vbs_order_cpt.asp)", xSql, xParameterList, "Error", ProgramID & "_over", True)
            End If
        End Select

        Set xParameterList = Nothing
    End Function

    '************************************************************************
    '*  関数名      : afIsJoin
    '*  機能概要    : JOIN要否
    '*  引数        : vMeisaiHyojiKomoku：明細表示項目の配列(1列目に項目ID)
    '*              : vIdCsv            ：項目IDをカンマ区切り
    '*  戻り値      : True ：JOIN必要
    '*              : False：JOIN不要
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Private Function afIsJoin(ByVal vMeisaiHyojiKomoku(),ByVal vIdCsv)
        Dim xIdx_Source
        Dim xIdx_Target
        Dim xTempArray

        xTempArray = Split(vIdCsv,",")

        For xIdx_Source = 0 To Ubound(vMeisaiHyojiKomoku,2)
            For xIdx_Target = 0 To Ubound(xTempArray)
                If CInt(vMeisaiHyojiKomoku(0,xIdx_Source)) = CInt(xTempArray(xIdx_Target)) Then
                    afIsJoin = True
                    Exit Function
                End If
            Next
        Next
        afIsJoin = False
    End Function
    '************************************************************************
    '*  関数名      : cfCheckShiiresakiHaisoPossible
    '*  機能概要    : 指定の仕入先配送パターンが指定納品日で配送可能かチェックする
    '*  引数        : vCreateDateTime           ：作成日時
    '*              : vCreateDateTime_THF100    ：発注状況一覧作成日時
    '*              : vKigyoCD                  ：企業CD
    '*              : vTenpoCD                  ：店舗CD
    '*              : vBumonCD                  ：部門CD
    '*              : vShiiresakiCD             ：仕入先CD
    '*              : vShiiresakiMeisho         ：仕入先名
    '*              : vEigyoshoCD               ：営業所CD
    '*              : vHaisoPatternCD           ：配送ﾊﾟﾀｰﾝCD
    '*              : vHaisoPatternEigyoshoCD   ：配送ﾊﾟﾀｰﾝ営業所CD
    '*              : vHaisoPatternTenpoCD      ：配送ﾊﾟﾀｰﾝ店舗CD
    '*              : vShukuSaijitsuKyugyoSettei：祝祭日休業設定
    '*              : vNohimbiForCheck          ：ﾁｪｯｸ用納品日
    '*              : vHatchubi                 ：発注日
    '*              : vSeniMotoID               ：遷移元画面ID
    '*              : rHaisoPatternArray        ：配送ﾊﾟﾀｰﾝ（配列）
    '*  戻り値      : -99：処理エラー
    '*              :   0：配送不可
    '*              :   1：配送可能
    '*  備考        : cfCheckShiiresakiHaisoPossible_HacchuDateTimeの第17引数rHacchuDateTime省略版
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '*              : Rev 16.9.1   週間発注の確定入力納品日判断修正対応 by 森川
    '************************************************************************
    Public Function cfCheckShiiresakiHaisoPossible(ByVal vCreateDateTime _
                                                  ,ByVal vCreateDateTime_THF100 _
                                                  ,ByVal vKigyoCD _
                                                  ,ByVal vTenpoCD _
                                                  ,ByVal vBumonCD _
                                                  ,ByVal vShiiresakiCD _
                                                  ,ByVal vShiiresakiMeisho _
                                                  ,ByVal vEigyoshoCD _
                                                  ,ByVal vHaisoPatternCD _
                                                  ,ByVal vHaisoPatternEigyoshoCD _
                                                  ,ByVal vHaisoPatternTenpoCD _
                                                  ,ByVal vShukuSaijitsuKyugyoSettei _
                                                  ,ByVal vNohimbiForCheck _
                                                  ,ByVal vHatchubi _
                                                  ,ByVal vSeniMotoID _
                                                  ,ByRef rHaisoPatternArray())
        Dim xDummy  '不要引数用

        cfCheckShiiresakiHaisoPossible = cfCheckShiiresakiHaisoPossible_HacchuDateTime(vCreateDateTime _
                                                                                      ,vCreateDateTime_THF100 _
                                                                                      ,vKigyoCD _
                                                                                      ,vTenpoCD _
                                                                                      ,vBumonCD _
                                                                                      ,vShiiresakiCD _
                                                                                      ,vShiiresakiMeisho _
                                                                                      ,vEigyoshoCD _
                                                                                      ,vHaisoPatternCD _
                                                                                      ,vHaisoPatternEigyoshoCD _
                                                                                      ,vHaisoPatternTenpoCD _
                                                                                      ,vShukuSaijitsuKyugyoSettei _
                                                                                      ,vNohimbiForCheck _
                                                                                      ,vHatchubi _
                                                                                      ,vSeniMotoID _
                                                                                      ,rHaisoPatternArray _
                                                                                      ,xDummy)

    End Function

    '************************************************************************
    '*  関数名      : cfCheckShiiresakiHaisoPossible_HacchuDateTime
    '*  機能概要    : 指定の仕入先配送パターンが指定納品日で配送可能かチェックする
    '*  引数        : vCreateDateTime           ：作成日時
    '*              : vCreateDateTime_THF100    ：発注状況一覧作成日時
    '*              : vKigyoCD                  ：企業CD
    '*              : vTenpoCD                  ：店舗CD
    '*              : vBumonCD                  ：部門CD
    '*              : vShiiresakiCD             ：仕入先CD
    '*              : vShiiresakiMeisho         ：仕入先名
    '*              : vEigyoshoCD               ：営業所CD
    '*              : vHaisoPatternCD           ：配送ﾊﾟﾀｰﾝCD
    '*              : vHaisoPatternEigyoshoCD   ：配送ﾊﾟﾀｰﾝ営業所CD
    '*              : vHaisoPatternTenpoCD      ：配送ﾊﾟﾀｰﾝ店舗CD
    '*              : vShukuSaijitsuKyugyoSettei：祝祭日休業設定
    '*              : vNohimbiForCheck          ：ﾁｪｯｸ用納品日
    '*              : vHatchubi                 ：発注日
    '*              : vSeniMotoID               ：遷移元画面ID
    '*              : rHaisoPatternArray        ：配送ﾊﾟﾀｰﾝ（配列）
    '*              : rHacchuDateTime           ：最終発注日締時間(※戻り値が1：配送可能の場合に有効)
    '*  戻り値      : -99：処理エラー
    '*              :   0：配送不可
    '*              :   1：配送可能
    '*  備考        :
    '*  更新履歴    : Rev 16.9.1  新規作成（週間発注の確定入力納品日判断修正対応） by 森川
    '*             : Rev 21.8.11   No.253 SESSIONID削除 AspitID追加 by 横尾  
    '************************************************************************
    Public Function cfCheckShiiresakiHaisoPossible_HacchuDateTime(ByVal vCreateDateTime _
                                                                 ,ByVal vCreateDateTime_THF100 _
                                                                 ,ByVal vKigyoCD _
                                                                 ,ByVal vTenpoCD _
                                                                 ,ByVal vBumonCD _
                                                                 ,ByVal vShiiresakiCD _
                                                                 ,ByVal vShiiresakiMeisho _
                                                                 ,ByVal vEigyoshoCD _
                                                                 ,ByVal vHaisoPatternCD _
                                                                 ,ByVal vHaisoPatternEigyoshoCD _
                                                                 ,ByVal vHaisoPatternTenpoCD _
                                                                 ,ByVal vShukuSaijitsuKyugyoSettei _
                                                                 ,ByVal vNohimbiForCheck _
                                                                 ,ByVal vHatchubi _
                                                                 ,ByVal vSeniMotoID _
                                                                 ,ByRef rHaisoPatternArray() _
                                                                 ,ByRef rHacchuDateTime)
        Dim xDiff
        Dim xSql
        Dim xParameterList
        Dim xResult               '関数戻り値
        Dim xDummy                '不要引数用
        Dim xHatchubiKirikaeJikan '発注日切替時間

        If vSeniMotoID = "THF100_Input" Then
            '＠引数．遷移元画面ID = "THF100_Input" の場合、直近納品日かチェックする。
            xDiff = Datediff("d",vHatchubi,vNohimbiForCheck)

            Set xParameterList = New ParameterList
            xSql = ""
            xSql = xSql & " SELECT "
            If xDiff = 0 Then
                xSql = xSql & "      W.当日納品日"
            Else
                xSql = xSql & "      W.納品日" & xDiff
            End If
            xSql = xSql & " FROM "
            xSql = xSql & "    WH_発注状況一覧2014 AS W  "
            xSql = xSql & " WHERE "
            xSql = xSql & "    W.作成日時 = ? "
            xSql = xSql & "    AND W.AspitID = ? "
            xSql = xSql & "    AND W.仕入先CD = ? "
            xSql = xSql & "    AND W.配送ﾊﾟﾀｰﾝCD = ? "
            xSql = xSql & "    AND W.発注日 = ? "
            xSql = xSql & "    AND W.配送部門CD = 0 "

            Call xParameterList.AddVarchar(vCreateDateTime_THF100, 19)  '発注状況一覧作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
            Call xParameterList.AddNumeric(vShiiresakiCD, 9, 0)         '仕入先CD
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
            Call xParameterList.AddVarchar(vHatchubi, 10)               '発注日

            Select Case afSelectFirstData_CPT(xSql, xParameterList,xResult, "cfCheckShiiresakiHaisoPossible_HacchuDateTime(vbs_order_cpt.asp)", ProgramID, DebugFlag)
            Case SQL_NG,SQL_DATA_NONE
                cfCheckShiiresakiHaisoPossible_HacchuDateTime = -99
                Set xParameterList = Nothing
                Exit Function
            Case SQL_SUCCESS
                Set xParameterList = Nothing
                If Not (xResult = "To" Or xResult = "RTo") Then
                    '‐取得値 = "To"(指定発注日での納品日）　OR  = "Rto"(臨時配送設定での納品日） 以外の場合、＠戻り値 = 0 を返して処理終了
                    cfCheckShiiresakiHaisoPossible_HacchuDateTime = 0
                    Exit Function
                End If
            End Select
        End If

        '指定納品日の最終発注日締時間を取得する
        xResult = cfGetShiiresakiHacchuDateTime(vKigyoCD _
                                                ,vTenpoCD _
                                                ,vShiiresakiCD _
                                                ,vEigyoshoCD _
                                                ,vHaisoPatternCD _
                                                ,vHaisoPatternEigyoshoCD _
                                                ,vHaisoPatternTenpoCD _
                                                ,vShukuSaijitsuKyugyoSettei _
                                                ,vNohimbiForCheck _
                                                ,xDummy _
                                                ,xDummy)

        Select Case CStr(xResult)
        Case "-99"      '処理エラー
            cfCheckShiiresakiHaisoPossible_HacchuDateTime = -99
        Case "99:99"    '配送不可
            cfCheckShiiresakiHaisoPossible_HacchuDateTime = 0
        Case Else
            '最終発注日締時間をセット
            rHacchuDateTime = xResult
            xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
            Select Case afSelectFirstData_CPT(xSql, Nothing,xHatchubiKirikaeJikan, "cfCheckShiiresakiHaisoPossible(vbs_order_cpt.asp)", ProgramID, DebugFlag)
            Case SQL_NG,SQL_DATA_NONE
                cfCheckShiiresakiHaisoPossible_HacchuDateTime = -99
                Exit Function
            Case SQL_SUCCESS
                If xHatchubiKirikaeJikan >= Right(xResult,5) Then
                    '取得値．発注日切替時間 >= ＠戻り値．時刻部分 の場合

                    '取得した発注締時間の発注日が発注想定日未満の場合は配送不可
                    If  Format(xResult,"yyyy/mm/dd") < vHatchubi Then
                        '配送不可
                        cfCheckShiiresakiHaisoPossible_HacchuDateTime = 0
                        Exit Function
                    End If

                    '取得した発注締時間+1日がシステム日時以下の場合は配送不可
                    If  Format(DateAdd("d",1,xResult),"yyyy/mm/dd") & " " & Format(xResult,"hh:nn") <= Format(cfSetDatetime(),"yyyy/mm/dd") & " " & Format(cfSetDatetime(),"hh:nn") Then
                        '配送不可
                        cfCheckShiiresakiHaisoPossible_HacchuDateTime = 0
                        Exit Function
                    End If
                Else
                    '取得した発注締時間の発注日が発注想定日未満の場合は配送不可
                    If  Format(xResult,"yyyy/mm/dd") < vHatchubi Then
                        '配送不可
                        cfCheckShiiresakiHaisoPossible_HacchuDateTime = 0
                        Exit Function
                    End If

                    '取得した発注締時間がシステム日時以下の場合は配送不可
                    If  xResult <= Format(cfSetDatetime(),"yyyy/mm/dd") & " " & Format(cfSetDatetime(),"hh:nn") Then
                        '配送不可
                        cfCheckShiiresakiHaisoPossible_HacchuDateTime = 0
                        Exit Function
                    End If
                End If
            End Select

            '配送可能
            If IsArray(rHaisoPatternArray) Then
                Redim Preserve rHaisoPatternArray(10,Ubound(rHaisoPatternArray,2)+1)
            Else
                Redim rHaisoPatternArray(10,0)
            End If
            rHaisoPatternArray( 0,Ubound(rHaisoPatternArray,2)) = vShiiresakiCD              '仕入先CD
            rHaisoPatternArray( 1,Ubound(rHaisoPatternArray,2)) = vShiiresakiMeisho          '仕入先名称
            rHaisoPatternArray( 2,Ubound(rHaisoPatternArray,2)) = vEigyoshoCD                '営業所CD
            rHaisoPatternArray( 3,Ubound(rHaisoPatternArray,2)) = vHaisoPatternCD            '配送ﾊﾟﾀｰﾝCD
            rHaisoPatternArray( 4,Ubound(rHaisoPatternArray,2)) = vHaisoPatternEigyoshoCD    '配送ﾊﾟﾀｰﾝ営業所CD
            rHaisoPatternArray( 5,Ubound(rHaisoPatternArray,2)) = vHaisoPatternTenpoCD       '配送ﾊﾟﾀｰﾝ店舗CD
            rHaisoPatternArray( 6,Ubound(rHaisoPatternArray,2)) = vNohimbiForCheck           '納品日
            rHaisoPatternArray( 7,Ubound(rHaisoPatternArray,2)) = cfGetHatchuSoteibi()       '発注日
            rHaisoPatternArray( 8,Ubound(rHaisoPatternArray,2)) = 0                          '配送部門CD
            rHaisoPatternArray( 9,Ubound(rHaisoPatternArray,2)) = 0                          '配送区分(0:仕入先、1:配送部門)
            rHaisoPatternArray(10,Ubound(rHaisoPatternArray,2)) = Weekday(Left(xResult,10))  '発注曜日

            cfCheckShiiresakiHaisoPossible_HacchuDateTime = 1
        End Select
    End Function

    '************************************************************************
    '*  関数名      : cfCheckHaisobumonHaisoPossible
    '*  機能概要    : 指定の配送部門配送パターンが指定納品日で配送可能かチェックする
    '*  引数        : vCreateDateTime           ：作成日時
    '*              : vCreateDateTime_THF100    ：発注状況一覧作成日時
    '*              : vKigyoCD                  ：企業CD
    '*              : vTenpoCD                  ：店舗CD
    '*              : vBumonCD                  ：部門CD
    '*              : vChikuCD                  ：地区CD
    '*              : vHaisoBumonCD             ：配送部門CD
    '*              : vHaisoBumonMeisho         ：配送部門名
    '*              : vHaisoPatternCD           ：配送ﾊﾟﾀｰﾝCD
    '*              : vHaisoPatternChikuCD      ：配送ﾊﾟﾀｰﾝ地区CD
    '*              : vHaisoPatternTenpoCD      ：配送ﾊﾟﾀｰﾝ店舗CD
    '*              : vShukuSaijitsuKyugyoSettei：祝祭日休業設定
    '*              : vNohimbiForCheck          ：ﾁｪｯｸ用納品日
    '*              : vHatchubi                 ：発注日
    '*              : vSeniMotoID               ：遷移元画面ID
    '*              : rHaisoPatternArray        ：配送ﾊﾟﾀｰﾝ（配列）
    '*  戻り値      : -99：処理エラー
    '*              :   0：配送不可
    '*              :   1：配送可能
    '*  備考        : cfCheckHaisobumonHaisoPossible_HacchuDateTimeの第17引数rHacchuDateTime省略版
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '*              : Rev 16.9.1   週間発注の確定入力納品日判断修正対応 by 森川
    '************************************************************************
    Public Function cfCheckHaisobumonHaisoPossible(ByVal vCreateDateTime _
                                                  ,ByVal vCreateDateTime_THF100 _
                                                  ,ByVal vKigyoCD _
                                                  ,ByVal vTenpoCD _
                                                  ,ByVal vBumonCD _
                                                  ,ByVal vChikuCD _
                                                  ,ByVal vHaisoBumonCD _
                                                  ,ByVal vHaisoBumonMeisho _
                                                  ,ByVal vHaisoPatternCD _
                                                  ,ByVal vHaisoPatternChikuCD _
                                                  ,ByVal vHaisoPatternTenpoCD _
                                                  ,ByVal vShukuSaijitsuKyugyoSettei _
                                                  ,ByVal vNohimbiForCheck _
                                                  ,ByVal vHatchubi _
                                                  ,ByVal vSeniMotoID _
                                                  ,ByRef rHaisoPatternArray())
        Dim xDummy  '不要引数用
        
        cfCheckHaisobumonHaisoPossible = cfCheckHaisobumonHaisoPossible_HacchuDateTime(vCreateDateTime _
                                                                                      ,vCreateDateTime_THF100 _
                                                                                      ,vKigyoCD _
                                                                                      ,vTenpoCD _
                                                                                      ,vBumonCD _
                                                                                      ,vChikuCD _
                                                                                      ,vHaisoBumonCD _
                                                                                      ,vHaisoBumonMeisho _
                                                                                      ,vHaisoPatternCD _
                                                                                      ,vHaisoPatternChikuCD _
                                                                                      ,vHaisoPatternTenpoCD _
                                                                                      ,vShukuSaijitsuKyugyoSettei _
                                                                                      ,vNohimbiForCheck _
                                                                                      ,vHatchubi _
                                                                                      ,vSeniMotoID _
                                                                                      ,rHaisoPatternArray _
                                                                                      ,xDummy)

    End Function

    '************************************************************************
    '*  関数名      : cfCheckHaisobumonHaisoPossible_HacchuDateTime
    '*  機能概要    : 指定の配送部門配送パターンが指定納品日で配送可能かチェックする
    '*  引数        : vCreateDateTime           ：作成日時
    '*              : vCreateDateTime_THF100    ：発注状況一覧作成日時
    '*              : vKigyoCD                  ：企業CD
    '*              : vTenpoCD                  ：店舗CD
    '*              : vBumonCD                  ：部門CD
    '*              : vChikuCD                  ：地区CD
    '*              : vHaisoBumonCD             ：配送部門CD
    '*              : vHaisoBumonMeisho         ：配送部門名
    '*              : vHaisoPatternCD           ：配送ﾊﾟﾀｰﾝCD
    '*              : vHaisoPatternChikuCD      ：配送ﾊﾟﾀｰﾝ地区CD
    '*              : vHaisoPatternTenpoCD      ：配送ﾊﾟﾀｰﾝ店舗CD
    '*              : vShukuSaijitsuKyugyoSettei：祝祭日休業設定
    '*              : vNohimbiForCheck          ：ﾁｪｯｸ用納品日
    '*              : vHatchubi                 ：発注日
    '*              : vSeniMotoID               ：遷移元画面ID
    '*              : rHaisoPatternArray        ：配送ﾊﾟﾀｰﾝ（配列）
    '*              : rHacchuDateTime           ：最終発注日締時間(※戻り値が1：配送可能の場合に有効)
    '*  戻り値      : -99：処理エラー
    '*              :   0：配送不可
    '*              :   1：配送可能
    '*  備考        :
    '*  更新履歴    : Rev 16.9.1  新規作成（週間発注の確定入力納品日判断修正対応） by 森川
    '************************************************************************
    Public Function cfCheckHaisobumonHaisoPossible_HacchuDateTime(ByVal vCreateDateTime _
                                                  ,ByVal vCreateDateTime_THF100 _
                                                  ,ByVal vKigyoCD _
                                                  ,ByVal vTenpoCD _
                                                  ,ByVal vBumonCD _
                                                  ,ByVal vChikuCD _
                                                  ,ByVal vHaisoBumonCD _
                                                  ,ByVal vHaisoBumonMeisho _
                                                  ,ByVal vHaisoPatternCD _
                                                  ,ByVal vHaisoPatternChikuCD _
                                                  ,ByVal vHaisoPatternTenpoCD _
                                                  ,ByVal vShukuSaijitsuKyugyoSettei _
                                                  ,ByVal vNohimbiForCheck _
                                                  ,ByVal vHatchubi _
                                                  ,ByVal vSeniMotoID _
                                                  ,ByRef rHaisoPatternArray() _
                                                  ,ByRef rHacchuDateTime)
        Dim xDiff
        Dim xSql
        Dim xParameterList
        Dim xResult               '関数戻り値
        Dim xDummy                '不要引数用
        Dim xHatchubiKirikaeJikan '発注日切替時間

        If vSeniMotoID = "THF100_Input" Then
            '＠引数．遷移元画面ID = "THF100_Input" の場合、直近納品日かチェックする。
            xDiff = Datediff("d",vHatchubi,vNohimbiForCheck)

            Set xParameterList = New ParameterList
            xSql = ""
            xSql = xSql & " SELECT "
            If xDiff = 0 Then
                xSql = xSql & "      W.当日納品日"
            Else
                xSql = xSql & "      W.納品日" & xDiff
            End If
            xSql = xSql & " FROM "
            xSql = xSql & "    WH_発注状況一覧2014 AS W  "
            xSql = xSql & " WHERE "
            xSql = xSql & "    W.作成日時 = ? "
            xSql = xSql & "    AND W.AspitID = ? "
            xSql = xSql & "    AND W.配送部門CD = ? "
            xSql = xSql & "    AND W.配送ﾊﾟﾀｰﾝCD = ? "
            xSql = xSql & "    AND W.発注日 = ? "

            Call xParameterList.AddVarchar(vCreateDateTime_THF100, 19)  '発注状況一覧作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
            Call xParameterList.AddNumeric(vHaisoBumonCD, 4, 0)         '配送部門CD
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
            Call xParameterList.AddVarchar(vHatchubi, 10)               '発注日

            Select Case afSelectFirstData_CPT(xSql, xParameterList,xResult, "cfCheckHaisobumonHaisoPossible_HacchuDateTime(vbs_order_cpt.asp)", ProgramID, DebugFlag)
            Case SQL_NG,SQL_DATA_NONE
                cfCheckHaisobumonHaisoPossible_HacchuDateTime = -99
                Set xParameterList = Nothing
                Exit Function
            Case SQL_SUCCESS
                Set xParameterList = Nothing
                If Not (xResult = "To" Or xResult = "RTo") Then
                    '‐取得値 = "To"(指定発注日での納品日）　OR  = "Rto"(臨時配送設定での納品日） 以外の場合、＠戻り値 = 0 を返して処理終了
                    cfCheckHaisobumonHaisoPossible_HacchuDateTime = 0
                    Exit Function
                End If
            End Select
        End If

        '指定納品日の最終発注日締時間を取得する
        xResult = cfGetHaisobumonHacchuDateTime(vKigyoCD _
                                               ,vTenpoCD _
                                               ,vChikuCD _
                                               ,vHaisoBumonCD _
                                               ,vHaisoPatternCD _
                                               ,vHaisoPatternChikuCD _
                                               ,vHaisoPatternTenpoCD _
                                               ,vShukuSaijitsuKyugyoSettei _
                                               ,vNohimbiForCheck _
                                               ,xDummy _
                                               ,xDummy)
        Select Case CStr(xResult)
        Case "-99"      '処理エラー
            cfCheckHaisobumonHaisoPossible_HacchuDateTime = -99
        Case "99:99"    '配送不可
            cfCheckHaisobumonHaisoPossible_HacchuDateTime = 0
        Case Else
            '最終発注日締時間をセット
            rHacchuDateTime = xResult
            xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
            Select Case afSelectFirstData_CPT(xSql, Nothing,xHatchubiKirikaeJikan, "cfCheckHaisobumonHaisoPossible_HacchuDateTime(vbs_order_cpt.asp)", ProgramID, DebugFlag)
            Case SQL_NG,SQL_DATA_NONE
                cfCheckHaisobumonHaisoPossible_HacchuDateTime = -99
                Exit Function
            Case SQL_SUCCESS
                If xHatchubiKirikaeJikan >= Right(xResult,5) Then
                    '取得値．発注日切替時間 >= ＠戻り値．時刻部分 の場合

                    '取得した発注締時間の発注日が発注想定日未満の場合は配送不可
                    If  Format(xResult,"yyyy/mm/dd") < vHatchubi Then
                        '配送不可
                        cfCheckHaisobumonHaisoPossible_HacchuDateTime = 0
                        Exit Function
                    End If

                    '取得した発注締時間+1日がシステム日時以下の場合は配送不可
                    If  Format(DateAdd("d",1,xResult),"yyyy/mm/dd") & " " & Format(xResult,"hh:nn") <= Format(cfSetDatetime(),"yyyy/mm/dd") & " " & Format(cfSetDatetime(),"hh:nn") Then
                        '配送不可
                        cfCheckHaisobumonHaisoPossible_HacchuDateTime = 0
                        Exit Function
                    End If
                Else
                    '取得した発注締時間の発注日が発注想定日未満の場合は配送不可
                    If  Format(xResult,"yyyy/mm/dd") < vHatchubi Then
                        '配送不可
                        cfCheckHaisobumonHaisoPossible_HacchuDateTime = 0
                        Exit Function
                    End If

                    '取得した発注締時間がシステム日時以下の場合は配送不可
                    If  xResult <= Format(cfSetDatetime(),"yyyy/mm/dd") & " " & Format(cfSetDatetime(),"hh:nn") Then
                        '配送不可
                        cfCheckHaisobumonHaisoPossible_HacchuDateTime = 0
                        Exit Function
                    End If
                End If
            End Select

            '配送可能
            If IsArray(rHaisoPatternArray) Then
                Redim Preserve rHaisoPatternArray(10,Ubound(rHaisoPatternArray,2)+1)
            Else
                Redim rHaisoPatternArray(10,0)
            End If
            rHaisoPatternArray( 0,Ubound(rHaisoPatternArray,2)) = 999999999                  '仕入先CD
            rHaisoPatternArray( 1,Ubound(rHaisoPatternArray,2)) = vHaisoBumonMeisho          '仕入先名称
            rHaisoPatternArray( 2,Ubound(rHaisoPatternArray,2)) = 0                          '営業所CD
            rHaisoPatternArray( 3,Ubound(rHaisoPatternArray,2)) = vHaisoPatternCD            '配送ﾊﾟﾀｰﾝCD
            rHaisoPatternArray( 4,Ubound(rHaisoPatternArray,2)) = vHaisoPatternChikuCD       '配送ﾊﾟﾀｰﾝ営業所CD
            rHaisoPatternArray( 5,Ubound(rHaisoPatternArray,2)) = vHaisoPatternTenpoCD       '配送ﾊﾟﾀｰﾝ店舗CD
            rHaisoPatternArray( 6,Ubound(rHaisoPatternArray,2)) = vNohimbiForCheck           '納品日
            rHaisoPatternArray( 7,Ubound(rHaisoPatternArray,2)) = cfGetHatchuSoteibi()       '発注日
            rHaisoPatternArray( 8,Ubound(rHaisoPatternArray,2)) = vHaisoBumonCD              '配送部門CD
            rHaisoPatternArray( 9,Ubound(rHaisoPatternArray,2)) = 1                          '配送区分(0:仕入先、1:配送部門)
            rHaisoPatternArray(10,Ubound(rHaisoPatternArray,2)) = Weekday(Left(xResult,10))  '発注曜日

            cfCheckHaisobumonHaisoPossible_HacchuDateTime = 1
        End Select
    End Function








    Function cfUpdateHacchuF(ByVal vShimeJikiKubun _
                            ,ByVal vCreateDateTime _
                            ,ByVal vTenpoCD _
                            ,ByVal vBumonCD _
                            ,ByVal vZenBumonFlag _
                            ,ByVal vShiiresakiCD _
                            ,ByVal vHaisoBumonCD _
                            ,ByVal vHaisoPatternCD _
                            ,ByVal vNohimbi _
                            ,ByVal vUpdateDateTime)
    '************************************************************************
    '*  関数名      : cfUpdateHacchuF
    '*  機能概要    : WH_発注入力更新2014の内容をH_発注Fへ登録（更新）する。
    '*  引数        : vShimeJikiKubun   ：締時機区分
    '*              : vCreateDateTime   ：作成日時
    '*              : vTenpoCD          ：店舗CD
    '*              : vBumonCD          ：部門CD
    '*              : vZenBumonFlag     ：全部門フラグ
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vNohimbi          ：納品日
    '*              : vUpdateDateTime   ：更新日時
    '*  戻り値      : True ：正常
    '*              : False：異常
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '*              : Rev 21.8.5   No.253 SESSIONID削除 AspitID追加 by 横尾  
    '************************************************************************
        Dim xSql
        Dim xParameterList
        Dim xTempCnt
        Dim xTempData()
        Dim xIdx
        Dim xUpdateResultCount
        
        Set xParameterList = New ParameterList
        '-------------------------------------
        '更新対象のワークデータを取得
        '-------------------------------------
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      W.ID "
        xSql = xSql & "    , W.営業所CD "
        xSql = xSql & "    , CASE  "
        xSql = xSql & "        WHEN W.指定科目CD = W.科目CD  "
        xSql = xSql & "        THEN 0  "
        xSql = xSql & "        ELSE W.指定科目CD  "
        xSql = xSql & "        END                               AS 科目CD "
        xSql = xSql & "    , W.食材CD                            AS 企業食材CD "
        xSql = xSql & "    , W.発注量                            AS 発注数量 "
        xSql = xSql & "    , CEILING(W.単価 * W.入数 * W.発注量) AS 発注金額 "
        xSql = xSql & "    , W.摘要CD "
        xSql = xSql & "    , W.摘要文言  "
        xSql = xSql & "    , W.部門CD  "
        xSql = xSql & "    , W.発注日 "
        xSql = xSql & "FROM "
        xSql = xSql & "    WH_発注入力更新2014 AS W  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    W.作成日時 = ? "
        xSql = xSql & "    AND W.AspitID = ? "
        xSql = xSql & "    AND W.企業CD = ? "
        xSql = xSql & "    AND W.店舗CD = ? "
        If vZenBumonFlag = 0 Then
            xSql = xSql & "    AND W.部門CD = ? "
        End If
        xSql = xSql & "    AND W.納品日 = ? "
        xSql = xSql & "    AND W.仕入先CD = ? "
        xSql = xSql & "    AND W.配送部門CD = ? "
        xSql = xSql & "    AND W.配送ﾊﾟﾀｰﾝCD = ? "
        xSql = xSql & "    AND ((W.更新ﾌﾗｸﾞ = 1) OR (W.摘要更新ﾌﾗｸﾞ = 1 AND W.発注量 > 0)) "
        xSql = xSql & "    AND ((W.ID = 'NEW' AND W.発注量 <> 0) OR (W.ID <> 'NEW'))"

        Call xParameterList.AddVarchar(vCreateDateTime, 19)         '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
        If vZenBumonFlag = 0 Then
            Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
        End If
        Call xParameterList.AddVarchar(vNohimbi, 10)                '納品日
        Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
        Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)         '配送部門CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD

        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempData, "cfUpdateHacchuF(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfUpdateHacchuF = -99
            Exit Function
        Case SQL_DATA_NONE
            cfUpdateHacchuF = 0
            Exit Function
        End Select

        '-------------------------------------
        'H_発注Fへ登録（更新）処理を行う。
        '-------------------------------------
        xUpdateResultCount = 0
        For xIdx = 0 To Ubound(xTempData,2)
            xParameterList.Clear()
            If xTempData(0,xIdx) = "NEW" Then
                '≫ 取得ﾃﾞｰﾀ．ID = "NEW" AND　取得ﾃﾞｰﾀ．発注量 <> 0 の場合、　Insert処理実施
                xSql = ""
                xSql = xSql & "INSERT INTO H_発注F(  "
    '            xSql = xSql & "    ID "
                xSql = xSql & "      [企業CD] "
                xSql = xSql & "    , [店舗CD] "
                xSql = xSql & "    , [部門CD] "
                xSql = xSql & "    , [仕入先CD] "
                xSql = xSql & "    , [営業所CD] "
    '            xSql = xSql & "    , [二次店仕入先CD] "
                xSql = xSql & "    , [本部配送部門CD] "
                xSql = xSql & "    , [配送ﾊﾟﾀｰﾝCD] "
                xSql = xSql & "    , [発注日] "
                xSql = xSql & "    , [納品日] "
    '            xSql = xSql & "    , [企業伝票番号] "
    '            xSql = xSql & "    , [仕入先伝票番号] "
                xSql = xSql & "    , [科目CD] "
                xSql = xSql & "    , [企業食材CD] "
                xSql = xSql & "    , [発注数量] "
                xSql = xSql & "    , [発注金額] "
    '            xSql = xSql & "    , [発注締ﾌﾗｸﾞ] "
    '            xSql = xSql & "    , [締日時] "
    '            xSql = xSql & "    , [伝票発行区分] "
                xSql = xSql & "    , [摘要CD] "
                xSql = xSql & "    , [摘要文言] "
                xSql = xSql & "    , [ﾕｰｻﾞID] "
                xSql = xSql & "    , [更新日付] "
                xSql = xSql & ")VALUES (  "
    '            xSql = xSql & "      ? "    'ID
                xSql = xSql & "      ? "    '企業CD
                xSql = xSql & "    , ? "    '店舗CD
                xSql = xSql & "    , ? "    '部門CD
                xSql = xSql & "    , ? "    '仕入先CD
                xSql = xSql & "    , ? "    '営業所CD
    '            xSql = xSql & "    , ? "    '二次店仕入先CD
                xSql = xSql & "    , ? "    '本部配送部門CD
                xSql = xSql & "    , ? "    '配送ﾊﾟﾀｰﾝCD
                xSql = xSql & "    , ? "    '発注日
                xSql = xSql & "    , ? "    '納品日
    '            xSql = xSql & "    , ? "    '企業伝票番号
    '            xSql = xSql & "    , ? "    '仕入先伝票番号
                xSql = xSql & "    , ? "    '科目CD
                xSql = xSql & "    , ? "    '企業食材CD
                xSql = xSql & "    , ? "    '発注数量
                xSql = xSql & "    , ? "    '発注金額
    '            xSql = xSql & "    , ? "    '発注締ﾌﾗｸﾞ
    '            xSql = xSql & "    , ? "    '締日時
    '            xSql = xSql & "    , ? "    '伝票発行区分
                xSql = xSql & "    , ? "    '摘要CD
                xSql = xSql & "    , ? "    '摘要文言
                xSql = xSql & "    , ? "    'ﾕｰｻﾞID
                xSql = xSql & "    , ? "    '更新日付
                xSql = xSql & ") "

                Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)       '企業CD
                Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                  '店舗CD
                Call xParameterList.AddNumeric(xTempData(8,xIdx), 4, 0)         '部門CD
                If CInt(vHaisoBumonCD) = 0 Then
                    Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
                Else
                    '配送部門への発注時は0固定
                    Call xParameterList.AddNumeric(0, 8, 0)                     '仕入先CD
                End If
                Call xParameterList.AddNumeric(xTempData(1,xIdx), 3, 0)         '営業所CD
                Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)             '配送部門CD
                Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)           '配送ﾊﾟﾀｰﾝCD
                Call xParameterList.AddVarchar(xTempData(9,xIdx), 10)           '発注日
                Call xParameterList.AddVarchar(vNohimbi, 10)                    '納品日
                Call xParameterList.AddNumeric(xTempData(2,xIdx), 4, 0)         '科目CD
                Call xParameterList.AddVarchar(xTempData(3,xIdx), 13)           '食材CD
                Call xParameterList.AddMoney(xTempData(4,xIdx))                 '発注数量
                Call xParameterList.AddNumeric(xTempData(5,xIdx),10, 0)         '発注金額
                Call xParameterList.AddNumeric(xTempData(6,xIdx), 4, 0)         '摘要CD
                Call xParameterList.AddVarchar(xTempData(7,xIdx), 60)           '摘要文言
                Call xParameterList.AddVarchar(Session("LogonID"), 8)           'ﾕｰｻﾞID
                Call xParameterList.AddVarchar(vUpdateDateTime, 19)             '更新日付
            Else
                '≫ 取得ﾃﾞｰﾀ．ID <> "NEW"  の場合、　Update処理実施
                xSql = ""
                xSql = xSql & "UPDATE H_発注F SET "
                xSql = xSql & "      発注日 = ? "
                xSql = xSql & "    , 発注数量 = ? "
                xSql = xSql & "    , 発注金額 = ? "
                xSql = xSql & "    , 摘要CD = ? "
                xSql = xSql & "    , 摘要文言 = ? "
                xSql = xSql & "    , ﾕｰｻﾞID = ? "
                xSql = xSql & "    , 更新日付 = ? "
                xSql = xSql & "WHERE "
                xSql = xSql & "    ID = ? "

                Call xParameterList.AddVarchar(xTempData(9,xIdx), 10)           '発注日
                Call xParameterList.AddMoney(xTempData(4,xIdx))                 '発注数量
                Call xParameterList.AddNumeric(xTempData(5,xIdx),10, 0)         '発注金額
                Call xParameterList.AddNumeric(xTempData(6,xIdx), 4, 0)         '摘要CD
                Call xParameterList.AddVarchar(xTempData(7,xIdx), 60)           '摘要文言
                Call xParameterList.AddVarchar(Session("LogonID"), 8)           'ﾕｰｻﾞID
                Call xParameterList.AddVarchar(vUpdateDateTime, 19)             '更新日付
                Call xParameterList.AddNumeric(xTempData(0,xIdx), 32, 0)        'ID
            End If

            If Not afExecuteSql_CPT(xSql, xParameterList, xTempCnt, "cfUpdateHacchuF(vbs_order_cpt.asp)", ProgramID, DebugFlag) Then
                'DBアクセスエラー
                'アクションログ出力
                Call asPutUserActionLog_Update(xTempData(3,xIdx),xTempData(4,xIdx),xTempData(5,xIdx),"NG")
                Set xParameterList = Nothing
                cfUpdateHacchuF = -99
                Exit Function
            End If

            'アクションログ出力
            Call asPutUserActionLog_Update(xTempData(3,xIdx),xTempData(4,xIdx),xTempData(5,xIdx),"OK")

            '更新結果件数を加算
            xUpdateResultCount = xUpdateResultCount + xTempCnt
        Next

        cfUpdateHacchuF = xUpdateResultCount

        Set xParameterList = Nothing
        
    End Function

    Function cfUpdateWeeklyHacchuF(ByVal vShimeJikiKubun _
                                  ,ByVal vCreateDateTime _
                                  ,ByVal vTenpoCD _
                                  ,ByVal vBumonCD _
                                  ,ByVal vShiiresakiCD _
                                  ,ByVal vHaisoBumonCD _
                                  ,ByVal vHaisoPatternCD _
                                  ,ByVal vKitembi _
                                  ,ByVal vHatchubi _
                                  ,ByVal vUpdateDateTime)
    '************************************************************************
    '*  関数名      : cfUpdateWeeklyHacchuF
    '*  機能概要    : WH_週間発注入力2014の内容をH_発注Fへ登録（更新）する。
    '*  引数        : vShimeJikiKubun   ：締時機区分
    '*              : vCreateDateTime   ：作成日時
    '*              : vTenpoCD          ：店舗CD
    '*              : vBumonCD          ：部門CD
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vKitembi          ：基点日
    '*              : vHatchubi         ：発注日
    '*              : vUpdateDateTime   ：更新日時
    '*  戻り値      : True ：正常
    '*              : False：異常
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
        Dim xSql
        Dim xParameterList
        Dim xTempCnt
        Dim xTempData()
        Dim xID
        Dim xIdx
        Dim xIdx_Week
        Dim xNohimbi
        Dim xUpdateResultCount
        Dim xUpdateShokuzaiCount
        
        Set xParameterList = New ParameterList
        '-------------------------------------
        '更新対象のワークデータを取得
        '-------------------------------------

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      W.食材CD                    AS 企業食材CD "  ' 0
        xSql = xSql & "    , W.営業所CD "
        xSql = xSql & "    , CASE  "
        xSql = xSql & "        WHEN W.指定科目CD = W.科目CD  "
        xSql = xSql & "        THEN 0  "
        xSql = xSql & "        ELSE W.指定科目CD  "
        xSql = xSql & "        END                       AS 科目CD "
        
        xSql = xSql & "    , W.納品日0 "                                  ' 3
        xSql = xSql & "    , W.納品日1 "
        xSql = xSql & "    , W.納品日2 "
        xSql = xSql & "    , W.納品日3 "
        xSql = xSql & "    , W.納品日4 "
        xSql = xSql & "    , W.納品日5 "
        xSql = xSql & "    , W.納品日6 "

        xSql = xSql & "    , W.検索時発注量0 "                            '10
        xSql = xSql & "    , W.検索時発注量1 "
        xSql = xSql & "    , W.検索時発注量2 "
        xSql = xSql & "    , W.検索時発注量3 "
        xSql = xSql & "    , W.検索時発注量4 "
        xSql = xSql & "    , W.検索時発注量5 "
        xSql = xSql & "    , W.検索時発注量6 "

        xSql = xSql & "    , W.発注量0 "                                  '17
        xSql = xSql & "    , W.発注量1 "
        xSql = xSql & "    , W.発注量2 "
        xSql = xSql & "    , W.発注量3 "
        xSql = xSql & "    , W.発注量4 "
        xSql = xSql & "    , W.発注量5 "
        xSql = xSql & "    , W.発注量6 "

        xSql = xSql & "    , W.単価 * W.発注量0 * W.入数 AS 発注金額0 "   '24
        xSql = xSql & "    , W.単価 * W.発注量1 * W.入数 AS 発注金額1 "
        xSql = xSql & "    , W.単価 * W.発注量2 * W.入数 AS 発注金額2 "
        xSql = xSql & "    , W.単価 * W.発注量3 * W.入数 AS 発注金額3 "
        xSql = xSql & "    , W.単価 * W.発注量4 * W.入数 AS 発注金額4 "
        xSql = xSql & "    , W.単価 * W.発注量5 * W.入数 AS 発注金額5 "
        xSql = xSql & "    , W.単価 * W.発注量6 * W.入数 AS 発注金額6 "
        
        xSql = xSql & "    , W.摘要CD0 "                                  '31
        xSql = xSql & "    , W.摘要CD1 "
        xSql = xSql & "    , W.摘要CD2 "
        xSql = xSql & "    , W.摘要CD3 "
        xSql = xSql & "    , W.摘要CD4 "
        xSql = xSql & "    , W.摘要CD5 "
        xSql = xSql & "    , W.摘要CD6 "
        
        xSql = xSql & "    , W.摘要文言0 "                                '38
        xSql = xSql & "    , W.摘要文言1 "
        xSql = xSql & "    , W.摘要文言2 "
        xSql = xSql & "    , W.摘要文言3 "
        xSql = xSql & "    , W.摘要文言4 "
        xSql = xSql & "    , W.摘要文言5 "
        xSql = xSql & "    , W.摘要文言6  "
        xSql = xSql & "FROM "
        xSql = xSql & "    WH_週間発注入力2014 AS W  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    W.作成日時 = ? "
        xSql = xSql & "    AND W.AspitID = ? "
        xSql = xSql & "    AND W.企業CD = ? "
        xSql = xSql & "    AND W.店舗CD = ? "
        xSql = xSql & "    AND W.部門CD = ? "
        xSql = xSql & "    AND W.基点日 = ? "
        xSql = xSql & "    AND W.仕入先CD = ? "
        xSql = xSql & "    AND W.配送部門CD = ? "
        xSql = xSql & "    AND W.配送ﾊﾟﾀｰﾝCD = ? "
        xSql = xSql & "    AND ((W.更新ﾌﾗｸﾞ = 1)  "
        xSql = xSql & "        OR (  "
        xSql = xSql & "            W.摘要更新ﾌﾗｸﾞ = 1  "
        xSql = xSql & "            AND (  "
        xSql = xSql & "                (W.納品日0 > 0 AND W.発注量0 > 0)  "
        xSql = xSql & "                OR (W.納品日1 > 0 AND W.発注量1 > 0) "
        xSql = xSql & "                OR (W.納品日2 > 0 AND W.発注量2 > 0) "
        xSql = xSql & "                OR (W.納品日3 > 0 AND W.発注量3 > 0) "
        xSql = xSql & "                OR (W.納品日4 > 0 AND W.発注量4 > 0) "
        xSql = xSql & "                OR (W.納品日5 > 0 AND W.発注量5 > 0) "
        xSql = xSql & "                OR (W.納品日6 > 0 AND W.発注量6 > 0) "
        xSql = xSql & "            )  "
        xSql = xSql & "        ) "
        xSql = xSql & "    ) "

        Call xParameterList.AddVarchar(vCreateDateTime, 19)         '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
        Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
        Call xParameterList.AddVarchar(vKitembi, 10)                '基点日
        Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
        Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)         '配送部門CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD

        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempData, "cfUpdateWeeklyHacchuF(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfUpdateWeeklyHacchuF = -99
            Exit Function
        Case SQL_DATA_NONE
            cfUpdateWeeklyHacchuF = 0
            Exit Function
        End Select

        '-------------------------------------
        'H_発注Fへ登録（更新）処理を行う。
        '-------------------------------------
        xUpdateResultCount = 0
        xUpdateShokuzaiCount = 0

        For xIdx = 0 To Ubound(xTempData,2)
            For xIdx_Week = 0 To 6
                If CInt(xTempData(3 + xIdx_Week,xIdx)) > 0 Then
                    '納品可能日なので同キーの未締ﾚｺｰﾄﾞが存在するかﾁｪｯｸ

                    '納品日を計算
                    xNohimbi = Format(DateAdd("d",xIdx_Week,vKitembi),"yyyy/mm/dd")

                    xParameterList.Clear()
                    xSql = ""
                    xSql = xSql & "SELECT "
                    xSql = xSql & "      H_発注F.ID  "
                    xSql = xSql & "FROM "
                    xSql = xSql & "    H_発注F  "
                    xSql = xSql & "WHERE "
                    xSql = xSql & "    H_発注F.企業CD = ? "
                    xSql = xSql & "    AND H_発注F.店舗CD = ? "
                    xSql = xSql & "    AND H_発注F.部門CD = ? "
                    xSql = xSql & "    AND H_発注F.科目CD = ? "
                    xSql = xSql & "    AND H_発注F.仕入先CD = ? "
                    xSql = xSql & "    AND H_発注F.本部配送部門CD = ? "
                    xSql = xSql & "    AND H_発注F.配送ﾊﾟﾀｰﾝCD = ? "
                    xSql = xSql & "    AND H_発注F.納品日 = ? "
                    xSql = xSql & "    AND H_発注F.企業食材CD = ? "
                    xSql = xSql & "    AND H_発注F.発注締ﾌﾗｸﾞ = 0 "

                    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
                    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
                    Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
                    Call xParameterList.AddNumeric(xTempData(2,xIdx), 4, 0)     '科目CD
                    If CInt(vHaisoBumonCD) = 0 Then
                        Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)     '仕入先CD
                    Else
                        '配送部門への発注時は0固定
                        Call xParameterList.AddNumeric(0, 8, 0)                 '仕入先CD
                    End If
                    Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)         '配送部門CD
                    Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
                    Call xParameterList.AddVarchar(xNohimbi, 10)                '納品日
                    Call xParameterList.AddVarchar(xTempData(0,xIdx), 13)       '企業食材CD

                    Select Case afSelectFirstData_CPT(xSql, xParameterList, xID, "cfUpdateWeeklyHacchuF(vbs_order_cpt.asp)", ProgramID, DebugFlag)
                    Case SQL_NG
                        cfUpdateWeeklyHacchuF = -99
                        Exit Function
                    Case SQL_DATA_NONE
                        If xTempData(17 + xIdx_Week,xIdx) > 0 Then
                            xParameterList.Clear()
                            xSql = ""
                            xSql = xSql & "INSERT INTO H_発注F(  "
                '            xSql = xSql & "    ID "
                            xSql = xSql & "      [企業CD] "
                            xSql = xSql & "    , [店舗CD] "
                            xSql = xSql & "    , [部門CD] "
                            xSql = xSql & "    , [仕入先CD] "
                            xSql = xSql & "    , [営業所CD] "
                '            xSql = xSql & "    , [二次店仕入先CD] "
                            xSql = xSql & "    , [本部配送部門CD] "
                            xSql = xSql & "    , [配送ﾊﾟﾀｰﾝCD] "
                            xSql = xSql & "    , [発注日] "
                            xSql = xSql & "    , [納品日] "
                '            xSql = xSql & "    , [企業伝票番号] "
                '            xSql = xSql & "    , [仕入先伝票番号] "
                            xSql = xSql & "    , [科目CD] "
                            xSql = xSql & "    , [企業食材CD] "
                            xSql = xSql & "    , [発注数量] "
                            xSql = xSql & "    , [発注金額] "
                '            xSql = xSql & "    , [発注締ﾌﾗｸﾞ] "
                '            xSql = xSql & "    , [締日時] "
                '            xSql = xSql & "    , [伝票発行区分] "
                            xSql = xSql & "    , [摘要CD] "
                            xSql = xSql & "    , [摘要文言] "
                            xSql = xSql & "    , [ﾕｰｻﾞID] "
                            xSql = xSql & "    , [更新日付] "
                            xSql = xSql & ")VALUES (  "
                '            xSql = xSql & "      ? "    'ID
                            xSql = xSql & "      ? "    '企業CD
                            xSql = xSql & "    , ? "    '店舗CD
                            xSql = xSql & "    , ? "    '部門CD
                            xSql = xSql & "    , ? "    '仕入先CD
                            xSql = xSql & "    , ? "    '営業所CD
                '            xSql = xSql & "    , ? "    '二次店仕入先CD
                            xSql = xSql & "    , ? "    '本部配送部門CD
                            xSql = xSql & "    , ? "    '配送ﾊﾟﾀｰﾝCD
                            xSql = xSql & "    , ? "    '発注日
                            xSql = xSql & "    , ? "    '納品日
                '            xSql = xSql & "    , ? "    '企業伝票番号
                '            xSql = xSql & "    , ? "    '仕入先伝票番号
                            xSql = xSql & "    , ? "    '科目CD
                            xSql = xSql & "    , ? "    '企業食材CD
                            xSql = xSql & "    , ? "    '発注数量
                            xSql = xSql & "    , ? "    '発注金額
                '            xSql = xSql & "    , ? "    '発注締ﾌﾗｸﾞ
                '            xSql = xSql & "    , ? "    '締日時
                '            xSql = xSql & "    , ? "    '伝票発行区分
                            xSql = xSql & "    , ? "    '摘要CD
                            xSql = xSql & "    , ? "    '摘要文言
                            xSql = xSql & "    , ? "    'ﾕｰｻﾞID
                            xSql = xSql & "    , ? "    '更新日付
                            xSql = xSql & ") "

                            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
                            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                      '店舗CD
                            Call xParameterList.AddNumeric(vBumonCD, 4, 0)                      '部門CD
                            Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)                 '仕入先CD
                            Call xParameterList.AddNumeric(xTempData(1,xIdx), 8, 0)             '営業所CD
                            Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)                 '配送部門CD
                            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)               '配送ﾊﾟﾀｰﾝCD
                            Call xParameterList.AddVarchar(vHatchubi, 10)                       '発注日
                            Call xParameterList.AddVarchar(xNohimbi, 10)                        '納品日
                            Call xParameterList.AddNumeric(xTempData(2,xIdx), 4, 0)             '科目CD
                            Call xParameterList.AddVarchar(xTempData(0,xIdx), 13)               '食材CD
                            Call xParameterList.AddMoney(xTempData(17 + xIdx_Week,xIdx))        '発注数量
                            Call xParameterList.AddNumeric(xTempData(24 + xIdx_Week,xIdx),10,0) '発注金額
                            Call xParameterList.AddNumeric(xTempData(31 + xIdx_Week,xIdx), 4,0) '摘要CD
                            Call xParameterList.AddVarchar(xTempData(38 + xIdx_Week,xIdx), 60)  '摘要文言
                            Call xParameterList.AddVarchar(Session("LogonID"), 8)               'ﾕｰｻﾞID
                            Call xParameterList.AddVarchar(vUpdateDateTime, 19)                 '更新日付

                            If Not afExecuteSql_CPT(xSql, xParameterList, xTempCnt, "cfUpdateWeeklyHacchuF(vbs_order_cpt.asp)", ProgramID, DebugFlag) Then
                                'DBアクセスエラー
                                'アクションログ出力
                                Call asPutUserActionLog_Update(xTempData(0,xIdx),xTempData(17 + xIdx_Week,xIdx),xTempData(24 + xIdx_Week,xIdx),"NG")
                                Set xParameterList = Nothing
                                cfUpdateWeeklyHacchuF = -99
                                Exit Function
                            End If

                            'アクションログ出力
                            asPutUserActionLog_UpdateNohimbi(xNohimbi)

                            'アクションログ出力
                            Call asPutUserActionLog_Update(xTempData(0,xIdx),xTempData(17 + xIdx_Week,xIdx),xTempData(24 + xIdx_Week,xIdx),"OK")

                            '更新結果件数を加算
                            xUpdateResultCount = xUpdateResultCount + xTempCnt
                        End If
                    Case SQL_SUCCESS
                        xParameterList.Clear()
                        xSql = ""
                        xSql = xSql & "UPDATE H_発注F SET "
                        xSql = xSql & "      発注日 = ? "
                        xSql = xSql & "    , 発注数量 = ? "
                        xSql = xSql & "    , 発注金額 = ? "
                        xSql = xSql & "    , 摘要CD = ? "
                        xSql = xSql & "    , 摘要文言 = ? "
                        xSql = xSql & "    , ﾕｰｻﾞID = ? "
                        xSql = xSql & "    , 更新日付 = ? "
                        xSql = xSql & "WHERE "
                        xSql = xSql & "    ID = ? "

                        Call xParameterList.AddVarchar(vHatchubi, 10)                       '発注日
                        Call xParameterList.AddMoney(xTempData(17 + xIdx_Week,xIdx))        '発注数量
                        Call xParameterList.AddNumeric(xTempData(24 + xIdx_Week,xIdx),10,0) '発注金額
                        Call xParameterList.AddNumeric(xTempData(31 + xIdx_Week,xIdx), 4,0) '摘要CD
                        Call xParameterList.AddVarchar(xTempData(38 + xIdx_Week,xIdx), 60)  '摘要文言
                        Call xParameterList.AddVarchar(Session("LogonID"), 8)               'ﾕｰｻﾞID
                        Call xParameterList.AddVarchar(vUpdateDateTime, 19)                 '更新日付
                        Call xParameterList.AddNumeric(xID, 32, 0)                          'ID

                        If Not afExecuteSql_CPT(xSql, xParameterList, xTempCnt, "cfUpdateWeeklyHacchuF(vbs_order_cpt.asp)", ProgramID, DebugFlag) Then
                            'DBアクセスエラー
                            'アクションログ出力
                            Call asPutUserActionLog_Update(xTempData(0,xIdx),xTempData(17 + xIdx_Week,xIdx),xTempData(24 + xIdx_Week,xIdx),"NG")
                            Set xParameterList = Nothing
                            cfUpdateWeeklyHacchuF = -99
                            Exit Function
                        End If

                        'アクションログ出力
                        asPutUserActionLog_UpdateNohimbi(xNohimbi)

                        'アクションログ出力
                        Call asPutUserActionLog_Update(xTempData(0,xIdx),xTempData(17 + xIdx_Week,xIdx),xTempData(24 + xIdx_Week,xIdx),"OK")

                        '更新結果件数を加算
                        xUpdateResultCount = xUpdateResultCount + xTempCnt
                    End Select
                End If
            Next 'xIdx_Week
            xUpdateShokuzaiCount = xUpdateShokuzaiCount + 1
        Next 'xIdx

        cfUpdateWeeklyHacchuF = xUpdateShokuzaiCount

        Set xParameterList = Nothing
        
    End Function

    '************************************************************************
    '*  関数名      : asPutUserActionLog_UpdateNohimbi
    '*  機能概要    : アクションログ出力(更新時納品日)
    '*  引数        : vNohimbi：納品日
    '*  備考        : 週間発注で使用
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Private Sub asPutUserActionLog_UpdateNohimbi(ByVal vNohimbi)
        Dim xContent
        xContent = "   ‐納品日       ：" & vNohimbi
        Call asPutUserActionLog(xContent)
    End Sub

    '************************************************************************
    '*  関数名      : asPutUserActionLog_Update
    '*  機能概要    : アクションログ出力(更新対象)
    '*  引数        : vShokuzaiCd：食材CD
    '*              : vSuuryou   ：発注量
    '*              : vKingaku   ：金額
    '*              : vResult    ：結果("OK","NG")
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Private Sub asPutUserActionLog_Update(ByVal vShokuzaiCd,ByVal vSuuryou,ByVal vKingaku,ByVal vResult)
        Const CON_MAX_SHOKUZAICD_LENGTH = 13
        Dim xContent

        xContent = "   ‐更新対象     ："
        xContent = xContent & "食材CD：" & Left(vShokuzaiCd & Space(CON_MAX_SHOKUZAICD_LENGTH),CON_MAX_SHOKUZAICD_LENGTH)
        xContent = xContent & "  発注量：" & vSuuryou
        xContent = xContent & "  金額：" & vKingaku
        xContent = xContent & "  結果：" & vResult

        Call asPutUserActionLog(xContent)
    End Sub

    Private Sub asPutUserActionLog(ByVal vContent)
    '************************************************************************
    '*  関数名      : asPutUserActionLog
    '*  機能概要    : アクションログ出力
    '*  引数        : vContent  :出力内容
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
        Call csPutUserActionLog(ProgramID,vContent)
    End Sub

    '************************************************************************
    '*  関数名      : cfGetShiiresakiHaisoPattern
    '*  機能概要    : 仕入先配送パターン設定を取得する。
    '*  引数        : vHacchuJyokyoDate     ：発注状況一覧作成日時
    '*              : vKigyoCD              ：企業CD
    '*              : vTenpoCD              ：店舗CD
    '*              : vBumonCD              ：部門CD
    '*              : vHacchubi             ：発注日
    '*              : vShiiresakiCD         ：仕入先CD
    '*              : vHaisoPatternCD       ：配送パターンCD
    '*              : vNohinbi              ：納品日
    '*              : vProcID               ：遷移元画面ID
    '*              : rHaisoPatternList()   ：臨時締時間設定区分
    '*  戻り値      : 取得件数
    '*              : エラー ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '*              : Rev 16.10.27 No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ) by 力久
    '*              : Rev 21.8.11   No.253 SESSIONID削除 AspitID追加 by 横尾  
    '************************************************************************
    Function cfGetShiiresakiHaisoPattern(ByVal vHacchuJyokyoDate _
                                        ,ByVal vKigyoCD _
                                        ,ByVal vTenpoCD _
                                        ,ByVal vBumonCD _
                                        ,ByVal vHacchubi _
                                        ,ByVal vShiiresakiCD _
                                        ,ByVal vHaisoPatternCD _
                                        ,ByVal vNohinbi _
                                        ,ByVal vProcID _
                                        ,ByRef rHaisoPatternList())
        Dim xIdx
        Dim xRet
        Dim xHaisoPatternCnt
        Dim xTempArr()
        Dim xTempCnt
        Dim xSql
        Dim xParameterList

        cfGetShiiresakiHaisoPattern = -99
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      [M_配送基本2014].[仕入先CD] AS 仕入先CD "
        xSql = xSql & "     ,[M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] AS 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "     ,0 AS 配送ﾊﾟﾀｰﾝ営業所CD "
        xSql = xSql & "     ,0 AS 配送ﾊﾟﾀｰﾝ店舗CD "
        xSql = xSql & "     ,0 AS 祝祭日休業設定 "
        xSql = xSql & "     ,[M_企業仕入先].[仕入先略称] AS 仕入先名 "
        xSql = xSql & "     ,[M_配送基本2014].[店舗営業所CD] "
        xSql = xSql & "     ,[M_店舗仕入先選択].[優先順位] "
        xSql = xSql & "FROM "
        xSql = xSql & "     (SELECT * "
        xSql = xSql & "      FROM [M_企業仕入先] "
        xSql = xSql & "      WHERE [企業CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        xSql = xSql & "      AND   [発注未使用区分] <> 1 "
        xSql = xSql & "     ) AS M_企業仕入先 "
        xSql = xSql & "INNER JOIN "
        xSql = xSql & "     (SELECT * "
        xSql = xSql & "      FROM [M_店舗仕入先選択] "
        xSql = xSql & "      WHERE [企業CD] = ? "
        xSql = xSql & "      AND   [店舗CD] = ? "
        xSql = xSql & "      AND   [取引終了日] >= ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddVarchar(vHacchubi, 10)           '発注日
        xSql = xSql & "     ) AS M_店舗仕入先選択 "
        xSql = xSql & "     ON  [M_企業仕入先].[企業CD] = [M_店舗仕入先選択].[企業CD] "
        xSql = xSql & "     AND [M_企業仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD] "
        xSql = xSql & "INNER JOIN "
        xSql = xSql & "     (SELECT DISTINCT "
        xSql = xSql & "          [M_配送基本2014].[企業CD] "
        xSql = xSql & "         ,[M_配送基本2014].[仕入先CD] "
        xSql = xSql & "         ,[M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "         ,ISNULL([M_仕入先営業所設定].[営業所CD], 0) AS 店舗営業所CD "
        xSql = xSql & "      FROM [M_配送基本2014] "
        xSql = xSql & "      LEFT JOIN "
        xSql = xSql & "         (SELECT * "
        xSql = xSql & "          FROM [M_仕入先営業所設定] "
        xSql = xSql & "          WHERE [企業CD] = ? "
        xSql = xSql & "          AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        xSql = xSql & "         ) AS M_仕入先営業所設定 "
        xSql = xSql & "         ON  [M_配送基本2014].[企業CD] = [M_仕入先営業所設定].[企業CD] "
        xSql = xSql & "         AND [M_配送基本2014].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "
        xSql = xSql & "         AND [M_仕入先営業所設定].[店舗CD] = ? "
        xSql = xSql & "      WHERE [M_配送基本2014].[企業CD] = ? "
        xSql = xSql & "      AND   [M_配送基本2014].[店舗CD] IN (?, 0) "
        xSql = xSql & "      AND   [M_配送基本2014].[営業所CD] IN (ISNULL([M_仕入先営業所設定].[営業所CD], 0),0) "
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        If Trim(CStr(vShiiresakiCD)) <> "" Then
            '引数の仕入先CDが設定されていれば条件追加
            xSql = xSql & "      AND   [M_配送基本2014].[仕入先CD] = ? "
            Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0) '仕入先CD
        End If
        
        If (Trim(CStr(vProcID)) <> "THF100_Input" And Trim(CStr(vHacchuJyokyoDate)) = "" And Trim(CStr(vHaisoPatternCD)) <> "") _
         Or Trim(CStr(vProcID)) = "THF100_Circle" Then
            '発注条件設定から発注入力へ遷移して配送ﾊﾟﾀｰﾝを指定して検索した場合 
            ' Or 発注状況一覧の「〇」か「☆」のリンクから発注入力へ遷移して検索した場合 →配送ﾊﾟﾀｰﾝCDを指定する
            xSql = xSql & "      AND   [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0) '配送ﾊﾟﾀｰﾝCD
            
        ElseIf Trim(CStr(vProcID)) = "THF100_Input" And Trim(CStr(vHacchuJyokyoDate)) <> "" Then
            xSql = xSql & "      AND   [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] IN ( "
            xSql = xSql & "                 SELECT [配送ﾊﾟﾀｰﾝCD] "
            xSql = xSql & "                 FROM [WH_発注状況一覧2014] "
            xSql = xSql & "                 WHERE [作成日時] = ? "
            xSql = xSql & "                 AND   [AspitID] = ? "
            xSql = xSql & "                 AND   [企業CD] = ? "
            xSql = xSql & "                 AND   [仕入先CD] = ? "
            xSql = xSql & "                 AND   [発注日] = ? "
            xSql = xSql & "                 AND   [選択] = 1) "
            Call xParameterList.AddVarchar(vHacchuJyokyoDate, 19)   '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID
            Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
            Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)     '仕入先CD
            Call xParameterList.AddVarchar(vHacchubi, 10)           '発注日
        End If
        xSql = xSql & "     ) AS M_配送基本2014 "
        xSql = xSql & "     ON  [M_店舗仕入先選択].[企業CD] = [M_配送基本2014].[企業CD] "
        xSql = xSql & "     AND [M_店舗仕入先選択].[仕入先CD] = [M_配送基本2014].[仕入先CD] "
        xSql = xSql & "ORDER BY [M_配送基本2014].[仕入先CD], [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] "

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xHaisoPatternCnt, rHaisoPatternList, "cfGetShiiresakiHaisoPattern(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetShiiresakiHaisoPattern = -99
            Set xParameterList = Nothing
            Exit Function
        Case SQL_DATA_NONE
            cfGetShiiresakiHaisoPattern = 0
            Set xParameterList = Nothing
            Exit Function
        Case SQL_SUCCESS
            '戻り値に取得件数を設定し、営業所CDなど取得へ
            cfGetShiiresakiHaisoPattern = xHaisoPatternCnt
        End Select
        
        xParameterList.Clear()

        For xIdx = 0 To UBound(rHaisoPatternList, 2)
            xSql = ""
            xSql = xSql & "SELECT TOP 1 * "
            xSql = xSql & "FROM [M_配送基本2014] "
            xSql = xSql & "WHERE [企業CD] = ? "
            xSql = xSql & "AND   [店舗CD] IN (?, 0) "
            xSql = xSql & "AND   [仕入先CD] = ? "
            xSql = xSql & "AND   [営業所CD] IN (?, 0) "
            xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(vKigyoCD, 8, 0)                      '企業CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                      '店舗CD
            Call xParameterList.AddNumeric(rHaisoPatternList(0, xIdx), 8, 0)    '仕入先CD
            Call xParameterList.AddNumeric(rHaisoPatternList(6, xIdx), 4, 0)    '営業所CD
            Call xParameterList.AddNumeric(rHaisoPatternList(1, xIdx), 4, 0)    '配送ﾊﾟﾀｰﾝCD
            xSql = xSql & "ORDER BY [店舗CD] DESC, [営業所CD] DESC "

	        'RECOMPILE無しに設定する
	        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE
        
            'SQL実行
            Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetShiiresakiHaisoPattern(vbs_order_cpt.asp)", ProgramID, DebugFlag)
            Case SQL_NG, SQL_DATA_NONE
                cfGetShiiresakiHaisoPattern = -99
                Set xParameterList = Nothing
                Exit Function
            Case SQL_SUCCESS
                '配送パターン設定の0の項目に値を設定
                rHaisoPatternList(2, xIdx) = xTempArr(2, 0)     '営業所CD
                rHaisoPatternList(3, xIdx) = xTempArr(3, 0)     '店舗CD
                rHaisoPatternList(4, xIdx) = xTempArr(19, 0)    '祝祭日休業設定
            End Select
            
            xParameterList.Clear()
        
        Next
        
        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfGetShiiresakiHaisoPatternDetail
    '*  機能概要    : 仕入先配送パターン設定を取得する。
    '*  引数        : vKigyoCD              ：企業CD
    '*              : vTenpoCD              ：店舗CD
    '*              : vBumonCD              ：部門CD
    '*              : vHacchubi             ：発注日
    '*              : vShiiresakiCD         ：仕入先CD
    '*              : vHaisoPatternCD       ：配送パターンCD
    '*              : vNohinbi              ：納品日
    '*              : vProcID               ：遷移元画面ID
    '*              : rHaisoPatternList()   ：臨時締時間設定区分
    '*  戻り値      : 取得件数
    '*              : エラー ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 仕入先グループ追加対応 by 吉村
    '************************************************************************
    Function cfGetShiiresakiHaisoPatternDetail(ByVal vKigyoCD _
                                        ,ByVal vTenpoCD _
                                        ,ByVal vBumonCD _
                                        ,ByVal vHacchubi _
                                        ,ByVal vShiiresakiCD _
                                        ,ByVal vHaisoPatternCD _
                                        ,ByVal vNohinbi _
                                        ,ByRef rHaisoPatternList())
        cfGetShiiresakiHaisoPatternDetail = cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup(vKigyoCD _
                                                                                            , vTenpoCD _
                                                                                            , vBumonCD _
                                                                                            , vHacchubi _
                                                                                            , 0 _
                                                                                            , vShiiresakiCD _
                                                                                            , vHaisoPatternCD _
                                                                                            , vNohinbi _
                                                                                            , rHaisoPatternList)
    End Function
    
    '************************************************************************
    '*  関数名      : cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup
    '*  機能概要    : 仕入先配送パターン設定を取得する。
    '*  引数        : ByVal vKigyoCD              ：企業CD
    '*              : ByVal vTenpoCD              ：店舗CD
    '*              : ByVal vBumonCD              ：部門CD
    '*              : ByVal vHacchubi             ：発注日
    '*              : ByVal vlngShiiresakiGroupCd ：仕入先グループCD
    '*              : ByVal vShiiresakiCD         ：仕入先CD
    '*              : ByVal vHaisoPatternCD       ：配送パターンCD
    '*              : ByVal vNohinbi              ：納品日
    '*              : ByRef rHaisoPatternList()   ：臨時締時間設定区分
    '*  戻り値      : 取得件数
    '*              : エラー ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
    '************************************************************************
    Function cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup(ByVal vKigyoCD _
                                                              ,ByVal vTenpoCD _
                                                              ,ByVal vBumonCD _
                                                              ,ByVal vHacchubi _
                                                              ,ByVal vlngShiiresakiGroupCd _
                                                              ,ByVal vShiiresakiCD _
                                                              ,ByVal vHaisoPatternCD _
                                                              ,ByVal vNohinbi _
                                                              ,ByRef rHaisoPatternList())
        Dim xIdx
        Dim xRet
        Dim xHaisoPatternCnt
        Dim xTempArr()
        Dim xTempCnt
        Dim xSql
        Dim xParameterList

        cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup = -99
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      [M_配送基本2014].[仕入先CD] AS 仕入先CD "
        xSql = xSql & "     ,[M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] AS 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "     ,0 AS 配送ﾊﾟﾀｰﾝ営業所CD "
        xSql = xSql & "     ,0 AS 配送ﾊﾟﾀｰﾝ店舗CD "
        xSql = xSql & "     ,0 AS 祝祭日休業設定 "
        xSql = xSql & "     ,[M_企業仕入先].[仕入先略称] AS 仕入先名 "
        xSql = xSql & "     ,[M_配送基本2014].[店舗営業所CD] "
        xSql = xSql & "     ,1 AS 配送区分 "
        xSql = xSql & "     ,ISNULL([M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称],'') AS 配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "     ,[M_店舗仕入先選択].[取引終了日] "
        xSql = xSql & "     ,[M_店舗仕入先選択].[優先順位] "
        xSql = xSql & "     ,0 AS 納品日1 "
        xSql = xSql & "     ,0 AS 納品日2 "
        xSql = xSql & "     ,0 AS 納品日3 "
        xSql = xSql & "     ,0 AS 納品日4 "
        xSql = xSql & "     ,0 AS 納品日5 "
        xSql = xSql & "     ,0 AS 納品日6 "
        xSql = xSql & "     ,0 AS 納品日7 "
        xSql = xSql & "FROM "
        xSql = xSql & "     (SELECT * "
        xSql = xSql & "      FROM [M_企業仕入先] "
        xSql = xSql & "      WHERE [企業CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        xSql = xSql & "      AND   ISNULL([発注未使用区分],0) <> 1 "
        xSql = xSql & "     ) AS M_企業仕入先 "
        xSql = xSql & "INNER JOIN "
        xSql = xSql & "     (SELECT * "
        xSql = xSql & "      FROM [M_店舗仕入先選択] "
        xSql = xSql & "      WHERE [企業CD] = ? "
        xSql = xSql & "      AND   [店舗CD] = ? "
        xSql = xSql & "      AND   [取引終了日] >= ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddVarchar(vHacchubi, 10)           '発注日
        xSql = xSql & "     ) AS M_店舗仕入先選択 "
        xSql = xSql & "     ON  [M_企業仕入先].[企業CD] = [M_店舗仕入先選択].[企業CD] "
        xSql = xSql & "     AND [M_企業仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD] "
        xSql = xSql & "INNER JOIN "
        xSql = xSql & "     (SELECT DISTINCT "
        xSql = xSql & "          [M_配送基本2014].[企業CD] "
        xSql = xSql & "         ,[M_配送基本2014].[仕入先CD] "
        xSql = xSql & "         ,[M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "         ,ISNULL([M_仕入先営業所設定].[営業所CD], 0) AS 店舗営業所CD "
        xSql = xSql & "      FROM [M_配送基本2014] "
        xSql = xSql & "      LEFT JOIN "
        xSql = xSql & "         (SELECT * "
        xSql = xSql & "          FROM [M_仕入先営業所設定] "
        xSql = xSql & "          WHERE [企業CD] = ? "
        xSql = xSql & "          AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        xSql = xSql & "         ) AS M_仕入先営業所設定 "
        xSql = xSql & "         ON  [M_配送基本2014].[企業CD] = [M_仕入先営業所設定].[企業CD] "
        xSql = xSql & "         AND [M_配送基本2014].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "
        xSql = xSql & "         AND [M_仕入先営業所設定].[店舗CD] = ? "
        xSql = xSql & "      WHERE [M_配送基本2014].[企業CD] = ? "
        xSql = xSql & "      AND   [M_配送基本2014].[店舗CD] IN (?, 0) "
        xSql = xSql & "      AND   [M_配送基本2014].[営業所CD] IN (ISNULL([M_仕入先営業所設定].[営業所CD], 0),0) "
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        If vlngShiiresakiGroupCd > 0 Then
            '引数の仕入先グループCDが設定されていれば条件追加
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [M_発注用仕入先ｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[企業CD] = ?"
            xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[店舗CD] = ?"
            xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先ｸﾞﾙｰﾌﾟCD] = ?"
            xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先CD] = [M_配送基本2014].[仕入先CD]"
            xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先区分] = 1"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(vKigyoCD, 8, 0)              '企業CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
            Call xParameterList.AddNumeric(vlngShiiresakiGroupCd, 4, 0) '仕入先ｸﾞﾙｰﾌﾟCD
        End If
        If Trim(CStr(vShiiresakiCD)) <> "" Then
            '引数の仕入先CDが設定されていれば条件追加
            xSql = xSql & "      AND   [M_配送基本2014].[仕入先CD] = ? "
            Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0) '仕入先CD
        End If
        
        If Trim(CStr(vHaisoPatternCD)) <> "" Then
            xSql = xSql & "      AND   [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0) '配送ﾊﾟﾀｰﾝCD
        End If
        xSql = xSql & "     ) AS M_配送基本2014 "
        xSql = xSql & "     ON  [M_店舗仕入先選択].[企業CD] = [M_配送基本2014].[企業CD] "
        xSql = xSql & "     AND [M_店舗仕入先選択].[仕入先CD] = [M_配送基本2014].[仕入先CD] "
        xSql = xSql & "    LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ "
        xSql = xSql & "        ON M_仕入先配送ﾊﾟﾀｰﾝ.企業CD = [M_配送基本2014].[企業CD] "
        xSql = xSql & "        AND M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD = [M_配送基本2014].[仕入先CD] "
        xSql = xSql & "        AND M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD = [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "ORDER BY [M_店舗仕入先選択].[優先順位], [M_配送基本2014].[仕入先CD], [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] "

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xHaisoPatternCnt, rHaisoPatternList, "cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup = -99
            Set xParameterList = Nothing
            Exit Function
        Case SQL_DATA_NONE
            cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup = 0
            Set xParameterList = Nothing
            Exit Function
        Case SQL_SUCCESS
            '戻り値に取得件数を設定し、営業所CDなど取得へ
            cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup = xHaisoPatternCnt
        End Select
        
        xParameterList.Clear()

        For xIdx = 0 To UBound(rHaisoPatternList, 2)
            xSql = ""
            xSql = xSql & "SELECT TOP 1 * "
            xSql = xSql & "FROM [M_配送基本2014] "
            xSql = xSql & "WHERE [企業CD] = ? "
            xSql = xSql & "AND   [店舗CD] IN (?, 0) "
            xSql = xSql & "AND   [仕入先CD] = ? "
            xSql = xSql & "AND   [営業所CD] IN (?, 0) "
            xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(vKigyoCD, 8, 0)                      '企業CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                      '店舗CD
            Call xParameterList.AddNumeric(rHaisoPatternList(0, xIdx), 9, 0)    '仕入先CD
            Call xParameterList.AddNumeric(rHaisoPatternList(6, xIdx), 4, 0)    '営業所CD
            Call xParameterList.AddNumeric(rHaisoPatternList(1, xIdx), 4, 0)    '配送ﾊﾟﾀｰﾝCD
            xSql = xSql & "ORDER BY [店舗CD] DESC, [営業所CD] DESC "

	        'RECOMPILE無しに設定する
	        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE
        
            'SQL実行
            Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup(vbs_order_cpt.asp)", ProgramID, DebugFlag)
            Case SQL_NG, SQL_DATA_NONE
                cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup = -99
                Set xParameterList = Nothing
                Exit Function
            Case SQL_SUCCESS
                '配送パターン設定の0の項目に値を設定
                rHaisoPatternList(2, xIdx) = xTempArr(2, 0)     '営業所CD
                rHaisoPatternList(3, xIdx) = xTempArr(3, 0)     '店舗CD
                rHaisoPatternList(4, xIdx) = xTempArr(19, 0)    '祝祭日休業設定
                rHaisoPatternList(11, xIdx) = xTempArr(5, 0)    '納品日1
                rHaisoPatternList(12, xIdx) = xTempArr(6, 0)    '納品日2
                rHaisoPatternList(13, xIdx) = xTempArr(7, 0)    '納品日3
                rHaisoPatternList(14, xIdx) = xTempArr(8, 0)    '納品日4
                rHaisoPatternList(15, xIdx) = xTempArr(9, 0)    '納品日5
                rHaisoPatternList(16, xIdx) = xTempArr(10, 0)   '納品日6
                rHaisoPatternList(17, xIdx) = xTempArr(11, 0)   '納品日7
            End Select
            
            xParameterList.Clear()
        
        Next
        
        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfGetShiiresakiHacchuDateTime
    '*  機能概要    : 最終発注日締時間を取得する。
    '*  引数        : vKigyo            ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vEigyoshoCD       ：営業所CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHaisoPatternCD_E ：配送パターン営業所CD
    '*              : vHaisoPatternCD_T ：配送パターン店舗CD
    '*              : vSpecialHoliDay   ：祝祭日休業設定
    '*              : vNohinbi          ：納品日
    '*              : rSpecialHaisoKbn  ：臨時設定区分
    '*              : rSpecialShimeKbn  ：臨時締時間設定区分
    '*  戻り値      : 設定有 ：発注締時間(YYYY/MM/DD hh:mm)
    '*              : 休日   ：99:99
    '*              : エラー ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Function cfGetShiiresakiHacchuDateTime(ByVal vKigyoCD _
                                          ,ByVal vTenpoCD _
                                          ,ByVal vShiiresakiCD _
                                          ,ByVal vEigyoshoCD _
                                          ,ByVal vHaisoPatternCD _
                                          ,ByVal vHaisoPatternCD_E _
                                          ,ByVal vHaisoPatternCD_T _
                                          ,ByVal vSpecialHoliDay _
                                          ,ByVal vNohinbi _
                                          ,ByRef rSpecialHaisoKbn _
                                          ,ByRef rSpecialShimeKbn)
        Dim xIdx
        Dim xRet
        Dim xRetWeek
        Dim xNohinYobiKbn
        Dim xHacchubi
        Dim xHaisoDataList()
        Dim xSql
        Dim xParameterList
        
        cfGetShiiresakiHacchuDateTime = -99

        '納品日の曜日区分を取得(日:1 ～ 土:7)
        xNohinYobiKbn = WeekDay(vNohinbi, 1)

        '指定納品日が店休日でないかチェックする
        Select Case cfCheckTenpoHoliday(vKigyoCD _
                                       ,vTenpoCD _
                                       ,vNohinbi)
        Case SQL_NG         'エラー
            cfGetShiiresakiHacchuDateTime = -99
            Exit Function
        Case SQL_SUCCESS    '店休日
            cfGetShiiresakiHacchuDateTime = "99:99"
            rSpecialHaisoKbn = "0"
            Exit Function
        Case SQL_DATA_NONE  '通常日
        End Select

        '臨時配送設定情報を取得する
        xRet = cfGetShiiresakiSpecialHaisoPattern(vKigyoCD, _
                                                  vTenpoCD, _
                                                  vShiiresakiCD, _
                                                  vEigyoshoCD, _
                                                  vHaisoPatternCD, _
                                                  vNohinbi)
        
        Select Case xRet
        Case -99            'エラー
            cfGetShiiresakiHacchuDateTime = -99
            Exit Function

        Case "0000/00/00"   '休日設定
            cfGetShiiresakiHacchuDateTime = "99:99"
            rSpecialHaisoKbn = "1"
            Exit Function

        Case ""             '臨時設定無し(基本設定データ取得)
            If CInt(vSpecialHoliDay) = 1 Then
                '祝祭日が休業の設定の場合
                Select Case cfCheckSpecialHoliday(vNohinbi)
                Case SQL_NG         'エラー
                    cfGetShiiresakiHacchuDateTime = -99
                    Exit Function
                    
                Case SQL_SUCCESS    '納品日が祝祭日
                    cfGetShiiresakiHacchuDateTime = "99:99"
                    rSpecialHaisoKbn = "1"
                    Exit Function
                    
                Case Else           '納品日が祝祭日以外
                    'SQL_DATA_NONE
                End Select
            End If
        
            '仕入先配送設定情報を取得する
            Select Case cfGetShiiresakiHaisoInfo(vKigyoCD, _
                                                 vTenpoCD, _
                                                 vShiiresakiCD, _
                                                 vEigyoshoCD, _
                                                 vHaisoPatternCD, _
                                                 vHaisoPatternCD_E, _
                                                 vHaisoPatternCD_T, _
                                                 xNohinYobiKbn, _
                                                 xHaisoDataList)
            Case SQL_NG         'エラー
                cfGetShiiresakiHacchuDateTime = -99
                Exit Function
            
            Case SQL_DATA_NONE
                cfGetShiiresakiHacchuDateTime = "99:99"
                rSpecialHaisoKbn = "0"
                Exit Function
                
            Case Else           'SQL_SUCCESS

                '取得した配送設定情報の"第何曜日"が0以上(特殊休日設定あり)かどうか
                If CInt(xHaisoDataList(1, 0)) > 0 Then
                    '0以上の場合、納品日が特殊休日に該当するかチェック
                    '引数の納品日が第何曜日か取得
                    xRetWeek = cfGetMonthWeekNumber(vNohinbi)
                    
                    For xIdx = 0 To UBound(xHaisoDataList, 2)
                        If CInt(xHaisoDataList(1, xIdx)) = Cint(xRetWeek) Then
                            '納品日が休日設定となっている
                            cfGetShiiresakiHacchuDateTime = "99:99"
                            rSpecialHaisoKbn = "1"
                            Exit Function
                        End If
                    Next
                End If
                
                '取得した配送設定情報のﾘｰﾄﾞﾀｲﾑから発注日を取得
                If CInt(xHaisoDataList(0, 0)) = -1 Then
                    '休日設定
                    cfGetShiiresakiHacchuDateTime = "99:99"
                    rSpecialHaisoKbn = "0"
                    Exit Function
                Else

                    '通常設定
                    xHacchubi = cfFormatDateYMD(DateAdd("d", CInt(xHaisoDataList(0, 0)) * -1, vNohinbi))
                    rSpecialHaisoKbn = "0" & xHacchubi

                End If
            End Select
        Case Else           '臨時配送設定あり
            rSpecialHaisoKbn = "2" & xRet
            xHacchubi = xRet

        End Select

        '発注日の締時間を取得する
        xRet = cfGetShiireShimeTime(vKigyoCD, _
                                    vTenpoCD, _
                                    vShiiresakiCD, _
                                    vEigyoshoCD, _
                                    vHaisoPatternCD, _
                                    xHacchubi, _
                                    rSpecialShimeKbn)
        
        Select Case xRet
        Case SQL_NG     'エラー
            cfGetShiiresakiHacchuDateTime = -99
            Exit Function
                    
        Case ""         'データ無し
            cfGetShiiresakiHacchuDateTime = "99:99"
            rSpecialShimeKbn = "0"
        
        Case Else
            cfGetShiiresakiHacchuDateTime = xHacchubi & " " & xRet  'YYYY/MM/DD hh:mm
            rSpecialShimeKbn = rSpecialShimeKbn & xRet
        End Select

    End Function

    '************************************************************************
    '*  関数名      : cfGetShiiresakiSpecialHaisoPattern
    '*  機能概要    : 臨時配送設定情報を取得し、発注日を返す。
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vEigyoshoCD       ：営業所CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vNohinbi          ：納品日
    '*  戻り値      : データ有 ：発注日(YYYY/MM/DD)
    '*              : データ無 ：""
    '*              : エラー   ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfGetShiiresakiSpecialHaisoPattern(ByVal vKigyoCD _
                                               ,ByVal vTenpoCD _
                                               ,ByVal vShiiresakiCD _
                                               ,ByVal vEigyoshoCD _
                                               ,ByVal vHaisoPatternCD _
                                               ,ByVal vNohinbi)
        Dim xSql
        Dim xTempArr()
        Dim xTempCnt
        Dim xParameterList
        
        cfGetShiiresakiSpecialHaisoPattern = -99
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT TOP 1"
        xSql = xSql & "  [企業CD] "
        xSql = xSql & " ,[営業所CD] "
        xSql = xSql & " ,[店舗CD] "
        xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & " ,[日付] "
        xSql = xSql & " ,[発注日] "
        xSql = xSql & " ,[休日区分] "
        xSql = xSql & "FROM [M_仕入先ｶﾚﾝﾀﾞ] "
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "AND   [日付] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] IN (?, 99999) "
        xSql = xSql & "AND   [営業所CD] IN (?, 0) "
        xSql = xSql & "AND   [店舗CD] IN (?, 0) "
        xSql = xSql & "AND   [企業CD] IN (?, 0) "
        xSql = xSql & "ORDER BY [店舗CD] DESC, [営業所CD] DESC, [企業CD] DESC, [配送ﾊﾟﾀｰﾝCD], [休日区分] DESC "
        Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)     '仕入先CD
        Call xParameterList.AddVarchar(vNohinbi, 10)            '日付
        Call xParameterList.AddNumeric(vHaisoPatternCD, 5, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(vEigyoshoCD, 8, 0)       '営業所CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetShiiresakiSpecialHaisoPattern(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetShiiresakiSpecialHaisoPattern = -99
        Case SQL_DATA_NONE
            cfGetShiiresakiSpecialHaisoPattern = ""
        Case SQL_SUCCESS
            If CInt(xTempArr(6, 0)) = 0 Then
                '休日設定区分が休日の場合
                cfGetShiiresakiSpecialHaisoPattern = "0000/00/00"
            Else
                '休日設定区分が配送の場合
                cfGetShiiresakiSpecialHaisoPattern = CStr(xTempArr(5, 0))
            End If
        End Select

        Set xParameterList = Nothing

    End Function


    '************************************************************************
    '*  関数名      : cfGetShiiresakiHaisoInfo
    '*  機能概要    : 指定配送パターン納品曜日の配送情報・休日設定情報を取得する
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vEigyoshoCD       ：営業所CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHaisoPatternCD_E ：配送パターン営業所CD
    '*              : vHaisoPatternCD_T ：配送パターン店舗CD
    '*              : vNohinYobiKbn     ：納品曜日区分
    '*              : rArrHaisoData()   ：配送データ(配列)
    '*  戻り値      : データ有 ：SQL_SUCCESS
    '*              : データ無 ：SQL_DATA_NONE
    '*              : エラー   ：SQL_NG
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfGetShiiresakiHaisoInfo(ByVal vKigyoCD _
                                     ,ByVal vTenpoCD _
                                     ,ByVal vShiiresakiCD _
                                     ,ByVal vEigyoshoCD _
                                     ,ByVal vHaisoPatternCD _
                                     ,ByVal vHaisoPatternCD_E _
                                     ,ByVal vHaisoPatternCD_T _
                                     ,ByVal vNohinYobiKbn _
                                     ,ByRef rArrHaisoData())
        Dim xSql
        Dim xTempCnt
        Dim xParameterList
        
        cfGetShiiresakiHaisoInfo = SQL_NG
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "  [M_配送基本2014].[納品日" & vNohinYobiKbn & "] AS ﾘｰﾄﾞﾀｲﾑ "
        xSql = xSql & " ,ISNULL([M_配送休日設定].[第何曜日], 0) AS 第何曜日 "
        xSql = xSql & "FROM [M_配送基本2014] "
        xSql = xSql & "LEFT JOIN [M_配送休日設定] "
        xSql = xSql & "     ON  [M_配送基本2014].[企業CD] = [M_配送休日設定].[企業CD] "
        xSql = xSql & "     AND [M_配送基本2014].[仕入先CD] = [M_配送休日設定].[仕入先CD] "
        xSql = xSql & "     AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = [M_配送休日設定].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "     AND [M_配送基本2014].[営業所CD] = [M_配送休日設定].[営業所CD] "
        xSql = xSql & "     AND [M_配送基本2014].[店舗CD] = [M_配送休日設定].[店舗CD] "
        xSql = xSql & "     AND [M_配送休日設定].[曜日] = ? "
        Call xParameterList.AddNumeric(vNohinYobiKbn, 1, 0)     '曜日
        xSql = xSql & "WHERE [M_配送基本2014].[企業CD] = ? "
        xSql = xSql & "AND   [M_配送基本2014].[仕入先CD] = ? "
        xSql = xSql & "AND   [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   [M_配送基本2014].[営業所CD] = ? "
        xSql = xSql & "AND   [M_配送基本2014].[店舗CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)     '仕入先CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(vHaisoPatternCD_E, 4, 0) '営業所CD
        Call xParameterList.AddNumeric(vHaisoPatternCD_T, 4, 0) '店舗CD

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rArrHaisoData, "cfGetShiiresakiHaisoInfo(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetShiiresakiHaisoInfo = SQL_NG
            
        Case SQL_DATA_NONE
            cfGetShiiresakiHaisoInfo = SQL_DATA_NONE
            
        Case Else
            'SQL_SUCCESS
            cfGetShiiresakiHaisoInfo = SQL_SUCCESS
            
        End Select

        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfGetShiireShimeTime
    '*  機能概要    : 仕入先配送パターンの発注締時間を取得する
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vEigyoshoCD       ：営業所CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHacchubi         ：発注日
    '*              : rSpecialHaisoKbn  ：臨時設定区分
    '*  戻り値      : データ有 ：締時間(hh:mm)
    '*              : データ無 ：""
    '*              : エラー   ：SQL_NG
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfGetShiireShimeTime(ByVal vKigyoCD _
                                 ,ByVal vTenpoCD _
                                 ,ByVal vShiiresakiCD _
                                 ,ByVal vEigyoshoCD _
                                 ,ByVal vHaisoPatternCD _
                                 ,ByVal vHacchubi _
                                 ,ByRef rSpecialHaisoKbn)
        Dim xSql
        Dim xTempArr()
        Dim xTempCnt
        Dim xParameterList
        Dim xWkYobi
        
        cfGetShiireShimeTime = SQL_NG
        
        xWkYobi = WeekDay(vHacchubi, 1)
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT TOP 1"
        xSql = xSql & "  [発注締時間] "
        xSql = xSql & " ,[発注日] "
        xSql = xSql & "FROM [M_発注締時間] "
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "AND   [企業CD] IN (0, ?) "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] IN (99999, ?) "
        xSql = xSql & "AND   [店舗CD] IN (0, ?) "
        xSql = xSql & "AND   [営業所CD] IN (0, ?) "
        xSql = xSql & "AND   (   [発注曜日] = ? "
        xSql = xSql & "       OR [発注日] = ?) "
        xSql = xSql & "AND   [当日納品区分] = 0 "
        Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)     '仕入先CD
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 5, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(vEigyoshoCD, 4, 0)       '営業所CD
        Call xParameterList.AddNumeric(xWkYobi, 1, 0)           '発注曜日
        Call xParameterList.AddVarchar(vHacchubi, 10)           '発注日
        xSql = xSql & "ORDER BY [発注日], [店舗CD] DESC, [営業所CD] DESC, [企業CD] DESC, [配送ﾊﾟﾀｰﾝCD]"

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetShiireShimeTime(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetShiireShimeTime = SQL_NG
            
        Case SQL_DATA_NONE
            cfGetShiireShimeTime = ""
            
        Case Else
            'SQL_SUCCESS
            cfGetShiireShimeTime = xTempArr(0, 0)
            If CStr(xTempArr(1, 0)) = "9999/99/99" Then
                '基本設定
                rSpecialHaisoKbn = 0
            Else
                '臨時設定
                rSpecialHaisoKbn = 2
            End If
            
        End Select

        Set xParameterList = Nothing

    End Function    

    '************************************************************************
    '*  関数名      : cfGetHaisobumonHaisoPattern
    '*  機能概要    : 配送部門配送パターンを取得する
    '*  引数        : vHacchuJyokyoDate     ：発注状況一覧作成日時
    '*              : vKigyo                ：企業CD
    '*              : vTenpoCD              ：店舗CD
    '*              : vBumonCD              ：部門CD
    '*              : vHacchubi             ：発注日
    '*              : vHaisoBumonCD         ：配送部門CD
    '*              : vHaisoPatternCD       ：配送パターンCD
    '*              : vNohinbi              ：納品日
    '*              : vProcID               ：遷移元画面ID
    '*              : rHaisoPatternList()   ：臨時締時間設定区分
    '*  戻り値      : 取得件数
    '*              : エラー ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '*              : Rev 16.10.27 No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ) by 力久
    '*              : Rev 21.8.11   No.253 SESSIONID削除 AspitID追加 by 横尾  
    '************************************************************************
    Function cfGetHaisobumonHaisoPattern(ByVal vHacchuJyokyoDate _
                                        ,ByVal vKigyoCD _
                                        ,ByVal vTenpoCD _
                                        ,ByVal vBumonCD _
                                        ,ByVal vHacchubi _
                                        ,ByVal vHaisoBumonCD _
                                        ,ByVal vHaisoPatternCD _
                                        ,ByVal vNohinbi _
                                        ,ByVal vProcID _
                                        ,ByRef rHaisoPatternList())
        Dim xIdx
        Dim xRet
        Dim xHaisoPatternCnt
        Dim xTempArr()
        Dim xTempCnt
        Dim xSql
        Dim xParameterList

        cfGetHaisobumonHaisoPattern = -99
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      [M_配送部門用配送基本2014].[配送部門CD] AS 配送部門CD "
        xSql = xSql & "     ,[M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] AS 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "     ,0 AS 配送ﾊﾟﾀｰﾝ地区CD "
        xSql = xSql & "     ,0 AS 配送ﾊﾟﾀｰﾝ店舗CD "
        xSql = xSql & "     ,0 AS 祝祭日休業設定 "
        xSql = xSql & "     ,[M_店舗].[店舗名称] AS 配送部門名 "
        xSql = xSql & "     ,[M_配送部門用配送基本2014].[地区CD] AS 店舗地区CD "
        xSql = xSql & "     ,99999 AS 優先順位 "
        xSql = xSql & "FROM "
        xSql = xSql & "     (SELECT [M_店舗].* "
        xSql = xSql & "      FROM [M_店舗] "
        xSql = xSql & "      LEFT JOIN [M_店舗詳細]"
        xSql = xSql & "         ON  [M_店舗詳細].[企業CD] = [M_店舗].[企業CD] "
        xSql = xSql & "         AND [M_店舗詳細].[店舗CD] = [M_店舗].[店舗CD] "
        xSql = xSql & "      WHERE [M_店舗].[企業CD] = ? "
        xSql = xSql & "      AND   [M_店舗].[店舗区分] = 2 "
        xSql = xSql & "      AND   [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] >= ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddVarchar(vHacchubi, 10)           'ASPITﾃﾞｰﾀ終了日付
        xSql = xSql & "     ) AS M_店舗 "
        xSql = xSql & "INNER JOIN "
        xSql = xSql & "     (SELECT DISTINCT "
        xSql = xSql & "          [M_配送部門用配送基本2014].[企業CD] "
        xSql = xSql & "         ,[M_配送部門用配送基本2014].[配送部門CD] "
        xSql = xSql & "         ,[M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "         ,[M_店舗].[地区CD] "
        xSql = xSql & "      FROM [M_配送部門用配送基本2014] "
        xSql = xSql & "      LEFT JOIN "
        xSql = xSql & "         (SELECT * "
        xSql = xSql & "          FROM [M_店舗] "
        xSql = xSql & "          WHERE [企業CD] = ? "
        xSql = xSql & "          AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        xSql = xSql & "         ) AS M_店舗 "
        xSql = xSql & "         ON  [M_配送部門用配送基本2014].[企業CD] = [M_店舗].[企業CD] "
        xSql = xSql & "         AND [M_店舗].[店舗CD] = ? "
        xSql = xSql & "      WHERE [M_配送部門用配送基本2014].[企業CD] = ? "
        xSql = xSql & "      AND   [M_配送部門用配送基本2014].[店舗CD] IN (?, 0) "
        xSql = xSql & "      AND   [M_配送部門用配送基本2014].[地区CD] IN ([M_店舗].[地区CD], 0) "
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        If Trim(CStr(vHaisoBumonCD)) <> "" Then
            '引数の仕入先CDが設定されていれば条件追加
            xSql = xSql & "      AND   [M_配送部門用配送基本2014].[配送部門CD] = ? "
            Call xParameterList.AddNumeric(vHaisoBumonCD, 4, 0) '配送部門CD
        End If
        
        If Trim(CStr(vProcID)) <> "THF100_Input" And Trim(CStr(vHacchuJyokyoDate)) = "" And Trim(CStr(vHaisoPatternCD)) <> ""  _
         Or Trim(CStr(vProcID)) = "THF100_Circle" Then
            '発注条件設定から発注入力へ遷移して配送ﾊﾟﾀｰﾝを指定して検索した場合 
            ' Or 発注状況一覧の「〇」か「☆」のリンクから発注入力へ遷移して検索した場合 →配送ﾊﾟﾀｰﾝCDを指定する
            xSql = xSql & "      AND   [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0) '配送ﾊﾟﾀｰﾝCD
            
        ElseIf Trim(CStr(vProcID)) = "THF100_Input" And Trim(CStr(vHacchuJyokyoDate)) <> "" Then
            xSql = xSql & "      AND   [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] IN ( "
            xSql = xSql & "                 SELECT [配送ﾊﾟﾀｰﾝCD] "
            xSql = xSql & "                 FROM [WH_発注状況一覧2014] "
            xSql = xSql & "                 WHERE [作成日時] = ? "
            xSql = xSql & "                 AND   [AspitID] = ? "
            xSql = xSql & "                 AND   [企業CD] = ? "
            xSql = xSql & "                 AND   [配送部門CD] = ? "
            xSql = xSql & "                 AND   [発注日] = ? "
            xSql = xSql & "                 AND   [選択] = 1) "
            Call xParameterList.AddVarchar(vHacchuJyokyoDate, 19)   '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID
            Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
            Call xParameterList.AddNumeric(vHaisoBumonCD, 4, 0)     '配送部門CD
            Call xParameterList.AddVarchar(vHacchubi, 10)           '発注日
        End If
        xSql = xSql & "     ) AS M_配送部門用配送基本2014 "
        xSql = xSql & "     ON  [M_配送部門用配送基本2014].[企業CD] = [M_店舗].[企業CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[配送部門CD] = [M_店舗].[店舗CD] "
        xSql = xSql & "WHERE [M_店舗].[店舗CD] = "
        xSql = xSql & "     ISNULL((SELECT [配送部門CD] "
        xSql = xSql & "             FROM [M_配送店舗設定] "
        xSql = xSql & "             WHERE [企業CD] = ? "
        xSql = xSql & "             AND   [店舗CD] = ?), 0) "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        xSql = xSql & "OR    [M_店舗].[店舗CD] IN ( "
        xSql = xSql & "         SELECT [M_企業食材].[配送部門CD] "
        xSql = xSql & "         FROM [M_企業食材] "
        xSql = xSql & "         LEFT JOIN ( "
        xSql = xSql & "             SELECT * "
        xSql = xSql & "             FROM [M_使用食材選択] "
        xSql = xSql & "             WHERE [区分] = 0 "
        xSql = xSql & "             ) AS WK_業態食材 "
        xSql = xSql & "             ON  [M_企業食材].[企業CD] = [WK_業態食材].[企業CD] "
        xSql = xSql & "             AND [WK_業態食材].[KeyCD] = "
        xSql = xSql & "                     (SELECT [業態CD] "
        xSql = xSql & "                      FROM [M_店舗] "
        xSql = xSql & "                      WHERE [企業CD] = ? "
        xSql = xSql & "                      AND   [店舗CD] = ?) "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        xSql = xSql & "             AND [M_企業食材].[企業食材CD] = [WK_業態食材].[企業食材CD] "
        xSql = xSql & "         LEFT JOIN ( "
        xSql = xSql & "             SELECT * "
        xSql = xSql & "             FROM [M_使用食材選択] "
        xSql = xSql & "             WHERE [区分] = 1 "
        xSql = xSql & "             ) AS WK_店舗食材 "
        xSql = xSql & "             ON  [M_企業食材].[企業CD] = [WK_店舗食材].[企業CD] "
        xSql = xSql & "             AND [WK_店舗食材].[KeyCD] = ? "
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        xSql = xSql & "             AND [M_企業食材].[企業食材CD] = [WK_店舗食材].[企業食材CD] "
        xSql = xSql & "         WHERE [M_企業食材].[企業CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        xSql = xSql & "         AND   [WK_業態食材].[企業食材CD] IS NULL "
        xSql = xSql & "         AND   [WK_店舗食材].[企業食材CD] IS NULL) "
        xSql = xSql & "ORDER BY [M_配送部門用配送基本2014].[配送部門CD], [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] "

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xHaisoPatternCnt, rHaisoPatternList, "cfGetHaisobumonHaisoPattern(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetHaisobumonHaisoPattern = -99
            Set xParameterList = Nothing
            Exit Function
        Case SQL_DATA_NONE
            cfGetHaisobumonHaisoPattern = 0
            Set xParameterList = Nothing
            Exit Function
        Case SQL_SUCCESS
            '戻り値に取得件数を設定し、地区CDなど取得へ
            cfGetHaisobumonHaisoPattern = xHaisoPatternCnt
        End Select
        
        xParameterList.Clear()

        For xIdx = 0 To UBound(rHaisoPatternList, 2)
            xSql = ""
            xSql = xSql & "SELECT TOP 1 * "
            xSql = xSql & "FROM [M_配送部門用配送基本2014] "
            xSql = xSql & "WHERE [企業CD] = ? "
            xSql = xSql & "AND   [配送部門CD] = ? "
            xSql = xSql & "AND   [店舗CD] IN (?, 0) "
            xSql = xSql & "AND   [地区CD] IN (?, 0) "
            xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(vKigyoCD, 8, 0)                      '企業CD
            Call xParameterList.AddNumeric(rHaisoPatternList(0, xIdx), 4, 0)    '配送部門CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                      '店舗CD
            Call xParameterList.AddNumeric(rHaisoPatternList(6, xIdx), 4, 0)    '地区CD
            Call xParameterList.AddNumeric(rHaisoPatternList(1, xIdx), 4, 0)    '配送ﾊﾟﾀｰﾝCD
            xSql = xSql & "ORDER BY [店舗CD] DESC, [地区CD] DESC "
 
	        'RECOMPILE無しに設定する
	        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE
       
            'SQL実行
            Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetHaisobumonHaisoPattern(vbs_order_cpt.asp)", ProgramID, DebugFlag)
            Case SQL_NG, SQL_DATA_NONE
                cfGetHaisobumonHaisoPattern = -99
                Set xParameterList = Nothing
                Exit Function
            Case SQL_SUCCESS
                '配送パターン設定の0の項目に値を設定
                rHaisoPatternList(2, xIdx) = xTempArr(3, 0)     '地区CD
                rHaisoPatternList(3, xIdx) = xTempArr(4, 0)     '店舗CD
                rHaisoPatternList(4, xIdx) = xTempArr(12, 0)    '祝祭日休業設定
            End Select
            
            xParameterList.Clear()
        
        Next
        
        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfGetHaisobumonHaisoPatternDetail
    '*  機能概要    : 配送部門配送パターンを取得する
    '*  引数        : vKigyo                ：企業CD
    '*              : vTenpoCD              ：店舗CD
    '*              : vBumonCD              ：部門CD
    '*              : vHacchubi             ：発注日
    '*              : vHaisoBumonCD         ：配送部門CD
    '*              : vHaisoPatternCD       ：配送パターンCD
    '*              : vNohinbi              ：納品日
    '*              : rHaisoPatternList()   ：臨時締時間設定区分
    '*  戻り値      : 取得件数
    '*              : エラー ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 仕入先グループ追加対応 by 吉村
    '************************************************************************
    Function cfGetHaisobumonHaisoPatternDetail(ByVal vKigyoCD _
                                        ,ByVal vTenpoCD _
                                        ,ByVal vBumonCD _
                                        ,ByVal vHacchubi _
                                        ,ByVal vHaisoBumonCD _
                                        ,ByVal vHaisoPatternCD _
                                        ,ByVal vNohinbi _
                                        ,ByRef rHaisoPatternList())
        cfGetHaisobumonHaisoPatternDetail = cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup(vKigyoCD _
                                                                                            , vTenpoCD _
                                                                                            , vBumonCD _
                                                                                            , vHacchubi _
                                                                                            , 0 _
                                                                                            , vHaisoBumonCD _
                                                                                            , vHaisoPatternCD _
                                                                                            , vNohinbi _
                                                                                            , rHaisoPatternList)
    End Function
    '************************************************************************
    '*  関数名      : cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup
    '*  機能概要    : 配送部門配送パターンを取得する
    '*  引数        : ByVal vKigyoCD              ：企業CD
    '*              : ByVal vTenpoCD              ：店舗CD
    '*              : ByVal vBumonCD              ：部門CD
    '*              : ByVal vHacchubi             ：発注日
    '*              : ByVal vlngShiiresakiGroupCd ：仕入先グループCD
    '*              : ByVal vHaisoBumonCD         ：配送部門CD
    '*              : ByVal vHaisoPatternCD       ：配送パターンCD
    '*              : ByVal vNohinbi              ：納品日
    '*              : ByRef rHaisoPatternList()   ：臨時締時間設定区分
    '*  戻り値      : 取得件数
    '*              : エラー ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
    '************************************************************************
    Function cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup(ByVal vKigyoCD _
                                                              ,ByVal vTenpoCD _
                                                              ,ByVal vBumonCD _
                                                              ,ByVal vHacchubi _
                                                              ,ByVal vlngShiiresakiGroupCd _
                                                              ,ByVal vHaisoBumonCD _
                                                              ,ByVal vHaisoPatternCD _
                                                              ,ByVal vNohinbi _
                                                              ,ByRef rHaisoPatternList())
        Dim xIdx
        Dim xRet
        Dim xHaisoPatternCnt
        Dim xTempArr()
        Dim xTempCnt
        Dim xSql
        Dim xParameterList

        cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup = -99
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      [M_配送部門用配送基本2014].[配送部門CD] AS 配送部門CD "
        xSql = xSql & "     ,[M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] AS 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "     ,0 AS 配送ﾊﾟﾀｰﾝ地区CD "
        xSql = xSql & "     ,0 AS 配送ﾊﾟﾀｰﾝ店舗CD "
        xSql = xSql & "     ,0 AS 祝祭日休業設定 "
        xSql = xSql & "     ,[M_店舗].[店舗名称] AS 配送部門名 "
        xSql = xSql & "     ,[M_配送部門用配送基本2014].[地区CD] AS 店舗地区CD "
        xSql = xSql & "     ,2 AS 配送区分 "
        xSql = xSql & "     ,ISNULL([M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称],'') AS 配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "     ,[M_店舗].[ASPITﾃﾞｰﾀ終了日付] AS 取引終了日 "
        xSql = xSql & "     ,999999 AS 優先順位 "
        xSql = xSql & "     ,0 AS 納品日1 "
        xSql = xSql & "     ,0 AS 納品日2 "
        xSql = xSql & "     ,0 AS 納品日3 "
        xSql = xSql & "     ,0 AS 納品日4 "
        xSql = xSql & "     ,0 AS 納品日5 "
        xSql = xSql & "     ,0 AS 納品日6 "
        xSql = xSql & "     ,0 AS 納品日7 "
        xSql = xSql & "FROM "
        xSql = xSql & "     (SELECT [M_店舗].*,[M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] "
        xSql = xSql & "      FROM [M_店舗] "
        xSql = xSql & "      LEFT JOIN [M_店舗詳細]"
        xSql = xSql & "         ON  [M_店舗詳細].[企業CD] = [M_店舗].[企業CD] "
        xSql = xSql & "         AND [M_店舗詳細].[店舗CD] = [M_店舗].[店舗CD] "
        xSql = xSql & "      WHERE [M_店舗].[企業CD] = ? "
        xSql = xSql & "      AND   [M_店舗].[店舗区分] = 2 "
        xSql = xSql & "      AND   [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] >= ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddVarchar(vHacchubi, 10)           'ASPITﾃﾞｰﾀ終了日付
        xSql = xSql & "     ) AS M_店舗 "
        xSql = xSql & "INNER JOIN "
        xSql = xSql & "     (SELECT DISTINCT "
        xSql = xSql & "          [M_配送部門用配送基本2014].[企業CD] "
        xSql = xSql & "         ,[M_店舗].[地区CD] "
        xSql = xSql & "         ,[M_配送部門用配送基本2014].[配送部門CD] "
        xSql = xSql & "         ,[M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "      FROM [M_配送部門用配送基本2014] "
        xSql = xSql & "      LEFT JOIN "
        xSql = xSql & "         (SELECT * "
        xSql = xSql & "          FROM [M_店舗] "
        xSql = xSql & "          WHERE [企業CD] = ? "
        xSql = xSql & "          AND   [店舗CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        xSql = xSql & "         ) AS M_店舗 "
        xSql = xSql & "         ON  [M_配送部門用配送基本2014].[企業CD] = [M_店舗].[企業CD] "
        xSql = xSql & "         AND [M_店舗].[店舗CD] = ? "
        xSql = xSql & "      WHERE [M_配送部門用配送基本2014].[企業CD] = ? "
        xSql = xSql & "      AND   [M_配送部門用配送基本2014].[店舗CD] IN (?, 0) "
        xSql = xSql & "      AND   [M_配送部門用配送基本2014].[地区CD] IN ([M_店舗].[地区CD], 0) "
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        If vlngShiiresakiGroupCd > 0 Then
            '引数の仕入先グループCDが設定されていれば条件追加
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [M_発注用仕入先ｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[企業CD] = ?"
            xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[店舗CD] = ?"
            xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先ｸﾞﾙｰﾌﾟCD] = ?"
            xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先CD] = [M_配送部門用配送基本2014].[配送部門CD]"
            xSql = xSql & " AND [M_発注用仕入先ｸﾞﾙｰﾌﾟ].[仕入先区分] = 2"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(vKigyoCD, 8, 0)              '企業CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
            Call xParameterList.AddNumeric(vlngShiiresakiGroupCd, 4, 0) '仕入先ｸﾞﾙｰﾌﾟCD
        End If
        If Trim(CStr(vHaisoBumonCD)) <> "" Then
            '引数の配送部門CDが設定されていれば条件追加
            xSql = xSql & "      AND   [M_配送部門用配送基本2014].[配送部門CD] = ? "
            Call xParameterList.AddNumeric(vHaisoBumonCD, 4, 0) '配送部門CD
        End If
        
        If Trim(CStr(vHaisoPatternCD)) <> "" Then
            xSql = xSql & "      AND   [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0) '配送ﾊﾟﾀｰﾝCD
        End If
        xSql = xSql & "     ) AS M_配送部門用配送基本2014 "
        xSql = xSql & "     ON  [M_配送部門用配送基本2014].[企業CD] = [M_店舗].[企業CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[配送部門CD] = [M_店舗].[店舗CD] "
        
        xSql = xSql & "LEFT JOIN M_配送ﾊﾟﾀｰﾝ"
        xSql = xSql & "     ON  [M_配送部門用配送基本2014].[企業CD] = [M_配送ﾊﾟﾀｰﾝ].[企業CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] = [M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "WHERE [M_店舗].[店舗CD] = "
        xSql = xSql & "     ISNULL((SELECT [配送部門CD] "
        xSql = xSql & "             FROM [M_配送店舗設定] "
        xSql = xSql & "             WHERE [企業CD] = ? "
        xSql = xSql & "             AND   [店舗CD] = ?), 0) "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        xSql = xSql & "OR    [M_店舗].[店舗CD] IN ( "
        xSql = xSql & "         SELECT [M_企業食材].[配送部門CD] "
        xSql = xSql & "         FROM [M_企業食材] "
        xSql = xSql & "         LEFT JOIN ( "
        xSql = xSql & "             SELECT * "
        xSql = xSql & "             FROM [M_使用食材選択] "
        xSql = xSql & "             WHERE [区分] = 0 "
        xSql = xSql & "             ) AS WK_業態食材 "
        xSql = xSql & "             ON  [M_企業食材].[企業CD] = [WK_業態食材].[企業CD] "
        xSql = xSql & "             AND [WK_業態食材].[KeyCD] = "
        xSql = xSql & "                     (SELECT [業態CD] "
        xSql = xSql & "                      FROM [M_店舗] "
        xSql = xSql & "                      WHERE [企業CD] = ? "
        xSql = xSql & "                      AND   [店舗CD] = ?) "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        xSql = xSql & "             AND [M_企業食材].[企業食材CD] = [WK_業態食材].[企業食材CD] "
        xSql = xSql & "         LEFT JOIN ( "
        xSql = xSql & "             SELECT * "
        xSql = xSql & "             FROM [M_使用食材選択] "
        xSql = xSql & "             WHERE [区分] = 1 "
        xSql = xSql & "             ) AS WK_店舗食材 "
        xSql = xSql & "             ON  [M_企業食材].[企業CD] = [WK_店舗食材].[企業CD] "
        xSql = xSql & "             AND [WK_店舗食材].[KeyCD] = ? "
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        xSql = xSql & "             AND [M_企業食材].[企業食材CD] = [WK_店舗食材].[企業食材CD] "
        xSql = xSql & "         WHERE [M_企業食材].[企業CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        xSql = xSql & "         AND   [WK_業態食材].[企業食材CD] IS NULL "
        xSql = xSql & "         AND   [WK_店舗食材].[企業食材CD] IS NULL) "
        xSql = xSql & "ORDER BY [M_配送部門用配送基本2014].[配送部門CD], [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] "

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xHaisoPatternCnt, rHaisoPatternList, "cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup = -99
            Set xParameterList = Nothing
            Exit Function
        Case SQL_DATA_NONE
            cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup = 0
            Set xParameterList = Nothing
            Exit Function
        Case SQL_SUCCESS
            '戻り値に取得件数を設定し、地区CDなど取得へ
            cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup = xHaisoPatternCnt
        End Select
        
        xParameterList.Clear()

        For xIdx = 0 To UBound(rHaisoPatternList, 2)
            xSql = ""
            xSql = xSql & "SELECT TOP 1 * "
            xSql = xSql & "FROM [M_配送部門用配送基本2014] "
            xSql = xSql & "WHERE [企業CD] = ? "
            xSql = xSql & "AND   [配送部門CD] = ? "
            xSql = xSql & "AND   [店舗CD] IN (?, 0) "
            xSql = xSql & "AND   [地区CD] IN (?, 0) "
            xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(vKigyoCD, 8, 0)                      '企業CD
            Call xParameterList.AddNumeric(rHaisoPatternList(0, xIdx), 4, 0)    '配送部門CD
            Call xParameterList.AddNumeric(vTenpoCD, 4, 0)                      '店舗CD
            Call xParameterList.AddNumeric(rHaisoPatternList(6, xIdx), 4, 0)    '地区CD
            Call xParameterList.AddNumeric(rHaisoPatternList(1, xIdx), 4, 0)    '配送ﾊﾟﾀｰﾝCD
            xSql = xSql & "ORDER BY [店舗CD] DESC, [地区CD] DESC "
 
	        'RECOMPILE無しに設定する
	        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE
       
            'SQL実行
            Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup(vbs_order_cpt.asp)", ProgramID, DebugFlag)
            Case SQL_NG, SQL_DATA_NONE
                cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup = -99
                Set xParameterList = Nothing
                Exit Function
            Case SQL_SUCCESS
                '配送パターン設定の0の項目に値を設定
                rHaisoPatternList(2, xIdx) = xTempArr(3, 0)     '地区CD
                rHaisoPatternList(3, xIdx) = xTempArr(4, 0)     '店舗CD
                rHaisoPatternList(4, xIdx) = xTempArr(12, 0)    '祝祭日休業設定
                rHaisoPatternList(11, xIdx) = xTempArr(5, 0)    '納品日1
                rHaisoPatternList(12, xIdx) = xTempArr(6, 0)    '納品日2
                rHaisoPatternList(13, xIdx) = xTempArr(7, 0)    '納品日3
                rHaisoPatternList(14, xIdx) = xTempArr(8, 0)    '納品日4
                rHaisoPatternList(15, xIdx) = xTempArr(9, 0)    '納品日5
                rHaisoPatternList(16, xIdx) = xTempArr(10, 0)   '納品日6
                rHaisoPatternList(17, xIdx) = xTempArr(11, 0)   '納品日7
            End Select
            
            xParameterList.Clear()
        
        Next
        
        Set xParameterList = Nothing

    End Function
    '************************************************************************
    '*  関数名      : cfGetHaisobumonHacchuDateTime
    '*  機能概要    : 最終発注日締時間を取得する(配送部門)
    '*  引数        : vKigyo            ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vChikuCD          ：地区CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHaisoPatternCD_C ：配送パターン地区CD
    '*              : vHaisoPatternCD_T ：配送パターン店舗CD
    '*              : vSpecialHoliDay   ：祝祭日休業設定
    '*              : vNohinbi          ：納品日
    '*              : rSpecialHaisoKbn  ：臨時設定区分
    '*              : rSpecialShimeKbn  ：臨時締時間設定区分
    '*  戻り値      : 設定有 ：発注締時間(YYYY/MM/DD hh:mm)
    '*              : 休日   ：99:99
    '*              : エラー ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Function cfGetHaisobumonHacchuDateTime(ByVal vKigyoCD _
                                          ,ByVal vTenpoCD _
                                          ,ByVal vChikuCD _
                                          ,ByVal vHaisoBumonCD _
                                          ,ByVal vHaisoPatternCD _
                                          ,ByVal vHaisoPatternCD_C _
                                          ,ByVal vHaisoPatternCD_T _
                                          ,ByVal vSpecialHoliDay _
                                          ,ByVal vNohinbi _
                                          ,ByRef rSpecialHaisoKbn _
                                          ,ByRef rSpecialShimeKbn)
        Dim xIdx
        Dim xRet
        Dim xRetWeek
        Dim xNohinYobiKbn
        Dim xHacchubi
        Dim xHaisoDataList()
        Dim xSql
        Dim xParameterList
        
        cfGetHaisobumonHacchuDateTime = -99

        '納品日の曜日区分を取得(日:1 ～ 土:7)
        xNohinYobiKbn = WeekDay(vNohinbi, 1)

        '指定納品日が店休日でないかチェックする
        Select Case cfCheckTenpoHoliday(vKigyoCD _
                                       ,vTenpoCD _
                                       ,vNohinbi)
        Case SQL_NG         'エラー
            cfGetHaisobumonHacchuDateTime = -99
            Exit Function
        Case SQL_SUCCESS    '店休日
            cfGetHaisobumonHacchuDateTime = "99:99"
            rSpecialHaisoKbn = "0"
            Exit Function
        Case SQL_DATA_NONE  '通常日
        End Select

        '臨時配送設定情報を取得する
        xRet = cfGetHaisobumonSpecialHaisoPattern(vKigyoCD, _
                                                  vTenpoCD, _
                                                  vChikuCD, _
                                                  vHaisoBumonCD, _
                                                  vHaisoPatternCD, _
                                                  vNohinbi)
        
        Select Case xRet
        Case -99            'エラー
            cfGetHaisobumonHacchuDateTime = -99
            Exit Function

        Case "0000/00/00"   '休日設定
            cfGetHaisobumonHacchuDateTime = "99:99"
            rSpecialHaisoKbn = "1"
            Exit Function

        Case ""             '臨時設定無し(基本設定データ取得)
            If CInt(vSpecialHoliDay) = 1 Then
                '祝祭日が休業の設定の場合
                Select Case cfCheckSpecialHoliday(vNohinbi)
                Case SQL_NG         'エラー
                    cfGetHaisobumonHacchuDateTime = -99
                    Exit Function
                    
                Case SQL_SUCCESS    '納品日が祝祭日
                    cfGetHaisobumonHacchuDateTime = "99:99"
                    rSpecialHaisoKbn = "1"
                    Exit Function
                    
                Case Else           '納品日が祝祭日以外
                    'SQL_DATA_NONE
                End Select
            End If
        
            '仕入先配送設定情報を取得する
            Select Case cfGetHaisobumonHaisoInfo(vKigyoCD, _
                                                 vTenpoCD, _
                                                 vChikuCD, _
                                                 vHaisoBumonCD, _
                                                 vHaisoPatternCD, _
                                                 vHaisoPatternCD_C, _
                                                 vHaisoPatternCD_T, _
                                                 xNohinYobiKbn, _
                                                 xHaisoDataList)
            Case SQL_NG         'エラー
                cfGetHaisobumonHacchuDateTime = -99
                Exit Function
            
            Case SQL_DATA_NONE
                cfGetHaisobumonHacchuDateTime = "99:99"
                rSpecialHaisoKbn = "0"
                Exit Function
                
            Case Else           'SQL_SUCCESS
                '取得した配送設定情報の"第何曜日"が0以上(特殊休日設定あり)かどうか
                If CInt(xHaisoDataList(1, 0)) > 0 Then
                    '0以上の場合、納品日が特殊休日に該当するかチェック
                    '引数の納品日が第何曜日か取得
                    xRetWeek = cfGetMonthWeekNumber(vNohinbi)
                    
                    For xIdx = 0 To UBound(xHaisoDataList, 2)
                        If CInt(xHaisoDataList(1, xIdx)) = Cint(xRetWeek) Then
                            '納品日が休日設定となっている
                            cfGetHaisobumonHacchuDateTime = "99:99"
                            rSpecialHaisoKbn = "1"
                            Exit Function
                        End If
                    Next
                End If
                
                '取得した配送設定情報のﾘｰﾄﾞﾀｲﾑから発注日を取得
                If CInt(xHaisoDataList(0, 0)) = -1 Then
                    '休日設定
                    cfGetHaisobumonHacchuDateTime = "99:99"
                    rSpecialHaisoKbn = "0"
                    Exit Function
                Else
                    '通常設定
                    xHacchubi = cfFormatDateYMD(DateAdd("d", CInt(xHaisoDataList(0, 0)) * -1, vNohinbi))
                    rSpecialHaisoKbn = "0" & xHacchubi
                End If
            End Select
        Case Else           '臨時配送設定あり
            rSpecialHaisoKbn = "2" & xRet
            xHacchubi = xRet

        End Select

        '発注日の締時間を取得する
        xRet = cfGetHaisoShimeTime(vKigyoCD, _
                                   vTenpoCD, _
                                   vHaisoBumonCD, _
                                   vHaisoPatternCD, _
                                   xHacchubi, _
                                   rSpecialShimeKbn)
        
        Select Case xRet
        Case SQL_NG     'エラー
            cfGetHaisobumonHacchuDateTime = -99
            Exit Function
                    
        Case ""         'データ無し
            cfGetHaisobumonHacchuDateTime = "99:99"
            rSpecialShimeKbn = "0"
        
        Case Else
            cfGetHaisobumonHacchuDateTime = xHacchubi & " " & xRet  'YYYY/MM/DD hh:mm
            rSpecialShimeKbn = rSpecialShimeKbn & xRet
            
        End Select

    End Function

    '************************************************************************
    '*  関数名      : cfGetHaisobumonSpecialHaisoPattern
    '*  機能概要    : 臨時配送設定情報を取得し、発注日を返す(配送部門)
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vChikuCD          ：地区CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vNohinbi          ：納品日
    '*  戻り値      : データ有 ：発注日(YYYY/MM/DD)
    '*              : データ無 ：""
    '*              : エラー   ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfGetHaisobumonSpecialHaisoPattern(ByVal vKigyoCD _
                                               ,ByVal vTenpoCD _
                                               ,ByVal vChikuCD _
                                               ,ByVal vHaisoBumonCD _
                                               ,ByVal vHaisoPatternCD _
                                               ,ByVal vNohinbi)
        Dim xSql
        Dim xTempArr()
        Dim xTempCnt
        Dim xParameterList
        
        cfGetHaisobumonSpecialHaisoPattern = -99
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT TOP 1"
        xSql = xSql & "  [企業CD] "
        xSql = xSql & " ,[地区CD] "
        xSql = xSql & " ,[店舗CD] "
        xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & " ,[納品日] "
        xSql = xSql & " ,[発注日] "
        xSql = xSql & " ,CASE WHEN [発注日] = '' "
        xSql = xSql & "     THEN 0 "
        xSql = xSql & "     ELSE 1 "
        xSql = xSql & "     END AS [休日区分] "
        xSql = xSql & "FROM [M_配送ｶﾚﾝﾀﾞ] "
        xSql = xSql & "WHERE [企業CD] = ? "
        xSql = xSql & "AND   [納品日] = ? "
        xSql = xSql & "AND   [配送部門CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] IN (?, 99999) "
        xSql = xSql & "AND   [地区CD] IN (?, 0) "
        xSql = xSql & "AND   [店舗CD] IN (?, 0) "
        xSql = xSql & "ORDER BY [店舗CD] DESC, [地区CD] DESC, [配送ﾊﾟﾀｰﾝCD], [休日区分] DESC "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddVarchar(vNohinbi, 10)            '納品日
        Call xParameterList.AddNumeric(vHaisoBumonCD, 10, 0)    '配送部門CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 8, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(vChikuCD, 4, 0)          '地区CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetHaisobumonSpecialHaisoPattern(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetHaisobumonSpecialHaisoPattern = -99
        Case SQL_DATA_NONE
            cfGetHaisobumonSpecialHaisoPattern = ""
        Case SQL_SUCCESS
            If CInt(xTempArr(6, 0)) = 0 Then
                '休日設定区分が休日の場合
                cfGetHaisobumonSpecialHaisoPattern = "0000/00/00"
            Else
                '休日設定区分が配送の場合
                cfGetHaisobumonSpecialHaisoPattern = CStr(xTempArr(5, 0))
            End If
        End Select

        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfGetHaisobumonHaisoInfo
    '*  機能概要    : 指定配送パターン納品曜日の配送情報・休日設定情報を取得する
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vChikuCD          ：地区CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHaisoPatternCD_C ：配送パターン地区CD
    '*              : vHaisoPatternCD_T ：配送パターン店舗CD
    '*              : vNohinYobiKbn     ：納品曜日区分
    '*              : rArrHaisoData()   ：配送データ(配列)
    '*  戻り値      : データ有 ：SQL_SUCCESS
    '*              : データ無 ：SQL_DATA_NONE
    '*              : エラー   ：SQL_NG
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfGetHaisobumonHaisoInfo(ByVal vKigyoCD _
                                     ,ByVal vTenpoCD _
                                     ,ByVal vChikuCD _
                                     ,ByVal vHaisoBumonCD _
                                     ,ByVal vHaisoPatternCD _
                                     ,ByVal vHaisoPatternCD_C _
                                     ,ByVal vHaisoPatternCD_T _
                                     ,ByVal vNohinYobiKbn _
                                     ,ByRef rArrHaisoData())
        Dim xSql
        Dim xTempCnt
        Dim xParameterList
        
        cfGetHaisobumonHaisoInfo = SQL_NG
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "  [M_配送部門用配送基本2014].[納品日" & vNohinYobiKbn & "] AS ﾘｰﾄﾞﾀｲﾑ "
        xSql = xSql & " ,ISNULL([M_配送部門用配送休日設定].[第何曜日], 0) AS 第何曜日 "
        xSql = xSql & "FROM [M_配送部門用配送基本2014] "
        xSql = xSql & "LEFT JOIN [M_配送部門用配送休日設定] "
        xSql = xSql & "     ON  [M_配送部門用配送基本2014].[企業CD] = [M_配送部門用配送休日設定].[企業CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[配送部門CD] = [M_配送部門用配送休日設定].[配送部門CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] = [M_配送部門用配送休日設定].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[地区CD] = [M_配送部門用配送休日設定].[地区CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[店舗CD] = [M_配送部門用配送休日設定].[店舗CD] "
        xSql = xSql & "     AND [M_配送部門用配送休日設定].[曜日] = ? "
        Call xParameterList.AddNumeric(vNohinYobiKbn, 1, 0)     '曜日
        xSql = xSql & "WHERE [M_配送部門用配送基本2014].[企業CD] = ? "
        xSql = xSql & "AND   [M_配送部門用配送基本2014].[配送部門CD] = ? "
        xSql = xSql & "AND   [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   [M_配送部門用配送基本2014].[地区CD] = ? "
        xSql = xSql & "AND   [M_配送部門用配送基本2014].[店舗CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vHaisoBumonCD, 4, 0)     '配送部門CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(vHaisoPatternCD_C, 4, 0) '地区CD
        Call xParameterList.AddNumeric(vHaisoPatternCD_T, 4, 0) '店舗CD

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rArrHaisoData, "cfGetHaisobumonHaisoInfo(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetHaisobumonHaisoInfo = SQL_NG
            
        Case SQL_DATA_NONE
            cfGetHaisobumonHaisoInfo = SQL_DATA_NONE
            
        Case Else
            'SQL_SUCCESS
            cfGetHaisobumonHaisoInfo = SQL_SUCCESS
            
        End Select

        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfGetHaisoShimeTime
    '*  機能概要    : 配送店舗配送パターンの発注締時間を取得する
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHacchubi         ：発注日
    '*              : rSpecialHaisoKbn  ：臨時設定区分
    '*  戻り値      : データ有 ：締時間(hh:mm)
    '*              : データ無 ：""
    '*              : エラー   ：SQL_NG
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfGetHaisoShimeTime(ByVal vKigyoCD _
                                ,ByVal vTenpoCD _
                                ,ByVal vHaisoBumonCD _
                                ,ByVal vHaisoPatternCD _
                                ,ByVal vHacchubi _
                                ,ByRef rSpecialHaisoKbn)
        Dim xSql
        Dim xTempArr()
        Dim xTempCnt
        Dim xParameterList
        Dim xWkYobi
        
        cfGetHaisoShimeTime = SQL_NG
        
        xWkYobi = WeekDay(vHacchubi, 1)
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT TOP 1"
        xSql = xSql & "  [発注締時間] "
        xSql = xSql & " ,[発注日] "
        xSql = xSql & "FROM [M_発注締時間配送] "
        xSql = xSql & "WHERE [企業CD] = ? "
        xSql = xSql & "AND   [配送部門CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] IN (99999, ?) "
        xSql = xSql & "AND   [店舗CD] IN (0, ?) "
        xSql = xSql & "AND   [地区CD] IN (0,  "
        xSql = xSql & "                   (SELECT [地区CD] "
        xSql = xSql & "                    FROM [M_店舗] "
        xSql = xSql & "                    WHERE [企業CD] = ? "
        xSql = xSql & "                    AND   [店舗CD] = ?)) "
        xSql = xSql & "AND   (   [発注曜日] = ? "
        xSql = xSql & "       OR [発注日] = ?) "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)     '配送部門CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 5, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(xWkYobi, 1, 0)           '発注曜日
        Call xParameterList.AddVarchar(vHacchubi, 10)           '発注日
        xSql = xSql & "ORDER BY [発注日], [店舗CD] DESC, [地区CD] DESC, [配送ﾊﾟﾀｰﾝCD]"

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetHaisoShimeTime(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetHaisoShimeTime = SQL_NG
            
        Case SQL_DATA_NONE
            cfGetHaisoShimeTime = ""
            
        Case Else
            'SQL_SUCCESS
            cfGetHaisoShimeTime = xTempArr(0, 0)
            If CStr(xTempArr(1, 0)) = "9999/99/99" Then
                '基本設定
                rSpecialHaisoKbn = 0
            Else
                '臨時設定
                rSpecialHaisoKbn = 2
            End If
            
        End Select

        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfGetShiiresakiHacchuDateTime_Tuika
    '*  機能概要    : (追加配送用)最終発注日締時間を取得する。
    '*  引数        : vKigyo            ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vEigyoshoCD       ：営業所CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHaisoPatternCD_E ：配送パターン営業所CD
    '*              : vHaisoPatternCD_T ：配送パターン店舗CD
    '*              : vSpecialHoliDay   ：祝祭日休業設定
    '*              : vNohinbi          ：納品日
    '*              : rSpecialHaisoKbn  ：臨時設定区分(0:基本設定 1:休日設定 2:臨時設定)
    '*              : rSpecialShimeKbn  ：臨時締時間設定区分
    '*  戻り値      : 設定有 ：発注締時間(YYYY/MM/DD hh:mm)
    '*              : 休日   ：99:99
    '*              : エラー ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Function cfGetShiiresakiHacchuDateTime_Tuika(ByVal vKigyoCD _
                                                ,ByVal vTenpoCD _
                                                ,ByVal vShiiresakiCD _
                                                ,ByVal vEigyoshoCD _
                                                ,ByVal vHaisoPatternCD _
                                                ,ByVal vHaisoPatternCD_E _
                                                ,ByVal vHaisoPatternCD_T _
                                                ,ByVal vSpecialHoliDay _
                                                ,ByVal vNohinbi _
                                                ,ByRef rSpecialHaisoKbn _
                                                ,ByRef rSpecialShimeKbn)
        Dim xIdx
        Dim xRet
        Dim xRetWeek
        Dim xTempSpecialKbn
        Dim xNohinYobiKbn
        Dim xHacchubi
        Dim xHacchubi_Normal
        Dim xHaisoDataList()
        Dim xSql
        Dim xParameterList
        
        cfGetShiiresakiHacchuDateTime_Tuika = -99

        '納品日の曜日区分を取得(日:1 ～ 土:7)
        xNohinYobiKbn = WeekDay(vNohinbi, 1)

        '指定納品日が店休日でないかチェックする
        Select Case cfCheckTenpoHoliday(vKigyoCD _
                                       ,vTenpoCD _
                                       ,vNohinbi)
        Case SQL_NG         'エラー
            cfGetShiiresakiHacchuDateTime_Tuika = -99
            Exit Function
        Case SQL_SUCCESS    '店休日
            cfGetShiiresakiHacchuDateTime_Tuika = "99:99"
            rSpecialHaisoKbn = "0"
            Exit Function
        Case SQL_DATA_NONE  '通常日
        End Select
        
        '臨時配送設定情報を取得する
        xRet = cfGetShiiresakiSpecialHaisoPattern(vKigyoCD, _
                                                  vTenpoCD, _
                                                  vShiiresakiCD, _
                                                  vEigyoshoCD, _
                                                  vHaisoPatternCD, _
                                                  vNohinbi)
        Select Case xRet
        Case -99            'エラー
            cfGetShiiresakiHacchuDateTime_Tuika = -99
            Exit Function
        Case "0000/00/00"   '休日設定
            cfGetShiiresakiHacchuDateTime_Tuika = "99:99"
            rSpecialHaisoKbn = "1"
            Exit Function
        Case ""             '臨時設定無し(基本設定データ取得)
        Case Else           '臨時配送設定あり(追加設定は空白表示)
            cfGetShiiresakiHacchuDateTime_Tuika = "99:99"
            rSpecialHaisoKbn = "0"
            rSpecialShimeKbn = ""
            Exit Function
        End Select

        '基本設定データ取得
        If CInt(vSpecialHoliDay) = 1 Then
            '祝祭日が休業の設定の場合
            Select Case cfCheckSpecialHoliday(vNohinbi)
            Case SQL_NG         'エラー
                cfGetShiiresakiHacchuDateTime_Tuika = -99
                Exit Function
                
            Case SQL_SUCCESS    '納品日が祝祭日
                cfGetShiiresakiHacchuDateTime_Tuika = "99:99"
                rSpecialHaisoKbn = "1"
                Exit Function
                
            Case Else           '納品日が祝祭日以外
                'SQL_DATA_NONE
            End Select
        End If
    
        '仕入先配送設定情報を取得する
        Select Case cfGetShiiresakiHaisoInfo_Tuika(vKigyoCD, _
                                                vTenpoCD, _
                                                vShiiresakiCD, _
                                                vEigyoshoCD, _
                                                vHaisoPatternCD, _
                                                vHaisoPatternCD_E, _
                                                vHaisoPatternCD_T, _
                                                xNohinYobiKbn, _
                                                xHaisoDataList)
        Case SQL_NG         'エラー
            cfGetShiiresakiHacchuDateTime_Tuika = -99
            Exit Function
        
        Case SQL_DATA_NONE
            cfGetShiiresakiHacchuDateTime_Tuika = "99:99"
            rSpecialHaisoKbn = "0"
            Exit Function
            
        Case Else           'SQL_SUCCESS

            '取得した配送設定情報の"第何曜日"が0以上(特殊休日設定あり)かどうか
            If CInt(xHaisoDataList(1, 0)) > 0 Then
                '0以上の場合、納品日が特殊休日に該当するかチェック
                '引数の納品日が第何曜日か取得
                xRetWeek = cfGetMonthWeekNumber(vNohinbi)
                
                For xIdx = 0 To UBound(xHaisoDataList, 2)
                    If CInt(xHaisoDataList(1, xIdx)) = Cint(xRetWeek) Then
                        '納品日が休日設定となっている
                        cfGetShiiresakiHacchuDateTime_Tuika = "99:99"
                        rSpecialHaisoKbn = "1"
                        Exit Function
                    End If
                Next
            End If
            
            '取得した配送設定情報のﾘｰﾄﾞﾀｲﾑから発注日を取得
            If CInt(xHaisoDataList(0, 0)) = -1 Then
                '休日設定
                cfGetShiiresakiHacchuDateTime_Tuika = "99:99"
                rSpecialHaisoKbn = "0"
                Exit Function
            Else

                '通常設定
                xHacchubi = cfFormatDateYMD(DateAdd("d", CInt(xHaisoDataList(0, 0)) * -1, vNohinbi))
                rSpecialHaisoKbn = "0" & xHacchubi
                '通常配送の発注日を取得（臨時の締時間設定の取得用）
                xHacchubi_Normal = cfFormatDateYMD(DateAdd("d", CInt(xHaisoDataList(2, 0)) * -1, vNohinbi))
            End If
        End Select
        
        '発注日の臨時締時間を取得する
        xRet = cfGetShiireShimeTime(vKigyoCD, _
                                    vTenpoCD, _
                                    vShiiresakiCD, _
                                    vEigyoshoCD, _
                                    vHaisoPatternCD, _
                                    xHacchubi_Normal, _
                                    xTempSpecialKbn)
        If xRet = -99 Then
            'エラー
            cfGetShiiresakiHacchuDateTime_Tuika = -99
            Exit Function
        Else
            If xTempSpecialKbn = 2 Then
            '臨時締時間設定有（追加設定は空白表示）
                cfGetShiiresakiHacchuDateTime_Tuika = "99:99"
                rSpecialHaisoKbn = "0"
                rSpecialShimeKbn = ""
                Exit Function
            End If
        End If

        '発注日の締時間を取得する
        xRet = cfGetShiireShimeTime_Tuika(vKigyoCD, _
                                        vTenpoCD, _
                                        vShiiresakiCD, _
                                        vEigyoshoCD, _
                                        vHaisoPatternCD, _
                                        xHacchubi, _
                                        rSpecialShimeKbn)
        
        Select Case xRet
        Case SQL_NG     'エラー
            cfGetShiiresakiHacchuDateTime_Tuika = -99
            Exit Function
                    
        Case ""         'データ無し
            cfGetShiiresakiHacchuDateTime_Tuika = "99:99"
            rSpecialShimeKbn = "0"
        
        Case Else
            cfGetShiiresakiHacchuDateTime_Tuika = xHacchubi & " " & xRet  'YYYY/MM/DD hh:mm
            rSpecialShimeKbn = rSpecialShimeKbn & xRet
        End Select

    End Function


    '************************************************************************
    '*  関数名      : cfGetShiiresakiHaisoInfo_Tuika
    '*  機能概要    : (追加配送用)指定配送パターン納品曜日の配送情報・休日設定情報を取得する
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vEigyoshoCD       ：営業所CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHaisoPatternCD_E ：配送パターン営業所CD
    '*              : vHaisoPatternCD_T ：配送パターン店舗CD
    '*              : vNohinYobiKbn     ：納品曜日区分
    '*              : rArrHaisoData()   ：配送データ(配列)
    '*  戻り値      : データ有 ：SQL_SUCCESS
    '*              : データ無 ：SQL_DATA_NONE
    '*              : エラー   ：SQL_NG
    '*  備考        : 臨時の締時間設定を取得できるように通常のﾘｰﾄﾞﾀｲﾑも取得する
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfGetShiiresakiHaisoInfo_Tuika(ByVal vKigyoCD _
                                            ,ByVal vTenpoCD _
                                            ,ByVal vShiiresakiCD _
                                            ,ByVal vEigyoshoCD _
                                            ,ByVal vHaisoPatternCD _
                                            ,ByVal vHaisoPatternCD_E _
                                            ,ByVal vHaisoPatternCD_T _
                                            ,ByVal vNohinYobiKbn _
                                            ,ByRef rArrHaisoData())
        Dim xSql
        Dim xTempCnt
        Dim xParameterList
        
        cfGetShiiresakiHaisoInfo_Tuika = SQL_NG
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "  [M_配送基本2014_追加].[納品日" & vNohinYobiKbn & "] AS ﾘｰﾄﾞﾀｲﾑ "
        xSql = xSql & " ,ISNULL([M_配送休日設定].[第何曜日], 0) AS 第何曜日 "
        xSql = xSql & " ,[M_配送基本2014].[納品日" & vNohinYobiKbn & "] AS ﾘｰﾄﾞﾀｲﾑ_通常配送 "
        xSql = xSql & "FROM [M_配送基本2014_追加] "
        xSql = xSql & "LEFT JOIN [M_配送基本2014] "
        xSql = xSql & "     ON  [M_配送基本2014_追加].[企業CD] = [M_配送基本2014].[企業CD] "
        xSql = xSql & "     AND [M_配送基本2014_追加].[仕入先CD] = [M_配送基本2014].[仕入先CD] "
        xSql = xSql & "     AND [M_配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD] = [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "     AND [M_配送基本2014_追加].[営業所CD] = [M_配送基本2014].[営業所CD] "
        xSql = xSql & "     AND [M_配送基本2014_追加].[店舗CD] = [M_配送基本2014].[店舗CD] "
        xSql = xSql & "LEFT JOIN [M_配送休日設定] "
        xSql = xSql & "     ON  [M_配送基本2014].[企業CD] = [M_配送休日設定].[企業CD] "
        xSql = xSql & "     AND [M_配送基本2014].[仕入先CD] = [M_配送休日設定].[仕入先CD] "
        xSql = xSql & "     AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = [M_配送休日設定].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "     AND [M_配送基本2014].[営業所CD] = [M_配送休日設定].[営業所CD] "
        xSql = xSql & "     AND [M_配送基本2014].[店舗CD] = [M_配送休日設定].[店舗CD] "
        xSql = xSql & "     AND [M_配送休日設定].[曜日] = ? "
        Call xParameterList.AddNumeric(vNohinYobiKbn, 1, 0)     '曜日
        xSql = xSql & "WHERE [M_配送基本2014_追加].[企業CD] = ? "
        xSql = xSql & "AND   [M_配送基本2014_追加].[仕入先CD] = ? "
        xSql = xSql & "AND   [M_配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   [M_配送基本2014_追加].[営業所CD] = ? "
        xSql = xSql & "AND   [M_配送基本2014_追加].[店舗CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)     '仕入先CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(vHaisoPatternCD_E, 4, 0) '営業所CD
        Call xParameterList.AddNumeric(vHaisoPatternCD_T, 4, 0) '店舗CD

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rArrHaisoData, "cfGetShiiresakiHaisoInfo_Tuika(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetShiiresakiHaisoInfo_Tuika = SQL_NG
            
        Case SQL_DATA_NONE
            cfGetShiiresakiHaisoInfo_Tuika = SQL_DATA_NONE
            
        Case Else
            'SQL_SUCCESS
            cfGetShiiresakiHaisoInfo_Tuika = SQL_SUCCESS
            
        End Select

        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfGetShiireShimeTime_Tuika
    '*  機能概要    : (追加配送用)仕入先配送パターンの発注締時間を取得する
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vShiiresakiCD     ：仕入先CD
    '*              : vEigyoshoCD       ：営業所CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHacchubi         ：発注日
    '*              : rSpecialHaisoKbn  ：臨時設定区分
    '*  戻り値      : データ有 ：締時間(hh:mm)
    '*              : データ無 ：""
    '*              : エラー   ：SQL_NG
    '*  備考        : 通常設定と同じ階層のデータを取得するように変更
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfGetShiireShimeTime_Tuika(ByVal vKigyoCD _
                                        ,ByVal vTenpoCD _
                                        ,ByVal vShiiresakiCD _
                                        ,ByVal vEigyoshoCD _
                                        ,ByVal vHaisoPatternCD _
                                        ,ByVal vHacchubi _
                                        ,ByRef rSpecialHaisoKbn)
        Dim xSql
        Dim xTempArr()
        Dim xTempCnt
        Dim xParameterList
        Dim xWkYobi
        Dim xTempTenpoCD
        Dim xTempEigyoshoCD
        
        cfGetShiireShimeTime_Tuika = SQL_NG
        
        xWkYobi = WeekDay(vHacchubi, 1)
        
        Set xParameterList = New ParameterList
        
        '通常設定の階層を取得
        xSql = ""
        xSql = xSql & "SELECT TOP 1"
        xSql = xSql & "  [店舗CD] "
        xSql = xSql & " ,[営業所CD] "
        xSql = xSql & "FROM [M_発注締時間] WITH(NOLOCK)"
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "AND   [企業CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   [店舗CD] IN (0, ?) "
        xSql = xSql & "AND   [営業所CD] IN (0, ?) "
        xSql = xSql & "AND   [発注曜日] = ? "
        xSql = xSql & "AND   [発注日] = '9999/99/99' "
        xSql = xSql & "AND   [当日納品区分] = 0 "
        Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)     '仕入先CD
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 5, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(vEigyoshoCD, 4, 0)       '営業所CD
        Call xParameterList.AddNumeric(xWkYobi, 1, 0)           '発注曜日
        xSql = xSql & "ORDER BY [店舗CD] DESC, [営業所CD] DESC"

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE


        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetShiireShimeTime_Tuika(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            Set xParameterList = Nothing
            cfGetShiireShimeTime_Tuika = SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            Set xParameterList = Nothing
            cfGetShiireShimeTime_Tuika = ""
            Exit Function
        Case Else
            xTempTenpoCD    = xTempArr(0,0)
            xTempEigyoshoCD = xTempArr(1,0)
        End Select
        
        xParameterList.Clear()
        
        '通常設定と同じ階層の追加設定を取得
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "  [発注締時間] "
        xSql = xSql & " ,[発注日] "
        xSql = xSql & "FROM [M_発注締時間_追加] WITH(NOLOCK)"
        xSql = xSql & "WHERE [仕入先CD] = ? "
        xSql = xSql & "AND   [企業CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   [店舗CD] = ? "
        xSql = xSql & "AND   [営業所CD] = ? "
        xSql = xSql & "AND   [発注曜日] = ? "
        xSql = xSql & "AND   [当日納品区分] = 0 "
        Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)     '仕入先CD
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 5, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(xTempTenpoCD, 4, 0)      '店舗CD
        Call xParameterList.AddNumeric(xTempEigyoshoCD, 4, 0)   '営業所CD
        Call xParameterList.AddNumeric(xWkYobi, 1, 0)           '発注曜日

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetShiireShimeTime_Tuika(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetShiireShimeTime_Tuika = SQL_NG
            
        Case SQL_DATA_NONE
            cfGetShiireShimeTime_Tuika = ""
            
        Case Else
            'SQL_SUCCESS
            cfGetShiireShimeTime_Tuika = xTempArr(0, 0)
            '追加設定は必ず基本設定
            rSpecialHaisoKbn = 0
        End Select

        Set xParameterList = Nothing

    End Function
    
    '************************************************************************
    '*  関数名      : cfGetHaisobumonHacchuDateTime_Tuika
    '*  機能概要    : (追加配送用)最終発注日締時間を取得する(配送部門)
    '*  引数        : vKigyo            ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vChikuCD          ：地区CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHaisoPatternCD_C ：配送パターン地区CD
    '*              : vHaisoPatternCD_T ：配送パターン店舗CD
    '*              : vSpecialHoliDay   ：祝祭日休業設定
    '*              : vNohinbi          ：納品日
    '*              : rSpecialHaisoKbn  ：臨時設定区分(0:基本設定 1:休日設定 2:臨時設定)
    '*              : rSpecialShimeKbn  ：臨時締時間設定区分
    '*  戻り値      : 設定有 ：発注締時間(YYYY/MM/DD hh:mm)
    '*              : 休日   ：99:99
    '*              : エラー ：-99
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Function cfGetHaisobumonHacchuDateTime_Tuika(ByVal vKigyoCD _
                                                  ,ByVal vTenpoCD _
                                                  ,ByVal vChikuCD _
                                                  ,ByVal vHaisoBumonCD _
                                                  ,ByVal vHaisoPatternCD _
                                                  ,ByVal vHaisoPatternCD_C _
                                                  ,ByVal vHaisoPatternCD_T _
                                                  ,ByVal vSpecialHoliDay _
                                                  ,ByVal vNohinbi _
                                                  ,ByRef rSpecialHaisoKbn _
                                                  ,ByRef rSpecialShimeKbn)
        Dim xIdx
        Dim xRet
        Dim xRetWeek
        Dim xTempSpecialKbn
        Dim xNohinYobiKbn
        Dim xHacchubi
        Dim xHacchubi_Normal
        Dim xHaisoDataList()
        Dim xSql
        Dim xParameterList
        
        cfGetHaisobumonHacchuDateTime_Tuika = -99

        '納品日の曜日区分を取得(日:1 ～ 土:7)
        xNohinYobiKbn = WeekDay(vNohinbi, 1)

        '指定納品日が店休日でないかチェックする
        Select Case cfCheckTenpoHoliday(vKigyoCD _
                                       ,vTenpoCD _
                                       ,vNohinbi)
        Case SQL_NG         'エラー
            cfGetHaisobumonHacchuDateTime_Tuika = -99
            Exit Function
        Case SQL_SUCCESS    '店休日
            cfGetHaisobumonHacchuDateTime_Tuika = "99:99"
            rSpecialHaisoKbn = "0"
            Exit Function
        Case SQL_DATA_NONE  '通常日
        End Select
        
        '臨時配送設定を取得する
        xRet = cfGetHaisobumonSpecialHaisoPattern(vKigyoCD, _
                                                  vTenpoCD, _
                                                  vChikuCD, _
                                                  vHaisoBumonCD, _
                                                  vHaisoPatternCD, _
                                                  vNohinbi)
        Select Case xRet
        Case -99            'エラー
            cfGetHaisobumonHacchuDateTime_Tuika = -99
            Exit Function
        Case "0000/00/00"   '休日設定
            cfGetHaisobumonHacchuDateTime_Tuika = "99:99"
            rSpecialHaisoKbn = "1"
            Exit Function
        Case ""             '臨時設定無し(基本設定データ取得)
        Case Else           '臨時配送設定あり(追加設定は空白表示)
            cfGetHaisobumonHacchuDateTime_Tuika = "99:99"
            rSpecialHaisoKbn = "0"
            rSpecialShimeKbn = ""
            Exit Function
        End Select

        If CInt(vSpecialHoliDay) = 1 Then
            '祝祭日が休業の設定の場合
            Select Case cfCheckSpecialHoliday(vNohinbi)
            Case SQL_NG         'エラー
                cfGetHaisobumonHacchuDateTime_Tuika = -99
                Exit Function
                
            Case SQL_SUCCESS    '納品日が祝祭日
                cfGetHaisobumonHacchuDateTime_Tuika = "99:99"
                rSpecialHaisoKbn = "1"
                Exit Function
                
            Case Else           '納品日が祝祭日以外
                'SQL_DATA_NONE
            End Select
        End If
    
        '配送設定情報を取得する
        Select Case cfGetHaisobumonHaisoInfo_Tuika(vKigyoCD, _
                                                 vTenpoCD, _
                                                 vChikuCD, _
                                                 vHaisoBumonCD, _
                                                 vHaisoPatternCD, _
                                                 vHaisoPatternCD_C, _
                                                 vHaisoPatternCD_T, _
                                                 xNohinYobiKbn, _
                                                 xHaisoDataList)
        Case SQL_NG         'エラー
            cfGetHaisobumonHacchuDateTime_Tuika = -99
            Exit Function
        
        Case SQL_DATA_NONE
            cfGetHaisobumonHacchuDateTime_Tuika = "99:99"
            rSpecialHaisoKbn = "0"
            Exit Function
            
        Case Else           'SQL_SUCCESS
            '取得した配送設定情報の"第何曜日"が0以上(特殊休日設定あり)かどうか
            If CInt(xHaisoDataList(1, 0)) > 0 Then
                '0以上の場合、納品日が特殊休日に該当するかチェック
                '引数の納品日が第何曜日か取得
                xRetWeek = cfGetMonthWeekNumber(vNohinbi)
                
                For xIdx = 0 To UBound(xHaisoDataList, 2)
                    If CInt(xHaisoDataList(1, xIdx)) = Cint(xRetWeek) Then
                        '納品日が休日設定となっている
                        cfGetHaisobumonHacchuDateTime_Tuika = "99:99"
                        rSpecialHaisoKbn = "1"
                        Exit Function
                    End If
                Next
            End If
            
            '取得した配送設定情報のﾘｰﾄﾞﾀｲﾑから発注日を取得
            If CInt(xHaisoDataList(0, 0)) = -1 Then
                '休日設定
                cfGetHaisobumonHacchuDateTime_Tuika = "99:99"
                rSpecialHaisoKbn = "0"
                Exit Function
            Else
                '通常設定
                xHacchubi = cfFormatDateYMD(DateAdd("d", CInt(xHaisoDataList(0, 0)) * -1, vNohinbi))
                rSpecialHaisoKbn = "0" & xHacchubi
                '通常配送の発注日を取得（臨時の締時間設定の取得用）
                xHacchubi_Normal = cfFormatDateYMD(DateAdd("d", CInt(xHaisoDataList(2, 0)) * -1, vNohinbi))
            End If
        End Select
        
        '発注日の臨時締時間を取得する
        xRet = cfGetHaisoShimeTime(vKigyoCD, _
                                   vTenpoCD, _
                                   vHaisoBumonCD, _
                                   vHaisoPatternCD, _
                                   xHacchubi_Normal, _
                                   xTempSpecialKbn)
        If xRet = -99 Then
            'エラー
            cfGetHaisobumonHacchuDateTime_Tuika = -99
            Exit Function
        Else
            If xTempSpecialKbn = 2 Then
            '臨時締時間設定有（追加設定は空白表示）
                cfGetHaisobumonHacchuDateTime_Tuika = "99:99"
                rSpecialHaisoKbn = "0"
                rSpecialShimeKbn = ""
                Exit Function
            End If
        End If
        
        '発注日の締時間を取得する
        xRet = cfGetHaisoShimeTime_Tuika(vKigyoCD, _
                                       vTenpoCD, _
                                       vHaisoBumonCD, _
                                       vHaisoPatternCD, _
                                       xHacchubi, _
                                       rSpecialShimeKbn)
        
        Select Case xRet
        Case SQL_NG     'エラー
            cfGetHaisobumonHacchuDateTime_Tuika = -99
            Exit Function
                    
        Case ""         'データ無し
            cfGetHaisobumonHacchuDateTime_Tuika = "99:99"
            rSpecialShimeKbn = "0"
        
        Case Else
            cfGetHaisobumonHacchuDateTime_Tuika = xHacchubi & " " & xRet  'YYYY/MM/DD hh:mm
            rSpecialShimeKbn = rSpecialShimeKbn & xRet
            
        End Select

    End Function

    '************************************************************************
    '*  関数名      : cfGetHaisobumonHaisoInfo_Tuika
    '*  機能概要    : (追加配送用)指定配送パターン納品曜日の配送情報・休日設定情報を取得する
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vChikuCD          ：地区CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHaisoPatternCD_C ：配送パターン地区CD
    '*              : vHaisoPatternCD_T ：配送パターン店舗CD
    '*              : vNohinYobiKbn     ：納品曜日区分
    '*              : rArrHaisoData()   ：配送データ(配列)
    '*  戻り値      : データ有 ：SQL_SUCCESS
    '*              : データ無 ：SQL_DATA_NONE
    '*              : エラー   ：SQL_NG
    '*  備考        : 臨時の締時間設定を取得できるように通常のﾘｰﾄﾞﾀｲﾑも取得する 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfGetHaisobumonHaisoInfo_Tuika(ByVal vKigyoCD _
                                             ,ByVal vTenpoCD _
                                             ,ByVal vChikuCD _
                                             ,ByVal vHaisoBumonCD _
                                             ,ByVal vHaisoPatternCD _
                                             ,ByVal vHaisoPatternCD_C _
                                             ,ByVal vHaisoPatternCD_T _
                                             ,ByVal vNohinYobiKbn _
                                             ,ByRef rArrHaisoData())
        Dim xSql
        Dim xTempCnt
        Dim xParameterList
        
        cfGetHaisobumonHaisoInfo_Tuika = SQL_NG
        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "  [M_配送部門用配送基本2014_追加].[納品日" & vNohinYobiKbn & "] AS ﾘｰﾄﾞﾀｲﾑ "
        xSql = xSql & " ,ISNULL([M_配送部門用配送休日設定].[第何曜日], 0) AS 第何曜日 "
        xSql = xSql & " ,[M_配送部門用配送基本2014].[納品日" & vNohinYobiKbn & "] AS ﾘｰﾄﾞﾀｲﾑ_通常配送 "
        xSql = xSql & "FROM [M_配送部門用配送基本2014_追加] "
        xSql = xSql & "LEFT JOIN [M_配送部門用配送基本2014] "
        xSql = xSql & "     ON  [M_配送部門用配送基本2014_追加].[企業CD] = [M_配送部門用配送基本2014].[企業CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014_追加].[配送部門CD] = [M_配送部門用配送基本2014].[配送部門CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD] = [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014_追加].[地区CD] = [M_配送部門用配送基本2014].[地区CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014_追加].[店舗CD] = [M_配送部門用配送基本2014].[店舗CD] "
        xSql = xSql & "LEFT JOIN [M_配送部門用配送休日設定] "
        xSql = xSql & "     ON  [M_配送部門用配送基本2014].[企業CD] = [M_配送部門用配送休日設定].[企業CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[配送部門CD] = [M_配送部門用配送休日設定].[配送部門CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] = [M_配送部門用配送休日設定].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[地区CD] = [M_配送部門用配送休日設定].[地区CD] "
        xSql = xSql & "     AND [M_配送部門用配送基本2014].[店舗CD] = [M_配送部門用配送休日設定].[店舗CD] "
        xSql = xSql & "     AND [M_配送部門用配送休日設定].[曜日] = ? "
        Call xParameterList.AddNumeric(vNohinYobiKbn, 1, 0)     '曜日
        xSql = xSql & "WHERE [M_配送部門用配送基本2014_追加].[企業CD] = ? "
        xSql = xSql & "AND   [M_配送部門用配送基本2014_追加].[配送部門CD] = ? "
        xSql = xSql & "AND   [M_配送部門用配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   [M_配送部門用配送基本2014_追加].[地区CD] = ? "
        xSql = xSql & "AND   [M_配送部門用配送基本2014_追加].[店舗CD] = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vHaisoBumonCD, 4, 0)     '配送部門CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(vHaisoPatternCD_C, 4, 0) '地区CD
        Call xParameterList.AddNumeric(vHaisoPatternCD_T, 4, 0) '店舗CD

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rArrHaisoData, "cfGetHaisobumonHaisoInfo_Tuika(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetHaisobumonHaisoInfo_Tuika = SQL_NG
            
        Case SQL_DATA_NONE
            cfGetHaisobumonHaisoInfo_Tuika = SQL_DATA_NONE
            
        Case Else
            'SQL_SUCCESS
            cfGetHaisobumonHaisoInfo_Tuika = SQL_SUCCESS
            
        End Select

        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfGetHaisoShimeTime_Tuika
    '*  機能概要    : 配送店舗配送パターンの発注締時間を取得する
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vHaisoBumonCD     ：配送部門CD
    '*              : vHaisoPatternCD   ：配送パターンCD
    '*              : vHacchubi         ：発注日
    '*              : rSpecialHaisoKbn  ：臨時設定区分
    '*  戻り値      : データ有 ：締時間(hh:mm)
    '*              : データ無 ：""
    '*              : エラー   ：SQL_NG
    '*  備考        : 通常設定と同じ階層のデータを取得するように変更
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfGetHaisoShimeTime_Tuika(ByVal vKigyoCD _
                                    ,ByVal vTenpoCD _
                                    ,ByVal vHaisoBumonCD _
                                    ,ByVal vHaisoPatternCD _
                                    ,ByVal vHacchubi _
                                    ,ByRef rSpecialHaisoKbn)
        Dim xSql
        Dim xTempArr()
        Dim xTempCnt
        Dim xParameterList
        Dim xTempTenpoCD
        Dim xTempChikuCD
        Dim xWkYobi
        
        cfGetHaisoShimeTime_Tuika = SQL_NG
        
        xWkYobi = WeekDay(vHacchubi, 1)
        
        Set xParameterList = New ParameterList
        
        '通常設定の階層を取得
        xSql = ""
        xSql = xSql & "SELECT TOP 1"
        xSql = xSql & "  [店舗CD] "
        xSql = xSql & " ,[地区CD] "
        xSql = xSql & "FROM [M_発注締時間配送] WITH(NOLOCK)"
        xSql = xSql & "WHERE [企業CD] = ? "
        xSql = xSql & "AND   [配送部門CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   [店舗CD] IN (0, ?) "
        xSql = xSql & "AND   [地区CD] IN (0,  "
        xSql = xSql & "                   (SELECT [地区CD] "
        xSql = xSql & "                    FROM [M_店舗] "
        xSql = xSql & "                    WHERE [企業CD] = ? "
        xSql = xSql & "                    AND   [店舗CD] = ?)) "
        xSql = xSql & "AND   [発注曜日] = ? "
        xSql = xSql & "AND   [発注日] = '9999/99/99' "
        xSql = xSql & "AND   [当日納品区分] = 0 "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)     '配送部門CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 5, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)          '店舗CD
        Call xParameterList.AddNumeric(xWkYobi, 1, 0)           '発注曜日
        xSql = xSql & "ORDER BY [店舗CD] DESC, [地区CD] DESC"
 
        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE
       
        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetHaisoShimeTime_Tuika(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            Set xParameterList = Nothing
            cfGetHaisoShimeTime_Tuika = SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            Set xParameterList = Nothing
            cfGetHaisoShimeTime_Tuika = ""
            Exit Function
        Case Else
            xTempTenpoCD = xTempArr(0, 0)
            xTempChikuCD = xTempArr(1, 0)
        End Select
        
        xParameterList.Clear()
        
        '通常設定と同じ階層の追加設定を取得
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "  [発注締時間] "
        xSql = xSql & " ,[発注日] "
        xSql = xSql & "FROM [M_発注締時間配送_追加] WITH(NOLOCK)"
        xSql = xSql & "WHERE [企業CD] = ? "
        xSql = xSql & "AND   [配送部門CD] = ? "
        xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "AND   [店舗CD] = ? "
        xSql = xSql & "AND   [地区CD] = ? "
        xSql = xSql & "AND   [発注曜日] = ? "
        xSql = xSql & "AND   [当日納品区分] = 0 "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)          '企業CD
        Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)     '配送部門CD
        Call xParameterList.AddNumeric(vHaisoPatternCD, 5, 0)   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddNumeric(xTempTenpoCD, 4, 0)      '店舗CD
        Call xParameterList.AddNumeric(xTempChikuCD, 8, 0)      '地区CD
        Call xParameterList.AddNumeric(xWkYobi, 1, 0)           '発注曜日

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        Select Case afSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempArr, "cfGetHaisoShimeTime_Tuika(vbs_order_cpt.asp)", ProgramID, DebugFlag)
        Case SQL_NG
            cfGetHaisoShimeTime_Tuika = SQL_NG
            
        Case SQL_DATA_NONE
            cfGetHaisoShimeTime_Tuika = ""
            
        Case Else
            'SQL_SUCCESS
            cfGetHaisoShimeTime_Tuika = xTempArr(0, 0)
            '追加設定は必ず基本設定
            rSpecialHaisoKbn = 0
        End Select

        Set xParameterList = Nothing

    End Function

    '************************************************************************
    '*  関数名      : cfCheckTenpoHoliday
    '*  機能概要    : 指定日付が店休日かどうかチェックする
    '*  引数        : vKigyoCD          ：企業CD
    '*              : vTenpoCD          ：店舗CD
    '*              : vDate             ：日付
    '*  戻り値      : SQL_SUCCESS  ：店休日
    '*              : SQL_DATA_NONE：通常日
    '*              : SQL_NG       ：処理エラー
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
	'*              : Rev 16.2.12  No.15_081 レスポンス対応 by 山村
    '************************************************************************
    Function cfCheckTenpoHoliday(ByVal vKigyoCD _
                                ,ByVal vTenpoCD _
                                ,ByVal vDate)
        Dim xSql
        Dim xParameterList

        
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      'X'  "
        xSql = xSql & "FROM "
        xSql = xSql & "    M_店休日  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    M_店休日.企業CD = ? "
        xSql = xSql & "    AND M_店休日.店舗CD = ? "
        xSql = xSql & "    AND M_店休日.年月日 = ? "

        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)  '企業CD
        Call xParameterList.AddNumeric(vTenpoCD, 4, 0)  '店舗CD
        Call xParameterList.AddVarchar(vDate, 10)       '年月日

        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

        'SQL実行
        cfCheckTenpoHoliday = afIsExistData_CPT(xSql, xParameterList, "cfCheckTenpoHoliday(vbs_order_cpt.asp)", ProgramID, DebugFlag)

        Set xParameterList = Nothing

    End Function

'******
'*----- DBアクセス処理のラッパー関数
'******

    '************************************************************************
    '*  関数名      : Function afSelectFirstData_CPT
    '*  機能概要    : ＤＢレコードデータ取得処理（単一）
    '*  引数        : ByVal vSql           : SQL文(IN)
    '*              : ByVal vParameterList : ParameterListオブジェクト(IN)
    '*              : ByRef rResult        : 結果が格納される変数(OUT)
    '*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
    '*              : ByVal vstrLogName    : LogName(IN)
    '*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
    '*  戻り値      : SQL_SUCCESS     : 成功(データあり)
    '*              : SQL_DATA_NONE   : データ無し
    '*              : SQL_NG          : 異常終了
    '*  備考        : cfSelectFirstData_CPTのvbs_order_cpt内部用ラッパー関数
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Private Function afSelectFirstData_CPT(ByVal vSql, ByVal vParameterList, ByRef rResult, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
        afSelectFirstData_CPT = afConvertResultCode(cfSelectFirstData_CPT(vSql, vParameterList, rResult, vPlaceName, vstrLogName, vblnLogFlg))
    End Function

    '************************************************************************
    '*  関数名      : Function afSelectArrayData_CPT
    '*  機能概要    : ＤＢレコードデータ取得処理（複数）
    '*  引数        : ByVal vSql           : SQL文(IN)
    '*              : ByVal vParameterList : ParameterListオブジェクト(IN)
    '*              : ByRef rRcdCount      : 検索結果レコード数(OUT)
    '*              : ByRef rResultTbl     : 結果が格納される配列(OUT)
    '*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
    '*              : ByVal vstrLogName    : LogName(IN)
    '*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
    '*  戻り値      : SQL_SUCCESS     : 成功(データあり)
    '*              : SQL_DATA_NONE   : データ無し
    '*              : SQL_NG          : 異常終了
    '*  備考        : cfSelectArrayData_CPTのvbs_order_cpt内部用ラッパー関数
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Private Function afSelectArrayData_CPT(ByVal vSql, ByVal vParameterList, ByRef rRcdCount, ByRef rResultTbl(), ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
        afSelectArrayData_CPT = afConvertResultCode(cfSelectArrayData_CPT(vSql, vParameterList, rRcdCount, rResultTbl, vPlaceName, vstrLogName, vblnLogFlg))
    End Function

    '************************************************************************
    '*  関数名      : Function afIsExistData_CPT
    '*  機能概要    : ＤＢレコードデータ取得処理（単一）
    '*  引数        : ByVal vSql           : SQL文(IN)
    '*              : ByVal vParameterList : ParameterListオブジェクト(IN)
    '*              : ByRef rResult        : 結果が格納される変数(OUT)
    '*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
    '*              : ByVal vstrLogName    : LogName(IN)
    '*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
    '*  戻り値      : SQL_SUCCESS     : 成功(データあり)
    '*              : SQL_DATA_NONE   : データ無し
    '*              : SQL_NG          : 異常終了
    '*  備考        : cfIsExistData_CPTのvbs_order_cpt内部用ラッパー関数
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Private Function afIsExistData_CPT(ByVal vSql, ByVal vParameterList, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
        afIsExistData_CPT = afConvertResultCode(cfIsExistData_CPT(vSql, vParameterList, vPlaceName, vstrLogName, vblnLogFlg))
    End Function

    '************************************************************************
    '*  関数名      : Function afConvertResultCode
    '*  機能概要    : 結果コードの変換処理
    '*  引数        : ByVal vResultCode : 結果コード(IN)
    '*  戻り値      : SQL_SUCCESS     : 成功(データあり)
    '*              : SQL_DATA_NONE   : データ無し
    '*              : SQL_NG          : 異常終了
    '*  備考        : 
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Private Function afConvertResultCode(ByVal vResultCode)
        Select Case vResultCode
        Case SQL_SUCCESS
            afConvertResultCode = SQL_SUCCESS
        Case SQL_DATA_NONE
            afConvertResultCode = SQL_DATA_NONE
        Case Else
            afConvertResultCode = SQL_NG
            IsSystemRetryPossible = cfSystemRetryPossible(vResultCode)
        End Select
    End Function

    '************************************************************************
    '*  関数名      : Function afExecuteSql_CPT
    '*  機能概要    : ＤＢレコードデータ取得処理（単一）
    '*  引数        : ByVal vSql           : SQL文(IN)
    '*              : ByVal vParameterList : ParameterListオブジェクト(IN)
    '*              : ByRef rResult        : 結果が格納される変数(OUT)
    '*              : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
    '*              : ByVal vstrLogName    : LogName(IN)
    '*              : ByVal vblnLogFlg     : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
    '*  戻り値      : True  : 成功
    '*              : False : 異常終了
    '*  備考        : cfExecuteSql_CPTのvbs_order_cpt内部用ラッパー関数
    '*  更新履歴    : Rev 15.10.20 No.15_050 エラー検知、操作ログ取得 新規作成 By 吉村
    '************************************************************************
    Private Function afExecuteSql_CPT(ByVal vSql, ByVal vParameterList, ByRef rResult, ByVal vPlaceName, ByVal vstrLogName, ByVal vblnLogFlg)
        Dim xResultCode
        xResultCode = cfExecuteSql_CPT(vSql, vParameterList, rResult, vPlaceName, vstrLogName, vblnLogFlg)
        If xResultCode = SQL_SUCCESS Then
            afExecuteSql_CPT = True
        Else
            afExecuteSql_CPT = False
            IsSystemRetryPossible = cfSystemRetryPossible(xResultCode)
        End If
    End Function

End Class
%>
