<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 17.10.4 企業食材名称を M_企業食材 から取得するように修正 by 松尾
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 23.6.8   V2A9-72 FC請求の適格請求書対応（s-1017） by 鷺山
'*              : Rev 23.7.26  【保守対応】納品/返品明細書 タイムアウトエラー対応(help-9895) by 末永
'*              : Rev 24.3.5  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE
        '"仕入先マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "仕入先")
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_CODE_KIGYO_REVISION
        '"企業修正マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業修正")
	Case P_CON_RESULT_CODE_SANSHOUKIKAN_GAI
        xMessage = "参照期間外です。<br>" & apstrLimitDate & "以降のデータが参照可能です。"    
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xDBResult.RecordTbl(0,0))
        rlngGatsudoFlg    = CLng(xDBResult.RecordTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function

Function afFormatShiteiKikan(ByVal vstrDateFrom, ByVal vstrDateTo)
'************************************************************************
'*  関数名      : Function afFormatShiteiKikan
'*  機能概要    : 表示指定期間フォーマット
'*  引数        : vstrDateFrom  : 対象期間From
'*              : vstrDateTo    : 対象期間To
'*  戻り値      : 指定期間
'*  備考        :
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'************************************************************************
    Dim xstrShiteiKikan


    xstrShiteiKikan = cfYear(vstrDateFrom) & "年" & cfMonth(vstrDateFrom) & "月" & cfDay(vstrDateFrom) & "日（" & WeekDayName(Weekday(vstrDateFrom), True) & "）"
    xstrShiteiKikan = xstrShiteiKikan & "～ " & cfYear(vstrDateTo) & "年" & cfMonth(vstrDateTo) & "月" & cfDay(vstrDateTo) & "日（" & WeekDayName(Weekday(vstrDateTo), True) & "）"


    afFormatShiteiKikan = xstrShiteiKikan
End Function


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False

    Dim xLoopFrom
    Dim xLoopTo
    If aplngOutputMethod = P_CON_OUTPUT_METHOD_TANPYO Then
        xLoopFrom = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
        xLoopTo = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
    Else
        xLoopFrom = P_CON_SHORI_TARGET_TABLE_4DENPYO
        xLoopTo = P_CON_SHORI_TARGET_TABLE_4DENPYO
    End If
    
    'ワーク削除は対象に限らず全て行う
    Dim xTargetTable
    For xTargetTable = xLoopFrom To xLoopTo
        Dim xTable
        xTable = afGetShoriTargetTableName(xTargetTable)
    
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        xSql = xSql & "DELETE FROM [" & xTable & "] "
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"

        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
   
        'DELETE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            afDeleteWork_MeisaiSearch = True
        Case Else
            'SQL_NG
            afDeleteWork_MeisaiSearch = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        Set xParameterList = Nothing
    Next
    
End Function

Function afExistsDensiChobo()
'************************************************************************
'*  関数名      : Function afExistsDensiChobo()
'*  機能概要    : 電子帳簿データ_納品明細書にレコードが存在するかチェック
'*  引数        : なし
'*  戻り値      : True:存在する、False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afExistsDensiChobo = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [仕入伝票].*"
    xSql = xSql & " FROM [S_電子帳簿データHF_納品明細書_企業] AS [仕入伝票] WITH(NOLOCK)"
    xSql = xSql & " WHERE [仕入伝票].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)              '企業CD, numeric(8, 0)
    
    '店舗CD絞込
    If apblnIsTenpo Then
        xSql = xSql & " AND [仕入伝票].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)          'ログオン店舗CD, numeric(4, 0)
    End If

    '伝票登録（tsf050）の出力ボタンならば、伝票番号の条件のみ使う
    If apRequestDataMap.GetStr("hidDenpyoNum") <> "" Then
        xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
        Call xParameterList.AddNumeric(Request("hidDenpyoNum"), 8, 0)    '伝票番号From, numeric(8, 0)
    
    '1伝票表示するボタンならば、伝票番号と精算仕入日の条件を使う
    ElseIf apRequestDataMap.GetStr("hid1DenpyoHyoji") <> "" Then
        xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
        xSql = xSql & " AND [仕入伝票].[伝票区分] <> 2"
        Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)      '伝票番号From, numeric(8, 0)  
        If apstrLimitDate <> "" Then
        '参照日付が空でない場合
        '精算仕入日が参照期間内の伝票であるかチェック
        xSql = xSql & " AND [仕入伝票].精算仕入日 >= ?"
        Call xParameterList.AddVarchar(apstrLimitDate, 10)               '参照日付(yyyy/MM/dd), varchar(10)
        End If
    'そうでなければ、以下の条件使う
    Else
        '仕入先CD絞込
        if aplngShiiresaki <> 0 Then
            xSql = xSql & " AND [仕入伝票].[仕入先CD] = ?"
            Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)        '仕入先CD, numeric(8, 0)
        End If

        '伝票区分絞込
        If apDenpyoKubun = 1 Then
            xSql = xSql & " AND [仕入伝票].伝票区分 = 0 AND [仕入伝票].[発注日] = ''"
        ElseIf apDenpyoKubun = 2 Then
            xSql = xSql & " AND [仕入伝票].[伝票区分] = 1"
        ElseIf apDenpyoKubun = 3 Then
            xSql = xSql & " AND [仕入伝票].[伝票区分] = 0 AND [仕入伝票].[発注日] <> ''"
        ElseIf apDenpyoKubun = 4 Then
            xSql = xSql & " AND [仕入伝票].[伝票区分] <> 2"
        End If

        '伝票番号絞込
        Select Case aplngDenpyoBangou
        Case G_CON_SHITEI_METHOD_VALUE '値指定
            If apstrDenpyoBangouFrom <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
                Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)    '伝票番号From, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_RANGE '範囲
            If apstrDenpyoBangouFrom <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] >= ?"
                Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)    '伝票番号From, numeric(8, 0)
            End If
            If apstrDenpyoBangouTo <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] <= ?"
                Call xParameterList.AddNumeric(apstrDenpyoBangouTo, 8, 0)      '伝票番号To, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE '複数
            If apstrDenpyoBangou <> "" Then
                xArray = Split(apstrDenpyoBangou, vbLf)
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)   '伝票番号, numeric(8, 0)
                Next
                xSql = xSql & ")"
            End If
        End Select

        xSql = xSql & "   AND [仕入伝票].精算仕入日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(apdateSeisanShiireFrom, 19)  '精算仕入日, varchar(19)
        Call xParameterList.AddVarchar(apdateSeisanShiireTo, 19)    '精算仕入日, varchar(19)

    End If

    Set xDBResult = cfIsExistData(xSql, xParameterList, "cfValidateLoginStatus(vbs_vbscript_core.asp)")
    If xDBResult.Code = SQL_SUCCESS Then
        afExistsDensiChobo = True
    End If
    
End Function

Function afInsertWork_MeisaiSearch_DeshiChobo()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_DeshiChobo
'*  機能概要    : 検索結果をワークテーブルに登録
'*              :   電子帳簿に保存されている伝票を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWork_MeisaiSearch_DeshiChobo = False
    
    Dim xTargetTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo

        if(xTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE) Then
            '[SVS_納品明細書k]以外の場合、処理をスキップ
            '  軽減税率対応前の伝票は電子帳簿に保存されていないため
            afInsertWork_MeisaiSearch_DeshiChobo = True

        Else 
            Dim xTable
            xTable = afGetShoriTargetTableName(xTargetTable)
        
            Set xParameterList = New ParameterList
    
            'SQL文
            xSql = ""
            xSql = xSql & "INSERT INTO [" & xTable & "] "
            xSql = xSql & "([SESSIONID]"
            xSql = xSql & ",[作成日時]"
            xSql = xSql & ",[サーバー名]"
            xSql = xSql & ",[企業CD]"
            xSql = xSql & ",[企業名]"
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[店舗名]"
            xSql = xSql & ",[部門CD]"
            xSql = xSql & ",[部門名]"
            xSql = xSql & ",[伝票番号]"
            xSql = xSql & ",[伝票区分]"
            xSql = xSql & ",[仕入先CD]"
            xSql = xSql & ",[仕入先名]"
            xSql = xSql & ",[営業所CD]"
            xSql = xSql & ",[営業所名]"
            xSql = xSql & ",[精算仕入日]"
            xSql = xSql & ",[発注日]"
            xSql = xSql & ",[仕入日]"
            xSql = xSql & ",[行番号]"
            xSql = xSql & ",[企業食材CD]"
            xSql = xSql & ",[企業食材名]"
            xSql = xSql & ",[業者食材CD]"
            xSql = xSql & ",[業者食材名]"
            xSql = xSql & ",[規格]"
            xSql = xSql & ",[入数]"
            xSql = xSql & ",[発注数量]"
            xSql = xSql & ",[発注単位]"
            xSql = xSql & ",[単位]"
            xSql = xSql & ",[出荷数]"
            xSql = xSql & ",[店舗単価]"
            xSql = xSql & ",[店舗金額]"
            xSql = xSql & ",[税出力区分]"
            xSql = xSql & ",[外税対象金額]"
            xSql = xSql & ",[伝票消費税]"
            xSql = xSql & ",[店舗伝票合計金額]"
            xSql = xSql & ",[伝票合計金額]"
            xSql = xSql & ",[選択ﾌﾗｸﾞ]"
            xSql = xSql & ",[伝票発行区分]"
            xSql = xSql & ", [税率] "
            xSql = xSql & ", [出荷明細備考] "
            xSql = xSql & ", [単価ラベル] "
            xSql = xSql & ", [適格請求書発行事業者番号] "
            xSql = xSql & ", [返品元年月] "
            xSql = xSql & ", [適格請求書_確認メッセージ] "
            xSql = xSql & ", [旧税率ﾌﾗｸﾞ] "
            xSql = xSql & ", [合計欄_税抜合計] "
            xSql = xSql & ", [合計欄_消費税] "
            xSql = xSql & ", [合計欄_税込合計] "
            xSql = xSql & ", [合計欄_旧税率_税抜合計] "
            xSql = xSql & ", [合計欄_旧税率_消費税] "
            xSql = xSql & ", [合計欄_旧税率_税込合計] "
            xSql = xSql & ", [合計欄_旧税率_内税込合計] "
            xSql = xSql & ", [合計欄_軽減税率_税率値] "
            xSql = xSql & ", [合計欄_軽減税率_税抜合計] "
            xSql = xSql & ", [合計欄_軽減税率_消費税] "
            xSql = xSql & ", [合計欄_軽減税率_税込合計] "
            xSql = xSql & ", [合計欄_軽減税率_内税込合計] "
            xSql = xSql & ", [合計欄_標準税率_税率値] "
            xSql = xSql & ", [合計欄_標準税率_税抜合計] "
            xSql = xSql & ", [合計欄_標準税率_消費税] "
            xSql = xSql & ", [合計欄_標準税率_税込合計] "
            xSql = xSql & ", [合計欄_標準税率_内税込合計] "
            xSql = xSql & ", [合計欄_非課税合計] "
            xSql = xSql & ", [消費税計算方法区分] "
            xSql = xSql & ", [消費税計算方法切替日] "
            xSql = xSql & ") "
            xSql = xSql & "SELECT"
            xSql = xSql & " ? AS [SESSIONID]"
            xSql = xSql & ",? AS [作成日時]"
            xSql = xSql & ",? AS [サーバー名]"
            Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
            Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
            xSql = xSql & ",[仕入伝票].[企業CD]"
            xSql = xSql & ",[M_企業].[企業名称]"
            xSql = xSql & ",[仕入伝票].[店舗CD]"
            xSql = xSql & ",[M_店舗].[店舗名称]"
            xSql = xSql & ",[仕入伝票].[部門CD]"
            xSql = xSql & ",ISNULL([部門名称],'') AS 部門名称"
            xSql = xSql & ",[仕入伝票].[企業伝票番号]"
            xSql = xSql & ",[伝票区分]"
            xSql = xSql & ",[仕入伝票].[仕入先CD]"
            If apMeishoShubetu = P_CON_SEISIKI_MEISHO Then
                xSql = xSql & ",[仕入先名称]"
            Else
                xSql = xSql & ",[M_企業仕入先].[仕入先略称]"
            End If
            xSql = xSql & ",[仕入伝票].[営業所CD]"
            xSql = xSql & ",ISNULL([営業所名称],'') AS 営業所名称"
            xSql = xSql & ",[精算仕入日]"
            xSql = xSql & ",ISNULL([発注日],'') AS 発注日"
            xSql = xSql & ",ISNULL([仕入日],'') AS 仕入日"
            xSql = xSql & ",[S_電子帳簿データMF_納品明細書_企業].[行番号]"
            xSql = xSql & ",ISNULL([S_電子帳簿データMF_納品明細書_企業].[企業食材CD],'') AS 企業食材CD"
            xSql = xSql & ",ISNULL([M_企業食材].[企業食材名称],'') AS 企業食材名称"
            xSql = xSql & ",[M_業者企業食材].[業者食材CD]"
            xSql = xSql & ",[M_業者企業食材].[業者食材名称]"
            xSql = xSql & ",[M_業者企業食材].[規格]"
            xSql = xSql & ",[M_業者企業食材].[発注入数]"
            xSql = xSql & ",ISNULL([発注数量],0) AS 発注数量"
            xSql = xSql & ",ISNULL([発注単位].[単位名称],'') AS 発注単位"
            xSql = xSql & ",ISNULL([単価単位].[単位名称],'') AS 単価単位"
            xSql = xSql & ",CASE WHEN [仕入伝票].[伝票区分] = 1 THEN [S_電子帳簿データMF_納品明細書_企業].[仕入数量] * -1"
            xSql = xSql & "      ELSE [S_電子帳簿データMF_納品明細書_企業].[仕入数量] END AS 出荷数"
            xSql = xSql & ", CASE WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
            xSql = xSql & "          THEN [S_電子帳簿データMF_納品明細書_企業].[店舗仕入単価] "
            xSql = xSql & "          ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN [S_電子帳簿データMF_納品明細書_企業].[店舗税抜単価] "
            xSql = xSql & "                    WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN [S_電子帳簿データMF_納品明細書_企業].[店舗税抜単価] + [S_電子帳簿データMF_納品明細書_企業].[店舗単価消費税] "
            xSql = xSql & "                    ELSE 0 "
            xSql = xSql & "               END "
            xSql = xSql & "     END AS [店舗単価] "
            xSql = xSql & ", CASE WHEN [仕入伝票].[伝票区分] = 1 THEN -1 ELSE 1 END * "
            xSql = xSql & "     CASE "
            '                        インボイス非対応計算の場合
            '                        　⇒明細金額そのまま（内税込）
            xSql = xSql & "          WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
            xSql = xSql & "          THEN [S_電子帳簿データMF_納品明細書_企業].[店舗仕入金額] "
            '                        インボイス対応計算（税抜積上）で内税食材の場合
            '                        　⇒税抜金額を計算 
            xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 1 AND [S_電子帳簿データMF_納品明細書_企業].[消費税区分] = 1"
            xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理([S_電子帳簿データMF_納品明細書_企業].[店舗税抜単価] * [S_電子帳簿データMF_納品明細書_企業].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
            '                        インボイス対応計算（税込積上）で外税食材の場合
            '                        　⇒内税金額を計算 
            xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 2 AND [S_電子帳簿データMF_納品明細書_企業].[消費税区分] = 0"
            xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理(([S_電子帳簿データMF_納品明細書_企業].[店舗税抜単価] + [S_電子帳簿データMF_納品明細書_企業].[店舗単価消費税]) * [S_電子帳簿データMF_納品明細書_企業].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
            '                        上記以外
            '                        　⇒明細金額そのまま（計算方法と明細金額が一致）
            xSql = xSql & "          ELSE [S_電子帳簿データMF_納品明細書_企業].[店舗仕入金額] "
            xSql = xSql & "      END AS [店舗金額] "
    
            xSql = xSql & ",[M_企業仕入先].[消費税計算区分]"
            xSql = xSql & ",[仕入伝票].[店舗伝票金額_外税対象]   AS 外税対象金額 "
    
            '[M_企業仕入先].[消費税計算方法切替月度]以降は、[仕入伝票].[店舗伝票金額_内税込]の値が「税抜」「税込」に変わるため、
            '「内税消費税込み」を出すのに、[仕入伝票].[店舗伝票金額_内税込]は使用できない。
            xSql = xSql & ", CASE WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日], 1) < [M_企業仕入先].[消費税計算方法切替月度] "
            xSql = xSql & "       THEN [仕入伝票].[店舗伝票金額_外税消費税]"
            xSql = xSql & "       ELSE [仕入伝票].[店舗伝票金額_外税消費税] + [仕入伝票].[店舗伝票金額_内税消費税]"
            xSql = xSql & "   END AS 伝票消費税"
            xSql = xSql & ",[仕入伝票].[店舗伝票金額_内税込] AS 店舗伝票合計金額"
            xSql = xSql & ",[仕入伝票].[伝票金額_内税込] AS 伝票合計金額"
    
            xSql = xSql & ",0"
            xSql = xSql & ",[伝票発行区分]"        
            xSql = xSql & ", CASE WHEN [S_電子帳簿データMF_納品明細書_企業].[消費税区分] = 2 THEN 0 " '非課税
            xSql = xSql & "          ELSE CASE WHEN [S_電子帳簿データMF_納品明細書_企業].[消費税率区分] = 1 OR [仕入伝票].[旧税率ﾌﾗｸﾞ] = 1  "
            xSql = xSql & "                    THEN ISNULL([仕入伝票].[消費税率], 0) "
            xSql = xSql & "                    ELSE ISNULL([仕入伝票].[消費税率_軽減], 0) "
            xSql = xSql & "               END "
            xSql = xSql & "     END AS [税率] "
            xSql = xSql & ", ISNULL([S_伝票明細備考].[明細備考], '') AS [出荷明細備考] "
            xSql = xSql & ", CASE WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
            xSql = xSql & "          THEN '単価' "
            xSql = xSql & "          ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN '税抜単価' "
            xSql = xSql & "                    WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN '税込単価' "
            xSql = xSql & "                    ELSE '' "
            xSql = xSql & "               END "
            xSql = xSql & "     END AS [単価ラベル] "
            xSql = xSql & ", CASE WHEN [M_企業仕入先].[消費税計算区分] = 1 "
            xSql = xSql & "                 AND [M_企業仕入先].[適格請求書発行事業者登録番号出力区分] = 3 "
            xSql = xSql & "                 AND [M_FC管理].[企業CD] IS NULL AND [M_FC管理].[FCｵｰﾅｰ企業CD] IS NULL "
            xSql = xSql & "                 AND [M_FC管理2023].[企業CD] IS NULL AND [M_FC管理2023].[FCｵｰﾅｰ企業CD] IS NULL "
            xSql = xSql & "          THEN CASE "
                                               '新事業者区分の場合
            xSql = xSql & "                    WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_新事業者区分開始日] THEN "
            xSql = xSql & "                         CASE WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 1 THEN "
            xSql = xSql & "                                   CASE WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_事業者登録番号出力適用日] "
            xSql = xSql & "                                        THEN [M_企業仕入先].[企業発行適格請求書_仕入先登録番号] "
            xSql = xSql & "                                        ELSE '' "
            xSql = xSql & "                                   END "
            xSql = xSql & "                              WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 2 THEN '' "
            xSql = xSql & "                              WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 0 THEN "
            xSql = xSql & "                                   CASE "
                                                                  '新事業者区分の場合
            xSql = xSql & "                                        WHEN [仕入伝票].[精算仕入日] >= [M_仕入先].[新事業者区分開始日] THEN "
            xSql = xSql & "                                             CASE "
            xSql = xSql & "                                                  WHEN [M_仕入先].[新事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
            xSql = xSql & "                                                  THEN [M_仕入先].[適格請求書発行事業者登録番号]"
            xSql = xSql & "                                                  ELSE '' "
            xSql = xSql & "                                             END"
                                                                  '事業者区分の場合
            xSql = xSql & "                                        ELSE "
            xSql = xSql & "                                             CASE "
            xSql = xSql & "                                                  WHEN [M_仕入先].[事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
            xSql = xSql & "                                                  THEN [M_仕入先].[適格請求書発行事業者登録番号]"
            xSql = xSql & "                                                  ELSE '' "
            xSql = xSql & "                                             END"
            xSql = xSql & "                                   END "
            xSql = xSql & "                         END "
                                              '事業者区分の場合
            xSql = xSql & "                    ELSE "
            xSql = xSql & "                         CASE WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 1 THEN "
            xSql = xSql & "                                   CASE WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_事業者登録番号出力適用日] "
            xSql = xSql & "                                        THEN [M_企業仕入先].[企業発行適格請求書_仕入先登録番号] "
            xSql = xSql & "                                        ELSE '' "
            xSql = xSql & "                                   END "
            xSql = xSql & "                              WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 2 THEN '' "
            xSql = xSql & "                              WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 0 THEN "
            xSql = xSql & "                                   CASE "
                                                                  '新事業者区分の場合
            xSql = xSql & "                                        WHEN [仕入伝票].[精算仕入日] >= [M_仕入先].[新事業者区分開始日] THEN "
            xSql = xSql & "                                             CASE "
            xSql = xSql & "                                                  WHEN [M_仕入先].[新事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
            xSql = xSql & "                                                  THEN [M_仕入先].[適格請求書発行事業者登録番号]"
            xSql = xSql & "                                                  ELSE '' "
            xSql = xSql & "                                             END"
                                                                  '事業者区分の場合
            xSql = xSql & "                                        ELSE "
            xSql = xSql & "                                             CASE "
            xSql = xSql & "                                                  WHEN [M_仕入先].[事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
            xSql = xSql & "                                                  THEN [M_仕入先].[適格請求書発行事業者登録番号]"
            xSql = xSql & "                                                  ELSE '' "
            xSql = xSql & "                                             END"
            xSql = xSql & "                                   END "
            xSql = xSql & "                         END "
            xSql = xSql & "               END "
            xSql = xSql & "          ELSE '' "
            xSql = xSql & "     END AS [適格請求書発行事業者番号] "
            xSql = xSql & ", ISNULL([仕入伝票].[返品元年月], '') AS [返品元年月] "
            xSql = xSql & ", [M_企業仕入先].[企業発行適格請求書_確認メッセージ] AS [適格請求書_確認メッセージ] "
            xSql = xSql & ", [仕入伝票].[旧税率ﾌﾗｸﾞ] AS [旧税率ﾌﾗｸﾞ] "
            '合計金額
            xSql = xSql & ", [仕入伝票].[店舗伝票金額_税抜]              AS [合計欄_税抜合計] "
            xSql = xSql & ", [仕入伝票].[店舗伝票金額_消費税]            AS [合計欄_消費税] "
            xSql = xSql & ", [仕入伝票].[店舗伝票金額_税込]              AS [合計欄_税込合計] "
            '旧税率
            xSql = xSql & ", CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [仕入伝票].[店舗伝票金額_旧税率_税抜]      END AS [合計欄_旧税率_税抜合計] "
            xSql = xSql & ", CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [仕入伝票].[店舗伝票金額_旧税率_消費税]    END AS [合計欄_旧税率_消費税] "
            xSql = xSql & ", CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [仕入伝票].[店舗伝票金額_旧税率_税込]      END AS [合計欄_旧税率_税込合計] "
            xSql = xSql & ", CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [仕入伝票].[店舗伝票金額_旧税率_内税対象] + [仕入伝票].[店舗伝票金額_旧税率_外税対象] END AS [合計欄_旧税率_内税込合計] "
            '軽減税率
            xSql = xSql & ", [仕入伝票].[消費税率_軽減]                  AS [合計欄_軽減税率_税率値] "    
            xSql = xSql & ", [仕入伝票].[店舗伝票金額_軽減税率_税抜]     AS [合計欄_軽減税率_税抜合計] "
            xSql = xSql & ", [仕入伝票].[店舗伝票金額_軽減税率_消費税]   AS [合計欄_軽減税率_消費税] "
            xSql = xSql & ", [仕入伝票].[店舗伝票金額_軽減税率_税込]     AS [合計欄_軽減税率_税込合計] "
            xSql = xSql & ", [仕入伝票].[店舗伝票金額_軽減税率_内税対象] + [仕入伝票].[店舗伝票金額_軽減税率_外税対象] AS [合計欄_軽減税率_内税込合計] "
            '標準税率
            '軽減税率開始日より前の精算仕入日では、旧税率は8%標準税率として登録
            xSql = xSql & ", CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 8 ELSE [仕入伝票].[消費税率]                      END AS [合計欄_標準税率_税率値] "    
            xSql = xSql & ", CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [仕入伝票].[店舗伝票金額_旧税率_税抜]   ELSE [仕入伝票].[店舗伝票金額_標準税率_税抜]    END AS [合計欄_標準税率_税抜合計] "
            xSql = xSql & ", CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [仕入伝票].[店舗伝票金額_旧税率_消費税] ELSE [仕入伝票].[店舗伝票金額_標準税率_消費税]  END AS [合計欄_標準税率_消費税] "
            xSql = xSql & ", CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [仕入伝票].[店舗伝票金額_旧税率_税込]   ELSE [仕入伝票].[店舗伝票金額_標準税率_税込]    END AS [合計欄_標準税率_税込合計] "
            xSql = xSql & ", CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [仕入伝票].[店舗伝票金額_旧税率_内税対象] + [仕入伝票].[店舗伝票金額_旧税率_外税対象] ELSE [仕入伝票].[店舗伝票金額_標準税率_内税対象] + [仕入伝票].[店舗伝票金額_標準税率_外税対象] END AS [合計欄_標準税率_内税込合計] "
            '非課税    
            xSql = xSql & ", [仕入伝票].[店舗伝票金額_非課税対象]      AS [合計欄_非課税合計] "
    
            xSql = xSql & ", [M_企業仕入先].[消費税計算方法区分] AS [消費税計算方法区分] "
            xSql = xSql & ", LEFT(dbo.fn_GetGetsudoHanni2([M_企業仕入先].[消費税計算方法切替月度],[M_企業仕入先].[締日],1), 10) AS [消費税計算方法切替日] "
        
            xSql = xSql & " FROM [VS_電子帳簿データHF_納品明細書_企業] AS 仕入伝票 WITH(NOLOCK)"
            xSql = xSql & " LEFT JOIN [S_電子帳簿データMF_納品明細書_企業] WITH(NOLOCK)"
            xSql = xSql & " ON [仕入伝票].[企業CD] = [S_電子帳簿データMF_納品明細書_企業].[企業CD]"
            xSql = xSql & " AND [仕入伝票].[企業伝票番号] = [S_電子帳簿データMF_納品明細書_企業].[企業伝票番号]"
            xSql = xSql & " LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
            xSql = xSql & " ON  [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
            xSql = xSql & " LEFT JOIN [S_伝票明細備考] WITH(NOLOCK)"
            xSql = xSql & " ON  [S_伝票明細備考].[企業CD]       = [S_電子帳簿データMF_納品明細書_企業].[企業CD] "
            xSql = xSql & " AND [S_伝票明細備考].[企業伝票番号] = [S_電子帳簿データMF_納品明細書_企業].[企業伝票番号] "
            xSql = xSql & " AND [S_伝票明細備考].[行番号]       = [S_電子帳簿データMF_納品明細書_企業].[行番号] "
            xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
            xSql = xSql & " ON [M_企業].[企業CD] = [仕入伝票].[企業CD]"
            If Request("hidDenpyoNum") = "" AND Request("hid1DenpyoHyoji") = "" AND Not apblnIsTenpo Then
                xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", _
                                                    aplngLogonKigyoCd, aplngTenpo, xParameterList)
                xSql = xSql & "       ) AS WK_店舗"
                xSql = xSql & " ON WK_店舗.[企業CD] = [仕入伝票].[企業CD]" 
                xSql = xSql & " AND WK_店舗.[店舗CD] = [仕入伝票].[店舗CD]"
            End If
            xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
            xSql = xSql & " ON [M_店舗].[企業CD] = [仕入伝票].[企業CD]"
            xSql = xSql & " AND [M_店舗].[店舗CD] = [仕入伝票].[店舗CD]"
            xSql = xSql & " LEFT JOIN [M_部門] WITH(NOLOCK)"
            xSql = xSql & " ON [M_部門].[企業CD] = [仕入伝票].[企業CD]"
            xSql = xSql & " AND [M_部門].[店舗CD] = [仕入伝票].[店舗CD]"
            xSql = xSql & " AND [M_部門].[部門CD] = [仕入伝票].[部門CD]"
            xSql = xSql & " INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
            xSql = xSql & " ON [M_企業仕入先].[企業CD] = [仕入伝票].[企業CD]"
            xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [仕入伝票].[仕入先CD]"
            xSql = xSql & " INNER JOIN [M_仕入先] WITH(NOLOCK)"
            xSql = xSql & " ON [M_仕入先].[仕入先CD] = [仕入伝票].[仕入先CD]"
            xSql = xSql & " LEFT JOIN [M_仕入先営業所] WITH(NOLOCK)"
            xSql = xSql & " ON [M_仕入先営業所].[仕入先CD] = [仕入伝票].[仕入先CD]"
            xSql = xSql & " AND [M_仕入先営業所].[営業所CD] = [仕入伝票].[営業所CD]"
            xSql = xSql & " LEFT LOOP JOIN [M_業者企業食材] WITH(NOLOCK)" 
            xSql = xSql & " ON [M_業者企業食材].[企業CD] = [仕入伝票].[企業CD]"
            xSql = xSql & " AND [M_業者企業食材].[業者CD] = [仕入伝票].[仕入先CD]"
            xSql = xSql & " AND [M_業者企業食材].[業者食材CD] = [S_電子帳簿データMF_納品明細書_企業].[業者食材CD]"
            xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = [S_電子帳簿データMF_納品明細書_企業].[企業食材CD]"
            xSql = xSql & " LEFT JOIN [M_単位] AS 発注単位 WITH(NOLOCK)"
            xSql = xSql & " ON [発注単位].[単位CD] = [M_業者企業食材].[発注単位]"
            xSql = xSql & " LEFT JOIN [M_単位] AS 単価単位 WITH(NOLOCK)"
            xSql = xSql & " ON [単価単位].[単位CD] = [M_業者企業食材].[単価単位]"
            xSql = xSql & " LEFT JOIN [M_企業食材] WITH(NOLOCK)"
            xSql = xSql & " ON  [M_企業食材].[企業CD] = [S_電子帳簿データMF_納品明細書_企業].[企業CD]"
            xSql = xSql & " AND [M_企業食材].[企業食材CD] = [S_電子帳簿データMF_納品明細書_企業].[企業食材CD]"
            xSql = xSql & " LEFT JOIN [M_FC管理] WITH (NOLOCK)"
            xSql = xSql & " ON 仕入伝票.[企業CD] = [M_FC管理].[FCｵｰﾅｰ企業CD]"
            xSql = xSql & " LEFT JOIN [M_FC管理2023] WITH (NOLOCK)"
            xSql = xSql & " ON 仕入伝票.[企業CD] = [M_FC管理2023].[FCｵｰﾅｰ企業CD]"
    
            xSql = xSql & " WHERE [仕入伝票].[企業CD] = ?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)              '企業CD, numeric(8, 0)
    
            '店舗CD絞込
            If apblnIsTenpo Then
                xSql = xSql & " AND [仕入伝票].[店舗CD] = ?"
                Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)          'ログオン店舗CD, numeric(4, 0)
            End If
    
            '伝票登録（tsf050）の出力ボタンならば、伝票番号の条件のみ使う
            If apRequestDataMap.GetStr("hidDenpyoNum") <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
                Call xParameterList.AddNumeric(Request("hidDenpyoNum"), 8, 0)    '伝票番号From, numeric(8, 0)
        
            '1伝票表示するボタンならば、伝票番号と精算仕入日の条件を使う
            ElseIf apRequestDataMap.GetStr("hid1DenpyoHyoji") <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
                xSql = xSql & " AND [仕入伝票].[伝票区分] <> 2"
                Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)      '伝票番号From, numeric(8, 0)  
                If apstrLimitDate <> "" Then
                    '参照日付が空でない場合
                    '精算仕入日が参照期間内の伝票であるかチェック
                    xSql = xSql & " AND [仕入伝票].精算仕入日 >= ?"
                    Call xParameterList.AddVarchar(apstrLimitDate, 10)  '参照日付(yyyy/MM/dd), varchar(10)
                End If
                  
            'そうでなければ、以下の条件使う
            Else 
                '仕入先CD絞込
                if aplngShiiresaki <> 0 Then
                    xSql = xSql & " AND [仕入伝票].[仕入先CD] = ?"
                    Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)        '仕入先CD, numeric(8, 0)
                End If
    
                '伝票区分絞込
                If apDenpyoKubun = 1 Then
                    xSql = xSql & " AND [仕入伝票].伝票区分 = 0 AND [仕入伝票].[発注日] = ''"
                ElseIf apDenpyoKubun = 2 Then
                    xSql = xSql & " AND [仕入伝票].[伝票区分] = 1"
                ElseIf apDenpyoKubun = 3 Then
                    xSql = xSql & " AND [仕入伝票].[伝票区分] = 0 AND [仕入伝票].[発注日] <> ''"
                ElseIf apDenpyoKubun = 4 Then
                    xSql = xSql & " AND [仕入伝票].[伝票区分] <> 2"
                End If
    
                '伝票番号絞込
                Select Case aplngDenpyoBangou
                Case G_CON_SHITEI_METHOD_VALUE '値指定
                    If apstrDenpyoBangouFrom <> "" Then
                        xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
                        Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)    '伝票番号From, numeric(8, 0)
                    End If
                Case G_CON_SHITEI_METHOD_RANGE '範囲
                    If apstrDenpyoBangouFrom <> "" Then
                        xSql = xSql & " AND [仕入伝票].[企業伝票番号] >= ?"
                        Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)    '伝票番号From, numeric(8, 0)
                    End If
                    If apstrDenpyoBangouTo <> "" Then
                        xSql = xSql & " AND [仕入伝票].[企業伝票番号] <= ?"
                        Call xParameterList.AddNumeric(apstrDenpyoBangouTo, 8, 0)      '伝票番号To, numeric(8, 0)
                    End If
                Case G_CON_SHITEI_METHOD_MULTIPLE '複数
                    If apstrDenpyoBangou <> "" Then
                        xArray = Split(apstrDenpyoBangou, vbLf)
                        xSql = xSql & " AND [仕入伝票].[企業伝票番号] IN ("
                        For xIdx = 0 To UBound(xArray)
                            If xIdx > 0 Then
                                xSql = xSql & ", ?"
                            Else
                                xSql = xSql & "?"
                            End If
                            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)   '伝票番号, numeric(8, 0)
                        Next
                        xSql = xSql & ")"
                    End If
                End Select
    
                xSql = xSql & "   AND [仕入伝票].精算仕入日 BETWEEN ? AND ? "
                Call xParameterList.AddVarchar(apdateSeisanShiireFrom, 19)  '精算仕入日, varchar(19)
                Call xParameterList.AddVarchar(apdateSeisanShiireTo, 19)    '精算仕入日, varchar(19)
    
                '伝票発行絞込
                If apDenpyoHakkou = 2 Or apstrPdfType <> "" Then
                    xSql = xSql & " AND [仕入伝票].[伝票発行区分] = 0"
                ElseIf apDenpyoHakkou = 3 Then
                    xSql = xSql & " AND [仕入伝票].[伝票発行区分] = 1"
                End If
    
                '仕入金額絞込
                If apstrShiireKingakuFrom <> "" Then
                    xSql = xSql & " AND [仕入伝票].[店舗伝票金額_内税込] >= ?"
                    Call xParameterList.AddNumeric(apstrShiireKingakuFrom, 8, 0)    '仕入金額From, numeric(8, 0)
                End If
                If apstrShiireKingakuTo <> "" Then
                    xSql = xSql & " AND [仕入伝票].[店舗伝票金額_内税込] <= ?"
                    Call xParameterList.AddNumeric(apstrShiireKingakuTo, 8, 0)      '仕入金額To, numeric(8, 0)
                End If
    
            End If
            
            '軽減税率後のデータのみ取得
            xSql = xSql & "   AND [仕入伝票].精算仕入日 >= LEFT(dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7),[M_企業仕入先].[締日],1), 10) "
            
    
            'INSERT実行
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_DeshiChobo(kensakuLoad_meisai.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
                afInsertWork_MeisaiSearch_DeshiChobo = True
            Case Else
                'SQL_NG
                afInsertWork_MeisaiSearch_DeshiChobo = False
                If xDBResult.IsSystemRetryPossible() Then
                    aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    aplngResultCode = G_CON_RESULT_CODE_NG
                End If
                Set xParameterList = Nothing
                Exit Function
            End Select
            Set xParameterList = Nothing
        end If
    Next
    
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 17.10.4 企業食材名称を M_企業食材 から取得するように修正 by 松尾
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 23.6.8   V2A9-72 FC請求の適格請求書対応（s-1017） by 鷺山
'*              : Rev 23.7.26  【保守対応】納品/返品明細書 タイムアウトエラー対応(help-9895) by 末永
'*              : Rev 24.3.5  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    Dim xTargetTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        Dim xTable
        xTable = afGetShoriTargetTableName(xTargetTable)
    
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        xSql = xSql & "INSERT INTO [" & xTable & "] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[伝票区分]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[精算仕入日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[仕入日]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[企業食材CD]"
        xSql = xSql & ",[企業食材名]"
        xSql = xSql & ",[業者食材CD]"
        xSql = xSql & ",[業者食材名]"
        xSql = xSql & ",[規格]"
        xSql = xSql & ",[入数]"
        xSql = xSql & ",[発注数量]"
        xSql = xSql & ",[発注単位]"
        xSql = xSql & ",[単位]"
        xSql = xSql & ",[出荷数]"
        xSql = xSql & ",[店舗単価]"
        xSql = xSql & ",[店舗金額]"
        xSql = xSql & ",[税出力区分]"
        xSql = xSql & ",[外税対象金額]"
        xSql = xSql & ",[伝票消費税]"
        xSql = xSql & ",[店舗伝票合計金額]"
        xSql = xSql & ",[伝票合計金額]"
        xSql = xSql & ",[選択ﾌﾗｸﾞ]"
        xSql = xSql & ",[伝票発行区分]"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & "   , [税率] "
            xSql = xSql & "   , [出荷明細備考] "
            xSql = xSql & "   , [単価ラベル] "
            xSql = xSql & "   , [適格請求書発行事業者番号] "
            xSql = xSql & "   , [返品元年月] "
            xSql = xSql & "   , [適格請求書_確認メッセージ] "
            xSql = xSql & "   , [旧税率ﾌﾗｸﾞ] "
            xSql = xSql & "   , [合計欄_税抜合計] "
            xSql = xSql & "   , [合計欄_消費税] "
            xSql = xSql & "   , [合計欄_税込合計] "
            xSql = xSql & "   , [合計欄_旧税率_税抜合計] "
            xSql = xSql & "   , [合計欄_旧税率_消費税] "
            xSql = xSql & "   , [合計欄_旧税率_税込合計] "
            xSql = xSql & "   , [合計欄_旧税率_内税込合計] "
            xSql = xSql & "   , [合計欄_軽減税率_税率値] "
            xSql = xSql & "   , [合計欄_軽減税率_税抜合計] "
            xSql = xSql & "   , [合計欄_軽減税率_消費税] "
            xSql = xSql & "   , [合計欄_軽減税率_税込合計] "
            xSql = xSql & "   , [合計欄_軽減税率_内税込合計] "
            xSql = xSql & "   , [合計欄_標準税率_税率値] "
            xSql = xSql & "   , [合計欄_標準税率_税抜合計] "
            xSql = xSql & "   , [合計欄_標準税率_消費税] "
            xSql = xSql & "   , [合計欄_標準税率_税込合計] "
            xSql = xSql & "   , [合計欄_標準税率_内税込合計] "
            xSql = xSql & "   , [合計欄_非課税合計] "
            xSql = xSql & "   , [消費税計算方法区分] "
            xSql = xSql & "   , [消費税計算方法切替日] "
        End If
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " ? AS [SESSIONID]"
        xSql = xSql & ",? AS [作成日時]"
        xSql = xSql & ",? AS [サーバー名]"
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
        xSql = xSql & ",[仕入伝票].[企業CD]"
        xSql = xSql & ",[M_企業].[企業名称]"
        xSql = xSql & ",[仕入伝票].[店舗CD]"
        xSql = xSql & ",[M_店舗].[店舗名称]"
        xSql = xSql & ",[仕入伝票].[部門CD]"
        xSql = xSql & ",ISNULL([部門名称],'') AS 部門名称"
        xSql = xSql & ",[仕入伝票].[企業伝票番号]"
        xSql = xSql & ",[伝票区分]"
        xSql = xSql & ",[仕入伝票].[仕入先CD]"
        If apMeishoShubetu = P_CON_SEISIKI_MEISHO Then
            xSql = xSql & ",[仕入先名称]"
        Else
            xSql = xSql & ",[M_企業仕入先].[仕入先略称]"
        End If
        xSql = xSql & ",[仕入伝票].[仕入先営業所CD]"
        xSql = xSql & ",ISNULL([営業所名称],'') AS 営業所名称"
        xSql = xSql & ",[精算仕入日]"
        xSql = xSql & ",ISNULL([発注日],'') AS 発注日"
        xSql = xSql & ",ISNULL([仕入日],'') AS 仕入日"
        xSql = xSql & ",[S_仕入伝票MF].[行番号]"
        xSql = xSql & ",ISNULL([S_仕入伝票MF].[企業食材CD],'') AS 企業食材CD"
        xSql = xSql & ",ISNULL([M_企業食材].[企業食材名称],'') AS 企業食材名称"
        xSql = xSql & ",[M_業者企業食材].[業者食材CD]"
        xSql = xSql & ",[M_業者企業食材].[業者食材名称]"
        xSql = xSql & ",[M_業者企業食材].[規格]"
        xSql = xSql & ",[M_業者企業食材].[発注入数]"
        xSql = xSql & ",ISNULL([発注数量],0) AS 発注数量"
        xSql = xSql & ",ISNULL([発注単位].[単位名称],'') AS 発注単位"
        xSql = xSql & ",ISNULL([単価単位].[単位名称],'') AS 単価単位"
        xSql = xSql & ",CASE WHEN [仕入伝票].[伝票区分] = 1 THEN [S_仕入伝票MF].[仕入数量] * -1"
        xSql = xSql & "      ELSE [S_仕入伝票MF].[仕入数量] END AS 出荷数"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then    
            xSql = xSql & "   , CASE WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
            xSql = xSql & "          THEN [S_仕入伝票MF].[店舗仕入単価] "
            xSql = xSql & "          ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN [S_仕入伝票MF].[店舗税抜単価] "
            xSql = xSql & "                    WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN [S_仕入伝票MF].[店舗税抜単価] + [S_仕入伝票MF].[店舗単価消費税] "
            xSql = xSql & "                    ELSE 0 "
            xSql = xSql & "               END "
            xSql = xSql & "     END AS [店舗単価] "
            xSql = xSql & "   , CASE WHEN [仕入伝票].[伝票区分] = 1 THEN -1 ELSE 1 END * "
            xSql = xSql & "     CASE "
            '                        インボイス非対応計算の場合
            '                        　⇒明細金額そのまま（内税込）
            xSql = xSql & "          WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
            xSql = xSql & "          THEN [S_仕入伝票MF].[店舗仕入金額] "
            '                        インボイス対応計算（税抜積上）で内税食材の場合
            '                        　⇒税抜金額を計算 
            xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 1 AND [S_仕入伝票MF].[消費税区分] = 1"
            xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理([S_仕入伝票MF].[店舗税抜単価] * [S_仕入伝票MF].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
            '                        インボイス対応計算（税込積上）で外税食材の場合
            '                        　⇒内税金額を計算 
            xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 2 AND [S_仕入伝票MF].[消費税区分] = 0"
            xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理(([S_仕入伝票MF].[店舗税抜単価] + [S_仕入伝票MF].[店舗単価消費税]) * [S_仕入伝票MF].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
            '                        上記以外
            '                        　⇒明細金額そのまま（計算方法と明細金額が一致）
            xSql = xSql & "          ELSE [S_仕入伝票MF].[店舗仕入金額] "
            xSql = xSql & "      END AS [店舗金額] "
        Else
            xSql = xSql & ",[店舗仕入単価]"
	        xSql = xSql & ", CASE WHEN [仕入伝票].[伝票区分] = 1 THEN -1 ELSE 1 END * [S_仕入伝票MF].[店舗仕入金額] AS 店舗金額" 
        End If

        xSql = xSql & ",[M_企業仕入先].[消費税計算区分]"
        xSql = xSql & ",[仕入伝票].[店舗伝票金額_外税対象]   AS 外税対象金額 "

        '[M_企業仕入先].[消費税計算方法切替月度]以降は、[仕入伝票].[店舗伝票金額_内税込]の値が「税抜」「税込」に変わるため、
        '「内税消費税込み」を出すのに、[仕入伝票].[店舗伝票金額_内税込]は使用できない。
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合に登録
            xSql = xSql & ", CASE WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日], 1) < [M_企業仕入先].[消費税計算方法切替月度] "
            xSql = xSql & "       THEN [仕入伝票].[店舗伝票金額_外税消費税]"
            xSql = xSql & "       ELSE [仕入伝票].[店舗伝票金額_外税消費税] + [仕入伝票].[店舗伝票金額_内税消費税]"
            xSql = xSql & "   END AS 伝票消費税"
            xSql = xSql & ",[仕入伝票].[店舗伝票金額_内税込] AS 店舗伝票合計金額"
            xSql = xSql & ",[仕入伝票].[伝票金額_内税込] AS 伝票合計金額"
        Else
            xSql = xSql & ", [仕入伝票].[店舗伝票金額_外税消費税] AS 伝票消費税"
            xSql = xSql & ", [仕入伝票].[店舗伝票金額_内税込]     AS 店舗伝票合計金額"
            xSql = xSql & ", [仕入伝票].[伝票金額_内税込]         AS 伝票合計金額"
        End If

        xSql = xSql & ",0"
        xSql = xSql & ",[伝票発行区分]"        
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & "   , CASE WHEN [S_仕入伝票MF].[消費税区分] = 2 THEN 0 " '非課税
            xSql = xSql & "          ELSE CASE WHEN [S_仕入伝票MF].[消費税率区分] = 1 OR [仕入伝票].[旧税率ﾌﾗｸﾞ] = 1  "
            xSql = xSql & "                    THEN ISNULL([仕入伝票].[消費税率], 0) "
            xSql = xSql & "                    ELSE ISNULL([仕入伝票].[消費税率_軽減], 0) "
            xSql = xSql & "               END "
            xSql = xSql & "     END AS [税率] "
            xSql = xSql & "   , ISNULL([S_伝票明細備考].[明細備考], '') AS [出荷明細備考] "
            xSql = xSql & "   , CASE WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
            xSql = xSql & "          THEN '単価' "
            xSql = xSql & "          ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN '税抜単価' "
            xSql = xSql & "                    WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN '税込単価' "
            xSql = xSql & "                    ELSE '' "
            xSql = xSql & "               END "
            xSql = xSql & "     END AS [単価ラベル] "
            xSql = xSql & "   , CASE WHEN [M_企業仕入先].[消費税計算区分] = 1 "
            xSql = xSql & "                 AND [M_企業仕入先].[適格請求書発行事業者登録番号出力区分] = 3 "
            xSql = xSql & "                 AND [M_FC管理].[企業CD] IS NULL AND [M_FC管理].[FCｵｰﾅｰ企業CD] IS NULL "
            xSql = xSql & "                 AND [M_FC管理2023].[企業CD] IS NULL AND [M_FC管理2023].[FCｵｰﾅｰ企業CD] IS NULL "
            xSql = xSql & "          THEN CASE "
                                               '新事業者区分の場合
            xSql = xSql & "                    WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_新事業者区分開始日] THEN "
            xSql = xSql & "                         CASE WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 1 THEN "
            xSql = xSql & "                                   CASE WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_事業者登録番号出力適用日] "
            xSql = xSql & "                                        THEN [M_企業仕入先].[企業発行適格請求書_仕入先登録番号] "
            xSql = xSql & "                                        ELSE '' "
            xSql = xSql & "                                   END "
            xSql = xSql & "                              WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 2 THEN '' "
            xSql = xSql & "                              WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 0 THEN "
            xSql = xSql & "                                   CASE "
                                                                  '新事業者区分の場合
            xSql = xSql & "                                        WHEN [仕入伝票].[精算仕入日] >= [M_仕入先].[新事業者区分開始日] THEN "
            xSql = xSql & "                                             CASE "
            xSql = xSql & "                                                  WHEN [M_仕入先].[新事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
            xSql = xSql & "                                                  THEN [M_仕入先].[適格請求書発行事業者登録番号]"
            xSql = xSql & "                                                  ELSE '' "
            xSql = xSql & "                                             END"
                                                                  '事業者区分の場合
            xSql = xSql & "                                        ELSE "
            xSql = xSql & "                                             CASE "
            xSql = xSql & "                                                  WHEN [M_仕入先].[事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
            xSql = xSql & "                                                  THEN [M_仕入先].[適格請求書発行事業者登録番号]"
            xSql = xSql & "                                                  ELSE '' "
            xSql = xSql & "                                             END"
            xSql = xSql & "                                   END "
            xSql = xSql & "                         END "
                                              '事業者区分の場合
            xSql = xSql & "                    ELSE "
            xSql = xSql & "                         CASE WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 1 THEN "
            xSql = xSql & "                                   CASE WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_事業者登録番号出力適用日] "
            xSql = xSql & "                                        THEN [M_企業仕入先].[企業発行適格請求書_仕入先登録番号] "
            xSql = xSql & "                                        ELSE '' "
            xSql = xSql & "                                   END "
            xSql = xSql & "                              WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 2 THEN '' "
            xSql = xSql & "                              WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 0 THEN "
            xSql = xSql & "                                   CASE "
                                                                  '新事業者区分の場合
            xSql = xSql & "                                        WHEN [仕入伝票].[精算仕入日] >= [M_仕入先].[新事業者区分開始日] THEN "
            xSql = xSql & "                                             CASE "
            xSql = xSql & "                                                  WHEN [M_仕入先].[新事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
            xSql = xSql & "                                                  THEN [M_仕入先].[適格請求書発行事業者登録番号]"
            xSql = xSql & "                                                  ELSE '' "
            xSql = xSql & "                                             END"
                                                                  '事業者区分の場合
            xSql = xSql & "                                        ELSE "
            xSql = xSql & "                                             CASE "
            xSql = xSql & "                                                  WHEN [M_仕入先].[事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
            xSql = xSql & "                                                  THEN [M_仕入先].[適格請求書発行事業者登録番号]"
            xSql = xSql & "                                                  ELSE '' "
            xSql = xSql & "                                             END"
            xSql = xSql & "                                   END "
            xSql = xSql & "                         END "
            xSql = xSql & "               END "
            xSql = xSql & "          ELSE '' "
            xSql = xSql & "     END AS [適格請求書発行事業者番号] "
            xSql = xSql & "   , ISNULL([仕入伝票].[返品元年月], '') AS [返品元年月] "
            xSql = xSql & "   , [M_企業仕入先].[企業発行適格請求書_確認メッセージ] AS [適格請求書_確認メッセージ] "
            xSql = xSql & "   , [仕入伝票].[旧税率ﾌﾗｸﾞ] AS [旧税率ﾌﾗｸﾞ] "
            '合計金額
            xSql = xSql & "   , [仕入伝票].[店舗伝票金額_税抜]              AS [合計欄_税抜合計] "
            xSql = xSql & "   , [仕入伝票].[店舗伝票金額_消費税]            AS [合計欄_消費税] "
            xSql = xSql & "   , [仕入伝票].[店舗伝票金額_税込]              AS [合計欄_税込合計] "
            '旧税率
            xSql = xSql & "   , CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [仕入伝票].[店舗伝票金額_旧税率_税抜]      END AS [合計欄_旧税率_税抜合計] "
            xSql = xSql & "   , CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [仕入伝票].[店舗伝票金額_旧税率_消費税]    END AS [合計欄_旧税率_消費税] "
            xSql = xSql & "   , CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [仕入伝票].[店舗伝票金額_旧税率_税込]      END AS [合計欄_旧税率_税込合計] "
            xSql = xSql & "   , CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [仕入伝票].[店舗伝票金額_旧税率_内税対象] + [仕入伝票].[店舗伝票金額_旧税率_外税対象] END AS [合計欄_旧税率_内税込合計] "
            '軽減税率
            xSql = xSql & "   , [仕入伝票].[消費税率_軽減]                  AS [合計欄_軽減税率_税率値] "    
            xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_税抜]     AS [合計欄_軽減税率_税抜合計] "
            xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_消費税]   AS [合計欄_軽減税率_消費税] "
            xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_税込]     AS [合計欄_軽減税率_税込合計] "
            xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_内税対象] + [仕入伝票].[店舗伝票金額_軽減税率_外税対象] AS [合計欄_軽減税率_内税込合計] "
            '標準税率
            '軽減税率開始日より前の精算仕入日では、旧税率は8%標準税率として登録
            xSql = xSql & "   , CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 8 ELSE [仕入伝票].[消費税率]                      END AS [合計欄_標準税率_税率値] "    
            xSql = xSql & "   , CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [仕入伝票].[店舗伝票金額_旧税率_税抜]   ELSE [仕入伝票].[店舗伝票金額_標準税率_税抜]    END AS [合計欄_標準税率_税抜合計] "
            xSql = xSql & "   , CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [仕入伝票].[店舗伝票金額_旧税率_消費税] ELSE [仕入伝票].[店舗伝票金額_標準税率_消費税]  END AS [合計欄_標準税率_消費税] "
            xSql = xSql & "   , CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [仕入伝票].[店舗伝票金額_旧税率_税込]   ELSE [仕入伝票].[店舗伝票金額_標準税率_税込]    END AS [合計欄_標準税率_税込合計] "
            xSql = xSql & "   , CASE WHEN [仕入伝票].[精算仕入日] < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [仕入伝票].[店舗伝票金額_旧税率_内税対象] + [仕入伝票].[店舗伝票金額_旧税率_外税対象] ELSE [仕入伝票].[店舗伝票金額_標準税率_内税対象] + [仕入伝票].[店舗伝票金額_標準税率_外税対象] END AS [合計欄_標準税率_内税込合計] "
            '非課税    
            xSql = xSql & "   , [仕入伝票].[店舗伝票金額_非課税対象]      AS [合計欄_非課税合計] "

            xSql = xSql & "   , [M_企業仕入先].[消費税計算方法区分] AS [消費税計算方法区分] "
            xSql = xSql & "   , LEFT(dbo.fn_GetGetsudoHanni2([M_企業仕入先].[消費税計算方法切替月度],[M_企業仕入先].[締日],1), 10) AS [消費税計算方法切替日] "
        End If
    
        xSql = xSql & " FROM [VS_仕入伝票HF] AS 仕入伝票 WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [S_仕入伝票MF] WITH(NOLOCK)"
        xSql = xSql & " ON [仕入伝票].[企業CD] = [S_仕入伝票MF].[企業CD]"
        xSql = xSql & " AND [仕入伝票].[企業伝票番号] = [S_仕入伝票MF].[企業伝票番号]"
        xSql = xSql & " LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
        xSql = xSql & " ON  [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & " LEFT JOIN [S_伝票明細備考] WITH(NOLOCK)"
            xSql = xSql & " ON  [S_伝票明細備考].[企業CD]       = [S_仕入伝票MF].[企業CD] "
            xSql = xSql & " AND [S_伝票明細備考].[企業伝票番号] = [S_仕入伝票MF].[企業伝票番号] "
            xSql = xSql & " AND [S_伝票明細備考].[行番号]       = [S_仕入伝票MF].[行番号] "
        End If
        xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
        xSql = xSql & " ON [M_企業].[企業CD] = [仕入伝票].[企業CD]"
        If Request("hidDenpyoNum") = "" AND Request("hid1DenpyoHyoji") = "" AND Not apblnIsTenpo Then
            xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", _
                                                aplngLogonKigyoCd, aplngTenpo, xParameterList)
            xSql = xSql & "       ) AS WK_店舗"
            xSql = xSql & " ON WK_店舗.[企業CD] = [仕入伝票].[企業CD]" 
            xSql = xSql & " AND WK_店舗.[店舗CD] = [仕入伝票].[店舗CD]"
        End If
        xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " ON [M_店舗].[企業CD] = [仕入伝票].[企業CD]"
        xSql = xSql & " AND [M_店舗].[店舗CD] = [仕入伝票].[店舗CD]"
        xSql = xSql & " LEFT JOIN [M_部門] WITH(NOLOCK)"
        xSql = xSql & " ON [M_部門].[企業CD] = [仕入伝票].[企業CD]"
        xSql = xSql & " AND [M_部門].[店舗CD] = [仕入伝票].[店舗CD]"
        xSql = xSql & " AND [M_部門].[部門CD] = [仕入伝票].[部門CD]"
        xSql = xSql & " INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
        xSql = xSql & " ON [M_企業仕入先].[企業CD] = [仕入伝票].[企業CD]"
        xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [仕入伝票].[仕入先CD]"
        xSql = xSql & " INNER JOIN [M_仕入先] WITH(NOLOCK)"
        xSql = xSql & " ON [M_仕入先].[仕入先CD] = [仕入伝票].[仕入先CD]"
        xSql = xSql & " LEFT JOIN [M_仕入先営業所] WITH(NOLOCK)"
        xSql = xSql & " ON [M_仕入先営業所].[仕入先CD] = [仕入伝票].[仕入先CD]"
        xSql = xSql & " AND [M_仕入先営業所].[営業所CD] = [仕入伝票].[仕入先営業所CD]"
        xSql = xSql & " LEFT LOOP JOIN [M_業者企業食材] WITH(NOLOCK)" 
        xSql = xSql & " ON [M_業者企業食材].[企業CD] = [仕入伝票].[企業CD]"
        xSql = xSql & " AND [M_業者企業食材].[業者CD] = [仕入伝票].[仕入先CD]"
        xSql = xSql & " AND [M_業者企業食材].[業者食材CD] = [S_仕入伝票MF].[業者食材CD]"
        xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = [S_仕入伝票MF].[企業食材CD]"
        xSql = xSql & " LEFT JOIN [M_単位] AS 発注単位 WITH(NOLOCK)"
        xSql = xSql & " ON [発注単位].[単位CD] = [M_業者企業食材].[発注単位]"
        xSql = xSql & " LEFT JOIN [M_単位] AS 単価単位 WITH(NOLOCK)"
        xSql = xSql & " ON [単価単位].[単位CD] = [M_業者企業食材].[単価単位]"
        xSql = xSql & " LEFT JOIN [M_企業食材] WITH(NOLOCK)"
        xSql = xSql & " ON  [M_企業食材].[企業CD] = [S_仕入伝票MF].[企業CD]"
        xSql = xSql & " AND [M_企業食材].[企業食材CD] = [S_仕入伝票MF].[企業食材CD]"
        xSql = xSql & " LEFT JOIN [M_FC管理] WITH (NOLOCK)"
        xSql = xSql & " ON 仕入伝票.[企業CD] = [M_FC管理].[FCｵｰﾅｰ企業CD]"
        xSql = xSql & " LEFT JOIN [M_FC管理2023] WITH (NOLOCK)"
        xSql = xSql & " ON 仕入伝票.[企業CD] = [M_FC管理2023].[FCｵｰﾅｰ企業CD]"

        xSql = xSql & " WHERE [仕入伝票].[企業CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)              '企業CD, numeric(8, 0)

        '店舗CD絞込
        If apblnIsTenpo Then
            xSql = xSql & " AND [仕入伝票].[店舗CD] = ?"
            Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)          'ログオン店舗CD, numeric(4, 0)
        End If

        '伝票登録（tsf050）の出力ボタンならば、伝票番号の条件のみ使う
        If apRequestDataMap.GetStr("hidDenpyoNum") <> "" Then
            xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
            Call xParameterList.AddNumeric(Request("hidDenpyoNum"), 8, 0)    '伝票番号From, numeric(8, 0)
    
        '1伝票表示するボタンならば、伝票番号と精算仕入日の条件を使う
        ElseIf apRequestDataMap.GetStr("hid1DenpyoHyoji") <> "" Then
            xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
            xSql = xSql & " AND [仕入伝票].[伝票区分] <> 2"
            Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)      '伝票番号From, numeric(8, 0)  
            If apstrLimitDate <> "" Then
                '参照日付が空でない場合
                '精算仕入日が参照期間内の伝票であるかチェック
                xSql = xSql & " AND [仕入伝票].精算仕入日 >= ?"
                Call xParameterList.AddVarchar(apstrLimitDate, 10)  '参照日付(yyyy/MM/dd), varchar(10)
            End If
              
        'そうでなければ、以下の条件使う
        Else 
            '仕入先CD絞込
            if aplngShiiresaki <> 0 Then
                xSql = xSql & " AND [仕入伝票].[仕入先CD] = ?"
                Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)        '仕入先CD, numeric(8, 0)
            End If

            '伝票区分絞込
            If apDenpyoKubun = 1 Then
                xSql = xSql & " AND [仕入伝票].伝票区分 = 0 AND [仕入伝票].[発注日] = ''"
            ElseIf apDenpyoKubun = 2 Then
                xSql = xSql & " AND [仕入伝票].[伝票区分] = 1"
            ElseIf apDenpyoKubun = 3 Then
                xSql = xSql & " AND [仕入伝票].[伝票区分] = 0 AND [仕入伝票].[発注日] <> ''"
            ElseIf apDenpyoKubun = 4 Then
                xSql = xSql & " AND [仕入伝票].[伝票区分] <> 2"
            End If

            '伝票番号絞込
            Select Case aplngDenpyoBangou
            Case G_CON_SHITEI_METHOD_VALUE '値指定
                If apstrDenpyoBangouFrom <> "" Then
                    xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
                    Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)    '伝票番号From, numeric(8, 0)
                End If
            Case G_CON_SHITEI_METHOD_RANGE '範囲
                If apstrDenpyoBangouFrom <> "" Then
                    xSql = xSql & " AND [仕入伝票].[企業伝票番号] >= ?"
                    Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)    '伝票番号From, numeric(8, 0)
                End If
                If apstrDenpyoBangouTo <> "" Then
                    xSql = xSql & " AND [仕入伝票].[企業伝票番号] <= ?"
                    Call xParameterList.AddNumeric(apstrDenpyoBangouTo, 8, 0)      '伝票番号To, numeric(8, 0)
                End If
            Case G_CON_SHITEI_METHOD_MULTIPLE '複数
                If apstrDenpyoBangou <> "" Then
                    xArray = Split(apstrDenpyoBangou, vbLf)
                    xSql = xSql & " AND [仕入伝票].[企業伝票番号] IN ("
                    For xIdx = 0 To UBound(xArray)
                        If xIdx > 0 Then
                            xSql = xSql & ", ?"
                        Else
                            xSql = xSql & "?"
                        End If
                        Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)   '伝票番号, numeric(8, 0)
                    Next
                    xSql = xSql & ")"
                End If
            End Select

            xSql = xSql & "   AND [仕入伝票].精算仕入日 BETWEEN ? AND ? "
            Call xParameterList.AddVarchar(apdateSeisanShiireFrom, 19)  '精算仕入日, varchar(19)
            Call xParameterList.AddVarchar(apdateSeisanShiireTo, 19)    '精算仕入日, varchar(19)

            '伝票発行絞込
            If apDenpyoHakkou = 2 Or apstrPdfType <> "" Then
                xSql = xSql & " AND [仕入伝票].[伝票発行区分] = 0"
            ElseIf apDenpyoHakkou = 3 Then
                xSql = xSql & " AND [仕入伝票].[伝票発行区分] = 1"
            End If

            '仕入金額絞込
            If apstrIsDensiChoboNouhin Then
                ' 電子帳簿データ利用企業の場合
                If apstrShiireKingakuFrom <> "" Then
                    xSql = xSql & " AND [仕入伝票].[店舗伝票金額_内税込] >= ?"
                    Call xParameterList.AddNumeric(apstrShiireKingakuFrom, 8, 0)    '仕入金額From, numeric(8, 0)
                End If
                If apstrShiireKingakuTo <> "" Then
                    xSql = xSql & " AND [仕入伝票].[店舗伝票金額_内税込] <= ?"
                    Call xParameterList.AddNumeric(apstrShiireKingakuTo, 8, 0)      '仕入金額To, numeric(8, 0)
                End If
            End If

        End If

        If xTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
            xSql = xSql & "   AND [仕入伝票].精算仕入日 < LEFT(dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7),[M_企業仕入先].[締日],1), 10) "
        Else
            xSql = xSql & "   AND [仕入伝票].精算仕入日 >= LEFT(dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7),[M_企業仕入先].[締日],1), 10) "
        End If
        
        ' 電子帳簿データにデータがある場合
        xSql = xSql & " AND NOT EXISTS (SELECT S_電子帳簿データ.*"
        xSql = xSql & "                 FROM S_電子帳簿データHF_納品明細書_企業 AS S_電子帳簿データ"
        xSql = xSql & "                 WHERE S_電子帳簿データ.企業CD = [仕入伝票].企業CD"
        xSql = xSql & "                 AND S_電子帳簿データ.企業伝票番号 = [仕入伝票].企業伝票番号 ) "

        'INSERT実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            If xDBResult.RecordCnt = 0 And xTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then 
                '[SVS_納品明細書]への登録数が0の場合、登録対象テーブルを[SVS_納品明細書k]のみにリセット
                Call asSetShiirebiSearchMode(xTargetTable)
            End If
            afInsertWork_MeisaiSearch = True
        Case Else
            'SQL_NG
            afInsertWork_MeisaiSearch = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        Set xParameterList = Nothing
    Next
    
End Function

Function afInsertWork4Denpyo_MeisaiSearch_DeshiChobo()
'************************************************************************
'*  関数名      : Function afInsertWork4Denpyo_MeisaiSearch_DeshiChobo
'*  機能概要    : 検索結果を4伝票ワークテーブルに登録（afInsertWork_MeisaiSearch_DeshiChobo()を参考）
'*              :   電子帳簿に保存されている伝票を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx

    afInsertWork4Denpyo_MeisaiSearch_DeshiChobo = False

    Dim xTable
    xTable = afGetShoriTargetTableName(P_CON_SHORI_TARGET_TABLE_4DENPYO)

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [" & xTable & "] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[控ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[伝票区分]"
    xSql = xSql & ",[伝票補足]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名]"
    xSql = xSql & ",[業者食材CD]"
    xSql = xSql & ",[業者食材名]"
    xSql = xSql & ",[規格]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[発注数量]"
    xSql = xSql & ",[発注単位]"
    xSql = xSql & ",[単位]"
    xSql = xSql & ",[出荷数]"
    xSql = xSql & ",[店舗単価]"
    xSql = xSql & ",[店舗金額]"
    xSql = xSql & ",[伝票発行区分]"
    xSql = xSql & ",[税出力区分]"
    xSql = xSql & ",[合計金額]"
    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
    xSql = xSql & ",[初回登録ﾌﾗｸﾞ]"
    xSql = xSql & ",[税率] "
    xSql = xSql & ",[出荷明細備考] "
    xSql = xSql & ",[単価ラベル] "
    xSql = xSql & ",[適格請求書発行事業者番号] "
    xSql = xSql & ",[返品元年月] "
    xSql = xSql & ",[適格請求書_確認メッセージ] "
    xSql = xSql & ",[旧税率ﾌﾗｸﾞ] "
    xSql = xSql & ",[合計欄_税抜合計] "
    xSql = xSql & ",[合計欄_消費税] "
    xSql = xSql & ",[合計欄_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_税抜合計] "
    xSql = xSql & ",[合計欄_旧税率_消費税] "
    xSql = xSql & ",[合計欄_旧税率_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_内税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_税率値] "
    xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
    xSql = xSql & ",[合計欄_軽減税率_消費税] "
    xSql = xSql & ",[合計欄_軽減税率_税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
    xSql = xSql & ",[合計欄_標準税率_税率値] "
    xSql = xSql & ",[合計欄_標準税率_税抜合計] "
    xSql = xSql & ",[合計欄_標準税率_消費税] "
    xSql = xSql & ",[合計欄_標準税率_税込合計] "
    xSql = xSql & ",[合計欄_標準税率_内税込合計] "
    xSql = xSql & ",[合計欄_非課税合計] "
    xSql = xSql & ",[消費税計算方法区分] "
    xSql = xSql & ",[消費税計算方法切替日] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & ",[仕入伝票].[企業CD]"
    xSql = xSql & ",[M_企業].[企業名称]"
    xSql = xSql & ",[仕入伝票].[店舗CD]"
    xSql = xSql & ",[M_店舗].[店舗名称]"
    xSql = xSql & ",[仕入伝票].[部門CD]"
    xSql = xSql & ",ISNULL([部門名称],'') AS 部門名称"
    xSql = xSql & ",1"      '表示ﾌﾗｸﾞ
    xSql = xSql & ",0"      '控ﾌﾗｸﾞ
    xSql = xSql & ",0"      'ﾍﾟｰｼﾞ数
    xSql = xSql & ",[仕入伝票].[企業伝票番号]"
    xSql = xSql & ",[仕入伝票].[伝票区分]"
    xSql = xSql & ",CASE WHEN [仕入伝票].[返品元年月] <> '' THEN '（返品元年月　' + LEFT([仕入伝票].[返品元年月], 4) + '年' + RIGHT([仕入伝票].[返品元年月], 2) + '月）'"
    xSql = xSql & "      ELSE CASE WHEN [仕入伝票].[旧税率ﾌﾗｸﾞ] = 1 AND [仕入伝票].[精算仕入日] >= [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN '（旧税率　' + FORMAT(CONVERT(datetime, [仕入伝票].[仕入日]), 'yyyy年MM月dd日') + '納品）'"
    xSql = xSql & "                ELSE '' END"
    xSql = xSql & "      END AS 伝票補足"
    xSql = xSql & ",[仕入伝票].[仕入先CD]"
    If apMeishoShubetu = P_CON_SEISIKI_MEISHO Then
        xSql = xSql & ",[仕入先名称]"
    Else
        xSql = xSql & ",[M_企業仕入先].[仕入先略称]"
    End If
    xSql = xSql & ",[仕入伝票].[営業所CD]"
    xSql = xSql & ",ISNULL([営業所名称],'') AS 営業所名称"
    xSql = xSql & ",[仕入伝票].[科目CD]"
    xSql = xSql & ",ISNULL([M_科目].[科目名称],'') AS 科目名称"
    xSql = xSql & ",[仕入伝票].[精算仕入日]"
    xSql = xSql & ",ISNULL([仕入伝票].[発注日],'') AS 発注日"
    xSql = xSql & ",ISNULL([仕入伝票].[仕入日],'') AS 仕入日"
    xSql = xSql & ",[S_電子帳簿データMF_納品明細書_企業].[行番号]"
    xSql = xSql & ",ISNULL([S_電子帳簿データMF_納品明細書_企業].[企業食材CD],'') AS 企業食材CD"
    xSql = xSql & ",ISNULL([M_企業食材].[企業食材名称],'') AS 企業食材名称"
    xSql = xSql & ",[M_業者企業食材].[業者食材CD]"
    xSql = xSql & ",[M_業者企業食材].[業者食材名称]"
    xSql = xSql & ",[M_業者企業食材].[規格]"
    xSql = xSql & ",[M_業者企業食材].[発注入数]"
    xSql = xSql & ",ISNULL([発注数量],0) AS 発注数量"
    xSql = xSql & ",ISNULL([発注単位].[単位名称],'') AS 発注単位"
    xSql = xSql & ",ISNULL([単価単位].[単位名称],'') AS 単価単位"
    xSql = xSql & ",CASE WHEN [仕入伝票].[伝票区分] = 1 THEN [S_電子帳簿データMF_納品明細書_企業].[仕入数量] * -1"
    xSql = xSql & "      ELSE [S_電子帳簿データMF_納品明細書_企業].[仕入数量] END AS 出荷数"
    xSql = xSql & ",CASE WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] THEN [S_電子帳簿データMF_納品明細書_企業].[店舗仕入単価] "
    xSql = xSql & "      ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN [S_電子帳簿データMF_納品明細書_企業].[店舗税抜単価] "
    xSql = xSql & "                WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN [S_電子帳簿データMF_納品明細書_企業].[店舗税抜単価] + [S_電子帳簿データMF_納品明細書_企業].[店舗単価消費税] "
    xSql = xSql & "           ELSE 0 END "
    xSql = xSql & "      END AS [店舗単価] "
    xSql = xSql & ",CASE WHEN [仕入伝票].[伝票区分] = 1 THEN -1 ELSE 1 END * "
    xSql = xSql & "      CASE "
    '                        インボイス非対応計算の場合
    '                        　⇒明細金額そのまま（内税込）
    xSql = xSql & "          WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
    xSql = xSql & "          THEN [S_電子帳簿データMF_納品明細書_企業].[店舗仕入金額] "
    '                        インボイス対応計算（税抜積上）で内税食材の場合
    '                        　⇒税抜金額を計算 
    xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 1 AND [S_電子帳簿データMF_納品明細書_企業].[消費税区分] = 1"
    xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理([S_電子帳簿データMF_納品明細書_企業].[店舗税抜単価] * [S_電子帳簿データMF_納品明細書_企業].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
    '                        インボイス対応計算（税込積上）で外税食材の場合
    '                        　⇒内税金額を計算 
    xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 2 AND [S_電子帳簿データMF_納品明細書_企業].[消費税区分] = 0"
    xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理(([S_電子帳簿データMF_納品明細書_企業].[店舗税抜単価] + [S_電子帳簿データMF_納品明細書_企業].[店舗単価消費税]) * [S_電子帳簿データMF_納品明細書_企業].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
    '                        上記以外
    '                        　⇒明細金額そのまま（計算方法と明細金額が一致）
    xSql = xSql & "          ELSE [S_電子帳簿データMF_納品明細書_企業].[店舗仕入金額] "
    xSql = xSql & "      END AS [店舗金額] "
    xSql = xSql & ",[仕入伝票].[伝票発行区分]"
    xSql = xSql & ",[M_企業仕入先].[消費税計算区分] AS 税出力区分"
    xSql = xSql & ",[仕入伝票].[店舗伝票金額_内税込] AS 合計金額"
    xSql = xSql & ",0"      '選択ﾌﾗｸﾞ
    xSql = xSql & ",1"      '初回登録ﾌﾗｸﾞ
    xSql = xSql & ",CASE WHEN [S_電子帳簿データMF_納品明細書_企業].[消費税区分] = 2 THEN 0 " '非課税
    xSql = xSql & "      ELSE CASE WHEN [S_電子帳簿データMF_納品明細書_企業].[消費税率区分] = 1 OR [仕入伝票].[旧税率ﾌﾗｸﾞ] = 1 THEN ISNULL([仕入伝票].[消費税率], 0) "
    xSql = xSql & "           ELSE ISNULL([仕入伝票].[消費税率_軽減], 0) END "
    xSql = xSql & "      END AS [税率] "
    xSql = xSql & ",ISNULL([S_伝票明細備考].[明細備考], '') AS [出荷明細備考] " 
    xSql = xSql & ",CASE WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] THEN '単価' "
    xSql = xSql & "      ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN '税抜単価' "
    xSql = xSql & "                WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN '税込単価' "
    xSql = xSql & "           ELSE '' END "
    xSql = xSql & "      END AS [単価ラベル] "
    xSql = xSql & ",CASE WHEN [M_企業仕入先].[消費税計算区分] = 1 "
    xSql = xSql & "              AND [M_企業仕入先].[適格請求書発行事業者登録番号出力区分] = 3 "
    xSql = xSql & "              AND [M_FC管理].[企業CD] IS NULL AND [M_FC管理].[FCｵｰﾅｰ企業CD] IS NULL "
    xSql = xSql & "              AND [M_FC管理2023].[企業CD] IS NULL AND [M_FC管理2023].[FCｵｰﾅｰ企業CD] IS NULL "
    xSql = xSql & "      THEN CASE "
                                   '新事業者区分の場合
    xSql = xSql & "                 WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_新事業者区分開始日] THEN "
    xSql = xSql & "                      CASE WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 1 THEN "
    xSql = xSql & "                                CASE WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_事業者登録番号出力適用日] "
    xSql = xSql & "                                     THEN [M_企業仕入先].[企業発行適格請求書_仕入先登録番号] "
    xSql = xSql & "                                     ELSE '' "
    xSql = xSql & "                                END "
    xSql = xSql & "                           WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 2 THEN '' "
    xSql = xSql & "                           WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 0 THEN "
    xSql = xSql & "                                CASE "
                                                       '新事業者区分の場合
    xSql = xSql & "                                     WHEN [仕入伝票].[精算仕入日] >= [M_仕入先].[新事業者区分開始日] THEN "
    xSql = xSql & "                                          CASE "
    xSql = xSql & "                                               WHEN [M_仕入先].[新事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
    xSql = xSql & "                                               THEN [M_仕入先].[適格請求書発行事業者登録番号]"
    xSql = xSql & "                                               ELSE '' "
    xSql = xSql & "                                          END"
                                                       '事業者区分の場合
    xSql = xSql & "                                     ELSE "
    xSql = xSql & "                                          CASE "
    xSql = xSql & "                                               WHEN [M_仕入先].[事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
    xSql = xSql & "                                               THEN [M_仕入先].[適格請求書発行事業者登録番号]"
    xSql = xSql & "                                               ELSE '' "
    xSql = xSql & "                                          END"
    xSql = xSql & "                                END "
    xSql = xSql & "                      END "
                                   '事業者区分の場合
    xSql = xSql & "                 ELSE "
    xSql = xSql & "                      CASE WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 1 THEN "
    xSql = xSql & "                                CASE WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_事業者登録番号出力適用日] "
    xSql = xSql & "                                     THEN [M_企業仕入先].[企業発行適格請求書_仕入先登録番号] "
    xSql = xSql & "                                     ELSE '' "
    xSql = xSql & "                                END "
    xSql = xSql & "                           WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 2 THEN '' "
    xSql = xSql & "                           WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 0 THEN "
    xSql = xSql & "                                CASE "
                                                       '新事業者区分の場合
    xSql = xSql & "                                     WHEN [仕入伝票].[精算仕入日] >= [M_仕入先].[新事業者区分開始日] THEN "
    xSql = xSql & "                                          CASE "
    xSql = xSql & "                                               WHEN [M_仕入先].[新事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
    xSql = xSql & "                                               THEN [M_仕入先].[適格請求書発行事業者登録番号]"
    xSql = xSql & "                                               ELSE '' "
    xSql = xSql & "                                          END"
                                                       '事業者区分の場合
    xSql = xSql & "                                     ELSE "
    xSql = xSql & "                                          CASE "
    xSql = xSql & "                                               WHEN [M_仕入先].[事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
    xSql = xSql & "                                               THEN [M_仕入先].[適格請求書発行事業者登録番号]"
    xSql = xSql & "                                               ELSE '' "
    xSql = xSql & "                                          END"
    xSql = xSql & "                                END "
    xSql = xSql & "                      END "
    xSql = xSql & "           END "
    xSql = xSql & "      ELSE '' "
    xSql = xSql & " END AS [適格請求書発行事業者番号] "
    xSql = xSql & ",ISNULL([仕入伝票].[返品元年月], '') AS [返品元年月] "
    xSql = xSql & ",[M_企業仕入先].[企業発行適格請求書_確認メッセージ] AS [適格請求書_確認メッセージ] "
    xSql = xSql & ",[仕入伝票].[旧税率ﾌﾗｸﾞ] AS [旧税率ﾌﾗｸﾞ] "
    '合計金額
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_税抜]              AS [合計欄_税抜合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_消費税]            AS [合計欄_消費税] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_税込]              AS [合計欄_税込合計] "
    '旧税率
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_旧税率_税抜]       AS [合計欄_旧税率_税抜合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_旧税率_消費税]     AS [合計欄_旧税率_消費税] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_旧税率_税込]       AS [合計欄_旧税率_税込合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_旧税率_内税対象] + [仕入伝票].[店舗伝票金額_旧税率_外税対象]  AS [合計欄_旧税率_内税込合計] "
    '軽減税率
    xSql = xSql & "   , [仕入伝票].[消費税率_軽減]                  AS [合計欄_軽減税率_税率値] "    
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_税抜]     AS [合計欄_軽減税率_税抜合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_消費税]   AS [合計欄_軽減税率_消費税] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_税込]     AS [合計欄_軽減税率_税込合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_内税対象] + [仕入伝票].[店舗伝票金額_軽減税率_外税対象] AS [合計欄_軽減税率_内税込合計] "
    '標準税率
    xSql = xSql & "   , [仕入伝票].[消費税率]                       AS [合計欄_標準税率_税率値] "    
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_標準税率_税抜]     AS [合計欄_標準税率_税抜合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_標準税率_消費税]   AS [合計欄_標準税率_消費税] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_標準税率_税込]     AS [合計欄_標準税率_税込合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_標準税率_内税対象] + [仕入伝票].[店舗伝票金額_標準税率_外税対象]  AS [合計欄_標準税率_内税込合計] "
    '非課税    
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_非課税対象]        AS [合計欄_非課税合計] "

    xSql = xSql & "   , [M_企業仕入先].[消費税計算方法区分] AS [消費税計算方法区分] "
    xSql = xSql & "   , LEFT(dbo.fn_GetGetsudoHanni2([M_企業仕入先].[消費税計算方法切替月度],[M_企業仕入先].[締日],1), 10) AS [消費税計算方法切替日] "

    xSql = xSql & "FROM [VS_電子帳簿データHF_納品明細書_企業] AS 仕入伝票 WITH(NOLOCK)"
    xSql = xSql & "LEFT JOIN [S_電子帳簿データMF_納品明細書_企業] WITH(NOLOCK)"
    xSql = xSql & " ON [仕入伝票].[企業CD] = [S_電子帳簿データMF_納品明細書_企業].[企業CD]"
    xSql = xSql & " AND [仕入伝票].[企業伝票番号] = [S_電子帳簿データMF_納品明細書_企業].[企業伝票番号]"
    xSql = xSql & "LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " ON  [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
    xSql = xSql & "LEFT JOIN [S_伝票明細備考] WITH(NOLOCK)"
    xSql = xSql & " ON  [S_伝票明細備考].[企業CD]       = [S_電子帳簿データMF_納品明細書_企業].[企業CD] "
    xSql = xSql & " AND [S_伝票明細備考].[企業伝票番号] = [S_電子帳簿データMF_納品明細書_企業].[企業伝票番号] "
    xSql = xSql & " AND [S_伝票明細備考].[行番号]       = [S_電子帳簿データMF_納品明細書_企業].[行番号] "
    xSql = xSql & "INNER JOIN [M_企業] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業].[企業CD] = [仕入伝票].[企業CD]"
    If Request("hidDenpyoNum") = "" AND Request("hid1DenpyoHyoji") = "" AND Not apblnIsTenpo Then
        xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", _
                                            aplngLogonKigyoCd, aplngTenpo, xParameterList)
        xSql = xSql & "       ) AS WK_店舗"
        xSql = xSql & " ON WK_店舗.[企業CD] = [仕入伝票].[企業CD]" 
        xSql = xSql & " AND WK_店舗.[店舗CD] = [仕入伝票].[店舗CD]"
    End If
    xSql = xSql & "INNER JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = [仕入伝票].[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = [仕入伝票].[店舗CD]"
    xSql = xSql & "LEFT JOIN [M_部門] WITH(NOLOCK)"
    xSql = xSql & " ON [M_部門].[企業CD] = [仕入伝票].[企業CD]"
    xSql = xSql & " AND [M_部門].[店舗CD] = [仕入伝票].[店舗CD]"
    xSql = xSql & " AND [M_部門].[部門CD] = [仕入伝票].[部門CD]"
    xSql = xSql & "INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = [仕入伝票].[企業CD]"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [仕入伝票].[仕入先CD]"
    xSql = xSql & "INNER JOIN [M_仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_仕入先].[仕入先CD] = [仕入伝票].[仕入先CD]"
    xSql = xSql & "LEFT JOIN [M_仕入先営業所] WITH(NOLOCK)"
    xSql = xSql & " ON [M_仕入先営業所].[仕入先CD] = [仕入伝票].[仕入先CD]"
    xSql = xSql & " AND [M_仕入先営業所].[営業所CD] = [仕入伝票].[営業所CD]"
    xSql = xSql & "LEFT JOIN [M_科目] WITH(NOLOCK)"
    xSql = xSql & " ON [M_科目].[科目CD] = [仕入伝票].[科目CD]"
    xSql = xSql & " AND [M_科目].[企業CD] = [仕入伝票].[企業CD]"
    xSql = xSql & "LEFT JOIN [M_業者企業食材] WITH(NOLOCK)" 
    xSql = xSql & " ON [M_業者企業食材].[企業CD] = [仕入伝票].[企業CD]"
    xSql = xSql & " AND [M_業者企業食材].[業者CD] = [仕入伝票].[仕入先CD]"
    xSql = xSql & " AND [M_業者企業食材].[業者食材CD] = [S_電子帳簿データMF_納品明細書_企業].[業者食材CD]"
    xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = [S_電子帳簿データMF_納品明細書_企業].[企業食材CD]"
    xSql = xSql & "LEFT JOIN [M_単位] AS 発注単位 WITH(NOLOCK)"
    xSql = xSql & " ON [発注単位].[単位CD] = [M_業者企業食材].[発注単位]"
    xSql = xSql & "LEFT JOIN [M_単位] AS 単価単位 WITH(NOLOCK)"
    xSql = xSql & " ON [単価単位].[単位CD] = [M_業者企業食材].[単価単位]"
    xSql = xSql & "LEFT JOIN [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " ON  [M_企業食材].[企業CD] = [S_電子帳簿データMF_納品明細書_企業].[企業CD]"
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = [S_電子帳簿データMF_納品明細書_企業].[企業食材CD]"
    xSql = xSql & "LEFT JOIN [M_FC管理] WITH (NOLOCK)"
    xSql = xSql & " ON 仕入伝票.[企業CD] = [M_FC管理].[FCｵｰﾅｰ企業CD]"
    xSql = xSql & "LEFT JOIN [M_FC管理2023] WITH (NOLOCK)"
    xSql = xSql & " ON 仕入伝票.[企業CD] = [M_FC管理2023].[FCｵｰﾅｰ企業CD]"

    xSql = xSql & " WHERE [仕入伝票].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)              '企業CD, numeric(8, 0)

    '店舗CD絞込
    If apblnIsTenpo Then
        xSql = xSql & " AND [仕入伝票].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)          'ログオン店舗CD, numeric(4, 0)
    End If

    '伝票登録（tsf050）の出力ボタンならば、伝票番号の条件のみ使う
    If apRequestDataMap.GetStr("hidDenpyoNum") <> "" Then
        xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
        Call xParameterList.AddNumeric(Request("hidDenpyoNum"), 8, 0)    '伝票番号From, numeric(8, 0)

    '1伝票表示するボタンならば、伝票番号の条件のみ使う
    ElseIf apRequestDataMap.GetStr("hid1DenpyoHyoji") <> "" Then
        xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
        xSql = xSql & " AND [仕入伝票].[伝票区分] <> 2"
        Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)      '伝票番号From, numeric(8, 0)

    'そうでなければ、以下の条件使う
    Else 
        '仕入先CD絞込
        if aplngShiiresaki <> 0 Then
            xSql = xSql & " AND [仕入伝票].[仕入先CD] = ?"
            Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)        '仕入先CD, numeric(8, 0)
        End If

        '伝票区分絞込
        If apDenpyoKubun = 1 Then
            xSql = xSql & " AND [仕入伝票].伝票区分 = 0 AND [仕入伝票].[発注日] = ''"
        ElseIf apDenpyoKubun = 2 Then
            xSql = xSql & " AND [仕入伝票].[伝票区分] = 1"
        ElseIf apDenpyoKubun = 3 Then
            xSql = xSql & " AND [仕入伝票].[伝票区分] = 0 AND [仕入伝票].[発注日] <> ''"
        ElseIf apDenpyoKubun = 4 Then
            xSql = xSql & " AND [仕入伝票].[伝票区分] <> 2"
        End If

        '伝票番号絞込
        Select Case aplngDenpyoBangou
        Case G_CON_SHITEI_METHOD_VALUE '値指定
            If apstrDenpyoBangouFrom <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
                Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)    '伝票番号From, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_RANGE '範囲
            If apstrDenpyoBangouFrom <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] >= ?"
                Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)    '伝票番号From, numeric(8, 0)
            End If
            If apstrDenpyoBangouTo <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] <= ?"
                Call xParameterList.AddNumeric(apstrDenpyoBangouTo, 8, 0)      '伝票番号To, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE '複数
            If apstrDenpyoBangou <> "" Then
                xArray = Split(apstrDenpyoBangou, vbLf)
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)   '伝票番号, numeric(8, 0)
                Next
                xSql = xSql & ")"
            End If
        End Select

        xSql = xSql & "   AND [仕入伝票].精算仕入日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(apdateSeisanShiireFrom, 19)  '精算仕入日, varchar(19)
        Call xParameterList.AddVarchar(apdateSeisanShiireTo, 19)    '精算仕入日, varchar(19)

        '伝票発行絞込
        If apDenpyoHakkou = 2 Or apstrPdfType <> "" Then
            xSql = xSql & " AND [仕入伝票].[伝票発行区分] = 0"
        ElseIf apDenpyoHakkou = 3 Then
            xSql = xSql & " AND [仕入伝票].[伝票発行区分] = 1"
        End If

        '仕入金額絞込
        If apstrShiireKingakuFrom <> "" Then
            xSql = xSql & " AND [仕入伝票].[店舗伝票金額_内税込] >= ?"
            Call xParameterList.AddNumeric(apstrShiireKingakuFrom, 8, 0)    '仕入金額From, numeric(8, 0)
        End If
        If apstrShiireKingakuTo <> "" Then
            xSql = xSql & " AND [仕入伝票].[店舗伝票金額_内税込] <= ?"
            Call xParameterList.AddNumeric(apstrShiireKingakuTo, 8, 0)      '仕入金額To, numeric(8, 0)
        End If

    End If

    xSql = xSql & "   AND [仕入伝票].[精算仕入日] >= LEFT(dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7),[M_企業仕入先].[締日],1), 10) "


    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork4Denpyo_MeisaiSearch_DeshiChobo(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork4Denpyo_MeisaiSearch_DeshiChobo = True
    Case Else
        'SQL_NG
        afInsertWork4Denpyo_MeisaiSearch_DeshiChobo = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afInsertWork4Denpyo_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork4Denpyo_MeisaiSearch
'*  機能概要    : 検索結果を4伝票ワークテーブルに登録（afInsertWork_MeisaiSearch()を参考）
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.6.8   V2A9-72 FC請求の適格請求書対応（s-1017） by 鷺山
'*              : Rev 24.3.5  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx

    afInsertWork4Denpyo_MeisaiSearch = False

    Dim xTable
    xTable = afGetShoriTargetTableName(P_CON_SHORI_TARGET_TABLE_4DENPYO)

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [" & xTable & "] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[控ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[伝票区分]"
    xSql = xSql & ",[伝票補足]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名]"
    xSql = xSql & ",[業者食材CD]"
    xSql = xSql & ",[業者食材名]"
    xSql = xSql & ",[規格]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[発注数量]"
    xSql = xSql & ",[発注単位]"
    xSql = xSql & ",[単位]"
    xSql = xSql & ",[出荷数]"
    xSql = xSql & ",[店舗単価]"
    xSql = xSql & ",[店舗金額]"
    xSql = xSql & ",[伝票発行区分]"
    xSql = xSql & ",[税出力区分]"
    xSql = xSql & ",[合計金額]"
    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
    xSql = xSql & ",[初回登録ﾌﾗｸﾞ]"
    xSql = xSql & ",[税率] "
    xSql = xSql & ",[出荷明細備考] "
    xSql = xSql & ",[単価ラベル] "
    xSql = xSql & ",[適格請求書発行事業者番号] "
    xSql = xSql & ",[返品元年月] "
    xSql = xSql & ",[適格請求書_確認メッセージ] "
    xSql = xSql & ",[旧税率ﾌﾗｸﾞ] "
    xSql = xSql & ",[合計欄_税抜合計] "
    xSql = xSql & ",[合計欄_消費税] "
    xSql = xSql & ",[合計欄_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_税抜合計] "
    xSql = xSql & ",[合計欄_旧税率_消費税] "
    xSql = xSql & ",[合計欄_旧税率_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_内税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_税率値] "
    xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
    xSql = xSql & ",[合計欄_軽減税率_消費税] "
    xSql = xSql & ",[合計欄_軽減税率_税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
    xSql = xSql & ",[合計欄_標準税率_税率値] "
    xSql = xSql & ",[合計欄_標準税率_税抜合計] "
    xSql = xSql & ",[合計欄_標準税率_消費税] "
    xSql = xSql & ",[合計欄_標準税率_税込合計] "
    xSql = xSql & ",[合計欄_標準税率_内税込合計] "
    xSql = xSql & ",[合計欄_非課税合計] "
    xSql = xSql & ",[消費税計算方法区分] "
    xSql = xSql & ",[消費税計算方法切替日] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & ",[仕入伝票].[企業CD]"
    xSql = xSql & ",[M_企業].[企業名称]"
    xSql = xSql & ",[仕入伝票].[店舗CD]"
    xSql = xSql & ",[M_店舗].[店舗名称]"
    xSql = xSql & ",[仕入伝票].[部門CD]"
    xSql = xSql & ",ISNULL([部門名称],'') AS 部門名称"
    xSql = xSql & ",1"      '表示ﾌﾗｸﾞ
    xSql = xSql & ",0"      '控ﾌﾗｸﾞ
    xSql = xSql & ",0"      'ﾍﾟｰｼﾞ数
    xSql = xSql & ",[仕入伝票].[企業伝票番号]"
    xSql = xSql & ",[仕入伝票].[伝票区分]"
    xSql = xSql & ",CASE WHEN [仕入伝票].[返品元年月] <> '' THEN '（返品元年月　' + LEFT([仕入伝票].[返品元年月], 4) + '年' + RIGHT([仕入伝票].[返品元年月], 2) + '月）'"
    xSql = xSql & "      ELSE CASE WHEN [仕入伝票].[旧税率ﾌﾗｸﾞ] = 1 AND [仕入伝票].[精算仕入日] >= [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN '（旧税率　' + FORMAT(CONVERT(datetime, [仕入伝票].[仕入日]), 'yyyy年MM月dd日') + '納品）'"
    xSql = xSql & "                ELSE '' END"
    xSql = xSql & "      END AS 伝票補足"
    xSql = xSql & ",[仕入伝票].[仕入先CD]"
    If apMeishoShubetu = P_CON_SEISIKI_MEISHO Then
        xSql = xSql & ",[仕入先名称]"
    Else
        xSql = xSql & ",[M_企業仕入先].[仕入先略称]"
    End If
    xSql = xSql & ",[仕入伝票].[仕入先営業所CD]"
    xSql = xSql & ",ISNULL([営業所名称],'') AS 営業所名称"
    xSql = xSql & ",[仕入伝票].[科目CD]"
    xSql = xSql & ",ISNULL([M_科目].[科目名称],'') AS 科目名称"
    xSql = xSql & ",[仕入伝票].[精算仕入日]"
    xSql = xSql & ",ISNULL([仕入伝票].[発注日],'') AS 発注日"
    xSql = xSql & ",ISNULL([仕入伝票].[仕入日],'') AS 仕入日"
    xSql = xSql & ",[S_仕入伝票MF].[行番号]"
    xSql = xSql & ",ISNULL([S_仕入伝票MF].[企業食材CD],'') AS 企業食材CD"
    xSql = xSql & ",ISNULL([M_企業食材].[企業食材名称],'') AS 企業食材名称"
    xSql = xSql & ",[M_業者企業食材].[業者食材CD]"
    xSql = xSql & ",[M_業者企業食材].[業者食材名称]"
    xSql = xSql & ",[M_業者企業食材].[規格]"
    xSql = xSql & ",[M_業者企業食材].[発注入数]"
    xSql = xSql & ",ISNULL([発注数量],0) AS 発注数量"
    xSql = xSql & ",ISNULL([発注単位].[単位名称],'') AS 発注単位"
    xSql = xSql & ",ISNULL([単価単位].[単位名称],'') AS 単価単位"
    xSql = xSql & ",CASE WHEN [仕入伝票].[伝票区分] = 1 THEN [S_仕入伝票MF].[仕入数量] * -1"
    xSql = xSql & "      ELSE [S_仕入伝票MF].[仕入数量] END AS 出荷数"
    xSql = xSql & ",CASE WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] THEN [S_仕入伝票MF].[店舗仕入単価] "
    xSql = xSql & "      ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN [S_仕入伝票MF].[店舗税抜単価] "
    xSql = xSql & "                WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN [S_仕入伝票MF].[店舗税抜単価] + [S_仕入伝票MF].[店舗単価消費税] "
    xSql = xSql & "           ELSE 0 END "
    xSql = xSql & "      END AS [店舗単価] "
    xSql = xSql & ",CASE WHEN [仕入伝票].[伝票区分] = 1 THEN -1 ELSE 1 END * "
    xSql = xSql & "      CASE "
    '                        インボイス非対応計算の場合
    '                        　⇒明細金額そのまま（内税込）
    xSql = xSql & "          WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
    xSql = xSql & "          THEN [S_仕入伝票MF].[店舗仕入金額] "
    '                        インボイス対応計算（税抜積上）で内税食材の場合
    '                        　⇒税抜金額を計算 
    xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 1 AND [S_仕入伝票MF].[消費税区分] = 1"
    xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理([S_仕入伝票MF].[店舗税抜単価] * [S_仕入伝票MF].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
    '                        インボイス対応計算（税込積上）で外税食材の場合
    '                        　⇒内税金額を計算 
    xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 2 AND [S_仕入伝票MF].[消費税区分] = 0"
    xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理(([S_仕入伝票MF].[店舗税抜単価] + [S_仕入伝票MF].[店舗単価消費税]) * [S_仕入伝票MF].[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
    '                        上記以外
    '                        　⇒明細金額そのまま（計算方法と明細金額が一致）
    xSql = xSql & "          ELSE [S_仕入伝票MF].[店舗仕入金額] "
    xSql = xSql & "      END AS [店舗金額] "
    xSql = xSql & ",[仕入伝票].[伝票発行区分]"
    xSql = xSql & ",[M_企業仕入先].[消費税計算区分] AS 税出力区分"
    xSql = xSql & ",[仕入伝票].[店舗伝票金額_内税込] AS 合計金額"
    xSql = xSql & ",0"      '選択ﾌﾗｸﾞ
    xSql = xSql & ",1"      '初回登録ﾌﾗｸﾞ
    xSql = xSql & ",CASE WHEN [S_仕入伝票MF].[消費税区分] = 2 THEN 0 " '非課税
    xSql = xSql & "      ELSE CASE WHEN [S_仕入伝票MF].[消費税率区分] = 1 OR [仕入伝票].[旧税率ﾌﾗｸﾞ] = 1 THEN ISNULL([仕入伝票].[消費税率], 0) "
    xSql = xSql & "           ELSE ISNULL([仕入伝票].[消費税率_軽減], 0) END "
    xSql = xSql & "      END AS [税率] "
    xSql = xSql & ",ISNULL([S_伝票明細備考].[明細備考], '') AS [出荷明細備考] " 
    xSql = xSql & ",CASE WHEN dbo.fn_GetGetsudo([仕入伝票].[精算仕入日],[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] THEN '単価' "
    xSql = xSql & "      ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN '税抜単価' "
    xSql = xSql & "                WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN '税込単価' "
    xSql = xSql & "           ELSE '' END "
    xSql = xSql & "      END AS [単価ラベル] "
    xSql = xSql & ",CASE WHEN [M_企業仕入先].[消費税計算区分] = 1 "
    xSql = xSql & "              AND [M_企業仕入先].[適格請求書発行事業者登録番号出力区分] = 3 "
    xSql = xSql & "              AND [M_FC管理].[企業CD] IS NULL AND [M_FC管理].[FCｵｰﾅｰ企業CD] IS NULL "
    xSql = xSql & "              AND [M_FC管理2023].[企業CD] IS NULL AND [M_FC管理2023].[FCｵｰﾅｰ企業CD] IS NULL "
    xSql = xSql & "      THEN CASE "
                                   '新事業者区分の場合
    xSql = xSql & "                 WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_新事業者区分開始日] THEN "
    xSql = xSql & "                      CASE WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 1 THEN "
    xSql = xSql & "                                CASE WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_事業者登録番号出力適用日] "
    xSql = xSql & "                                     THEN [M_企業仕入先].[企業発行適格請求書_仕入先登録番号] "
    xSql = xSql & "                                     ELSE '' "
    xSql = xSql & "                                END "
    xSql = xSql & "                           WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 2 THEN '' "
    xSql = xSql & "                           WHEN [M_企業仕入先].[企業発行適格請求書_新事業者区分] = 0 THEN "
    xSql = xSql & "                                CASE "
                                                       '新事業者区分の場合
    xSql = xSql & "                                     WHEN [仕入伝票].[精算仕入日] >= [M_仕入先].[新事業者区分開始日] THEN "
    xSql = xSql & "                                          CASE "
    xSql = xSql & "                                               WHEN [M_仕入先].[新事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
    xSql = xSql & "                                               THEN [M_仕入先].[適格請求書発行事業者登録番号]"
    xSql = xSql & "                                               ELSE '' "
    xSql = xSql & "                                          END"
                                                       '事業者区分の場合
    xSql = xSql & "                                     ELSE "
    xSql = xSql & "                                          CASE "
    xSql = xSql & "                                               WHEN [M_仕入先].[事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
    xSql = xSql & "                                               THEN [M_仕入先].[適格請求書発行事業者登録番号]"
    xSql = xSql & "                                               ELSE '' "
    xSql = xSql & "                                          END"
    xSql = xSql & "                                END "
    xSql = xSql & "                      END "
                                   '事業者区分の場合
    xSql = xSql & "                 ELSE "
    xSql = xSql & "                      CASE WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 1 THEN "
    xSql = xSql & "                                CASE WHEN [仕入伝票].[精算仕入日] >= [M_企業仕入先].[企業発行適格請求書_事業者登録番号出力適用日] "
    xSql = xSql & "                                     THEN [M_企業仕入先].[企業発行適格請求書_仕入先登録番号] "
    xSql = xSql & "                                     ELSE '' "
    xSql = xSql & "                                END "
    xSql = xSql & "                           WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 2 THEN '' "
    xSql = xSql & "                           WHEN [M_企業仕入先].[企業発行適格請求書_事業者区分] = 0 THEN "
    xSql = xSql & "                                CASE "
                                                       '新事業者区分の場合
    xSql = xSql & "                                     WHEN [仕入伝票].[精算仕入日] >= [M_仕入先].[新事業者区分開始日] THEN "
    xSql = xSql & "                                          CASE "
    xSql = xSql & "                                               WHEN [M_仕入先].[新事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
    xSql = xSql & "                                               THEN [M_仕入先].[適格請求書発行事業者登録番号]"
    xSql = xSql & "                                               ELSE '' "
    xSql = xSql & "                                          END"
                                                       '事業者区分の場合
    xSql = xSql & "                                     ELSE "
    xSql = xSql & "                                          CASE "
    xSql = xSql & "                                               WHEN [M_仕入先].[事業者区分] = 1 AND [仕入伝票].[精算仕入日] >= [M_仕入先].[事業者登録番号出力適用日]"
    xSql = xSql & "                                               THEN [M_仕入先].[適格請求書発行事業者登録番号]"
    xSql = xSql & "                                               ELSE '' "
    xSql = xSql & "                                          END"
    xSql = xSql & "                                END "
    xSql = xSql & "                      END "
    xSql = xSql & "           END "
    xSql = xSql & "      ELSE '' "
    xSql = xSql & " END AS [適格請求書発行事業者番号] "
    xSql = xSql & ",ISNULL([仕入伝票].[返品元年月], '') AS [返品元年月] "
    xSql = xSql & ",[M_企業仕入先].[企業発行適格請求書_確認メッセージ] AS [適格請求書_確認メッセージ] "
    xSql = xSql & ",[仕入伝票].[旧税率ﾌﾗｸﾞ] AS [旧税率ﾌﾗｸﾞ] "
    '合計金額
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_税抜]              AS [合計欄_税抜合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_消費税]            AS [合計欄_消費税] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_税込]              AS [合計欄_税込合計] "
    '旧税率
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_旧税率_税抜]       AS [合計欄_旧税率_税抜合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_旧税率_消費税]     AS [合計欄_旧税率_消費税] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_旧税率_税込]       AS [合計欄_旧税率_税込合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_旧税率_内税対象] + [仕入伝票].[店舗伝票金額_旧税率_外税対象]  AS [合計欄_旧税率_内税込合計] "
    '軽減税率
    xSql = xSql & "   , [仕入伝票].[消費税率_軽減]                  AS [合計欄_軽減税率_税率値] "    
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_税抜]     AS [合計欄_軽減税率_税抜合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_消費税]   AS [合計欄_軽減税率_消費税] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_税込]     AS [合計欄_軽減税率_税込合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_軽減税率_内税対象] + [仕入伝票].[店舗伝票金額_軽減税率_外税対象] AS [合計欄_軽減税率_内税込合計] "
    '標準税率
    xSql = xSql & "   , [仕入伝票].[消費税率]                       AS [合計欄_標準税率_税率値] "    
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_標準税率_税抜]     AS [合計欄_標準税率_税抜合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_標準税率_消費税]   AS [合計欄_標準税率_消費税] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_標準税率_税込]     AS [合計欄_標準税率_税込合計] "
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_標準税率_内税対象] + [仕入伝票].[店舗伝票金額_標準税率_外税対象]  AS [合計欄_標準税率_内税込合計] "
    '非課税    
    xSql = xSql & "   , [仕入伝票].[店舗伝票金額_非課税対象]        AS [合計欄_非課税合計] "

    xSql = xSql & "   , [M_企業仕入先].[消費税計算方法区分] AS [消費税計算方法区分] "
    xSql = xSql & "   , LEFT(dbo.fn_GetGetsudoHanni2([M_企業仕入先].[消費税計算方法切替月度],[M_企業仕入先].[締日],1), 10) AS [消費税計算方法切替日] "

    xSql = xSql & "FROM [VS_仕入伝票HF] AS 仕入伝票 WITH(NOLOCK)"
    xSql = xSql & "LEFT JOIN [S_仕入伝票MF] WITH(NOLOCK)"
    xSql = xSql & " ON [仕入伝票].[企業CD] = [S_仕入伝票MF].[企業CD]"
    xSql = xSql & " AND [仕入伝票].[企業伝票番号] = [S_仕入伝票MF].[企業伝票番号]"
    xSql = xSql & "LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " ON  [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
    xSql = xSql & "LEFT JOIN [S_伝票明細備考] WITH(NOLOCK)"
    xSql = xSql & " ON  [S_伝票明細備考].[企業CD]       = [S_仕入伝票MF].[企業CD] "
    xSql = xSql & " AND [S_伝票明細備考].[企業伝票番号] = [S_仕入伝票MF].[企業伝票番号] "
    xSql = xSql & " AND [S_伝票明細備考].[行番号]       = [S_仕入伝票MF].[行番号] "
    xSql = xSql & "INNER JOIN [M_企業] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業].[企業CD] = [仕入伝票].[企業CD]"
    If Request("hidDenpyoNum") = "" AND Request("hid1DenpyoHyoji") = "" AND Not apblnIsTenpo Then
        xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", _
                                            aplngLogonKigyoCd, aplngTenpo, xParameterList)
        xSql = xSql & "       ) AS WK_店舗"
        xSql = xSql & " ON WK_店舗.[企業CD] = [仕入伝票].[企業CD]" 
        xSql = xSql & " AND WK_店舗.[店舗CD] = [仕入伝票].[店舗CD]"
    End If
    xSql = xSql & "INNER JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = [仕入伝票].[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = [仕入伝票].[店舗CD]"
    xSql = xSql & "LEFT JOIN [M_部門] WITH(NOLOCK)"
    xSql = xSql & " ON [M_部門].[企業CD] = [仕入伝票].[企業CD]"
    xSql = xSql & " AND [M_部門].[店舗CD] = [仕入伝票].[店舗CD]"
    xSql = xSql & " AND [M_部門].[部門CD] = [仕入伝票].[部門CD]"
    xSql = xSql & "INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = [仕入伝票].[企業CD]"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [仕入伝票].[仕入先CD]"
    xSql = xSql & "INNER JOIN [M_仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_仕入先].[仕入先CD] = [仕入伝票].[仕入先CD]"
    xSql = xSql & "LEFT JOIN [M_仕入先営業所] WITH(NOLOCK)"
    xSql = xSql & " ON [M_仕入先営業所].[仕入先CD] = [仕入伝票].[仕入先CD]"
    xSql = xSql & " AND [M_仕入先営業所].[営業所CD] = [仕入伝票].[仕入先営業所CD]"
    xSql = xSql & "LEFT JOIN [M_科目] WITH(NOLOCK)"
    xSql = xSql & " ON [M_科目].[科目CD] = [仕入伝票].[科目CD]"
    xSql = xSql & " AND [M_科目].[企業CD] = [仕入伝票].[企業CD]"
    xSql = xSql & "LEFT JOIN [M_業者企業食材] WITH(NOLOCK)" 
    xSql = xSql & " ON [M_業者企業食材].[企業CD] = [仕入伝票].[企業CD]"
    xSql = xSql & " AND [M_業者企業食材].[業者CD] = [仕入伝票].[仕入先CD]"
    xSql = xSql & " AND [M_業者企業食材].[業者食材CD] = [S_仕入伝票MF].[業者食材CD]"
    xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = [S_仕入伝票MF].[企業食材CD]"
    xSql = xSql & "LEFT JOIN [M_単位] AS 発注単位 WITH(NOLOCK)"
    xSql = xSql & " ON [発注単位].[単位CD] = [M_業者企業食材].[発注単位]"
    xSql = xSql & "LEFT JOIN [M_単位] AS 単価単位 WITH(NOLOCK)"
    xSql = xSql & " ON [単価単位].[単位CD] = [M_業者企業食材].[単価単位]"
    xSql = xSql & "LEFT JOIN [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & " ON  [M_企業食材].[企業CD] = [S_仕入伝票MF].[企業CD]"
    xSql = xSql & " AND [M_企業食材].[企業食材CD] = [S_仕入伝票MF].[企業食材CD]"
    xSql = xSql & "LEFT JOIN [M_FC管理] WITH (NOLOCK)"
    xSql = xSql & " ON 仕入伝票.[企業CD] = [M_FC管理].[FCｵｰﾅｰ企業CD]"
    xSql = xSql & "LEFT JOIN [M_FC管理2023] WITH (NOLOCK)"
    xSql = xSql & " ON 仕入伝票.[企業CD] = [M_FC管理2023].[FCｵｰﾅｰ企業CD]"

    xSql = xSql & " WHERE [仕入伝票].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)              '企業CD, numeric(8, 0)

    '店舗CD絞込
    If apblnIsTenpo Then
        xSql = xSql & " AND [仕入伝票].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)          'ログオン店舗CD, numeric(4, 0)
    End If

    '伝票登録（tsf050）の出力ボタンならば、伝票番号の条件のみ使う
    If apRequestDataMap.GetStr("hidDenpyoNum") <> "" Then
        xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
        Call xParameterList.AddNumeric(Request("hidDenpyoNum"), 8, 0)    '伝票番号From, numeric(8, 0)

    '1伝票表示するボタンならば、伝票番号の条件のみ使う
    ElseIf apRequestDataMap.GetStr("hid1DenpyoHyoji") <> "" Then
        xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
        xSql = xSql & " AND [仕入伝票].[伝票区分] <> 2"
        Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)      '伝票番号From, numeric(8, 0)

    'そうでなければ、以下の条件使う
    Else 
        '仕入先CD絞込
        if aplngShiiresaki <> 0 Then
            xSql = xSql & " AND [仕入伝票].[仕入先CD] = ?"
            Call xParameterList.AddNumeric(aplngShiiresaki, 8, 0)        '仕入先CD, numeric(8, 0)
        End If

        '伝票区分絞込
        If apDenpyoKubun = 1 Then
            xSql = xSql & " AND [仕入伝票].伝票区分 = 0 AND [仕入伝票].[発注日] = ''"
        ElseIf apDenpyoKubun = 2 Then
            xSql = xSql & " AND [仕入伝票].[伝票区分] = 1"
        ElseIf apDenpyoKubun = 3 Then
            xSql = xSql & " AND [仕入伝票].[伝票区分] = 0 AND [仕入伝票].[発注日] <> ''"
        ElseIf apDenpyoKubun = 4 Then
            xSql = xSql & " AND [仕入伝票].[伝票区分] <> 2"
        End If

        '伝票番号絞込
        Select Case aplngDenpyoBangou
        Case G_CON_SHITEI_METHOD_VALUE '値指定
            If apstrDenpyoBangouFrom <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] = ?"
                Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)    '伝票番号From, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_RANGE '範囲
            If apstrDenpyoBangouFrom <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] >= ?"
                Call xParameterList.AddNumeric(apstrDenpyoBangouFrom, 8, 0)    '伝票番号From, numeric(8, 0)
            End If
            If apstrDenpyoBangouTo <> "" Then
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] <= ?"
                Call xParameterList.AddNumeric(apstrDenpyoBangouTo, 8, 0)      '伝票番号To, numeric(8, 0)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE '複数
            If apstrDenpyoBangou <> "" Then
                xArray = Split(apstrDenpyoBangou, vbLf)
                xSql = xSql & " AND [仕入伝票].[企業伝票番号] IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx > 0 Then
                        xSql = xSql & ", ?"
                    Else
                        xSql = xSql & "?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)   '伝票番号, numeric(8, 0)
                Next
                xSql = xSql & ")"
            End If
        End Select

        xSql = xSql & "   AND [仕入伝票].精算仕入日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(apdateSeisanShiireFrom, 19)  '精算仕入日, varchar(19)
        Call xParameterList.AddVarchar(apdateSeisanShiireTo, 19)    '精算仕入日, varchar(19)

        '伝票発行絞込
        If apDenpyoHakkou = 2 Or apstrPdfType <> "" Then
            xSql = xSql & " AND [仕入伝票].[伝票発行区分] = 0"
        ElseIf apDenpyoHakkou = 3 Then
            xSql = xSql & " AND [仕入伝票].[伝票発行区分] = 1"
        End If

        '仕入金額絞込
        If apstrIsDensiChoboNouhin Then
            ' 電子帳簿データ利用企業の場合
            If apstrShiireKingakuFrom <> "" Then
                xSql = xSql & " AND [仕入伝票].[店舗伝票金額_内税込] >= ?"
                Call xParameterList.AddNumeric(apstrShiireKingakuFrom, 8, 0)    '仕入金額From, numeric(8, 0)
            End If
            If apstrShiireKingakuTo <> "" Then
                xSql = xSql & " AND [仕入伝票].[店舗伝票金額_内税込] <= ?"
                Call xParameterList.AddNumeric(apstrShiireKingakuTo, 8, 0)      '仕入金額To, numeric(8, 0)
            End If
        End If

    End If

    xSql = xSql & "   AND [仕入伝票].[精算仕入日] >= LEFT(dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7),[M_企業仕入先].[締日],1), 10) "
    
    '電子帳簿データを除く
    xSql = xSql & " AND NOT EXISTS (SELECT S_電子帳簿データ.*"
    xSql = xSql & "                 FROM S_電子帳簿データHF_納品明細書_企業 AS S_電子帳簿データ"
    xSql = xSql & "                 WHERE S_電子帳簿データ.企業CD = [仕入伝票].企業CD"
    xSql = xSql & "                 AND S_電子帳簿データ.企業伝票番号 = [仕入伝票].企業伝票番号 ) "


    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork4Denpyo_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '一覧(6行明細×4伝票)の場合、登録対象テーブルは[SVS_納品明細書4伝票k]のみのためテーブルリセット不要
        afInsertWork4Denpyo_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork4Denpyo_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afInsertWork4Denpyo_Preview()
'************************************************************************
'*  関数名      : Function afInsertWork4Denpyo_Preview
'*  機能概要    : 4伝票ワークテーブル登録処理（帳票出力用）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    afInsertWork4Denpyo_Preview = False

    '初期化処理
    If Not afDeleteWork_FirstInsertData() Then
        Exit Function
    End If
    If Not afUpdateWork_InitializeAheadFlag() Then
        Exit Function
    End If

    '足りない明細行を追加
    Dim xMeisaiData
    If Not afSelectWork_MaxLineNumber(xMeisaiData) Then
        Exit Function
    End If
    If Not afInsertWork_MeisaiData(xMeisaiData) Then
        Exit Function
    End If

    '伝票計データ登録
    If Not afInsertWork_DenpyoData() Then
        Exit Function
    End If

    '科目計出力がONの場合、科目計データ登録
    If aplngOutputCondition_Subjects = 1 Then
        If Not afInsertWork_EmptyData(P_CON_WK_NOHINMEISAI_DISPFLG_EMPTYLINE_KAMOKUSUM) Then
            Exit Function
        End If
        If Not afInsertWork_KamokuData() Then
            Exit Function
        End If
    End If

    '総計出力がONの場合、総計データ登録
    If aplngOutputCondition_Total = 1 Then
        If Not afInsertWork_EmptyData(P_CON_WK_NOHINMEISAI_DISPFLG_EMPTYLINE_ALLSUM) Then
            Exit Function
        End If
        If Not afInsertWork_ZeiritsubetsuData() Then
            Exit Function
        End If
        If Not afInsertWork_TotalData() Then
            Exit Function
        End If
    End If

    '改ページキーを取得し、ページ数をセット
    Dim xPageKeyInfo
    If Not afSelectWork_PageKey(xPageKeyInfo) Then
        Exit Function
    End If
    If Not afUpdateWork_SetPageNum(xPageKeyInfo) Then
        Exit Function
    End If

    '科目計出力がONの場合、科目計レコードの行番号をセット
    If aplngOutputCondition_Subjects = 1 Then
        If Not afUpdateWork_KamokuLineNumber() Then
            Exit Function
        End If
    End If

    '控えデータ作成
    If aplngOutputTarget_Ahead = 1 Then
        If aplngOutputTarget_Report = 1 Then
            '提出用と控えの両方を出力する場合
            If Not afInsertWork_AheadData() Then
                Exit Function
            End If
        Else
            '控えのみ出力する場合
            If Not afUpdateWork_AheadData() Then
                Exit Function
            End If
        End If
    End If

    afInsertWork4Denpyo_Preview = True

End Function

Function afDeleteWork_FirstInsertData()
'************************************************************************
'*  関数名      : Function afDeleteWork_FirstInsertData
'*  機能概要    : 初回登録データ以外削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afDeleteWork_FirstInsertData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [SVS_納品明細書4伝票k] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [初回登録ﾌﾗｸﾞ] = 0"

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_FirstInsertData(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_FirstInsertData = True
    Case Else
        'SQL_NG
        afDeleteWork_FirstInsertData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afUpdateWork_InitializeAheadFlag()
'************************************************************************
'*  関数名      : Function afUpdateWork_InitializeAheadFlag
'*  機能概要    : 控ﾌﾗｸﾞを初期化
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    afUpdateWork_InitializeAheadFlag = False

    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [SVS_納品明細書4伝票k] "
    xSql = xSql & " SET 控ﾌﾗｸﾞ = 0 "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_InitializeAheadFlag(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afUpdateWork_InitializeAheadFlag = True

End Function

Function afSelectWork_MaxLineNumber(ByRef rMeisaiData)
'************************************************************************
'*	関数名		: Function afSelectWork_MaxLineNumber
'*	機能概要	: 伝票ごとの最終行を取得
'*  引数        : ByRef rMeisaiData 明細データ
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*  更新履歴　  : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afSelectWork_MaxLineNumber = False

    Set xParameterList = New ParameterList

    xSql = xSql & "SELECT [企業CD] "
    xSql = xSql & " ,[伝票番号] "
    xSql = xSql & " ,MAX([行番号]) AS 最終行 "
    xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH (NOLOCK) "
    xSql = xSql & "WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    xSql = xSql & " AND [サーバー名] = ? "
    If apstrSourceId <> "" Then
        xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1 "
    End If
    xSql = xSql & " AND [表示ﾌﾗｸﾞ] = 1 "

    Call xParameterList.AddVarchar(Session.SessionID,20)	 'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)	 '作成日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName,20)	     'サーバー名…Varchar(20)

    xSql = xSql & " GROUP BY [企業CD] "
    xSql = xSql & " ,[伝票番号] "

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectWork_MaxLineNumber(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rMeisaiData = xDBResult.RecordTbl
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afSelectWork_MaxLineNumber = True

End Function

Function afInsertWork_MeisaiData(ByVal vMeisaiData)
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiData
'*  機能概要    : 不足している明細行を登録
'*  引数        : ByVal vMeisaiData 企業CD,伝票番号,最終行のデータ 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Const X_CON_KIGYO_CD        = 0     '企業CD
    Const X_CON_DENPYO_NUM      = 1     '伝票番号
    Const X_CON_MAX_LINE_NUM    = 2     '最終行

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xLineNum

    afInsertWork_MeisaiData = False

    '6行未満の伝票は、不足分に1行目のデータを登録する
    For xIdx = 0 To UBound(vMeisaiData, 2)
        If Clng(vMeisaiData(X_CON_MAX_LINE_NUM, xIdx)) < 6 Then
            For xLineNum = Clng(vMeisaiData(X_CON_MAX_LINE_NUM, xIdx)) + 1 To 6
                Set xParameterList = New ParameterList
                'SQL文
                xSql = ""
                xSql = xSql & "INSERT INTO [SVS_納品明細書4伝票k] "
                xSql = xSql & "([SESSIONID]"
                xSql = xSql & ",[作成日時]"
                xSql = xSql & ",[サーバー名]"
                xSql = xSql & ",[企業CD]"
                xSql = xSql & ",[企業名]"
                xSql = xSql & ",[店舗CD]"
                xSql = xSql & ",[店舗名]"
                xSql = xSql & ",[部門CD]"
                xSql = xSql & ",[部門名]"
                xSql = xSql & ",[表示ﾌﾗｸﾞ]"
                xSql = xSql & ",[控ﾌﾗｸﾞ]"
                xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
                xSql = xSql & ",[伝票番号]"
                xSql = xSql & ",[伝票区分]"
                xSql = xSql & ",[伝票補足]"
                xSql = xSql & ",[仕入先CD]"
                xSql = xSql & ",[仕入先名]"
                xSql = xSql & ",[営業所CD]"
                xSql = xSql & ",[営業所名]"
                xSql = xSql & ",[科目CD]"
                xSql = xSql & ",[科目名称]"
                xSql = xSql & ",[精算仕入日]"
                xSql = xSql & ",[発注日]"
                xSql = xSql & ",[仕入日]"
                xSql = xSql & ",[行番号]"
                xSql = xSql & ",[伝票発行区分]"
                xSql = xSql & ",[税出力区分]"
                xSql = xSql & ",[合計金額]"
                xSql = xSql & ",[選択ﾌﾗｸﾞ]"
                xSql = xSql & ",[初回登録ﾌﾗｸﾞ]"
                xSql = xSql & ",[単価ラベル] "
                xSql = xSql & ",[適格請求書発行事業者番号] "
                xSql = xSql & ",[返品元年月] "
                xSql = xSql & ",[適格請求書_確認メッセージ] "
                xSql = xSql & ",[旧税率ﾌﾗｸﾞ] "
                xSql = xSql & ",[合計欄_税抜合計] "
                xSql = xSql & ",[合計欄_消費税] "
                xSql = xSql & ",[合計欄_税込合計] "
                xSql = xSql & ",[合計欄_旧税率_税抜合計] "
                xSql = xSql & ",[合計欄_旧税率_消費税] "
                xSql = xSql & ",[合計欄_旧税率_税込合計] "
                xSql = xSql & ",[合計欄_旧税率_内税込合計] "
                xSql = xSql & ",[合計欄_軽減税率_税率値] "
                xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
                xSql = xSql & ",[合計欄_軽減税率_消費税] "
                xSql = xSql & ",[合計欄_軽減税率_税込合計] "
                xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
                xSql = xSql & ",[合計欄_標準税率_税率値] "
                xSql = xSql & ",[合計欄_標準税率_税抜合計] "
                xSql = xSql & ",[合計欄_標準税率_消費税] "
                xSql = xSql & ",[合計欄_標準税率_税込合計] "
                xSql = xSql & ",[合計欄_標準税率_内税込合計] "
                xSql = xSql & ",[合計欄_非課税合計] "
                xSql = xSql & ",[消費税計算方法区分] "
                xSql = xSql & ",[消費税計算方法切替日] "
                xSql = xSql & ") "
                xSql = xSql & "SELECT"
                xSql = xSql & " [SESSIONID]"
                xSql = xSql & ",[作成日時]"
                xSql = xSql & ",[サーバー名]"
                xSql = xSql & ",[企業CD]"
                xSql = xSql & ",[企業名]"
                xSql = xSql & ",[店舗CD]"
                xSql = xSql & ",[店舗名]"
                xSql = xSql & ",[部門CD]"
                xSql = xSql & ",[部門名]"
                xSql = xSql & ",1"  '表示ﾌﾗｸﾞ(明細)
                xSql = xSql & ",0"  '控ﾌﾗｸﾞ(提出用)
                xSql = xSql & ",0"  'ﾍﾟｰｼﾞ数
                xSql = xSql & ",[伝票番号]"
                xSql = xSql & ",[伝票区分]"
                xSql = xSql & ",[伝票補足]"
                xSql = xSql & ",[仕入先CD]"
                xSql = xSql & ",[仕入先名]"
                xSql = xSql & ",[営業所CD]"
                xSql = xSql & ",[営業所名]"
                xSql = xSql & ",[科目CD]"
                xSql = xSql & ",[科目名称]"
                xSql = xSql & ",[精算仕入日]"
                xSql = xSql & ",[発注日]"
                xSql = xSql & ",[仕入日]"
                xSql = xSql & ",?"  '行番号
                xSql = xSql & ",[伝票発行区分]"
                xSql = xSql & ",[税出力区分]"
                xSql = xSql & ",[合計金額]"
                xSql = xSql & ",1"  '選択ﾌﾗｸﾞ
                xSql = xSql & ",0"  '初回登録ﾌﾗｸﾞ
                xSql = xSql & ",[単価ラベル] "
                xSql = xSql & ",[適格請求書発行事業者番号] "
                xSql = xSql & ",[返品元年月] "
                xSql = xSql & ",[適格請求書_確認メッセージ] "
                xSql = xSql & ",[旧税率ﾌﾗｸﾞ] "
                xSql = xSql & ",[合計欄_税抜合計] "
                xSql = xSql & ",[合計欄_消費税] "
                xSql = xSql & ",[合計欄_税込合計] "
                xSql = xSql & ",[合計欄_旧税率_税抜合計] "
                xSql = xSql & ",[合計欄_旧税率_消費税] "
                xSql = xSql & ",[合計欄_旧税率_税込合計] "
                xSql = xSql & ",[合計欄_旧税率_内税込合計] "
                xSql = xSql & ",[合計欄_軽減税率_税率値] "
                xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
                xSql = xSql & ",[合計欄_軽減税率_消費税] "
                xSql = xSql & ",[合計欄_軽減税率_税込合計] "
                xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
                xSql = xSql & ",[合計欄_標準税率_税率値] "
                xSql = xSql & ",[合計欄_標準税率_税抜合計] "
                xSql = xSql & ",[合計欄_標準税率_消費税] "
                xSql = xSql & ",[合計欄_標準税率_税込合計] "
                xSql = xSql & ",[合計欄_標準税率_内税込合計] "
                xSql = xSql & ",[合計欄_非課税合計] "
                xSql = xSql & ",[消費税計算方法区分] "
                xSql = xSql & ",[消費税計算方法切替日] "
                xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH(NOLOCK) "
                xSql = xSql & "WHERE [SESSIONID] = ? "
                xSql = xSql & "AND [作成日時] = ? "
                xSql = xSql & "AND [サーバー名] = ? "
                xSql = xSql & "AND [企業CD] = ? "
                xSql = xSql & "AND [伝票番号] = ? "
                xSql = xSql & "AND [行番号] = 1 "
                If apstrSourceId <> "" Then
                    xSql = xSql & "AND [選択ﾌﾗｸﾞ] = 1 "
                End If
                xSql = xSql & "AND [表示ﾌﾗｸﾞ] = 1 "

                Call xParameterList.AddNumeric(xLineNum, 2, 0)              '行番号, numeric(2, 0)
                Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
                Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
                Call xParameterList.AddNumeric(vMeisaiData(X_CON_KIGYO_CD, xIdx), 8, 0)     '企業CD, numeric(8, 0)
                Call xParameterList.AddNumeric(vMeisaiData(X_CON_DENPYO_NUM, xIdx), 8, 0)   '伝票番号, numeric(8, 0)

                'INSERT実行
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiData(default_vbsfunction.asp)")
                Select Case xDBResult.Code
                Case SQL_SUCCESS
                    If xDBResult.RecordCnt = 0 Then
                        Call asSetShiirebiSearchMode(P_CON_SHORI_TARGET_TABLE_4DENPYO)
                    End If
                Case Else
                    'SQL_NG
                    afInsertWork_MeisaiData = False
                    If xDBResult.IsSystemRetryPossible() Then
                        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        aplngResultCode = G_CON_RESULT_CODE_NG
                    End If
                    Set xParameterList = Nothing
                    Exit Function
                End Select
                Set xParameterList = Nothing
            Next
        End If
    Next

    afInsertWork_MeisaiData = True

End Function

Function afInsertWork_DenpyoData()
'************************************************************************
'*  関数名      : Function afInsertWork_DenpyoData
'*  機能概要    : 伝票計データを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx

    afInsertWork_DenpyoData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVS_納品明細書4伝票k] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[控ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[伝票区分]"
    xSql = xSql & ",[伝票補足]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[伝票発行区分]"
    xSql = xSql & ",[税出力区分]"
    xSql = xSql & ",[合計金額]"
    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
    xSql = xSql & ",[初回登録ﾌﾗｸﾞ]"
    xSql = xSql & ",[単価ラベル] "
    xSql = xSql & ",[適格請求書発行事業者番号] "
    xSql = xSql & ",[返品元年月] "
    xSql = xSql & ",[適格請求書_確認メッセージ] "
    xSql = xSql & ",[旧税率ﾌﾗｸﾞ] "
    xSql = xSql & ",[合計欄_税抜合計] "
    xSql = xSql & ",[合計欄_消費税] "
    xSql = xSql & ",[合計欄_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_税抜合計] "
    xSql = xSql & ",[合計欄_旧税率_消費税] "
    xSql = xSql & ",[合計欄_旧税率_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_内税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_税率値] "
    xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
    xSql = xSql & ",[合計欄_軽減税率_消費税] "
    xSql = xSql & ",[合計欄_軽減税率_税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
    xSql = xSql & ",[合計欄_標準税率_税率値] "
    xSql = xSql & ",[合計欄_標準税率_税抜合計] "
    xSql = xSql & ",[合計欄_標準税率_消費税] "
    xSql = xSql & ",[合計欄_標準税率_税込合計] "
    xSql = xSql & ",[合計欄_標準税率_内税込合計] "
    xSql = xSql & ",[合計欄_非課税合計] "
    xSql = xSql & ",[消費税計算方法区分] "
    xSql = xSql & ",[消費税計算方法切替日] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",0"  '表示ﾌﾗｸﾞ(伝票計)
    xSql = xSql & ",0"  '控ﾌﾗｸﾞ(提出用)
    xSql = xSql & ",0"  'ﾍﾟｰｼﾞ数
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[伝票区分]"
    xSql = xSql & ",[伝票補足]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",0"  '行番号
    xSql = xSql & ",[伝票発行区分]"
    xSql = xSql & ",[税出力区分]"
    xSql = xSql & ",[合計金額]"
    xSql = xSql & ",1"  '選択ﾌﾗｸﾞ
    xSql = xSql & ",0"  '初回登録ﾌﾗｸﾞ
    xSql = xSql & ",[単価ラベル] "
    xSql = xSql & ",[適格請求書発行事業者番号] "
    xSql = xSql & ",[返品元年月] "
    xSql = xSql & ",[適格請求書_確認メッセージ] "
    xSql = xSql & ",[旧税率ﾌﾗｸﾞ] "
    xSql = xSql & ",[合計欄_税抜合計] "
    xSql = xSql & ",[合計欄_消費税] "
    xSql = xSql & ",[合計欄_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_税抜合計] "
    xSql = xSql & ",[合計欄_旧税率_消費税] "
    xSql = xSql & ",[合計欄_旧税率_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_内税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_税率値] "
    xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
    xSql = xSql & ",[合計欄_軽減税率_消費税] "
    xSql = xSql & ",[合計欄_軽減税率_税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
    xSql = xSql & ",[合計欄_標準税率_税率値] "
    xSql = xSql & ",[合計欄_標準税率_税抜合計] "
    xSql = xSql & ",[合計欄_標準税率_消費税] "
    xSql = xSql & ",[合計欄_標準税率_税込合計] "
    xSql = xSql & ",[合計欄_標準税率_内税込合計] "
    xSql = xSql & ",[合計欄_非課税合計] "
    xSql = xSql & ",[消費税計算方法区分] "
    xSql = xSql & ",[消費税計算方法切替日] "
    xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH(NOLOCK) "
    xSql = xSql & "WHERE [SESSIONID] = ? "
    xSql = xSql & "AND [作成日時] = ? "
    xSql = xSql & "AND [サーバー名] = ? "
    xSql = xSql & "AND [行番号] = 1 "
    If apstrSourceId <> "" Then
        xSql = xSql & "AND [選択ﾌﾗｸﾞ] = 1 "
    End If
    xSql = xSql & "AND [表示ﾌﾗｸﾞ] = 1 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_DenpyoData(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt = 0 Then
            Call asSetShiirebiSearchMode(P_CON_SHORI_TARGET_TABLE_4DENPYO)
        End If
        afInsertWork_DenpyoData = True
    Case Else
        'SQL_NG
        afInsertWork_DenpyoData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afInsertWork_EmptyData(ByVal vDisplayFlg)
'************************************************************************
'*  関数名      : Function afInsertWork_EmptyData
'*  機能概要    : 空行データを登録
'*  引数        : ByVal vDisplayFlg 表示ﾌﾗｸﾞ(2:科目計前, 4:総計前)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWork_EmptyData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVS_納品明細書4伝票k] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[控ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
    xSql = xSql & ",[初回登録ﾌﾗｸﾞ]"
    xSql = xSql & ",[単価ラベル]"
    xSql = xSql & ",[適格請求書発行事業者番号]"
    xSql = xSql & ",[適格請求書_確認メッセージ]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",?"  '表示ﾌﾗｸﾞ
    xSql = xSql & ",0"  '控ﾌﾗｸﾞ(提出用)
    xSql = xSql & ",0"  'ﾍﾟｰｼﾞ数
    xSql = xSql & ",99999999"   '伝票番号
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",0"  '科目CD
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",0"  '行番号
    xSql = xSql & ",1"  '選択ﾌﾗｸﾞ
    xSql = xSql & ",0"  '初回登録ﾌﾗｸﾞ
    xSql = xSql & ",[単価ラベル]"
    xSql = xSql & ",[適格請求書発行事業者番号]"
    xSql = xSql & ",[適格請求書_確認メッセージ]"
    xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH(NOLOCK)"
    xSql = xSql & "WHERE [SESSIONID] = ? "
    xSql = xSql & "AND [作成日時] = ? "
    xSql = xSql & "AND [サーバー名] = ? "
    If apstrSourceId <> "" Then
        xSql = xSql & "AND [選択ﾌﾗｸﾞ] = 1 "
    End If
    xSql = xSql & "AND [表示ﾌﾗｸﾞ] = 0 "
    Call xParameterList.AddNumeric(vDisplayFlg, 1, 0)           '表示ﾌﾗｸﾞ, varNumeric(1, 0)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " GROUP BY "
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[単価ラベル]"
    xSql = xSql & ",[適格請求書発行事業者番号]"
    xSql = xSql & ",[適格請求書_確認メッセージ]"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_EmptyData(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt = 0 Then
            Call asSetShiirebiSearchMode(P_CON_SHORI_TARGET_TABLE_4DENPYO)
        End If
        afInsertWork_EmptyData = True
    Case Else
        'SQL_NG
        afInsertWork_EmptyData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afInsertWork_KamokuData()
'************************************************************************
'*  関数名      : Function afInsertWork_KamokuData
'*  機能概要    : 科目計データを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWork_KamokuData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVS_納品明細書4伝票k] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[控ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[合計金額]"
    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
    xSql = xSql & ",[初回登録ﾌﾗｸﾞ]"
    xSql = xSql & ",[単価ラベル]"
    xSql = xSql & ",[適格請求書発行事業者番号]"
    xSql = xSql & ",[適格請求書_確認メッセージ]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",3"  '表示ﾌﾗｸﾞ(科目計)
    xSql = xSql & ",0"  '控ﾌﾗｸﾞ(提出用)
    xSql = xSql & ",0"  'ﾍﾟｰｼﾞ数
    xSql = xSql & ",99999999"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",0"  '行番号
    xSql = xSql & ",SUM([合計金額])"
    xSql = xSql & ",1"  '選択ﾌﾗｸﾞ
    xSql = xSql & ",0 "  '初回登録ﾌﾗｸﾞ
    xSql = xSql & ",[単価ラベル]"
    xSql = xSql & ",[適格請求書発行事業者番号]"
    xSql = xSql & ",[適格請求書_確認メッセージ]"
    xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH(NOLOCK)"
    xSql = xSql & "WHERE [SESSIONID] = ? "
    xSql = xSql & "AND [作成日時] = ? "
    xSql = xSql & "AND [サーバー名] = ? "
    If apstrSourceId <> "" Then
        xSql = xSql & "AND [選択ﾌﾗｸﾞ] = 1 "
    End If
    xSql = xSql & "AND [表示ﾌﾗｸﾞ] = 0 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    xSql = xSql & "GROUP BY "
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[単価ラベル]"
    xSql = xSql & ",[適格請求書発行事業者番号]"
    xSql = xSql & ",[適格請求書_確認メッセージ]"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_KamokuData(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt = 0 Then
            Call asSetShiirebiSearchMode(P_CON_SHORI_TARGET_TABLE_4DENPYO)
        End If
        afInsertWork_KamokuData = True
    Case Else
        'SQL_NG
        afInsertWork_KamokuData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afInsertWork_ZeiritsubetsuData()
'************************************************************************
'*  関数名      : Function afInsertWork_ZeiritsubetsuData
'*  機能概要    : 税率別計データを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Const X_CON_HYOJI_FLAG_ZEIRITSUBETSU1 = 5   '表示ﾌﾗｸﾞ:税率別計1
    Const X_CON_HYOJI_FLAG_ZEIRITSUBETSU2 = 6   '表示ﾌﾗｸﾞ:税率別計2

    '税種別合計情報xSumInfoのインデックス
    Const X_CON_SUM_INFO_LABEL_KYUZEIRITSU  = 0
    Const X_CON_SUM_INFO_TAX_KYUZEIRITSU    = 1
    Const X_CON_SUM_INFO_SUM_KYUZEIRITSU    = 2
    Const X_CON_SUM_INFO_LABEL_KEIGEN       = 3
    Const X_CON_SUM_INFO_TAX_KEIGEN         = 4
    Const X_CON_SUM_INFO_SUM_KEIGEN         = 5
    Const X_CON_SUM_INFO_LABEL_HYOJUN       = 6
    Const X_CON_SUM_INFO_TAX_HYOJUN         = 7
    Const X_CON_SUM_INFO_SUM_HYOJUN         = 8
    Const X_CON_SUM_INFO_LABEL_HIKAZEI      = 9
    Const X_CON_SUM_INFO_TAX_HIKAZEI        = 10
    Const X_CON_SUM_INFO_SUM_HIKAZEI        = 11
    Const X_CON_SUM_INFO_KIGYO_CD           = 12
    Const X_CON_SUM_INFO_TENPO_CD           = 13
    Const X_CON_SUM_INFO_BUMON_CD           = 14
    Const X_CON_SUM_INFO_SHIIRESAKI_CD      = 15
    Const X_CON_SUM_INFO_EIGYOSHO_CD        = 16
    Const X_CON_SUM_INFO_SHIIREBI           = 17
    Const X_CON_SUM_INFO_SEISAN_SHIIREBI    = 18
    Const X_CON_SUM_INFO_HACCHUBI           = 19
    Const X_CON_SUM_INFO_TAX_OUTPUT_KUBUN   = 20

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xPage
    Dim xIdx
    Dim xSumInfo
    Dim InsertDataCnt
    Dim xInsertData(4, 3)   '登録するラベル・消費税・合計金額の情報
    Dim xLoopTo

    afInsertWork_ZeiritsubetsuData = False

    '税種別合計情報を取得
    If Not afSelectWork_SumInfo(xSumInfo) Then
        Exit Function
    End If

    '合計情報毎のループ
    For xPage = 0 To UBound(xSumInfo, 2)
        '税出力区分=1(伝票単位)の場合
        If xSumInfo(X_CON_SUM_INFO_TAX_OUTPUT_KUBUN, xPage) = "1" Then

            '登録用データ作成
            InsertDataCnt = 0
            If Clng(xSumInfo(X_CON_SUM_INFO_SUM_KYUZEIRITSU, xPage)) <> 0 Then
                xInsertData(InsertDataCnt, 0) = xSumInfo(X_CON_SUM_INFO_LABEL_KYUZEIRITSU, xPage)
                xInsertData(InsertDataCnt, 1) = xSumInfo(X_CON_SUM_INFO_TAX_KYUZEIRITSU, xPage)
                xInsertData(InsertDataCnt, 2) = xSumInfo(X_CON_SUM_INFO_SUM_KYUZEIRITSU, xPage)
                InsertDataCnt = InsertDataCnt + 1
            End If
            If Clng(xSumInfo(X_CON_SUM_INFO_SUM_KEIGEN, xPage)) <> 0 Then
                xInsertData(InsertDataCnt, 0) = xSumInfo(X_CON_SUM_INFO_LABEL_KEIGEN, xPage)
                xInsertData(InsertDataCnt, 1) = xSumInfo(X_CON_SUM_INFO_TAX_KEIGEN, xPage)
                xInsertData(InsertDataCnt, 2) = xSumInfo(X_CON_SUM_INFO_SUM_KEIGEN, xPage)
                InsertDataCnt = InsertDataCnt + 1
            End If
            If Clng(xSumInfo(X_CON_SUM_INFO_SUM_HYOJUN, xPage)) <> 0 Then
                xInsertData(InsertDataCnt, 0) = xSumInfo(X_CON_SUM_INFO_LABEL_HYOJUN, xPage)
                xInsertData(InsertDataCnt, 1) = xSumInfo(X_CON_SUM_INFO_TAX_HYOJUN, xPage)
                xInsertData(InsertDataCnt, 2) = xSumInfo(X_CON_SUM_INFO_SUM_HYOJUN, xPage)
                InsertDataCnt = InsertDataCnt + 1
            End If
            If Clng(xSumInfo(X_CON_SUM_INFO_SUM_HIKAZEI, xPage)) <> 0 Then
                xInsertData(InsertDataCnt, 0) = xSumInfo(X_CON_SUM_INFO_LABEL_HIKAZEI, xPage)
                xInsertData(InsertDataCnt, 1) = xSumInfo(X_CON_SUM_INFO_TAX_HIKAZEI, xPage)
                xInsertData(InsertDataCnt, 2) = xSumInfo(X_CON_SUM_INFO_SUM_HIKAZEI, xPage)
                InsertDataCnt = InsertDataCnt + 1
            End If

            If InsertDataCnt < 4 Then
                For xIdx = InsertDataCnt To 4
                    xInsertData(xIdx, 0) = ""
                    xInsertData(xIdx, 1) = 0
                    xInsertData(xIdx, 2) = 0
                Next
            End If

            '税種別合計情報が3件未満の場合は税率別計1のみ登録
            If InsertDataCnt < 3 Then
                xLoopTo = X_CON_HYOJI_FLAG_ZEIRITSUBETSU1
            Else
                xLoopTo = X_CON_HYOJI_FLAG_ZEIRITSUBETSU2
            End If

            For xIdx = X_CON_HYOJI_FLAG_ZEIRITSUBETSU1 To xLoopTo

                Set xParameterList = New ParameterList
                'SQL文
                xSql = ""
                xSql = xSql & "INSERT INTO [SVS_納品明細書4伝票k] "
                xSql = xSql & "([SESSIONID]"
                xSql = xSql & ",[作成日時]"
                xSql = xSql & ",[サーバー名]"
                xSql = xSql & ",[企業CD]"
                xSql = xSql & ",[企業名]"
                xSql = xSql & ",[店舗CD]"
                xSql = xSql & ",[店舗名]"
                xSql = xSql & ",[部門CD]"
                xSql = xSql & ",[部門名]"
                xSql = xSql & ",[表示ﾌﾗｸﾞ]"
                xSql = xSql & ",[控ﾌﾗｸﾞ]"
                xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
                xSql = xSql & ",[伝票番号]"
                xSql = xSql & ",[仕入先CD]"
                xSql = xSql & ",[仕入先名]"
                xSql = xSql & ",[営業所CD]"
                xSql = xSql & ",[営業所名]"
                xSql = xSql & ",[科目CD]"
                xSql = xSql & ",[精算仕入日]"
                xSql = xSql & ",[発注日]"
                xSql = xSql & ",[仕入日]"
                xSql = xSql & ",[行番号]"
                xSql = xSql & ",[選択ﾌﾗｸﾞ]"
                xSql = xSql & ",[初回登録ﾌﾗｸﾞ]"
                xSql = xSql & ",[ラベル用_税率1]"
                xSql = xSql & ",[消費税_税率1]"
                xSql = xSql & ",[合計金額_税率1]"
                xSql = xSql & ",[ラベル用_税率2]"
                xSql = xSql & ",[消費税_税率2]"
                xSql = xSql & ",[合計金額_税率2]"
                xSql = xSql & ",[単価ラベル]"
                xSql = xSql & ",[適格請求書発行事業者番号]"
                xSql = xSql & ",[適格請求書_確認メッセージ]"
                xSql = xSql & ") "
                xSql = xSql & "SELECT"
                xSql = xSql & " [SESSIONID]"
                xSql = xSql & ",[作成日時]"
                xSql = xSql & ",[サーバー名]"
                xSql = xSql & ",[企業CD]"
                xSql = xSql & ",[企業名]"
                xSql = xSql & ",[店舗CD]"
                xSql = xSql & ",[店舗名]"
                xSql = xSql & ",[部門CD]"
                xSql = xSql & ",[部門名]"
                xSql = xSql & ",?"  '表示ﾌﾗｸﾞ(5:税率別計1, 6:税率別計2)
                xSql = xSql & ",0"  '控ﾌﾗｸﾞ(提出用)
                xSql = xSql & ",0"  'ﾍﾟｰｼﾞ数
                xSql = xSql & ",99999999"
                xSql = xSql & ",[仕入先CD]"
                xSql = xSql & ",[仕入先名]"
                xSql = xSql & ",[営業所CD]"
                xSql = xSql & ",[営業所名]"
                xSql = xSql & ",0"  '科目CD
                xSql = xSql & ",[精算仕入日]"
                xSql = xSql & ",[発注日]"
                xSql = xSql & ",[仕入日]"
                xSql = xSql & ",0"  '行番号
                xSql = xSql & ",1"  '選択ﾌﾗｸﾞ
                xSql = xSql & ",0"  '初回登録ﾌﾗｸﾞ
                xSql = xSql & ",?"  'ラベル用_税率1
                xSql = xSql & ",?"  '消費税_税率1
                xSql = xSql & ",?"  '合計金額_税率1
                xSql = xSql & ",?"  'ラベル用_税率2
                xSql = xSql & ",?"  '消費税_税率2
                xSql = xSql & ",? "  '合計金額_税率2
                xSql = xSql & ",[単価ラベル]"
                xSql = xSql & ",[適格請求書発行事業者番号]"
                xSql = xSql & ",[適格請求書_確認メッセージ]"
                xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH(NOLOCK)"
                xSql = xSql & "WHERE [SESSIONID] = ? "
                xSql = xSql & "AND [作成日時] = ? "
                xSql = xSql & "AND [サーバー名] = ? "
                If apstrSourceId <> "" Then
                    xSql = xSql & "AND [選択ﾌﾗｸﾞ] = 1 "
                End If
                xSql = xSql & "AND [表示ﾌﾗｸﾞ] = 1 "
                xSql = xSql & "AND [行番号] = 1 "
                xSql = xSql & "AND [企業CD] = ? "
                xSql = xSql & "AND [店舗CD] = ? "
                xSql = xSql & "AND [部門CD] = ? "
                xSql = xSql & "AND [仕入先CD] = ? "
                xSql = xSql & "AND [営業所CD] = ? "
                xSql = xSql & "AND [精算仕入日] = ? "
                xSql = xSql & "AND [発注日] = ? "
                xSql = xSql & "AND [仕入日] = ? "

                Call xParameterList.AddNumeric(xidx, 1, 0)    '表示ﾌﾗｸﾞ, varNumeric(1, 0)

                If xIdx = X_CON_HYOJI_FLAG_ZEIRITSUBETSU1 Then
                    Call xParameterList.AddVarchar(xInsertData(0 ,0), 20)       'ラベル用_税率1, varchar(20)
                    Call xParameterList.AddNumeric(xInsertData(0 ,1), 8, 0)     '消費税_税率1, numeric(8, 0)
                    Call xParameterList.AddNumeric(xInsertData(0 ,2), 8, 0)     '合計金額_税率1, numeric(8, 0)
                    Call xParameterList.AddVarchar(xInsertData(1 ,0), 20)       'ラベル用_税率2, varchar(20)
                    Call xParameterList.AddNumeric(xInsertData(1 ,1), 8, 0)     '消費税_税率2, numeric(8, 0)
                    Call xParameterList.AddNumeric(xInsertData(1 ,2), 8, 0)     '合計金額_税率2, numeric(8, 0)
                Else
                    Call xParameterList.AddVarchar(xInsertData(2 ,0), 20)       'ラベル用_税率1, varchar(20)
                    Call xParameterList.AddNumeric(xInsertData(2 ,1), 8, 0)     '消費税_税率1, numeric(8, 0)
                    Call xParameterList.AddNumeric(xInsertData(2 ,2), 8, 0)     '合計金額_税率1, numeric(8, 0)
                    Call xParameterList.AddVarchar(xInsertData(3 ,0), 20)       'ラベル用_税率2, varchar(20)
                    Call xParameterList.AddNumeric(xInsertData(3 ,1), 8, 0)     '消費税_税率2, numeric(8, 0)
                    Call xParameterList.AddNumeric(xInsertData(3 ,2), 8, 0)     '合計金額_税率2, numeric(8, 0)
                End If

                Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
                Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
                Call xParameterList.AddNumeric(xSumInfo(X_CON_SUM_INFO_KIGYO_CD, xPage), 8, 0)        '企業CD, numeric(8, 0)
                Call xParameterList.AddNumeric(xSumInfo(X_CON_SUM_INFO_TENPO_CD, xPage), 4, 0)        '店舗CD, numeric(4, 0)
                Call xParameterList.AddNumeric(xSumInfo(X_CON_SUM_INFO_BUMON_CD, xPage), 4, 0)        '部門CD, numeric(4, 0)
                Call xParameterList.AddNumeric(xSumInfo(X_CON_SUM_INFO_SHIIRESAKI_CD, xPage), 8, 0)   '仕入先CD, numeric(8, 0)
                Call xParameterList.AddNumeric(xSumInfo(X_CON_SUM_INFO_EIGYOSHO_CD, xPage), 3, 0)     '営業所CD, numeric(3, 0)
                Call xParameterList.AddVarchar(xSumInfo(X_CON_SUM_INFO_SEISAN_SHIIREBI, xPage), 10)   '精算仕入日, varchar(10)
                Call xParameterList.AddVarchar(xSumInfo(X_CON_SUM_INFO_HACCHUBI, xPage), 10)          '発注日, varchar(10)
                Call xParameterList.AddVarchar(xSumInfo(X_CON_SUM_INFO_SHIIREBI, xPage), 10)          '仕入日, varchar(10)

                xSql = xSql & "GROUP BY "
                xSql = xSql & " [SESSIONID]"
                xSql = xSql & ",[作成日時]"
                xSql = xSql & ",[サーバー名]"
                xSql = xSql & ",[企業CD]"
                xSql = xSql & ",[企業名]"
                xSql = xSql & ",[店舗CD]"
                xSql = xSql & ",[店舗名]"
                xSql = xSql & ",[部門CD]"
                xSql = xSql & ",[部門名]"
                xSql = xSql & ",[仕入先CD]"
                xSql = xSql & ",[仕入先名]"
                xSql = xSql & ",[営業所CD]"
                xSql = xSql & ",[営業所名]"
                xSql = xSql & ",[精算仕入日]"
                xSql = xSql & ",[発注日]"
                xSql = xSql & ",[仕入日]"
                xSql = xSql & ",[単価ラベル]"
                xSql = xSql & ",[適格請求書発行事業者番号]"
                xSql = xSql & ",[適格請求書_確認メッセージ]"

                'INSERT実行
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_ZeiritsubetsuData(default_vbsfunction.asp)")
                Select Case xDBResult.Code
                Case SQL_SUCCESS
                    If xDBResult.RecordCnt = 0 Then
                        Call asSetShiirebiSearchMode(P_CON_SHORI_TARGET_TABLE_4DENPYO)
                    End If
                Case Else
                    'SQL_NG
                    afInsertWork_ZeiritsubetsuData = False
                    If xDBResult.IsSystemRetryPossible() Then
                        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        aplngResultCode = G_CON_RESULT_CODE_NG
                    End If
                    Set xParameterList = Nothing
                    Exit Function
                End Select
                Set xParameterList = Nothing

            Next
        End If
    Next

    afInsertWork_ZeiritsubetsuData = True

End Function

Function afSelectWork_SumInfo(ByRef rSumInfo)
'************************************************************************
'*	関数名		: Function afSelectWork_SumInfo
'*	機能概要	: 税種別合計情報を取得
'*  引数        : ByRef rSumInfo 税種別合計データ
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*  更新履歴　  : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afSelectWork_SumInfo = False

    Set xParameterList = New ParameterList

    xSql = xSql & "SELECT "
    xSql = xSql & "  '旧税率対象' "
    xSql = xSql & " ,SUM([合計欄_旧税率_消費税]) "
    xSql = xSql & " ,SUM([合計欄_旧税率_税抜合計]) "
    xSql = xSql & " ,REPLACE(CONVERT(varchar,[合計欄_軽減税率_税率値]) + '%対象', '.00', '') "
    xSql = xSql & " ,SUM([合計欄_軽減税率_消費税]) "
    xSql = xSql & " ,SUM([合計欄_軽減税率_税抜合計]) "
    xSql = xSql & " ,REPLACE(CONVERT(varchar,[合計欄_標準税率_税率値]) + '%対象', '.00', '') "
    xSql = xSql & " ,SUM([合計欄_標準税率_消費税]) "
    xSql = xSql & " ,SUM([合計欄_標準税率_税抜合計]) "
    xSql = xSql & " ,'非課税対象' "
    xSql = xSql & " ,0 "
    xSql = xSql & " ,SUM([合計欄_非課税合計]) "
    xSql = xSql & " ,[企業CD]"
    xSql = xSql & " ,[店舗CD]"
    xSql = xSql & " ,[部門CD]"
    xSql = xSql & " ,[仕入先CD]"
    xSql = xSql & " ,[営業所CD]"
    xSql = xSql & " ,[仕入日]"
    xSql = xSql & " ,[精算仕入日]"
    xSql = xSql & " ,[発注日]"
    xSql = xSql & " ,[税出力区分]"

    xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH(NOLOCK)"
    xSql = xSql & "WHERE [SESSIONID] = ? "
    xSql = xSql & "AND [作成日時] = ? "
    xSql = xSql & "AND [サーバー名] = ? "
    If apstrSourceId <> "" Then
        xSql = xSql & "AND [選択ﾌﾗｸﾞ] = 1 "
    End If
    xSql = xSql & "AND [表示ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "AND [行番号] = 1 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    xSql = xSql & "GROUP BY [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[合計欄_軽減税率_税率値]"
    xSql = xSql & ",[合計欄_標準税率_税率値]"
    xSql = xSql & ",[税出力区分]"

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectWork_SumInfo(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rSumInfo = xDBResult.RecordTbl
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afSelectWork_SumInfo = True

End Function

Function afInsertWork_TotalData()
'************************************************************************
'*  関数名      : Function afInsertWork_TotalData
'*  機能概要    : 総計データを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWork_TotalData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVS_納品明細書4伝票k] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[控ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[税出力区分]"
    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
    xSql = xSql & ",[初回登録ﾌﾗｸﾞ]"
    xSql = xSql & ",[合計欄_税抜合計] "
    xSql = xSql & ",[合計欄_消費税] "
    xSql = xSql & ",[合計欄_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_税抜合計] "
    xSql = xSql & ",[合計欄_旧税率_消費税] "
    xSql = xSql & ",[合計欄_旧税率_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_内税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_税率値] "
    xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
    xSql = xSql & ",[合計欄_軽減税率_消費税] "
    xSql = xSql & ",[合計欄_軽減税率_税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
    xSql = xSql & ",[合計欄_標準税率_税率値] "
    xSql = xSql & ",[合計欄_標準税率_税抜合計] "
    xSql = xSql & ",[合計欄_標準税率_消費税] "
    xSql = xSql & ",[合計欄_標準税率_税込合計] "
    xSql = xSql & ",[合計欄_標準税率_内税込合計] "
    xSql = xSql & ",[合計欄_非課税合計] "
    xSql = xSql & ",[単価ラベル]"
    xSql = xSql & ",[適格請求書発行事業者番号]"
    xSql = xSql & ",[適格請求書_確認メッセージ]"
    xSql = xSql & ",[合計金額]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",7"  '表示ﾌﾗｸﾞ(総計)
    xSql = xSql & ",0"  '控ﾌﾗｸﾞ(提出用)
    xSql = xSql & ",0"  'ﾍﾟｰｼﾞ数
    xSql = xSql & ",99999999"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",0"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",0"  '行番号
    xSql = xSql & ",[税出力区分]"
    xSql = xSql & ",1"  '選択ﾌﾗｸﾞ
    xSql = xSql & ",0"  '初回登録ﾌﾗｸﾞ
    xSql = xSql & ",SUM([合計欄_税抜合計]) "
    xSql = xSql & ",SUM([合計欄_消費税]) "
    xSql = xSql & ",SUM([合計欄_税込合計]) "
    xSql = xSql & ",SUM([合計欄_旧税率_税抜合計]) "
    xSql = xSql & ",SUM([合計欄_旧税率_消費税]) "
    xSql = xSql & ",SUM([合計欄_旧税率_税込合計]) "
    xSql = xSql & ",SUM([合計欄_旧税率_内税込合計]) "
    xSql = xSql & ",MAX([合計欄_軽減税率_税率値]) "
    xSql = xSql & ",SUM([合計欄_軽減税率_税抜合計]) "
    xSql = xSql & ",SUM([合計欄_軽減税率_消費税]) "
    xSql = xSql & ",SUM([合計欄_軽減税率_税込合計]) "
    xSql = xSql & ",SUM([合計欄_軽減税率_内税込合計]) "
    xSql = xSql & ",MAX([合計欄_標準税率_税率値]) "
    xSql = xSql & ",SUM([合計欄_標準税率_税抜合計]) "
    xSql = xSql & ",SUM([合計欄_標準税率_消費税]) "
    xSql = xSql & ",SUM([合計欄_標準税率_税込合計]) "
    xSql = xSql & ",SUM([合計欄_標準税率_内税込合計]) "
    xSql = xSql & ",SUM([合計欄_非課税合計]) "
    xSql = xSql & ",[単価ラベル]"
    xSql = xSql & ",[適格請求書発行事業者番号]"
    xSql = xSql & ",[適格請求書_確認メッセージ]"
    xSql = xSql & ",SUM([合計金額])"
    xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH(NOLOCK)"
    xSql = xSql & "WHERE [SESSIONID] = ? "
    xSql = xSql & "AND [作成日時] = ? "
    xSql = xSql & "AND [サーバー名] = ? "
    If apstrSourceId <> "" Then
        xSql = xSql & "AND [選択ﾌﾗｸﾞ] = 1 "
    End If
    xSql = xSql & "AND [表示ﾌﾗｸﾞ] = 0 "

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    xSql = xSql & "GROUP BY"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[税出力区分]"
    xSql = xSql & ",[単価ラベル]"
    xSql = xSql & ",[適格請求書発行事業者番号]"
    xSql = xSql & ",[適格請求書_確認メッセージ]"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_TotalData(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt = 0 Then
            Call asSetShiirebiSearchMode(P_CON_SHORI_TARGET_TABLE_4DENPYO)
        End If
        afInsertWork_TotalData = True
    Case Else
        'SQL_NG
        afInsertWork_TotalData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afSelectWork_PageKey(ByRef rPageKeyInfo)
'************************************************************************
'*	関数名		: Function afSelectWork_PageKey
'*	機能概要	: 改ページキーを取得
'*  引数        : ByRef rPageKeyInfo 改ページキー情報
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*  更新履歴　  : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList    
    Dim xDBResult

    afSelectWork_PageKey = False

    Set xParameterList = New ParameterList

    xSql = xSql & "SELECT [企業CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[部門CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & " ,[営業所CD] "
    xSql = xSql & " ,[精算仕入日] "
    xSql = xSql & " ,[発注日] "
    xSql = xSql & " ,[仕入日] "
    xSql = xSql & " ,[伝票番号] "
    xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH (NOLOCK) "
    xSql = xSql & "WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    xSql = xSql & " AND [サーバー名] = ? "
    If apstrSourceId <> "" Then
        xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1 "
    End If

    Call xParameterList.AddVarchar(Session.SessionID,20)	 'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)	 '作成日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName,20)	     'サーバー名…Varchar(20)

    xSql = xSql & " GROUP BY [企業CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[部門CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & " ,[営業所CD] "
    xSql = xSql & " ,[精算仕入日] "
    xSql = xSql & " ,[発注日] "
    xSql = xSql & " ,[仕入日] "
    xSql = xSql & " ,[伝票番号] "
    xSql = xSql & " ORDER BY [企業CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[部門CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & " ,[営業所CD] "
    xSql = xSql & " ,[精算仕入日] "
    xSql = xSql & " ,[発注日] "
    xSql = xSql & " ,[仕入日] "
    xSql = xSql & " ,[伝票番号] "

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectWork_PageKey(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rPageKeyInfo = xDBResult.RecordTbl
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afSelectWork_PageKey = True

End Function

Function afUpdateWork_SetPageNum(ByVal vPageKeyInfo)
'************************************************************************
'*  関数名      : Function afUpdateWork_SetPageNum
'*  機能概要    : ページ数をセット
'*  引数        : ByVal vPageKeyInfo 改ページキー情報
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    afUpdateWork_SetPageNum = False

    Const X_CON_KIGYO_CD          = 0     '企業CD
    Const X_CON_TENPO_CD          = 1     '店舗CD
    Const X_CON_BUMON_CD          = 2     '部門CD
    Const X_CON_SHIIRESAKI_CD     = 3     '仕入先CD
    Const X_CON_EIGYOSYO_CD       = 4     '営業所CD
    Const X_CON_SEISAN            = 5     '精算仕入日
    Const X_CON_HACCHUBI          = 6     '発注日
    Const X_CON_SHIIREBI          = 7     '仕入日
    Const X_CON_DENPYO_NUM        = 8     '伝票番号

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xPage
    Dim xTmpKey(8)      '前回改ページキー
    Dim xDenpyoCnt      '1ページの伝票数(4まで)
    Dim xIdx_KeyArr     '改ページキーチェック用
    Dim xIdx_KeyArr2

    xPage = 1
    xDenpyoCnt = 0

    For xIdx_KeyArr = X_CON_KIGYO_CD To X_CON_SHIIREBI
        xTmpKey(xIdx_KeyArr) = Cstr(vPageKeyInfo(xIdx_KeyArr, 0))
    Next
    
    '伝票ごとのループ
    For xIdx = 0 To Ubound(vPageKeyInfo, 2)
        '改ページキー項目のループ
        For xIdx_KeyArr = X_CON_KIGYO_CD To X_CON_SHIIREBI
            '改ページキーが変わった場合、改ページ
            If xTmpKey(xIdx_KeyArr) <> Cstr(vPageKeyInfo(xIdx_KeyArr, xIdx)) Then
                xPage = xPage + 2
                xDenpyoCnt = 0
                For xIdx_KeyArr2 = xIdx_KeyArr To Ubound(vPageKeyInfo, 1)
                    xTmpKey(xIdx_KeyArr2) = Cstr(vPageKeyInfo(xIdx_KeyArr2, xIdx))
                Next
            End If
        Next

        '伝票数が4を超えている場合改ページ
        xDenpyoCnt = xDenpyoCnt + 1
        If xDenpyoCnt > 4 Then
            xPage = xPage + 2
            xDenpyoCnt = 1
            For xIdx_KeyArr = X_CON_KIGYO_CD To X_CON_SHIIREBI
                xTmpKey(xIdx_KeyArr) = Cstr(vPageKeyInfo(xIdx_KeyArr, xIdx))
            Next
        End If

        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        xSql = xSql & "UPDATE [SVS_納品明細書4伝票k] "
        xSql = xSql & " SET ﾍﾟｰｼﾞ数 = ? "
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND [企業CD] = ? "
        xSql = xSql & " AND [店舗CD] = ? "
        xSql = xSql & " AND [部門CD] = ? "
        xSql = xSql & " AND [仕入先CD] = ? "
        xSql = xSql & " AND [営業所CD] = ? "
        xSql = xSql & " AND [精算仕入日] = ? "
        xSql = xSql & " AND [発注日] = ? "
        xSql = xSql & " AND [仕入日] = ? "
        xSql = xSql & " AND [伝票番号] = ? "
        Call xParameterList.AddNumeric(xPage, 4, 0)                 'ﾍﾟｰｼﾞ数, numeric(4, 0)
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        Call xParameterList.AddNumeric(vPageKeyInfo(X_CON_KIGYO_CD, xIdx), 8, 0)        '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(vPageKeyInfo(X_CON_TENPO_CD, xIdx), 4, 0)        '店舗CD, numeric(4, 0)
        Call xParameterList.AddNumeric(vPageKeyInfo(X_CON_BUMON_CD, xIdx), 4, 0)        '部門CD, numeric(4, 0)
        Call xParameterList.AddNumeric(vPageKeyInfo(X_CON_SHIIRESAKI_CD, xIdx), 8, 0)   '仕入先CD, numeric(8, 0)
        Call xParameterList.AddNumeric(vPageKeyInfo(X_CON_EIGYOSYO_CD, xIdx), 3, 0)     '営業所CD, numeric(3, 0)
        Call xParameterList.AddVarchar(vPageKeyInfo(X_CON_SEISAN, xIdx), 10)            '精算仕入日, varchar(10)
        Call xParameterList.AddVarchar(vPageKeyInfo(X_CON_HACCHUBI, xIdx), 10)          '発注日, varchar(10)
        Call xParameterList.AddVarchar(vPageKeyInfo(X_CON_SHIIREBI, xIdx), 10)          '仕入日, varchar(10)
        Call xParameterList.AddNumeric(vPageKeyInfo(X_CON_DENPYO_NUM, xIdx), 8, 0)      '伝票番号, numeric(8, 0)

        'UPDATE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_SetPageNum(default_vbsfunction.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS

        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        Set xParameterList = Nothing
    Next

    afUpdateWork_SetPageNum = True

End Function

Function afUpdateWork_KamokuLineNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_KamokuLineNumber
'*  機能概要    : 科目計レコードの行番号をセット
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    afUpdateWork_KamokuLineNumber = False

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xKamokuCodeInfo
    Dim xIdx

    Set xParameterList = New ParameterList

    'ページごとの先頭科目CDを取得
    xSql = xSql & "SELECT ﾍﾟｰｼﾞ数, MIN(科目CD) "
    xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH (NOLOCK) "
    xSql = xSql & "WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    xSql = xSql & " AND [サーバー名] = ? "
    xSql = xSql & " AND [表示ﾌﾗｸﾞ] = 3 "

    Call xParameterList.AddVarchar(Session.SessionID,20)	 'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)	 '作成日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName,20)	     'サーバー名…Varchar(20)

    xSql = xSql & " GROUP BY [ﾍﾟｰｼﾞ数] "
    xSql = xSql & " ORDER BY [ﾍﾟｰｼﾞ数] "

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectWork_PageKey(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xKamokuCodeInfo = xDBResult.RecordTbl
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    'ﾍﾟｰｼﾞ数のループ
    For xIdx = 0 To UBound(xKamokuCodeInfo, 2)

    Set xParameterList = New ParameterList

        'SQL文
        xSql = ""
        xSql = xSql & "UPDATE [SVS_納品明細書4伝票k] "
        xSql = xSql & " SET 行番号 = 1 "
        xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH(NOLOCK) "
        xSql = xSql & "WHERE [SESSIONID] = ? "
        xSql = xSql & " AND [作成日時] = ? "
        xSql = xSql & " AND [サーバー名] = ? "
        xSql = xSql & " AND [表示ﾌﾗｸﾞ] = 3 "  '科目計
        xSql = xSql & " AND [ﾍﾟｰｼﾞ数] = ? "
        xSql = xSql & " AND [科目CD] <> ? "

        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        Call xParameterList.AddNumeric(xKamokuCodeInfo(0, xIdx), 4, 0)        'ﾍﾟｰｼﾞ数, numeric(4, 0)
        Call xParameterList.AddNumeric(xKamokuCodeInfo(1, xIdx), 4, 0)        '科目CD, numeric(4, 0)

        'UPDATE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_KamokuLineNumber(default_vbsfunction.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS

        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        Set xParameterList = Nothing

    Next

    afUpdateWork_KamokuLineNumber = True

End Function

Function afInsertWork_AheadData()
'************************************************************************
'*  関数名      : Function afInsertWork_AheadData
'*  機能概要    : 控え用データを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWork_AheadData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVS_納品明細書4伝票k] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[控ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[伝票区分]"
    xSql = xSql & ",[伝票補足]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名]"
    xSql = xSql & ",[業者食材CD]"
    xSql = xSql & ",[業者食材名]"
    xSql = xSql & ",[規格]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[発注数量]"
    xSql = xSql & ",[発注単位]"
    xSql = xSql & ",[単位]"
    xSql = xSql & ",[出荷数]"
    xSql = xSql & ",[店舗単価]"
    xSql = xSql & ",[店舗金額]"
    xSql = xSql & ",[伝票発行区分]"
    xSql = xSql & ",[税出力区分]"
    xSql = xSql & ",[合計金額]"
    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
    xSql = xSql & ",[初回登録ﾌﾗｸﾞ]"
    xSql = xSql & ",[税率]"
    xSql = xSql & ",[出荷明細備考]"
    xSql = xSql & ",[単価ラベル] "
    xSql = xSql & ",[適格請求書発行事業者番号] "
    xSql = xSql & ",[返品元年月] "
    xSql = xSql & ",[適格請求書_確認メッセージ] "
    xSql = xSql & ",[旧税率ﾌﾗｸﾞ] "
    xSql = xSql & ",[ラベル用_税率1]"
    xSql = xSql & ",[消費税_税率1]"
    xSql = xSql & ",[合計金額_税率1]"
    xSql = xSql & ",[ラベル用_税率2]"
    xSql = xSql & ",[消費税_税率2]"
    xSql = xSql & ",[合計金額_税率2]"
    xSql = xSql & ",[合計欄_税抜合計] "
    xSql = xSql & ",[合計欄_消費税] "
    xSql = xSql & ",[合計欄_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_税抜合計] "
    xSql = xSql & ",[合計欄_旧税率_消費税] "
    xSql = xSql & ",[合計欄_旧税率_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_内税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_税率値] "
    xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
    xSql = xSql & ",[合計欄_軽減税率_消費税] "
    xSql = xSql & ",[合計欄_軽減税率_税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
    xSql = xSql & ",[合計欄_標準税率_税率値] "
    xSql = xSql & ",[合計欄_標準税率_税抜合計] "
    xSql = xSql & ",[合計欄_標準税率_消費税] "
    xSql = xSql & ",[合計欄_標準税率_税込合計] "
    xSql = xSql & ",[合計欄_標準税率_内税込合計] "
    xSql = xSql & ",[合計欄_非課税合計] "
    xSql = xSql & ",[消費税計算方法区分] "
    xSql = xSql & ",[消費税計算方法切替日] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名]"
    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    xSql = xSql & ",1"  '控ﾌﾗｸﾞ
    xSql = xSql & ",[ﾍﾟｰｼﾞ数] + 1"
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[伝票区分]"
    xSql = xSql & ",[伝票補足]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[精算仕入日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名]"
    xSql = xSql & ",[業者食材CD]"
    xSql = xSql & ",[業者食材名]"
    xSql = xSql & ",[規格]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[発注数量]"
    xSql = xSql & ",[発注単位]"
    xSql = xSql & ",[単位]"
    xSql = xSql & ",[出荷数]"
    xSql = xSql & ",[店舗単価]"
    xSql = xSql & ",[店舗金額]"
    xSql = xSql & ",[伝票発行区分]"
    xSql = xSql & ",[税出力区分]"
    xSql = xSql & ",[合計金額]"
    xSql = xSql & ",1"      '選択ﾌﾗｸﾞ
    xSql = xSql & ",0"      '初回登録ﾌﾗｸﾞ
    xSql = xSql & ",[税率]"
    xSql = xSql & ",[出荷明細備考]"
    xSql = xSql & ",[単価ラベル] "
    xSql = xSql & ",[適格請求書発行事業者番号] "
    xSql = xSql & ",[返品元年月] "
    xSql = xSql & ",[適格請求書_確認メッセージ] "
    xSql = xSql & ",[旧税率ﾌﾗｸﾞ] "
    xSql = xSql & ",[ラベル用_税率1]"
    xSql = xSql & ",[消費税_税率1]"
    xSql = xSql & ",[合計金額_税率1]"
    xSql = xSql & ",[ラベル用_税率2]"
    xSql = xSql & ",[消費税_税率2]"
    xSql = xSql & ",[合計金額_税率2]"
    xSql = xSql & ",[合計欄_税抜合計] "
    xSql = xSql & ",[合計欄_消費税] "
    xSql = xSql & ",[合計欄_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_税抜合計] "
    xSql = xSql & ",[合計欄_旧税率_消費税] "
    xSql = xSql & ",[合計欄_旧税率_税込合計] "
    xSql = xSql & ",[合計欄_旧税率_内税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_税率値] "
    xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
    xSql = xSql & ",[合計欄_軽減税率_消費税] "
    xSql = xSql & ",[合計欄_軽減税率_税込合計] "
    xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
    xSql = xSql & ",[合計欄_標準税率_税率値] "
    xSql = xSql & ",[合計欄_標準税率_税抜合計] "
    xSql = xSql & ",[合計欄_標準税率_消費税] "
    xSql = xSql & ",[合計欄_標準税率_税込合計] "
    xSql = xSql & ",[合計欄_標準税率_内税込合計] "
    xSql = xSql & ",[合計欄_非課税合計] "
    xSql = xSql & ",[消費税計算方法区分] "
    xSql = xSql & ",[消費税計算方法切替日] "
    xSql = xSql & "FROM [SVS_納品明細書4伝票k] WITH(NOLOCK)"
    xSql = xSql & "WHERE [SESSIONID] = ? "
    xSql = xSql & "AND [作成日時] = ? "
    xSql = xSql & "AND [サーバー名] = ? "
    If apstrSourceId <> "" Then
        xSql = xSql & "AND [選択ﾌﾗｸﾞ] = 1 "
    End If

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_AheadData(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt = 0 Then
            Call asSetShiirebiSearchMode(P_CON_SHORI_TARGET_TABLE_4DENPYO)
        End If
        afInsertWork_AheadData = True
    Case Else
        'SQL_NG
        afInsertWork_AheadData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afUpdateWork_AheadData()
'************************************************************************
'*  関数名      : Function afUpdateWork_AheadData
'*  機能概要    : 控ﾌﾗｸﾞを1(控え)で更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    afUpdateWork_AheadData = False

    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [SVS_納品明細書4伝票k] "
    xSql = xSql & " SET 控ﾌﾗｸﾞ = 1 "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    If apstrSourceId <> "" Then
        xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
    End If
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_AheadData(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afUpdateWork_AheadData = True

End Function

Function afSelectDenpyoSumInfo(ByRef rSumInfo)
'************************************************************************
'*	関数名		: Function afSelectDenpyoSumInfo
'*	機能概要	: 伝票別税種別合計情報の取得
'*  引数        : ByRef rSumInfo                   : 伝票別税種別合計情報
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*  更新履歴　  : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList    
    Dim xDBResult
    
    afSelectDenpyoSumInfo = False
    
    Set xParameterList = New ParameterList
    
    xSql = xSql & " SELECT "
    xSql = xSql & "   企業CD "
    xSql = xSql & "   , 伝票番号 "
    xSql = xSql & "   , 税出力区分 "
    xSql = xSql & "   , SUM(店舗伝票合計金額) AS 合計金額 "
    xSql = xSql & "   , SUM(合計欄_税抜合計) AS 合計欄_税抜合計 "
    xSql = xSql & "   , SUM(合計欄_消費税) AS 合計欄_消費税 "
    xSql = xSql & "   , SUM(合計欄_税込合計) AS 合計欄_税込合計 "
    xSql = xSql & "   , SUM(合計欄_旧税率_税抜合計) AS 合計欄_旧税率_税抜合計 "
    xSql = xSql & "   , SUM(合計欄_旧税率_消費税) AS 合計欄_旧税率_消費税 "
    xSql = xSql & "   , SUM(合計欄_旧税率_税込合計) AS 合計欄_旧税率_税込合計 "
    xSql = xSql & "   , SUM(合計欄_旧税率_内税込合計) AS 合計欄_旧税率_内税込合計 "
    xSql = xSql & "   , SUM(合計欄_軽減税率_税率値) AS 合計欄_軽減税率_税率値 "
    xSql = xSql & "   , SUM(合計欄_軽減税率_税抜合計) AS 合計欄_軽減税率_税抜合計 "
    xSql = xSql & "   , SUM(合計欄_軽減税率_消費税) AS 合計欄_軽減税率_消費税 "
    xSql = xSql & "   , SUM(合計欄_軽減税率_税込合計) AS 合計欄_軽減税率_税込合計 "
    xSql = xSql & "   , SUM(合計欄_軽減税率_内税込合計) AS 合計欄_軽減率_内税込合計 "
    xSql = xSql & "   , SUM(合計欄_標準税率_税率値) AS 合計欄_標準税率_税率値 "
    xSql = xSql & "   , SUM(合計欄_標準税率_税抜合計) AS 合計欄_標準税率_税抜合計 "
    xSql = xSql & "   , SUM(合計欄_標準税率_消費税) AS 合計欄_標準税率_消費税 "
    xSql = xSql & "   , SUM(合計欄_標準税率_税込合計) AS 合計欄_標準税率_税込合計 "
    xSql = xSql & "   , SUM(合計欄_標準税率_内税込合計) AS 合計欄_標準率_内税込合計 "
    xSql = xSql & "   , SUM(合計欄_非課税合計) AS 合計欄_非課税合計 "
    xSql = xSql & "   , 消費税計算方法区分 "
    xSql = xSql & "   , 消費税計算方法切替日 "
    xSql = xSql & "   , 旧税率ﾌﾗｸﾞ "
    xSql = xSql & "   , 精算仕入日 "
    xSql = xSql & " FROM SVS_納品明細書k WITH (NOLOCK) "
    xSql = xSql & " WHERE 作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND サーバー名 = ? "    
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)	            '作成日付…Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID,20)	            'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName,20)	                'サーバー名…Varchar(20)
    xSql = xSql & "   AND 行番号 = 1 "    
    xSql = xSql & " GROUP BY 企業CD "
    xSql = xSql & " , 伝票番号 "
    xSql = xSql & " , 税出力区分 "
    xSql = xSql & " , 消費税計算方法区分 "
    xSql = xSql & " , 消費税計算方法切替日 "
    xSql = xSql & " , 旧税率ﾌﾗｸﾞ "
    xSql = xSql & " , 精算仕入日 "

        
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectDenpyoSumInfo(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rSumInfo = xDBResult.RecordTbl
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afSelectDenpyoSumInfo = True

End Function

Function afUpdateDenpyoSumData(ByVal vSumInfo)
'************************************************************************
'*	関数名		: Function afSelectDenpyoSumInfo
'*	機能概要	: 伝票別税種別合計情報の取得
'*  引数        : ByVal vDenpyoType : 伝票(1:入出荷予定伝票 2:売上伝票)(IN)
'*	    		: ByVal vSumInfo    : 伝票別税種別合計情報
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*  更新履歴　  : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xIdx2
    
    Const X_CON_KIGYO_CODE                              = 0  '企業CD
    Const X_CON_DENPYO_NUMBER                           = 1  '伝票番号
    Const X_CON_TAX_OUTPUT_KUBUN                        = 2  '税出力区分
    Const X_CON_SUM_MONEY                               = 3  '合計金額
    Const X_CON_SUM_COLUMN_EXCLUDETAX_SUM               = 4  '合計欄_税抜合計
    Const X_CON_SUM_COLUMN_TAX_MONEY                    = 5  '合計欄_消費税
    Const X_CON_SUM_COLUMN_INCLUDETAX_SUM               = 6  '合計欄_税込合計
    Const X_CON_SUM_COLUMN_EXCLUDETAX_SUM_OLD           = 7  '合計欄_旧税率_税抜合計
    Const X_CON_SUM_COLUMN_TAX_MONEY_OLD                = 8  '合計欄_旧税率_消費税
    Const X_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD           = 9  '合計欄_旧税率_税込合計
    Const X_CON_SUM_COLUMN_UCHIZEI_SUM_OLD              = 10 '合計欄_旧税率_内税込合計
    Const X_CON_SUM_COLUMN_REDUCED_TAX_RATE             = 11 '合計欄_軽減税率_税率値
    Const X_CON_SUM_COLUMN_EXCLUDETAX_REDUCED           = 12 '合計欄_軽減税率_税抜合計"
    Const X_CON_SUM_COLUMN_TAX_MONEY_REDUCED            = 13 '合計欄_軽減税率_消費税
    Const X_CON_SUM_COLUMN_INCLUDETAX_REDUCED           = 14 '合計欄_軽減税率_税込合計"
    Const X_CON_SUM_COLUMN_UCHIZEI_REDUCED              = 15 '合計欄_軽減税率_内税込合計"
    Const X_CON_SUM_COLUMN_STANDARD_TAX_RATE            = 16 '合計欄_標準税率_税率値
    Const X_CON_SUM_COLUMN_EXCLUDETAX_STANDARD          = 17 '合計欄_標準税率_税抜合計"
    Const X_CON_SUM_COLUMN_TAX_MONEY_STANDARD           = 18 '合計欄_標準税率_消費税
    Const X_CON_SUM_COLUMN_INCLUDETAX_STANDARD          = 19 '合計欄_標準税率_税込合計"
    Const X_CON_SUM_COLUMN_UCHIZEI_STANDARD             = 20 '合計欄_標準税率_内税込合計"
    Const X_CON_SUM_COLUMN_HIKAZEI                      = 21 '合計欄_非課税合計
    Const X_CON_TAX_RATE_CALCULATE_METHOD_KUBUN         = 22 '消費税計算方法区分
    Const X_CON_TAX_RATE_CALCULATE_METHOD_CHANGE_DATE   = 23 '消費税計算方法切替日
    Const X_CON_OLD_TAX_RATE_FLAG                       = 24 '旧税率ﾌﾗｸﾞ
    Const X_CON_SHIIREBI                                = 25 '精算仕入日

    afUpdateDenpyoSumData = False
        
    Dim xLeftLabel(3)
    Dim xLeftMoney(3) 
    Dim xCenterLabel(3)
    Dim xCenterMoney(3)
    Dim xRightLabel(3)
    Dim xRightMoney(3)    
    Dim xCount
    For xIdx = 0 To UBound(vSumInfo, 2)
    
        '初期化処理
        For xIdx2 = 0 To 3 
            xLeftLabel(xIdx2) = ""
            xLeftMoney(xIdx2) = 0
            xCenterLabel(xIdx2) = ""
            xCenterMoney(xIdx2) = 0
            xRightLabel(xIdx2) = ""
            xRightMoney(xIdx2) = 0
        Next
        xCount = 0     

        If CStr(vSumInfo(X_CON_TAX_OUTPUT_KUBUN, xIdx)) = "1" Then
            '[M_企業仕入先].[消費税計算区分]が伝票単位

            '合計行
            xLeftLabel(xCount) = "税抜合計"
            xLeftMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_SUM, xIdx)
            xCenterLabel(xCount) = "消費税"
            xCenterMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_TAX_MONEY, xIdx)
            xRightLabel(xCount) = "税込合計"
            xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_SUM, xIdx)
            xCount = xCount + 1

            '旧税
            If CStr(vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD, xIdx)) <> "0" Then
                xLeftLabel(xCount) = "旧税率対象合計"
                xLeftMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_SUM_OLD, xIdx)
                xCenterLabel(xCount) = "旧税率消費税"
                xCenterMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_TAX_MONEY_OLD, xIdx)
                xRightLabel(xCount) = "旧税率税込合計"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD, xIdx)
                xCount = xCount + 1
            End If

            '軽減
            If CStr(vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_REDUCED, xIdx)) <> "0" Then
                xLeftLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%対象合計"
                xLeftMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_REDUCED, xIdx)
                xCenterLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%対象消費税"
                xCenterMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_TAX_MONEY_REDUCED, xIdx)
                xRightLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%税込合計"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_REDUCED, xIdx)
                xCount = xCount + 1
            End If

            '標準
            If CStr(vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_STANDARD, xIdx)) <> "0" Then
                xLeftLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%対象合計"
                xLeftMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_STANDARD, xIdx)
                xCenterLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%対象消費税"
                xCenterMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_TAX_MONEY_STANDARD, xIdx)
                xRightLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%税込合計"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_STANDARD, xIdx)
                xCount = xCount + 1
            End If

            '非課税
            If CStr(vSumInfo(X_CON_SUM_COLUMN_HIKAZEI, xIdx)) <> "0" Then
                xLeftLabel(xCount) = "非課税"
                xLeftMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_HIKAZEI, xIdx)
                xCenterLabel(xCount) = ""
                xCenterMoney(xCount) = 0
                xRightLabel(xCount) = ""
                xRightMoney(xCount) = 0
                xCount = xCount + 1
            End If
            

        ElseIf CStr(vSumInfo(X_CON_TAX_RATE_CALCULATE_METHOD_CHANGE_DATE, xIdx)) > CStr(vSumInfo(X_CON_SHIIREBI, xIdx)) Then
            'インボイス非対応
            xRightLabel(xCount) = "合計金額"
            xRightMoney(xCount) = vSumInfo(X_CON_SUM_MONEY, xIdx)
            xCount = xCount + 1

            '旧税
            If CStr(vSumInfo(X_CON_SUM_COLUMN_UCHIZEI_SUM_OLD, xIdx)) <> "0" Then
                xRightLabel(xCount) = "旧税率合計金額"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_UCHIZEI_SUM_OLD, xIdx)
                xCount = xCount + 1
            End If

            '軽減
            If CStr(vSumInfo(X_CON_SUM_COLUMN_UCHIZEI_REDUCED, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%合計金額"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_UCHIZEI_REDUCED, xIdx)
                xCount = xCount + 1
            End If

            '標準
            If CStr(vSumInfo(X_CON_SUM_COLUMN_UCHIZEI_STANDARD, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%合計金額"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_UCHIZEI_STANDARD, xIdx)
                xCount = xCount + 1
            End If

            '非課税
            If CStr(vSumInfo(X_CON_SUM_COLUMN_HIKAZEI, xIdx)) <> "0" Then
                xRightLabel(xCount) = "非課税"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_HIKAZEI, xIdx)
                xCount = xCount + 1
            End If
            
        ElseIf CStr(vSumInfo(X_CON_TAX_RATE_CALCULATE_METHOD_KUBUN, xIdx)) = "1" Then
            'インボイス対応後、税抜計算
            
            '合計行
            xRightLabel(xCount) = "税抜合計"
            xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_SUM, xIdx)
            xCount = xCount + 1

            '旧税
            If CStr(vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_SUM_OLD, xIdx)) <> "0" Then
                xRightLabel(xCount) = "旧税率税抜合計"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_SUM_OLD, xIdx)
                xCount = xCount + 1
            End If

            '軽減
            If CStr(vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_REDUCED, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%税抜合計"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_REDUCED, xIdx)
                xCount = xCount + 1
            End If

            '標準
            If CStr(vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_STANDARD, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%税抜合計"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_EXCLUDETAX_STANDARD, xIdx)
                xCount = xCount + 1
            End If

            '非課税
            If CStr(vSumInfo(X_CON_SUM_COLUMN_HIKAZEI, xIdx)) <> "0" Then
                xRightLabel(xCount) = "非課税"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_HIKAZEI, xIdx)
                xCount = xCount + 1
            End If
        Else
            'インボイス対応後、税込計算
            
            '合計行
            xRightLabel(xCount) = "税込合計"
            xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_SUM, xIdx)
            xCount = xCount + 1

            '旧税
            If CStr(vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD, xIdx)) <> "0" Then
                xRightLabel(xCount) = "旧税率税込合計"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD, xIdx)
                xCount = xCount + 1
            End If

            '軽減
            If CStr(vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_REDUCED, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%税込合計"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_REDUCED, xIdx)
                xCount = xCount + 1
            End If

            '標準
            If CStr(vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_STANDARD, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(X_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%税込合計"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_INCLUDETAX_STANDARD, xIdx)
                xCount = xCount + 1
            End If

            '非課税
            If CStr(vSumInfo(X_CON_SUM_COLUMN_HIKAZEI, xIdx)) <> "0" Then
                xRightLabel(xCount) = "非課税"
                xRightMoney(xCount) = vSumInfo(X_CON_SUM_COLUMN_HIKAZEI, xIdx)
                xCount = xCount + 1
            End If
            
        End If
    
        Set xParameterList = New ParameterList
    
        xSql = ""
        xSql = xSql & " UPDATE SVS_納品明細書k "
        xSql = xSql & " SET 企業CD = 企業CD "
        For xIdx2 = 0 To 3
            xSql = xSql & "   , 合計欄_左_ラベル_" & xIdx2 + 1 & " = ? "
            xSql = xSql & "   , 合計欄_左_金額_" & xIdx2 + 1 & " = ? "
            xSql = xSql & "   , 合計欄_中_ラベル_" & xIdx2 + 1 & " = ? "
            xSql = xSql & "   , 合計欄_中_金額_" & xIdx2 + 1 & " = ? "
            xSql = xSql & "   , 合計欄_右_ラベル_" & xIdx2 + 1 & " = ? "
            xSql = xSql & "   , 合計欄_右_金額_" & xIdx2 + 1 & " = ? "
            Call xParameterList.AddVarchar(xLeftLabel(xIdx2), 14)
            Call xParameterList.AddNumeric(xLeftMoney(xIdx2), 16, 4)
            Call xParameterList.AddVarchar(xCenterLabel(xIdx2), 14)
            Call xParameterList.AddNumeric(xCenterMoney(xIdx2), 16, 4)
            Call xParameterList.AddVarchar(xRightLabel(xIdx2), 14)
            Call xParameterList.AddNumeric(xRightMoney(xIdx2), 16, 4)
        Next
        xSql = xSql & " WHERE 作成日時 = ? "
        xSql = xSql & "   AND SESSIONID = ? "
        xSql = xSql & "   AND サーバー名 = ? "
        xSql = xSql & "   AND 企業CD = ? "
        xSql = xSql & "   AND 伝票番号 = ? "
    
        Call xParameterList.AddVarchar(apstrWorkCreateDate,19)	            '作成日付…Varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID,20)	            'SESSIONID…Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName,20)	                'サーバー名…Varchar(20)
        Call xParameterList.AddNumeric(vSumInfo(X_CON_KIGYO_CODE, 0), 8, 0)         '企業CD
        Call xParameterList.AddNumeric(vSumInfo(X_CON_DENPYO_NUMBER, xIdx), 8, 0)   '企業伝票番号
        
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateDenpyoSumData(default_vbsfunction.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            Exit Function
        End Select
        Set xParameterList = Nothing     
    Next 

    afUpdateDenpyoSumData = True

End Function


Function afUpdateWork_Input(ByVal flg, ByVal vstrSelectFlgList, ByVal vstrTableKubunList)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : flg
'*              : vstrSelectFlgList
'*              : vstrTableKubunList : テーブル区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xTempArr
    Dim xTempArrTableKubun

    'vstrSelectFlgListに文字が入ってたら、updateする
    if vstrSelectFlgList <> "" Then

        '伝票番号を","で区切ったCSV形式の変数を配列に格納
        xTempArr = Split(vstrSelectFlgList, ",")

        Dim xLoopFrom
        Dim xLoopTo
        If aplngOutputMethod = P_CON_OUTPUT_METHOD_TANPYO Then
            xLoopFrom = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
            xLoopTo = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
        Else
            xLoopFrom = P_CON_SHORI_TARGET_TABLE_4DENPYO
            xLoopTo = P_CON_SHORI_TARGET_TABLE_4DENPYO
        End If

        Dim xTargetTable
        For xTargetTable = xLoopFrom To xLoopTo
            If InStr(vstrTableKubunList, CStr(xTargetTable)) <> 0 Then
                xTempArrTableKubun = Split(vstrTableKubunList, ",")
                Dim xTable
                xTable = afGetShoriTargetTableName(xTargetTable)
        
                Set xParameterList = New ParameterList
                'SQL文
                xSql = ""
                xSql = xSql & "UPDATE [" & xTable & "] "
                xSql = xSql & " SET 選択ﾌﾗｸﾞ = ? "
                xSql = xSql & " WHERE [SESSIONID] = ?"
                xSql = xSql & " AND [作成日時] = ?"
                xSql = xSql & " AND [サーバー名] = ?"
                Call xParameterList.AddNumeric(flg, 1, 0)                   '選択ﾌﾗｸﾞ, Numeric(1,0)
                Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
                Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
 
                xSql = xSql & " AND 伝票番号 IN ("
    
                Dim xFlag
                xFlag = 0
                For xIdx = 0 To UBound(xTempArr)
                    If xTempArrTableKubun(xIdx) = CStr(xTargetTable) Then
                        If xFlag = 0 Then
                            xSql = xSql & "?"
                            xFlag = 1
                        Else
                            xSql = xSql & ", ?"
                        End If
                        Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)      '伝票番号, Numeric(8, 0)
                    End If
                Next
                xSql = xSql & ") "

                'UPDATE実行
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
                Select Case xDBResult.Code
                Case SQL_SUCCESS
        
                Case Else
                    'SQL_NG
                    If xDBResult.IsSystemRetryPossible() Then
                        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        aplngResultCode = G_CON_RESULT_CODE_NG
                    End If
                    Set xParameterList = Nothing
                    Exit Function
                End Select
                Set xParameterList = Nothing
            End If
        Next
    End If

    afUpdateWork_Input = True
    
End Function

Function afUpdateWork_SelectAll(ByVal flg)
'************************************************************************
'*  関数名      : Function afUpdateWork_SelectAll
'*  機能概要    : 選択ﾌﾗｸﾞをまとめて処理する
'*  引数        : flg
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    afUpdateWork_SelectAll = False
    
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Dim xLoopFrom
    Dim xLoopTo
    If aplngOutputMethod = P_CON_OUTPUT_METHOD_TANPYO Then
        xLoopFrom = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
        xLoopTo = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
    Else
        xLoopFrom = P_CON_SHORI_TARGET_TABLE_4DENPYO
        xLoopTo = P_CON_SHORI_TARGET_TABLE_4DENPYO
    End If

    Dim xTargetTable
    For xTargetTable = xLoopFrom To xLoopTo
        Dim xTable
        xTable = afGetShoriTargetTableName(xTargetTable)
        
        Set xParameterList = New ParameterList
        'SQL文
        xSql = ""
        xSql = xSql & "UPDATE [" & xTable & "] "
        xSql = xSql & " SET 選択ﾌﾗｸﾞ = ? "
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        Call xParameterList.AddNumeric(flg, 1, 0)                   '選択ﾌﾗｸﾞ, Numeric(1,0)
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
 
        'UPDATE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_SelectAll(kensakuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        Set xParameterList = Nothing
    Next

    afUpdateWork_SelectAll = True
    
End Function

Function afSelectMControl()
'************************************************************************
'*  関数名      : Function afSelectMControl()
'*  機能概要    : [M_ｺﾝﾄﾛｰﾙ]取得処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
	Dim xSql
    Dim xDBResult
	
	afSelectMControl = False
	
	xSql = ""
    xSql = xSql & " SELECT 軽減税率開始日 "
    xSql = xSql & " FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & " WHERE ID = 1 "

    Set xDBResult = cfSelectFirstData(xSql, Nothing, "afSelectMControl(meisai_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrReducedTaxStartDate = xDBResult.FirstData
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Exit Function
    End Select

    afSelectMControl = True

End Function

Sub asSetShiireSearchInfo()
'************************************************************************
'*  関数名　　  : Function asSetShiireSearchInfo()
'*  機能概要　  : 検索条件：売上日による情報をセット
'*  引数　　　  : 
'*  備考　　　  :
'*  更新履歴    : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    
        '帳票取得対象テーブルのループ回数設定
        If aplngOutputMethod = P_CON_OUTPUT_METHOD_TANPYO Then
            If aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_BEFORE_REDUCE Then
                '軽減税率開始日より前の場合
                apPdfOutputLoopFrom = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
                apPdfOutputLoopTo = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
            ElseIf aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_AFTER_REDUCE Then
                '軽減税率開始日以降の場合
                apPdfOutputLoopFrom = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
                apPdfOutputLoopTo = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
            Else
                '軽減税率開始日を跨ぐ場合
                apPdfOutputLoopFrom = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
                apPdfOutputLoopTo = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE     
            End If
        Else
            apPdfOutputLoopFrom = P_CON_SHORI_TARGET_TABLE_4DENPYO
            apPdfOutputLoopTo = P_CON_SHORI_TARGET_TABLE_4DENPYO  
        End If
End Sub

Function afGetShoriTargetTableName(ByVal vTargetTable)
'************************************************************************
'*  関数名　　  : Function afGetShoriTargetTableName()
'*  機能概要　  : 対象テーブル名取得処理
'*  引数　　　  : vTargetTable       :対象テーブル区分
'*  戻り値      : 対象テーブル名
'*  備考　　　  :
'*  更新履歴    : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xReturn

    Select Case vTargetTable
    Case P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
        xReturn = "SVS_納品明細書"
    Case P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
        xReturn = "SVS_納品明細書k"
    Case P_CON_SHORI_TARGET_TABLE_4DENPYO
        xReturn = "SVS_納品明細書4伝票k"
    End Select

    afGetShoriTargetTableName = xReturn
End Function

Sub asSetShiirebiSearchMode(ByVal vTargetTable)
'************************************************************************
'*  関数名      : Function asSetShiirebiSearchMode() 
'*  機能概要    : 仕入日検索モードの再セットを行う
'*  引数        : ByVal vRecordCount        : レコード数(IN)
'*              : ByVal vTargetTable        : 対象テーブル(IN)
'*  備考        :
'*  更新履歴　  : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    '登録件数が0の場合、売上日による検索モードの切替を行う(これ以降処理をしないため)
    If aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_BEFORE_REDUCE OR aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_BEFORE_REDUCE Then
        '軽減税率開始日より前、以降どちらか片方の場合、検索データなし
        aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_NONE
    Else
        '軽減税率開始日を跨ぐ場合、処理対象の期間に関しては、無駄なので、これ以上処理を行わないようモード切替
        '例：検索条件：仕入日　「2019/09/01　～ 2019/10/31」　
        '    「2019/09/01　～　2019/09/30」に伝票がなかった場合、以降「2019/10/01　～ 2019/10/31」のみを対象とするようモード切替
        If vTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
            aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_AFTER_REDUCE
        Else
            aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_BEFORE_REDUCE
        End If
    End If
End Sub

Function afGetLimitDate()
'************************************************************************
'*  関数名      : Function afGetLimitDate
'*  機能概要    : 参照期間の取得処理
'*  引数        : 
'*  備考        : 
'*  更新履歴　  : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'************************************************************************
    Dim xResultCode
    Dim xReferLimitDate
    afGetLimitDate = False
    If apstrIsDensiChoboNouhin Then
        '納品明細書の電子帳簿保存を利用する企業の場合
        aplngLimitMinYear = (Year(Now)-10)
    Else
        xResultCode = cfGetReferLimitDateByKey_ForKigyoUser(apstrProgramKey, xReferLimitDate)
        Select Case xResultCode
        Case SQL_SUCCESS, SQL_DATA_NONE
            'SQL_OK
            If xReferLimitDate.LimitDate <> "" Then
                '参照期間の開始日付が空でない場合
                '参照期間の開始日付を設定(yyyy/MM/dd)
                apstrLimitDate = xReferLimitDate.LimitDate
                '参照期間の開始年を抽出（yyyy）
                aplngLimitMinYear = left(apstrLimitDate, 4) 
                '参照期間メッセージを設定
                apstrLimitDateMessage = xReferLimitDate.LimitDateText
            Else
                '参照期間が未設定の場合
                aplngLimitMinYear= (Year(Now)-1)
            End If
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Exit Function
        End Select
    End If
    afGetLimitDate = True
End Function

Function afSelectKigyoRevision(ByVal vlngKigyoCd)
'************************************************************************
'*  関数名      : Function afSelectKigyoRevision()
'*  機能概要    : [M_企業修正]取得処理
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*  備考        :
'*  更新履歴    : Rev 24.10.31  V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
	Dim xSql
    Dim xParameterList
    Dim xDBResult
	
	afSelectKigyoRevision = False

    Set xParameterList = New ParameterList
	
	xSql = ""
    xSql = xSql & " SELECT 電子帳簿利用区分_納品明細書 "
    xSql = xSql & " FROM M_企業修正 WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSelectKigyoRevision(meisai_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrIsDensiChoboNouhin = xDBResult.FirstData
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Exit Function
    End Select

    afSelectKigyoRevision = True

End Function

%>
