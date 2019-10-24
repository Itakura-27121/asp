<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.8.4  店舗ログイン時かつ速報データ存在しない場合も明細が表示されるよう修正 by 森川
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_SOKUHOU_DATA_NONE
        xMessage = "速報データを取り込む店舗がありません。"
    Case P_CON_RESULT_CODE_NO_SOKUHOU_DATA
        xMessage = "速報データの取り込みを行っていません。"
    Case P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE
        xMessage = "売上基本マスタに必要なデータが存在しませんでした。"
    Case G_CON_RESULT_CODE_NO_DATA
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xWidth
    xWidth = "900px"
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        xWidth = "100%"
    End If
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:<%cwStr(xWidth) %>; text-align:center;"></div>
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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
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

Function afFormatShiteiKikan(ByVal vstrDateFrom)
'************************************************************************
'*  関数名      : Function afFormatShiteiKikan
'*  機能概要    : 売上日フォーマット
'*  引数        : vstrDateFrom  : 売上日
'*  戻り値      : 売上日
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xstrShiteiKikan

    xstrShiteiKikan = cfYear(vstrDateFrom) & "年" & cfMonth(vstrDateFrom) & "月" & cfDay(vstrDateFrom) & "日（" & WeekDayName(Weekday(vstrDateFrom), True) & "）"

    afFormatShiteiKikan = xstrShiteiKikan
End Function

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
    xSql = xSql & " DELETE FROM [WTA_売上速報]"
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
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.8.4  店舗ログイン時かつ速報データ存在しない場合も明細が表示されるよう修正 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WTA_売上速報] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"'1
    xSql = xSql & ",[店舗CD]"'2
    xSql = xSql & ",[店舗名称]"'3
    xSql = xSql & ",[速報日別存在ﾌﾗｸﾞ]"'4
    xSql = xSql & ",[速報ﾃﾞｰﾀ作成日時]"'5
    xSql = xSql & ",[予算金額]"'6
    xSql = xSql & ",[未会計件数]"'7
    xSql = xSql & ",[未会計金額]"'8
    xSql = xSql & ",[売上金額]"'9
    xSql = xSql & ",[客数]"'10
    xSql = xSql & ",[組数]"'11
    xSql = xSql & ",[ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数]"'12
    xSql = xSql & ",[ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額]"'13
    xSql = xSql & ",[POSﾒﾆｭｰ取消件数]"'14
    xSql = xSql & ",[POSﾒﾆｭｰ取消金額]"'15
    xSql = xSql & ",[会計前一括取消件数]"'16
    xSql = xSql & ",[会計前一括取消金額]"'17
    xSql = xSql & ",[会計後一括取消件数]"'18
    xSql = xSql & ",[会計後一括取消金額]"'19
    xSql = xSql & ",[最終取込日時]"'20
    xSql = xSql & ",[取込処理ｽﾃｰﾀｽ]"'21
    xSql = xSql & ",[速報時間別存在ﾌﾗｸﾞ]"'22
    xSql = xSql & ",[速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ]"'23
    xSql = xSql & ",[企業名称]"'24
    xSql = xSql & ") "    
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[企業CD],[M_店舗].[企業CD]) AS 企業CD"'1
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[店舗CD],[M_店舗].[店舗CD]) AS 店舗CD"'2
    xSql = xSql & ",[M_店舗].[店舗名称]"'3
    xSql = xSql & ",CASE WHEN [A_速報_日別売上F].[店舗CD] IS NULL THEN 0 ELSE 1 END"'4
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[速報ﾃﾞｰﾀ作成日時],'') AS 速報ﾃﾞｰﾀ作成日時"'5
    xSql = xSql & ",[A_日別売上予算F].[金額]"'6
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[未会計件数],0) AS 未会計件数"'7
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[未会計金額],0) AS 未会計金額"'8
    If aplngHyojijouken = P_CON_JUN_URIAGE_ZEIKOMI Then
        xSql = xSql & ",ISNULL([A_速報_日別売上F].[純売上]+[A_速報_日別売上F].[消費税],0) AS 売上金額"'9
    ElseIf aplngHyojijouken = P_CON_JUN_URIAGE_ZEINUKI Then
        xSql = xSql & ",ISNULL([A_速報_日別売上F].[純売上],0) AS 売上金額"'9
    ElseIf aplngHyojijouken = P_CON_SOU_URIAGE_ZEIKOMI Then
        xSql = xSql & ",ISNULL([A_速報_日別売上F].[総売上]+[A_速報_日別売上F].[消費税],0) AS 売上金額"'9
    ElseIf aplngHyojijouken = P_CON_SOU_URIAGE_ZEINUKI Then
        xSql = xSql & ",ISNULL([A_速報_日別売上F].[総売上],0) AS 売上金額"'9
    End If
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[客数],0) AS 客数"'10
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[組数],0) AS 組数"'11
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数],0) AS ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数"'12
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額],0) AS ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額"'13
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[POSﾒﾆｭｰ取消件数],0) AS POSﾒﾆｭｰ取消件数"'14
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[POSﾒﾆｭｰ取消金額],0) AS POSﾒﾆｭｰ取消金額"'15
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[会計前一括取消件数],0) AS 会計前一括取消件数"'16
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[会計前一括取消金額],0) AS 会計前一括取消金額"'17
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[会計後一括取消件数],0) AS 会計後一括取消件数"'18
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[会計後一括取消金額],0) AS 会計後一括取消金額"'19
    xSql = xSql & ",ISNULL([A_速報_日別売上F].[更新日付],'') AS 更新日付"'20
    xSql = xSql & ",0"'21
    xSql = xSql & ",CASE WHEN EXISTS (SELECT * FROM A_速報_日別時間別売上F WHERE 企業CD = [M_店舗].[企業CD] AND 店舗CD = [M_店舗].[店舗CD] AND 売上日 = ?) THEN 1 ELSE 0 END 速報時間別存在ﾌﾗｸﾞ"'22
    xSql = xSql & ",CASE WHEN EXISTS (SELECT * FROM A_速報_日別ﾒﾆｭｰF WHERE 企業CD = [M_店舗].[企業CD] AND 店舗CD = [M_店舗].[店舗CD] AND 売上日 = ?) THEN 1 ELSE 0 END 速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ"'23
    Call xParameterList.AddVarchar(apdateUriagebi, 19)      '売上日, varchar(19)
    Call xParameterList.AddVarchar(apdateUriagebi, 19)      '売上日, varchar(19)
    xSql = xSql & ",[M_企業].[企業略称]"'24
    
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業].[企業CD] = [M_店舗].[企業CD]"
    If aplngSokuhouHibetuFlg = 1 Then
        xSql = xSql & " INNER JOIN [A_速報_日別売上F] WITH(NOLOCK)"
    Else
        xSql = xSql & " LEFT JOIN [A_速報_日別売上F] WITH(NOLOCK)"
    End If
    xSql = xSql & " ON [M_店舗].[企業CD] = [A_速報_日別売上F].[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = [A_速報_日別売上F].[店舗CD]"
    xSql = xSql & " AND [A_速報_日別売上F].[売上日] = ?"
    Call xParameterList.AddVarchar(apdateUriagebi, 19)      '売上日, varchar(19)
    xSql = xSql & " LEFT JOIN [A_日別売上予算F] WITH(NOLOCK)"
    xSql = xSql & " ON [A_日別売上予算F].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [A_日別売上予算F].[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " AND [A_日別売上予算F].[売上日] = ?"
    Call xParameterList.AddVarchar(apdateUriagebi, 19)      '売上日, varchar(19)
    xSql = xSql & " LEFT JOIN"
    xSql = xSql & " [M_売上ﾃﾞｰﾀ取込管理]"
    xSql = xSql & " ON [M_売上ﾃﾞｰﾀ取込管理].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_売上ﾃﾞｰﾀ取込管理].[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_業態] WITH(NOLOCK)"
    xSql = xSql & " ON [M_業態].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_業態].[業態CD] = [M_店舗].[業態CD]"
    If Not apblnIsTenpo Then
        xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, _
                                            cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL,aplngLogonKigyoCd,aplngKigyoSelector), cfIIf(apstrTenpoSelectorCsv = "","0",apstrTenpoSelectorCsv), xParameterList)
        xSql = xSql & "       ) AS WK_店舗"   
        xSql = xSql & " ON [WK_店舗].[企業CD] = [M_店舗].[企業CD]" 
        xSql = xSql & " AND [WK_店舗].[店舗CD] = [M_店舗].[店舗CD]"
    End If
    
    xSql = xSql & " WHERE [M_店舗].[店舗区分] = 0"

    If apblnIsTenpo Then
        '店舗ログイン時はロオグオン店舗CDで絞込
        xSql = xSql & " AND [M_店舗].[企業CD] = ?"
        xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)      'ログオン企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)      'ログオン店舗CD, numeric(4, 0)
    End If
    
    xSql = xSql & " AND ("
    xSql = xSql & "     [M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] = 1"
    xSql = xSql & " OR  ([M_売上ﾃﾞｰﾀ取込管理].[売上速報取込ﾌﾗｸﾞ] IS NULL"
    xSql = xSql & "      AND EXISTS (SELECT *"
    xSql = xSql & "                    FROM M_売上ﾃﾞｰﾀ取込管理 売上"
    xSql = xSql & "                   WHERE 売上.[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & "                     AND 売上.[店舗CD] = 0"
    xSql = xSql & "                     AND 売上.[売上速報取込ﾌﾗｸﾞ] = 1)"
    xSql = xSql & "                  )"
    xSql = xSql & " )"

    'apstrGyotaiSelectorCsvに文字が入ってたら、Splitする
    If apstrGyotaiSelectorCsv <> "" Then
        '選択業態CDリストを","で区切ったCSV形式の変数を配列に格納
        xArray = Split(apstrGyotaiSelectorCsv, ",")
    
        '業態CD絞込
        If aplngFcMode = G_CON_FC_MODE_SVR Or apblnIsTenpo Then
        Else
            If apstrGyotaiSelectorCsv <> "0" Then
                xSql = xSql & " AND [M_業態].[業態CD] IN ("
                For xIdx = 0 To UBound(xArray)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)    '選択業態CD, Numeric(8, 0)
                Next
                xSql = xSql & ") "
            End If
        End If
    End If

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch_Goukei()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Goukei
'*  機能概要    : 検索結果の合計をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWork_MeisaiSearch_Goukei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WTA_売上速報] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"'1
    xSql = xSql & ",[店舗CD]"'2
    xSql = xSql & ",[店舗名称]"'3
    xSql = xSql & ",[速報日別存在ﾌﾗｸﾞ]"'4
    xSql = xSql & ",[速報ﾃﾞｰﾀ作成日時]"'5
    xSql = xSql & ",[予算金額]"'6
    xSql = xSql & ",[未会計件数]"'7
    xSql = xSql & ",[未会計金額]"'8
    xSql = xSql & ",[売上金額]"'9
    xSql = xSql & ",[客数]"'10
    xSql = xSql & ",[組数]"'11
    xSql = xSql & ",[ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数]"'12
    xSql = xSql & ",[ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額]"'13
    xSql = xSql & ",[POSﾒﾆｭｰ取消件数]"'14
    xSql = xSql & ",[POSﾒﾆｭｰ取消金額]"'15
    xSql = xSql & ",[会計前一括取消件数]"'16
    xSql = xSql & ",[会計前一括取消金額]"'17
    xSql = xSql & ",[会計後一括取消件数]"'18
    xSql = xSql & ",[会計後一括取消金額]"'19
    xSql = xSql & ",[最終取込日時]"'20
    xSql = xSql & ",[取込処理ｽﾃｰﾀｽ]"'21
    xSql = xSql & ",[速報時間別存在ﾌﾗｸﾞ]"'22
    xSql = xSql & ",[速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ]"'23
    xSql = xSql & ",[企業名称]"'24
    xSql = xSql & ") "    
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & ",99999999"'1
    xSql = xSql & ",99999"'2
    xSql = xSql & ",'総合計'"'3
    xSql = xSql & ",CASE WHEN SUM([WTA_売上速報].[速報日別存在ﾌﾗｸﾞ]) = 0 OR SUM([WTA_売上速報].[速報日別存在ﾌﾗｸﾞ]) IS NULL THEN 0 ELSE 1 END"'4
    xSql = xSql & ",''"'5
    xSql = xSql & ",SUM([WTA_売上速報].[予算金額])"'6
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[未会計件数]),0) AS 未会計件数"'7
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[未会計金額]),0) AS 未会計金額"'8
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[売上金額]),0) AS 売上金額"'9
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[客数]),0) AS 客数"'10
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[組数]),0) AS 組数"'11
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数]),0) AS ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数"'12
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額]),0) AS ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額"'13
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[POSﾒﾆｭｰ取消件数]),0) AS POSﾒﾆｭｰ取消件数"'14
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[POSﾒﾆｭｰ取消金額]),0) AS POSﾒﾆｭｰ取消金額"'15
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[会計前一括取消件数]),0) AS 会計前一括取消件数"'16
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[会計前一括取消金額]),0) AS 会計前一括取消金額"'17
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[会計後一括取消件数]),0) AS 会計後一括取消件数"'18
    xSql = xSql & ",ISNULL(SUM([WTA_売上速報].[会計後一括取消金額]),0) AS 会計後一括取消金額"'19
    xSql = xSql & ",''"'20
    xSql = xSql & ",1"'21
    xSql = xSql & ",CASE WHEN SUM([WTA_売上速報].[速報時間別存在ﾌﾗｸﾞ]) = 0 OR SUM([WTA_売上速報].[速報時間別存在ﾌﾗｸﾞ]) IS NULL THEN 0 ELSE"
    If apblnFlgUriKihonDiff_jikanbetu Then
        xSql = xSql & " 2 END"'22
    Else
        xSql = xSql & " 1 END"'22
    End If
    xSql = xSql & ",CASE WHEN SUM([WTA_売上速報].[速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ]) = 0 OR SUM([WTA_売上速報].[速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ]) IS NULL THEN 0 ELSE"
    If apblnFlgUriKihonDiff_menubetu Then
        xSql = xSql & " 2 END"'23
    Else
        xSql = xSql & " 1 END"'23
    End If
    xSql = xSql & ",'総合計'"'24
    xSql = xSql & " FROM [WTA_売上速報] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [A_速報_日別売上F] WITH(NOLOCK)"
    xSql = xSql & " ON [WTA_売上速報].[企業CD] = [A_速報_日別売上F].[企業CD]"
    xSql = xSql & " AND [WTA_売上速報].[店舗CD] = [A_速報_日別売上F].[店舗CD]"
    xSql = xSql & " AND [A_速報_日別売上F].[売上日] = ?"
    Call xParameterList.AddVarchar(apdateUriagebi, 19)          '売上日, varchar(19)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Goukei(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Goukei = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch_Goukei = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing
    
End Function

Function afCheckUriageKihonMaster_jikanbetu()
'************************************************************************
'*  関数名      : Function afCheckUriageKihonMaster_jikanbetu
'*  機能概要    : 売上基本マスタ相違判断(時間別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afCheckUriageKihonMaster_jikanbetu = False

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
    xSql = xSql & " AND WTA_売上速報.店舗CD <> 99999"
    xSql = xSql & " AND 速報時間別存在ﾌﾗｸﾞ = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    Set apMeisaiDBResult_checkUriageKihon = cfSelectArrayData(xSql, xParameterList, "afCheckUriageKihonMaster_jikanbetu(kensakuLoad_meisai.asp)")

    Select Case apMeisaiDBResult_checkUriageKihon.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '売上基本マスタに相違なし
        apblnFlgUriKihonDiff_jikanbetu = False
        afCheckUriageKihonMaster_jikanbetu = True
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apMeisaiDBResult_checkUriageKihon.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    If apMeisaiDBResult_checkUriageKihon.RecordCnt > 1 Then
        '売上基本マスタに相違あり
        apblnFlgUriKihonDiff_jikanbetu = True
        afCheckUriageKihonMaster_jikanbetu = True
        Set xParameterList = Nothing
        Exit Function
    End If

    '時間帯マスタ相違判断
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT 出力順"
    xSql = xSql & " FROM ("
    xSql = xSql & " SELECT WTA_売上速報.企業CD"
    xSql = xSql & ",M_店舗.店舗CD"
    xSql = xSql & ",ISNULL(M_時間帯業態.出力順, M_時間帯.出力順) AS 出力順"
    xSql = xSql & ",ISNULL(M_時間帯業態.開始時間, M_時間帯.開始時間) AS 開始時間"
    xSql = xSql & ",ISNULL(M_時間帯業態.終了時間, M_時間帯.終了時間) AS 終了時間"
    xSql = xSql & ",ISNULL(M_時間帯業態.開始分, M_時間帯.開始分) AS 開始分"
    xSql = xSql & ",ISNULL(M_時間帯業態.終了分, M_時間帯.終了分) AS 終了分"
    xSql = xSql & ",ISNULL(M_時間帯業態.時間帯名称, M_時間帯.時間帯名称) AS 時間帯名称"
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
    xSql = xSql & " WHERE WTA_売上速報.SESSIONID = ?"
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?" 
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)     
    xSql = xSql & " AND WTA_売上速報.店舗CD <> 99999" 
    xSql = xSql & " AND 速報時間別存在ﾌﾗｸﾞ = 1"
    xSql = xSql & " ) WK"
    xSql = xSql & " GROUP BY 出力順"
    xSql = xSql & " HAVING (MAX(開始時間) <> MIN(開始時間)"
    xSql = xSql & " OR MAX(終了時間) <> MIN(終了時間)"
    xSql = xSql & " OR MAX(開始分) <> MIN(開始分)"
    xSql = xSql & " OR MAX(終了分) <> MIN(終了分)"
    xSql = xSql & " OR MAX(時間帯名称) <> MIN(時間帯名称)"
    xSql = xSql & " )"
    xSql = xSql & " OR COUNT(*) <> "
    xSql = xSql & " ("
    xSql = xSql & " SELECT COUNT(*)"
    xSql = xSql & " FROM WTA_売上速報"
    xSql = xSql & " WHERE WTA_売上速報.SESSIONID = ?" 
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?" 
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)     
    xSql = xSql & " AND WTA_売上速報.店舗CD <> 99999" 
    xSql = xSql & " AND 速報時間別存在ﾌﾗｸﾞ = 1"
    xSql = xSql & " )"

    Set apMeisaiDBResult_checkUriageKihon = cfSelectArrayData(xSql, xParameterList, "afCheckUriageKihonMaster_jikanbetu(kensakuLoad_meisai.asp)")

    Select Case apMeisaiDBResult_checkUriageKihon.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '時間帯マスタに相違なし
        apblnFlgUriKihonDiff_jikanbetu = False
        afCheckUriageKihonMaster_jikanbetu = True
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        afCheckUriageKihonMaster_jikanbetu = False
        If apMeisaiDBResult_checkUriageKihon.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    '時間帯マスタに相違あり
    apblnFlgUriKihonDiff_jikanbetu = True
    afCheckUriageKihonMaster_jikanbetu = True

End Function

Function afCheckUriageKihonMaster_menubetu()
'************************************************************************
'*  関数名      : Function afCheckUriageKihonMaster_menubetu
'*  機能概要    : 売上基本マスタ相違判断(ﾒﾆｭｰ別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afCheckUriageKihonMaster_menubetu = False

    '売上基本マスタ相違判断
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT distinct"
    xSql = xSql & " isnull(isnull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A), 999) AS ABCﾗﾝｸ_A"
    xSql = xSql & ",isnull(isnull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B), 999) AS ABCﾗﾝｸ_B"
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
    xSql = xSql & " AND WTA_売上速報.店舗CD <> 99999"
    xSql = xSql & " AND 速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    Set apMeisaiDBResult_checkUriageKihon = cfSelectArrayData(xSql, xParameterList, "afCheckUriageKihonMaster_menubetu(kensakuLoad_meisai.asp)")

    Select Case apMeisaiDBResult_checkUriageKihon.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '売上基本マスタに相違なし
        apblnFlgUriKihonDiff_menubetu = False
        afCheckUriageKihonMaster_menubetu = True
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        afCheckUriageKihonMaster_menubetu = False
        If apMeisaiDBResult_checkUriageKihon.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    If apMeisaiDBResult_checkUriageKihon.RecordCnt > 1 Then
        '売上基本マスタに相違あり
        apblnFlgUriKihonDiff_menubetu = True
    Else
        '売上基本マスタに相違なし
        apblnFlgUriKihonDiff_menubetu = False
    End If

    afCheckUriageKihonMaster_menubetu = True

End Function
%>
