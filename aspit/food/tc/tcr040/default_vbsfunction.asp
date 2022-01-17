<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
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
    Case P_CON_RESULT_CODE_CHIKU_MASTER_NONE
        xMessage = Replace(MSG_INF005, "{0}", "地区")
    Case P_CON_RESULT_CODE_GYOTAI_MASTER_NONE
        xMessage = Replace(MSG_INF005, "{0}", "業態")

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
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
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
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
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

Function afFormatShiteiKikan(ByVal vlngKikanKbn, ByVal vlngShiteiKbn, ByVal vstrDateFrom, ByVal vstrDateTo)
'************************************************************************
'*  関数名      : Function afFormatShiteiKikan
'*  機能概要    : 表示指定期間フォーマット
'*  引数        : vlngKikanKbn  : 対象期間区分
'*              : vlngShiteiKbn : 指定範囲区分
'*              : vstrDateFrom  : 対象期間From
'*              : vstrDateTo    : 対象期間To
'*  戻り値      : 指定期間
'*  備考        :
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xstrShiteiKikan

    Select Case vlngKikanKbn
    Case P_CON_KBN_KIKAN_GATSUDO
        xstrShiteiKikan = cfYear(vstrDateFrom) & "年" & cfMonth(vstrDateFrom) & "月度"
        If vlngShiteiKbn = P_CON_KBN_SHITEI_RANGE Then
            xstrShiteiKikan = xstrShiteiKikan & "～ " & cfYear(vstrDateTo) & "年" & cfMonth(vstrDateTo) & "月度"
        End If
    Case P_CON_KBN_KIKAN_HIDUKE
        xstrShiteiKikan = cfYear(vstrDateFrom) & "年" & cfMonth(vstrDateFrom) & "月" & cfDay(vstrDateFrom) & "日（" & WeekDayName(Weekday(vstrDateFrom), True) & "）"
        If vlngShiteiKbn = P_CON_KBN_SHITEI_RANGE Then
            xstrShiteiKikan = xstrShiteiKikan & "～ " & cfYear(vstrDateTo) & "年" & cfMonth(vstrDateTo) & "月" & cfDay(vstrDateTo) & "日（" & WeekDayName(Weekday(vstrDateTo), True) & "）"
        End If
    End Select

    afFormatShiteiKikan = xstrShiteiKikan
End Function


Function afInsertExpandRecipe()
'************************************************************************
'*  関数名      : Function afExecuteExpandRecipe
'*  機能概要    : レシピ展開処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertExpandRecipe = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " INSERT INTO [WM_ﾚｼﾋﾟ展開対象]"
    xSql = xSql & " ("
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[メニューCD]"
    xSql = xSql & ",[メニュー区分]"
    xSql = xSql & ",[事前登録フラグ]"
    xSql = xSql & ")"
    xSql = xSql & "SELECT"
    xSql = xSql & " ?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    xSql = xSql & ",0"
    xSql = xSql & ",実績F.[店舗CD]"
    xSql = xSql & ",実績F.[ﾒﾆｭｰCD]"
    xSql = xSql & ",0"
    xSql = xSql & ",1"
    xSql = xSql & " FROM"
    xSql = xSql & " ("
    xSql = xSql & " SELECT "
    xSql = xSql & " [C_日別生産実績F].[企業CD]"
    xSql = xSql & ",[C_日別生産実績F].[店舗CD]"
    xSql = xSql & ",[M_店舗].[業態CD]"
    xSql = xSql & ",[M_店舗].[地区CD]"
    xSql = xSql & ",[C_日別生産実績F].[メニューCD]"
    xSql = xSql & " FROM [C_日別生産実績F] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = [C_日別生産実績F].[企業CD]" 
    xSql = xSql & " AND [M_店舗].[店舗CD] = [C_日別生産実績F].[店舗CD]"
    If Not apblnIsTenpo Then
        xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", _
                                            aplngLogonKigyoCd, apstrSelectTenpoCdCsv, xParameterList)
        xSql = xSql & "       ) AS WK_店舗"
        xSql = xSql & " ON [WK_店舗].[企業CD] = C_日別生産実績F.[企業CD]" 
        xSql = xSql & " AND [WK_店舗].[店舗CD] = C_日別生産実績F.[店舗CD]"
    End If
    xSql = xSql & " WHERE [C_日別生産実績F].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    If aplngShiteiKbn = P_CON_KBN_SHITEI_SINGLE And aplngKikanKbn = P_CON_KBN_KIKAN_HIDUKE Then
        xSql = xSql & " AND [年月日] = ?"
        Call xParameterList.AddVarchar(apdateRangeDateFrom, 10) '対象期間FROM, varchar(10)
    Else
        xSql = xSql & " AND [年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateRangeDateFrom, 10) '対象期間FROM, varchar(10)
        Call xParameterList.AddVarchar(apdateRangeDateTo, 10) '対象期間TO, varchar(10)
    End If

    xSql = xSql & " AND ([店内生産数] > 0 OR [持込み数] > 0 OR [売価金額] > 0)"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [C_日別生産実績F].[企業CD]"
    xSql = xSql & ",[C_日別生産実績F].[店舗CD]"
    xSql = xSql & ",[M_店舗].[業態CD]"
    xSql = xSql & ",[M_店舗].[地区CD]"
    xSql = xSql & ",[C_日別生産実績F].[メニューCD]"
    xSql = xSql & " ) 実績F"
    If Not apblnIsTenpo Then
        xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", _
                                            aplngLogonKigyoCd, apstrSelectTenpoCdCsv, xParameterList)
        xSql = xSql & "       ) AS WK_店舗"
        xSql = xSql & " ON [WK_店舗].[企業CD] = 実績F.[企業CD]" 
        xSql = xSql & " AND [WK_店舗].[店舗CD] = 実績F.[店舗CD]"
    End If
    xSql = xSql & " WHERE 実績F.[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD, numeric(8,0)
    If apblnIsTenpo Then
        xSql = xSql & " AND 実績F.[店舗CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0) '店舗CD, numeric(4,0)
    Else
        If aplngSelectChikuCd <> 0 Then
            xSql = xSql & " AND 実績F.[地区CD] = ?"
            Call xParameterList.AddNumeric(aplngSelectChikuCd, 4, 0) '地区CD, numeric(4, 0)
        End If
        If aplngSelectGyotaiCd <> 0 Then
            xSql = xSql & " AND 実績F.[業態CD] = ? "
            Call xParameterList.AddNumeric(aplngSelectGyotaiCd, 4, 0) '業態CD, numeric(4, 0)
        End If
    End If
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
    xSql = xSql & " WHERE レシピ.[企業CD] = 実績F.[企業CD]"
    xSql = xSql & " AND レシピ.[店舗CD] = 実績F.[店舗CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = 実績F.[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
    xSql = xSql & " WHERE レシピ.[企業CD] = 実績F.[企業CD]"
    xSql = xSql & " AND レシピ.[業態CD] IN (0, 実績F.[業態CD])"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = 実績F.[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
    xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = 実績F.[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = 実績F.[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = 実績F.[ﾒﾆｭｰCD]"
    xSql = xSql & ")"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertExpandRecipe(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt > 0 Then
            apblnExpandRecipeFlg = True
        End If
        afInsertExpandRecipe = True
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


Function afExpandRecipe_Menu()
'************************************************************************
'*  関数名      : Function afExpandRecipe_Menu
'*  機能概要    : レシピ展開実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xObjRecipe
    Dim xResult
    
    afExpandRecipe_Menu = False
    
    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Menu
    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        Call csWriteErrorLog("afExpandRecipe_Menu(kensakuLoad_meisai.asp)", "【CreateObjectエラー】")
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    
    xResult = xObjRecipe.ExpandRecipe_Menu(Session.SessionID, apstrWorkCreateDate, aplngLogonKigyoCd, "", "", "")
    If err <> 0 Or xResult <> 0 Then
        Call csWriteErrorLog("afExpandRecipe_Menu(kensakuLoad_meisai.asp)", "【レシピ展開エラー】")
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Set xObjRecipe = Nothing
    On Error GoTo 0
    
    afExpandRecipe_Menu = True
    
End Function


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [SVC_生産実績表] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 19) 'サーバー名, varchar(20)
    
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
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    Dim xLoss1Num
    Dim xLoss2Num
    Dim xLoss3Num
    Dim xLoss1Value
    Dim xLoss2Value
    Dim xLoss3Value

    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xLoss1Num       = " ISNULL(ロス1F.[廃棄数量],0)"
    xLoss2Num       = " ISNULL(ロス2F.[廃棄数量],0)"
    xLoss3Num       = " ISNULL(ロス3F.[廃棄数量],0)"
    xLoss1Value     = " ISNULL(ロス1F.[廃棄数量],0) * CASE WHEN 実績F.[店内生産数] > 0 THEN 実績F.[生産原価] ELSE 実績F.[持込み原価] END"
    xLoss2Value     = " ISNULL(ロス2F.[廃棄数量],0) * CASE WHEN 実績F.[店内生産数] > 0 THEN 実績F.[生産原価] ELSE 実績F.[持込み原価] END"
    xLoss3Value     = " ISNULL(ロス3F.[廃棄数量],0) * CASE WHEN 実績F.[店内生産数] > 0 THEN 実績F.[生産原価] ELSE 実績F.[持込み原価] END"

    xSql = ""
    xSql = xSql & "INSERT INTO [SVC_生産実績表] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[対象期間]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
    xSql = xSql & ",[生地CD]"
    xSql = xSql & ",[生地名称]"
    xSql = xSql & ",[ﾒﾆｭｰ分類1]"
    xSql = xSql & ",[売価]"
    xSql = xSql & ",[生産原価]"
    xSql = xSql & ",[持込み原価]"
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[店内生産数]"
    xSql = xSql & ",[持出し数]"
    xSql = xSql & ",[合計数]"
    xSql = xSql & ",[合計金額]"
    xSql = xSql & ",[ﾛｽ1数]"
    xSql = xSql & ",[ﾛｽ1金額]"
    xSql = xSql & ",[ﾛｽ2数]"
    xSql = xSql & ",[ﾛｽ2金額]"
    xSql = xSql & ",[ﾛｽ3数]"
    xSql = xSql & ",[ﾛｽ3金額]"
    xSql = xSql & ",[原価金額]"
    xSql = xSql & ",[明細罫線出力ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " ? AS SESSIONID"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & ",? AS 作成日時"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & ",? AS サーバー名"
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & ",? AS 企業CD"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    xSql = xSql & ",企業CDL"
    xSql = xSql & ",企業名称L"
    xSql = xSql & ",企業名称R"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",店舗名称"
    xSql = xSql & ",? AS 対象期間"
    Call xParameterList.AddVarchar(apstrRangeDate, 50)            '対象期間, varchar(50)
    xSql = xSql & ",ﾒﾆｭｰCD"
    xSql = xSql & ",ISNULL(ﾒﾆｭｰ名称,'')"
    xSql = xSql & ",ISNULL(ﾒﾆｭｰ部門CD,0)"
    xSql = xSql & ",ISNULL(ﾒﾆｭｰ部門名称,'')"
    xSql = xSql & ",生地CD"
    xSql = xSql & ",生地名称"
    xSql = xSql & ",ﾒﾆｭｰ分類1"
    xSql = xSql & ",MAX([売価]) AS 売価"
    xSql = xSql & ",MAX([生産原価]) AS 生産原価"
    xSql = xSql & ",MAX([持込み原価]) AS 持込み原価"
    xSql = xSql & ",SUM([持込み数]) AS 持込み数"
    xSql = xSql & ",SUM([店内生産数]) AS 店内生産数"
    xSql = xSql & ",SUM([持出し数]) AS 持出し数"
    xSql = xSql & ",SUM([合計数]) AS 合計数"
    xSql = xSql & ",SUM([売価金額]) AS  合計金額"
    xSql = xSql & ",SUM([ﾛｽ1数]) AS ﾛｽ1数"
    xSql = xSql & ",CEILING(SUM([ﾛｽ1金額])) AS ﾛｽ1金額"
    xSql = xSql & ",SUM([ﾛｽ2数]) AS ﾛｽ2数"
    xSql = xSql & ",CEILING(SUM([ﾛｽ2金額])) AS ﾛｽ2金額"
    xSql = xSql & ",SUM([ﾛｽ3数]) AS ﾛｽ3数"
    xSql = xSql & ",CEILING(SUM([ﾛｽ3金額])) AS ﾛｽ3金額"
    xSql = xSql & ",SUM([原価金額]) AS 原価金額"
    xSql = xSql & ",0 AS 明細罫線出力ﾌﾗｸﾞ"
    xSql = xSql & ",? AS ﾕｰｻﾞID"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)          'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & " FROM ( "
    xSql = xSql & " SELECT "
    xSql = xSql & apItemKigyoL_CD & " AS 企業CDL"
    xSql = xSql & "," & apItemKigyoL_NM & " AS 企業名称L"
    xSql = xSql & "," & apItemKigyoR_NM & " AS 企業名称R"

    If aplngOutputKbn = P_CON_KBN_OUTPUT_SUM Then
        xSql = xSql & ",99999 AS 店舗CD"
        xSql = xSql & ",'総合計' AS 店舗名称"
    Else
        xSql = xSql & ",実績F.[店舗CD] AS 店舗CD"
        xSql = xSql & ",[WK_店舗].[店舗名称]"
    End If

    xSql = xSql & ",実績F.[ﾒﾆｭｰCD] AS ﾒﾆｭｰCD"
    xSql = xSql & ",CASE WHEN 実績F.[ﾒﾆｭｰCD] = '0' THEN '値引金額' ELSE CASE WHEN [新予約日] > 実績F.[年月日] THEN [ﾒﾆｭｰ名称] ELSE [新ﾒﾆｭｰ名称] END END AS ﾒﾆｭｰ名称"
    xSql = xSql & ",CASE WHEN 実績F.[ﾒﾆｭｰCD] = '0' THEN 0  ELSE CASE WHEN [新予約日] > 実績F.[年月日] THEN [ﾒﾆｭｰ部門CD] ELSE [新ﾒﾆｭｰ部門CD] END END AS ﾒﾆｭｰ部門CD"
    xSql = xSql & ",CASE WHEN 実績F.[ﾒﾆｭｰCD] = '0' THEN '' ELSE CASE WHEN [新予約日] > 実績F.[年月日] THEN [ﾒﾆｭｰ部門名称] ELSE [新ﾒﾆｭｰ部門名称] END END AS ﾒﾆｭｰ部門名称"
    xSql = xSql & ",ISNULL(M_企業食材.[企業食材CD], '') AS 生地CD"
    xSql = xSql & ",ISNULL(M_企業食材.[企業食材名称], '') AS 生地名称"
    xSql = xSql & ",ISNULL([優先1ﾒﾆｭｰ分類CD], ISNULL([優先2ﾒﾆｭｰ分類CD],0)) AS ﾒﾆｭｰ分類1"
    xSql = xSql & ",実績F.[売価] AS 売価"
    xSql = xSql & ",[生産原価] AS 生産原価"
    xSql = xSql & ",[持込み原価] AS 持込み原価"
    xSql = xSql & ",[持込み数] AS 持込み数"
    xSql = xSql & ",[店内生産数] AS 店内生産数"
    xSql = xSql & ",[持出し数] AS 持出し数"
    xSql = xSql & ",[合計数量] AS 合計数"
    xSql = xSql & ",[売価金額] AS 売価金額"
    xSql = xSql & "," & xLoss1Num & " AS ﾛｽ1数"
    xSql = xSql & "," & xLoss1Value & " AS ﾛｽ1金額"
    xSql = xSql & "," & xLoss2Num & " AS ﾛｽ2数"
    xSql = xSql & "," & xLoss2Value & " AS ﾛｽ2金額"
    xSql = xSql & "," & xLoss3Num & " AS ﾛｽ3数"
    xSql = xSql & "," & xLoss3Value & " AS ﾛｽ3金額"
    xSql = xSql & ",[原価金額] AS 原価金額"
    xSql = xSql & ",CASE WHEN 新予約日 > 実績F.年月日 THEN 0 ELSE CASE WHEN ﾒﾆｭｰ名称 = 新ﾒﾆｭｰ名称 AND ﾒﾆｭｰ部門CD = 新ﾒﾆｭｰ部門CD THEN 0 ELSE 1 END END AS 新旧メニューフラグ "

    xSql = xSql & " FROM [C_日別生産実績F] 実績F WITH(NOLOCK)"
    If apblnIsTenpo Then
        xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
        xSql = xSql & " ON M_店舗.[企業CD] = 実績F.[企業CD]" 
        xSql = xSql & " AND M_店舗.[店舗CD] = 実績F.[店舗CD]"
    Else
    xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, "", _
                                        aplngLogonKigyoCd, apstrSelectTenpoCdCsv, xParameterList)
    xSql = xSql & "       ) AS M_店舗"
    xSql = xSql & " ON M_店舗.[企業CD] = 実績F.[企業CD]" 
    xSql = xSql & " AND M_店舗.[店舗CD] = 実績F.[店舗CD]"
    End If
    xSql = xSql & apJoinSql 

    'LEFT JOIN:ﾒﾆｭｰｻﾌﾞｸｴﾘ
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ("
    xSql = xSql & " SELECT"
    xSql = xSql & " M_ﾒﾆｭｰ.企業CD"
    xSql = xSql & ",M_ﾒﾆｭｰ.業態CD"
    xSql = xSql & ",TMP_業態ﾒﾆｭｰ使用店舗.店舗CD"
    xSql = xSql & ",M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
    xSql = xSql & ",M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
    xSql = xSql & ",M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
    xSql = xSql & ",M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
    xSql = xSql & ",M_ﾒﾆｭｰ.ﾒﾆｭｰ名称"
    xSql = xSql & ",M_ﾒﾆｭｰ.売価"
    xSql = xSql & ",M_ﾒﾆｭｰ.原価"
    xSql = xSql & ",M_ﾒﾆｭｰ.予約日"
    xSql = xSql & ",M_ﾒﾆｭｰ.新予約日"
    xSql = xSql & ",M_ﾒﾆｭｰ部門新.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD 新ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
    xSql = xSql & ",M_ﾒﾆｭｰ.新ﾒﾆｭｰ部門CD"
    xSql = xSql & ",M_ﾒﾆｭｰ部門新.ﾒﾆｭｰ部門名称 新ﾒﾆｭｰ部門名称"
    xSql = xSql & ",M_ﾒﾆｭｰ.新ﾒﾆｭｰ名称"
    xSql = xSql & ",M_ﾒﾆｭｰ.新売価"
    xSql = xSql & ",M_ﾒﾆｭｰ.新原価"
    xSql = xSql & ",M_ﾒﾆｭｰ.終了日"
    xSql = xSql & ",WK_ﾒﾆｭｰ分類業態.ﾒﾆｭｰ分類CD 優先1ﾒﾆｭｰ分類CD"
    xSql = xSql & ",WK_ﾒﾆｭｰ分類共通.ﾒﾆｭｰ分類CD 優先2ﾒﾆｭｰ分類CD"
    xSql = xSql & ",0 業店区分"
    xSql = xSql & " FROM M_ﾒﾆｭｰ WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN (SELECT 企業CD,店舗CD,業態CD FROM M_店舗 WITH(NOLOCK) WHERE 企業CD*10000+店舗CD not IN (SELECT 企業CD*10000+店舗CD FROM M_店舗ﾒﾆｭｰ WITH(NOLOCK) WHERE 企業CD = ?) AND 店舗区分=0) TMP_業態ﾒﾆｭｰ使用店舗"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    xSql = xSql & "  ON M_ﾒﾆｭｰ.企業CD=TMP_業態ﾒﾆｭｰ使用店舗.企業CD"
    xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=TMP_業態ﾒﾆｭｰ使用店舗.業態CD"
    xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ部門 WITH(NOLOCK)"
    xSql = xSql & "  ON M_ﾒﾆｭｰ.企業CD=M_ﾒﾆｭｰ部門.企業CD"
    xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=M_ﾒﾆｭｰ部門.業態CD"
    xSql = xSql & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD=M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
    xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ部門 M_ﾒﾆｭｰ部門新 WITH(NOLOCK)"
    xSql = xSql & "  ON M_ﾒﾆｭｰ.企業CD=M_ﾒﾆｭｰ部門新.企業CD"
    xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=M_ﾒﾆｭｰ部門新.業態CD"
    xSql = xSql & " AND M_ﾒﾆｭｰ.新ﾒﾆｭｰ部門CD=M_ﾒﾆｭｰ部門新.ﾒﾆｭｰ部門CD"
    xSql = xSql & " LEFT JOIN (SELECT 企業CD, KeyCD, ﾒﾆｭｰCD, MIN(ﾒﾆｭｰ分類CD) ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択 WITH(NOLOCK) WHERE ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 0 GROUP BY 企業CD, KeyCD, ﾒﾆｭｰCD ) WK_ﾒﾆｭｰ分類業態"
    xSql = xSql & "  ON M_ﾒﾆｭｰ.企業CD=WK_ﾒﾆｭｰ分類業態.企業CD"
    xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=WK_ﾒﾆｭｰ分類業態.KeyCD"
    xSql = xSql & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_ﾒﾆｭｰ分類業態.ﾒﾆｭｰCD"
    xSql = xSql & " LEFT JOIN (SELECT 企業CD, KeyCD, ﾒﾆｭｰCD, MIN(ﾒﾆｭｰ分類CD) ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択 WITH(NOLOCK) WHERE ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 2 GROUP BY 企業CD, KeyCD, ﾒﾆｭｰCD ) WK_ﾒﾆｭｰ分類共通"
    xSql = xSql & "  ON M_ﾒﾆｭｰ.企業CD=WK_ﾒﾆｭｰ分類共通.企業CD"
    xSql = xSql & " AND M_ﾒﾆｭｰ.業態CD=WK_ﾒﾆｭｰ分類共通.KeyCD"
    xSql = xSql & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_ﾒﾆｭｰ分類共通.ﾒﾆｭｰCD"
    xSql = xSql & " UNION ALL"
    xSql = xSql & " SELECT"
    xSql = xSql & " M_店舗ﾒﾆｭｰ.企業CD"
    xSql = xSql & ",TMP_店舗ﾒﾆｭｰ使用店舗.業態CD"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.店舗CD"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.売価"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.原価"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.予約日"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.新予約日"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ部門新.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD 新ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.新ﾒﾆｭｰ部門CD"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ部門新.ﾒﾆｭｰ部門名称 新ﾒﾆｭｰ部門名称"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.新ﾒﾆｭｰ名称"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.新売価"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.新原価"
    xSql = xSql & ",M_店舗ﾒﾆｭｰ.終了日"
    xSql = xSql & ",WK_ﾒﾆｭｰ分類店舗.ﾒﾆｭｰ分類CD 優先1ﾒﾆｭｰ分類CD"
    xSql = xSql & ",WK_ﾒﾆｭｰ分類共通.ﾒﾆｭｰ分類CD 優先2ﾒﾆｭｰ分類CD"
    xSql = xSql & ",1 業店区分"
    xSql = xSql & " FROM M_店舗ﾒﾆｭｰ WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,業態CD FROM M_店舗 WITH(NOLOCK) WHERE 店舗区分=0) TMP_店舗ﾒﾆｭｰ使用店舗"
    xSql = xSql & "  ON M_店舗ﾒﾆｭｰ.企業CD=TMP_店舗ﾒﾆｭｰ使用店舗.企業CD"
    xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD=TMP_店舗ﾒﾆｭｰ使用店舗.店舗CD"
    xSql = xSql & " LEFT JOIN M_店舗ﾒﾆｭｰ部門 WITH(NOLOCK)"
    xSql = xSql & "  ON M_店舗ﾒﾆｭｰ.企業CD=M_店舗ﾒﾆｭｰ部門.企業CD"
    xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD=M_店舗ﾒﾆｭｰ部門.店舗CD"
    xSql = xSql & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD=M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
    xSql = xSql & " LEFT JOIN M_店舗ﾒﾆｭｰ部門 M_店舗ﾒﾆｭｰ部門新 WITH(NOLOCK)"
    xSql = xSql & "  ON M_店舗ﾒﾆｭｰ.企業CD=M_店舗ﾒﾆｭｰ部門新.企業CD"
    xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD=M_店舗ﾒﾆｭｰ部門新.店舗CD"
    xSql = xSql & " AND M_店舗ﾒﾆｭｰ.新ﾒﾆｭｰ部門CD=M_店舗ﾒﾆｭｰ部門新.ﾒﾆｭｰ部門CD"
    xSql = xSql & " LEFT JOIN (SELECT 企業CD, KeyCD, ﾒﾆｭｰCD, MIN(ﾒﾆｭｰ分類CD) ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択 WITH(NOLOCK) WHERE ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 1 GROUP BY 企業CD, KeyCD, ﾒﾆｭｰCD ) WK_ﾒﾆｭｰ分類店舗"
    xSql = xSql & "  ON M_店舗ﾒﾆｭｰ.企業CD=WK_ﾒﾆｭｰ分類店舗.企業CD"
    xSql = xSql & " AND M_店舗ﾒﾆｭｰ.店舗CD=WK_ﾒﾆｭｰ分類店舗.KeyCD"
    xSql = xSql & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_ﾒﾆｭｰ分類店舗.ﾒﾆｭｰCD"
    xSql = xSql & " LEFT JOIN (SELECT 企業CD, KeyCD, ﾒﾆｭｰCD, MIN(ﾒﾆｭｰ分類CD) ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択 WITH(NOLOCK) WHERE ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 2 GROUP BY 企業CD, KeyCD, ﾒﾆｭｰCD ) WK_ﾒﾆｭｰ分類共通"
    xSql = xSql & "  ON M_店舗ﾒﾆｭｰ.企業CD=WK_ﾒﾆｭｰ分類共通.企業CD"
    xSql = xSql & " AND M_店舗ﾒﾆｭｰ.業態CD=WK_ﾒﾆｭｰ分類共通.KeyCD"
    xSql = xSql & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_ﾒﾆｭｰ分類共通.ﾒﾆｭｰCD"
    xSql = xSql & " ) メニューM"
    xSql = xSql & " ON メニューM.企業CD = 実績F.企業CD"
    xSql = xSql & " AND メニューM.店舗CD = 実績F.店舗CD"
    xSql = xSql & " AND メニューM.ﾒﾆｭｰCD = 実績F.ﾒﾆｭｰCD"
    'LEFT JOIN:レシピ展開
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " ("
	xSql = xSql & "	SELECT"
    xSql = xSql & " M_企業食材.企業CD"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",MIN(M_企業食材.企業食材CD) AS 企業食材CD"
    xSql = xSql & ",ﾒﾆｭｰCD"
    xSql = xSql & ",開始日"
    xSql = xSql & ",終了日"
	xSql = xSql & "	FROM M_企業食材 WITH(NOLOCK)"
	xSql = xSql & "	INNER JOIN TMP_レシピ展開_メニュー WITH(NOLOCK)"
	xSql = xSql & "	ON    M_企業食材.企業CD = TMP_レシピ展開_メニュー.企業CD"
	xSql = xSql & "	AND   M_企業食材.企業食材CD = TMP_レシピ展開_メニュー.企業食材CD"
	xSql = xSql & "	INNER JOIN MNT_生産管理ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
	xSql = xSql & "	ON    MNT_生産管理ｺﾝﾄﾛｰﾙ.企業CD = M_企業食材.企業CD"
	xSql = xSql & "	WHERE M_企業食材.企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
	xSql = xSql & "	AND ',' + [MNT_生産管理ｺﾝﾄﾛｰﾙ].[生地用大分類CD] + ',' like '%,' + Convert(Varchar, [M_企業食材].[大分類CD]) + ',%'"
	xSql = xSql & "	AND   TMP_レシピ展開_メニュー.階層番号 = 1"
	xSql = xSql & "	AND   TMP_レシピ展開_メニュー.半製品区分 = 0"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " M_企業食材.企業CD"
    xSql = xSql & ",TMP_レシピ展開_メニュー.店舗CD"
    xSql = xSql & ",ﾒﾆｭｰCD"
    xSql = xSql & ",開始日"
    xSql = xSql & ",終了日"
    xSql = xSql & " ) レシピ食材M"
    xSql = xSql & " ON レシピ食材M.企業CD = 実績F.企業CD"
    xSql = xSql & " AND レシピ食材M.店舗CD = 実績F.店舗CD"
    xSql = xSql & " AND レシピ食材M.ﾒﾆｭｰCD = 実績F.ﾒﾆｭｰCD"
    xSql = xSql & " AND レシピ食材M.開始日 <= 実績F.年月日"
    xSql = xSql & " AND レシピ食材M.終了日 >= 実績F.年月日"
    xSql = xSql & " LEFT JOIN M_企業食材 WITH(NOLOCK)"
    xSql = xSql & " ON レシピ食材M.企業CD = M_企業食材.企業CD"
    xSql = xSql & " AND レシピ食材M.企業食材CD = M_企業食材.企業食材CD"
    xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,廃棄日,廃棄数量 FROM G_ﾒﾆｭｰ廃棄F WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = ? AND 廃棄理由CD = (SELECT ﾒﾆｭｰ廃棄理由CD1 FROM MNT_生産管理ｺﾝﾄﾛｰﾙ WITH(NOLOCK) WHERE 企業CD=?)"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    xSql = xSql & " ) ロス1F"
    xSql = xSql & " ON ロス1F.企業CD = 実績F.企業CD"
    xSql = xSql & " AND ロス1F.店舗CD = 実績F.店舗CD"
    xSql = xSql & " AND ロス1F.ﾒﾆｭｰCD = 実績F.ﾒﾆｭｰCD"
    xSql = xSql & " AND ロス1F.廃棄日 = 実績F.年月日"
    xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,廃棄日,廃棄数量 FROM G_ﾒﾆｭｰ廃棄F WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = ? AND 廃棄理由CD = (SELECT ﾒﾆｭｰ廃棄理由CD2 FROM MNT_生産管理ｺﾝﾄﾛｰﾙ WITH(NOLOCK) WHERE 企業CD=?)"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    xSql = xSql & " ) ロス2F"
    xSql = xSql & " ON ロス2F.企業CD = 実績F.企業CD"
    xSql = xSql & " AND ロス2F.店舗CD = 実績F.店舗CD"
    xSql = xSql & " AND ロス2F.ﾒﾆｭｰCD = 実績F.ﾒﾆｭｰCD"
    xSql = xSql & " AND ロス2F.廃棄日 = 実績F.年月日"
    xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,廃棄日,廃棄数量 FROM G_ﾒﾆｭｰ廃棄F WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = ? AND 廃棄理由CD = (SELECT ﾒﾆｭｰ廃棄理由CD3 FROM MNT_生産管理ｺﾝﾄﾛｰﾙ WITH(NOLOCK) WHERE 企業CD=?)"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    xSql = xSql & " ) ロス3F"
    xSql = xSql & " ON ロス3F.企業CD = 実績F.企業CD"
    xSql = xSql & " AND ロス3F.店舗CD = 実績F.店舗CD"
    xSql = xSql & " AND ロス3F.ﾒﾆｭｰCD = 実績F.ﾒﾆｭｰCD"
    xSql = xSql & " AND ロス3F.廃棄日 = 実績F.年月日"
    xSql = xSql & " WHERE 実績F.[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD, numeric(8, 0)
    If aplngShiteiKbn = P_CON_KBN_SHITEI_SINGLE And aplngKikanKbn = P_CON_KBN_KIKAN_HIDUKE Then
        xSql = xSql & " AND 実績F.[年月日] = ?"
        Call xParameterList.AddVarchar(apdateRangeDateFrom, 10) '対象期間FROM, varchar(10)
    Else
        xSql = xSql & " AND 実績F.[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateRangeDateFrom, 10) '対象期間FROM, varchar(10)
        Call xParameterList.AddVarchar(apdateRangeDateTo, 10) '対象期間TO, varchar(10)
    End If

    xSql = xSql & " AND (実績F.[店内生産数] > 0 OR [持込み数] > 0 OR [売価金額] <> 0)"
    If apblnIsTenpo Then
        xSql = xSql & " AND 実績F.[店舗CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)          '店舗CD, numeric(4,0)
    Else
        If aplngSelectChikuCd <> 0 Then
            xSql = xSql & " AND [WK_店舗].[地区CD] = ?"
            Call xParameterList.AddNumeric(aplngSelectChikuCd, 4, 0)    '地区CD, numeric(4, 0)
        End If
        If aplngSelectGyotaiCd <> 0 Then
            xSql = xSql & " AND [WK_店舗].[業態CD] = ? "
            Call xParameterList.AddNumeric(aplngSelectGyotaiCd, 4, 0)   '業態CD, numeric(4, 0)
        End If
    End If
    If aplngSelectMenuGroupCd <> 0 Then
        xSql = xSql & " AND メニューM.[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = ?"
        Call xParameterList.AddNumeric(aplngSelectMenuGroupCd, 4, 0)        'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, numeric(4, 0)
    End If
    If aplngSelectMenuBumonCd <> 0 Then
        xSql = xSql & " AND メニューM.[ﾒﾆｭｰ部門CD] = ?"
        Call xParameterList.AddNumeric(aplngSelectMenuBumonCd, 4, 0)        'ﾒﾆｭｰ部門CD, numeric(4, 0)
    End If
    If apstrKijiName <> "" Then
        xSql = xSql & " AND M_企業食材.[企業食材名称] LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrKijiName & "%", 52)                 '生地名, varchar(52)
    End If

    Select Case aplngMenuCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        '値指定
        If apstrMenuCodeFrom <> "" Then
            xSql = xSql & " AND メニューM.[ﾒﾆｭｰCD] = ?"
            Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)    'ﾒﾆｭｰCD, varchar(20)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        '前方一致
        If apstrMenuCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, メニューM.[ﾒﾆｭｰCD]) LIKE ?"
            Call xParameterList.AddVarchar(apstrMenuCodeFrom & "%", 21) 'ﾒﾆｭｰCD, varchar(20)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        '範囲指定
        If apstrMenuCodeFrom <> "" Then
            xSql = xSql & " AND メニューM.[ﾒﾆｭｰCD] >= ?"
            Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)    'ﾒﾆｭｰCD, varchar(20)
        End If
        If apstrMenuCodeTo <> "" Then
            xSql = xSql & " AND メニューM.[ﾒﾆｭｰCD] <= ?"
            Call xParameterList.AddVarchar(apstrMenuCodeTo, 20)      'ﾒﾆｭｰCD, varchar(20)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        '複数指定
        If apstrMenuCode <> "" Then
            xArray = Split(apstrMenuCode, vbLf)
            xSql = xSql & " AND メニューM.[ﾒﾆｭｰCD] IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)        'ﾒﾆｭｰCD, varchar(20)
            Next
            xSql = xSql & ")"
        End If
    End Select


    If apstrMenuName <> "" Then
        xSql = xSql & " AND CASE WHEN [新予約日] > 実績F.[年月日] THEN [ﾒﾆｭｰ名称] ELSE [新ﾒﾆｭｰ名称] END LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrMenuName & "%", 52)  'ﾒﾆｭｰ名称, varchar(50)
    End If
    xSql = xSql & " ) WK_ﾒﾆｭｰ"
    'GROUP BY
    xSql = xSql & " GROUP BY"
    xSql = xSql & " WK_ﾒﾆｭｰ.店舗CD"
    xSql = xSql & ",WK_ﾒﾆｭｰ.店舗名称"
    xSql = xSql & ",WK_ﾒﾆｭｰ.ﾒﾆｭｰCD"
    xSql = xSql & ",ﾒﾆｭｰ名称"
    xSql = xSql & ",ﾒﾆｭｰ部門CD"
    xSql = xSql & ",ﾒﾆｭｰ部門名称"
    xSql = xSql & ",生地CD"
    xSql = xSql & ",生地名称"
    xSql = xSql & ",ﾒﾆｭｰ分類1"
    xSql = xSql & ",新旧メニューフラグ"
    xSql = xSql & ",企業CDL"
    xSql = xSql & ",企業名称L"
    xSql = xSql & ",企業名称R"
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        If xDBResult.RecordCnt = 0 Then
            aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Else
            afInsertWork_MeisaiSearch = True
        End If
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


Function afInsertWork_MeisaiSearch_Sum()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Sum
'*  機能概要    : 検索結果をワークテーブルに登録(総合計用)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWork_MeisaiSearch_Sum = False
    
    Set xParameterList = New ParameterList
    'SQL文

    xSql = ""
    xSql = xSql & "INSERT INTO [SVC_生産実績表] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[対象期間]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
    xSql = xSql & ",[生地CD]"
    xSql = xSql & ",[生地名称]"
    xSql = xSql & ",[ﾒﾆｭｰ分類1]"
    xSql = xSql & ",[売価]"
    xSql = xSql & ",[生産原価]"
    xSql = xSql & ",[持込み原価]"
    xSql = xSql & ",[持込み数]"
    xSql = xSql & ",[店内生産数]"
    xSql = xSql & ",[持出し数]"
    xSql = xSql & ",[合計数]"
    xSql = xSql & ",[合計金額]"
    xSql = xSql & ",[ﾛｽ1数]"
    xSql = xSql & ",[ﾛｽ1金額]"
    xSql = xSql & ",[ﾛｽ2数]"
    xSql = xSql & ",[ﾛｽ2金額]"
    xSql = xSql & ",[ﾛｽ3数]"
    xSql = xSql & ",[ﾛｽ3金額]"
    xSql = xSql & ",[原価金額]"
    xSql = xSql & ",[明細罫線出力ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS SESSIONID"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & ",? AS 作成日時"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & ",? AS サーバー名"
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & ",企業CD AS 企業CD"
    xSql = xSql & ",企業CDL AS 企業CDL"
    xSql = xSql & ",企業名称L AS 企業名称L"
    xSql = xSql & ",企業名称R AS 企業名称R"
    xSql = xSql & ",99999 AS 店舗CD"
    xSql = xSql & ",'総合計' AS 店舗名称"

    xSql = xSql & ",[対象期間] AS 対象期間"
    xSql = xSql & ",[ﾒﾆｭｰCD] AS ﾒﾆｭｰCD"
    xSql = xSql & ",[ﾒﾆｭｰ名称] AS ﾒﾆｭｰ名称"
    xSql = xSql & ",[ﾒﾆｭｰ部門CD] AS ﾒﾆｭｰ部門CD"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称] AS ﾒﾆｭｰ部門名称"
    xSql = xSql & ",[生地CD] AS 生地CD" 
    xSql = xSql & ",[生地名称] AS 生地名称" 
    xSql = xSql & ",[ﾒﾆｭｰ分類1] AS ﾒﾆｭｰ分類1" 
    xSql = xSql & ",MAX([売価]) AS 売価"
    xSql = xSql & ",MAX([生産原価]) AS 生産原価"
    xSql = xSql & ",MAX([持込み原価]) AS 持込み原価"
    xSql = xSql & ",SUM([持込み数]) AS 持込み数"
    xSql = xSql & ",SUM([店内生産数]) AS 店内生産数"
    xSql = xSql & ",SUM([持出し数]) AS 持出し数"
    xSql = xSql & ",SUM([合計数]) AS 合計数"
    xSql = xSql & ",SUM([合計金額]) AS 合計金額"
    xSql = xSql & ",SUM([ﾛｽ1数]) AS ﾛｽ1数"
    xSql = xSql & ",SUM([ﾛｽ1金額]) AS ﾛｽ1金額"
    xSql = xSql & ",SUM([ﾛｽ2数]) AS ﾛｽ2数"
    xSql = xSql & ",SUM([ﾛｽ2金額]) AS ﾛｽ2金額"
    xSql = xSql & ",SUM([ﾛｽ3数]) AS ﾛｽ3数"
    xSql = xSql & ",SUM([ﾛｽ3金額]) AS ﾛｽ3金額"
    xSql = xSql & ",SUM([原価金額]) AS 原価金額"

    xSql = xSql & ",0 AS 明細罫線出力フラグ"
    xSql = xSql & ",? AS ﾕｰｻﾞID"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)          'ﾕｰｻﾞID, varchar(8)

    xSql = xSql & " FROM [SVC_生産実績表] 実績F WITH(NOLOCK)"

    xSql = xSql & " WHERE 実績F.[SESSIONID] = ?"
    xSql = xSql & " AND   実績F.[作成日時] = ?"
    xSql = xSql & " AND   実績F.[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)

    'GROUP BY
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 企業CD"
    xSql = xSql & ",企業CDL"
    xSql = xSql & ",企業名称L"
    xSql = xSql & ",企業名称R"
    xSql = xSql & ",対象期間"
    xSql = xSql & ",ﾒﾆｭｰCD"
    xSql = xSql & ",ﾒﾆｭｰ名称"
    xSql = xSql & ",ﾒﾆｭｰ部門CD"
    xSql = xSql & ",ﾒﾆｭｰ部門名称"
    xSql = xSql & ",生地CD"
    xSql = xSql & ",生地名称"
    xSql = xSql & ",ﾒﾆｭｰ分類1"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Sum(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Sum = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch_Sum = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateWork_MeisaiSearch_Gyo()
'************************************************************************
'*  関数名      : Function afUpdateWork_MeisaiSearch_Gyo
'*  機能概要    :ワークに 罫線表示するためのフラグを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateWork_MeisaiSearch_Gyo = False
    
    Set xParameterList = New ParameterList
    'SQL文

    xSql = ""
    xSql = xSql & " UPDATE [SVC_生産実績表] SET"
    xSql = xSql & " [明細罫線出力ﾌﾗｸﾞ] = 1"

    xSql = xSql & " FROM ("
    xSql = xSql & " SELECT "
    xSql = xSql & " RANK() OVER (PARTITION BY [店舗名称]"
    xSql = xSql & " ORDER BY [店舗CD]"

    Select Case aplngHyojiKbn
    Case P_CON_KBN_SORT_KIJI            '生地・分類順
        xSql = xSql & ",生地CD, ﾒﾆｭｰ分類1, ﾒﾆｭｰCD"
    Case P_CON_KBN_SORT_MENUCODE        'ﾒﾆｭｰｺｰﾄﾞ順
        xSql = xSql & ",ﾒﾆｭｰCD"
    Case P_CON_KBN_SORT_TENPO           '店舗生産数量順
        xSql = xSql & ",店内生産数"
    Case P_CON_KBN_SORT_SELL            '販売数量順
        xSql = xSql & ",販売数量"
    Case P_CON_KBN_SORT_SEND            '持出し数量順
        xSql = xSql & ",持出し数"
    Case P_CON_KBN_SORT_RECEIVE         '持込み数量順
        xSql = xSql & ",持込み数"
    Case P_CON_KBN_SORT_GENKA_KINGAKU   '原価金額順
        xSql = xSql & ",原価金額"
    Case P_CON_KBN_SORT_GENKA_RATE      '原価率順
        xSql = xSql & ",原価率"
    Case P_CON_KBN_SORT_LOSS_KINGAKU    'ロス金額順
        xSql = xSql & ",ロス合計金額"
    Case P_CON_KBN_SORT_LOSS_AMOUNT     'ロス率順
        xSql = xSql & ",ロス合計数"
    End Select
    If aplngSortKbn = P_CON_KBN_SORT_ASC Then
        xSql = xSql & " ASC"
    Else
        xSql = xSql & " DESC"
    End If
    If aplngHyojiKbn <> P_CON_KBN_SORT_KIJI Then
        xSql = xSql & ", 生地CD, ﾒﾆｭｰ分類1"
        If aplngHyojiKbn <> P_CON_KBN_SORT_MENUCODE Then
            xSql = xSql & ", ﾒﾆｭｰCD"
        End If
    End If
    xSql = xSql & ",ﾒﾆｭｰ部門CD"
    xSql = xSql & ",ﾒﾆｭｰ名称"
    xSql = xSql & " ) AS 行番号"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
    xSql = xSql & ",[生地CD]"
    xSql = xSql & ",[ﾒﾆｭｰ分類1]"
    xSql = xSql & " FROM SVC_生産実績表 WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND   [作成日時] = ?"
    xSql = xSql & " AND   [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " )"
    xSql = xSQl & " 実績F"

    xSql = xSql & " WHERE 実績F.[SESSIONID] = [SVC_生産実績表].[SESSIONID]"
    xSql = xSql & " AND   実績F.[作成日時] = [SVC_生産実績表].[作成日時]"
    xSql = xSql & " AND   実績F.[サーバー名] = [SVC_生産実績表].[サーバー名]"
    xSql = xSql & " AND   実績F.[企業CD] = [SVC_生産実績表].[企業CD]"
    xSql = xSql & " AND   実績F.[店舗CD] = [SVC_生産実績表].[店舗CD]"
    xSql = xSql & " AND   実績F.[ﾒﾆｭｰCD] = [SVC_生産実績表].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND   実績F.[ﾒﾆｭｰ名称] = [SVC_生産実績表].[ﾒﾆｭｰ名称]"
    xSql = xSql & " AND   実績F.[ﾒﾆｭｰ部門CD] = [SVC_生産実績表].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & " AND   実績F.[ﾒﾆｭｰ部門名称] = [SVC_生産実績表].[ﾒﾆｭｰ部門名称]"
    xSql = xSql & " AND   実績F.[生地CD] = [SVC_生産実績表].[生地CD]"
    xSql = xSql & " AND   実績F.[ﾒﾆｭｰ分類1] = [SVC_生産実績表].[ﾒﾆｭｰ分類1]"
    
    xSql = xSql & " AND   行番号 % 3 = 0"

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_MeisaiSearch_Gyo(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_MeisaiSearch_Gyo = True
    Case Else
        'SQL_NG
        afUpdateWork_MeisaiSearch_Gyo = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

%>
