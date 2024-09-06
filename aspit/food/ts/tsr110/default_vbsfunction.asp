<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*              : Rev 18.6.6  レスポンス改善 by 末永
'*              : Rev 23.10.3 V2A9-951 食材別推移表タイムアウトエラー対応 (help-10234) by tamura
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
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
    Case P_CON_RESULT_CODE_DAIBUNRUI_MASTER_NONE
        '"大分類マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "食材大分類")
    Case P_CON_RESULT_CODE_BUMON_MASTER_NONE
        '"部門マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "部門")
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
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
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
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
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


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : (画面表示(kensakuLoad_meisai)・プレビュー表示(kensakuAjax_preview)にて使用)
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
Dim xWorkRegistFlg
    xWorkRegistFlg = False
    
    afInsertWork_MeisaiSearch = False
    '--------------------------------------------------------
    ' 【実績】検索結果を部門単位で全てワークテーブルに登録
    '--------------------------------------------------------
    If aplngMeisaiTanni = P_CON_MEISAI_BUMON Or aplngMeisaiTanni = P_CON_MEISAI_TENPOBUMON Then
        If Not afInsertWork_MeisaiSearch_FromJisseki(P_CON_REGIST_WORK_SYUYAKU_BUMON) Then
            Exit Function
        End If
        xWorkRegistFlg = True
    End If
        
    '--------------------------------------------------------
    '  【実績orWork】検索結果を店舗単位で全てワークテーブルに登録
    '--------------------------------------------------------
    If aplngMeisaiTanni <> P_CON_MEISAI_BUMON Then
        If xWorkRegistFlg = True Then
            If Not afInsertWork_MeisaiSearch_FromWkTbl(P_CON_REGIST_WORK_SYUYAKU_TENPO) Then
                Exit Function
            End If
        Else
            If Not afInsertWork_MeisaiSearch_FromJisseki(P_CON_REGIST_WORK_SYUYAKU_TENPO) Then
                Exit Function
            End If
            xWorkRegistFlg = True
        End If
    End If

    '''店舗ログイン時以外、以降集計を検索条件の判断によって行う
    If Not apblnIsTenpo Then
        '--------------------------------------------------------
        '  【Work】検索結果を地区or業態単位で全てワークテーブルに登録
        '--------------------------------------------------------
        If aplngChikuKei = P_CON_CHIKUKEI_ARI Then
            If Not afInsertWork_MeisaiSearch_FromWkTbl(P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI) Then
                Exit Function
            End If
        End If

        '--------------------------------------------------------
        '  【Work】検索結果を総合計集約で全てワークテーブルに登録
        '--------------------------------------------------------
        If aplngSouGoukei = P_CON_SOUGOUKEI_ARI Then
            If Not afInsertWork_MeisaiSearch_FromWkTbl(P_CON_REGIST_WORK_SYUYAKU_SOUGOKEI) Then
                Exit Function
            End If
        End If

        '--------------------------------------------------------
        '  【Work】明細無しの場合、明細を削除
        '--------------------------------------------------------
        If aplngMeisaiTanni = P_CON_MEISAI_NASHI Then
            If Not afDeleteWork_MeisaiSearch_MeisaiTanni() Then
                Exit Function
            End If
        End If
    End If

    afInsertWork_MeisaiSearch = True
End Function


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :(画面表示(kensakuLoad_meisai)・プレビュー表示(kensakuAjax_preview)にて使用)
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [SVS_食材別仕入高推移_2016] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)
    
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


Function afInsertWork_MeisaiSearch_FromJisseki(ByVal vSyuyakuTanni)
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_FromJisseki
'*  機能概要    : 検索結果を実績データより指定単位で集約しワークテーブルに登録
'*  引数        : vSyuyakuTanni : ワーク登録時の集約単位
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*              : Rev 18.6.6  レスポンス改善 by 末永
'*              : Rev 23.10.3 V2A9-951 食材別推移表タイムアウトエラー対応 (help-10234) by tamura
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xObjSelectItem
    Dim xstrJoinSql         '帳票表示設定情報取得用の結合SQL
    Dim xstrItemKigyoL_CD   '表示項目名_企業LCD
    Dim xstrItemKigyoL_NM   '表示項目名_企業L名称
    Dim xstrItemKigyoR_Disp '表示項目名_企業R
    Dim xstrItemTenpoNM     '表示項目名_店舗名称
    
    afInsertWork_MeisaiSearch_FromJisseki = False
 
    '店舗ログインの場合
    If apblnIsTenpo Then
        '表示順の取得
        If Not afGetHyoujijun() Then Exit Function
    End If
       
    ' 帳票表示設定の取得
    If Not cfGetRptDispConf(aplngLogonKigyoCd, aplngLogonTenpoCd, apstrWkComType, "M_店舗", "企業CD", "店舗CD", _
                            xstrJoinSql, xstrItemKigyoL_CD, xstrItemKigyoL_NM, xstrItemKigyoR_Disp, xstrItemTenpoNM, False) Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If

    '企業店舗食材サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_KigyoItem = True	
	xObjSelectItem.Select_ShiiresakiItem = True	
	xObjSelectItem.Select_BaikaItem = True	
    If aplngKigyoCode <> "0" Then
        xObjSelectItem.Condition_KigyoCd = aplngKigyoCode
    End If
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVS_食材別仕入高推移_2016] ( "
    xSql = xSql & "  [SESSIONID] "
    xSql = xSql & "  , [作成日時] "
    xSql = xSql & "  , [ｻｰﾊﾞｰ名] "
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [企業名称] "
    xSql = xSql & "  , [企業CDL] "
    xSql = xSql & "  , [企業名称L] "
    xSql = xSql & "  , [地区CD] "
    xSql = xSql & "  , [地区名] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [店舗名] "
    xSql = xSql & "  , [企業名称R] "
    xSql = xSql & "  , [部門CD] "
    xSql = xSql & "  , [部門名] "
    xSql = xSql & "  , [大分類CD] "
    xSql = xSql & "  , [中分類CD] "
    xSql = xSql & "  , [食材CD] "
    xSql = xSql & "  , [食材名称] "
    If apblnIsTenpo Then
        xSql = xSql & "  , [構成比母数金額] "
    End If
    If apblnHyojiTanka_Tenpo Then
        xSql = xSql & "  , [店舗構成比母数金額] "
    End If
    If apblnHyojiTanka_Honbu Then
        xSql = xSql & "  , [本部構成比母数金額] "
    End If
    If apblnIsTenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計金額] "
        Next
    End If
    If apblnHyojiTanka_Tenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計店舗金額] "
        Next
    End If
    If apblnHyojiTanka_Honbu Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計本部金額] "
        Next
    End If
    For xIdx = 1 to 13
        xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計数量] "
    Next
    If apblnIsTenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計平均単価] "
        Next
    End If
    If apblnHyojiTanka_Tenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計平均店舗単価] "
        Next
    End If
    If apblnHyojiTanka_Honbu Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計平均本部単価] "
        Next
    End If
    For xIdx = 1 to 13
        xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "] "
    Next
    xSql = xSql & "  , [単価] "
    xSql = xSql & "  , [種別名称] "
    xSql = xSql & "  , [明細名称] "
    If apblnIsTenpo Then
        xSql = xSql & "  , [合計金額] "
    End If
    If apblnHyojiTanka_Tenpo Then
        xSql = xSql & "  , [合計店舗金額] "
    End If
    If apblnHyojiTanka_Honbu Then
        xSql = xSql & "  , [合計本部金額] "
    End If
    xSql = xSql & "  , [合計数量] "
    xSql = xSql & "  , [単位] "
    xSql = xSql & "  , [規格] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "    ? AS SESSIONID "
    xSql = xSql & "  , ? AS 作成日時 "
    xSql = xSql & "  , ? AS ｻｰﾊﾞｰ名 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)
    xSql = xSql & "  , TMP_実績.[企業CD] "
    xSql = xSql & "  , TMP_実績.[企業名称] "
    xSql = xSql & "  , TMP_実績.[企業CDL]"
    xSql = xSql & "  , TMP_実績.[企業名称L]"
    xSql = xSql & "  , TMP_実績.[地区CD] "
    xSql = xSql & "  , TMP_実績.[地区名称] "
    xSql = xSql & "  , TMP_実績.[店舗CD] "
    xSql = xSql & "  , TMP_実績.[店舗名称] "
    xSql = xSql & "  , TMP_実績.[企業名称R]"
    xSql = xSql & "  , TMP_実績.[部門CD] "
    xSql = xSql & "  , TMP_実績.[部門名称] "
    xSql = xSql & "  , TMP_実績.[大分類CD] "
    xSql = xSql & "  , TMP_実績.[中分類CD] "
    xSql = xSql & "  , TMP_実績.[企業食材CD] "
    xSql = xSql & "  , TMP_実績.[企業食材名称] "
    If apblnIsTenpo Then
        xSql = xSql & "  , TMP_集計.[構成比母数金額] "
    End If
    If apblnHyojiTanka_Tenpo Then
        xSql = xSql & "  , TMP_集計.[店舗構成比母数金額] "
    End If
    If apblnHyojiTanka_Honbu Then
        xSql = xSql & "  , TMP_集計.[本部構成比母数金額] "
    End If
    If apblnIsTenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計金額] "
        Next
    End If
    If apblnHyojiTanka_Tenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計店舗金額] "
        Next
    End If
    If apblnHyojiTanka_Honbu Then
        For xIdx = 1 to 13
            xSql = xSql & "  , TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計本部金額] "
        Next
    End If
    For xIdx = 1 to 13
        xSql = xSql & "  , ROUND(TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計数量],0) "
    Next
    If apblnIsTenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , CASE WHEN TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計金額] <> 0 AND TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計数量] <> 0"
            xSql = xSql & "         THEN ROUND(TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計金額] / TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計数量],0) "
            xSql = xSql & "         ELSE 0 "
            xSql = xSql & "         END    AS [月" & RIGHT("0" & xIdx,2) & "計平均単価] "
        Next
    End If
    If apblnHyojiTanka_Tenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , CASE WHEN TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計店舗金額] <> 0 AND TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計数量] <> 0"
            xSql = xSql & "         THEN ROUND(TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計店舗金額] / TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計数量],0) "
            xSql = xSql & "         ELSE 0 "
            xSql = xSql & "         END    AS [月" & RIGHT("0" & xIdx,2) & "計平均店舗単価] "
        Next
    End If
    If apblnHyojiTanka_Honbu Then
        For xIdx = 1 to 13
            xSql = xSql & "  , CASE WHEN TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計本部金額] <> 0 AND TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計数量] <> 0"
            xSql = xSql & "         THEN ROUND(TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計本部金額] / TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計数量],0) "
            xSql = xSql & "         ELSE 0 "
            xSql = xSql & "         END    AS [月" & RIGHT("0" & xIdx,2) & "計平均本部単価] "
        Next
    End If
    For xIdx = 1 to 13
        xSql = xSql & "  , TMP_実績.[月" & RIGHT("0" & xIdx,2) & "] "
    Next
    xSql = xSql & "  , TMP_実績.[単価] "
    xSql = xSql & "  , " & cfIIf(aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU,"'地区'","'業態'") & " AS [種別名称] "
    Select Case vSyuyakuTanni
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON
        xSql = xSql & "  , '部門' AS [明細名称] "
    Case Else
        xSql = xSql & "  , '店舗' AS [明細名称] "
    End Select
    If apblnIsTenpo Then
        xSql = xSql & "  , "
        For xIdx = 1 to 13
            xSql = xSql & cfIIf( xIdx <> 1 ," + ","")
            xSql = xSql & "  TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計金額] "
        Next
        xSql = xSql & " AS [合計金額] "
    End If
    If apblnHyojiTanka_Tenpo Then
        xSql = xSql & "  , "
        For xIdx = 1 to 13
            xSql = xSql & cfIIf( xIdx <> 1 ," + ","")
            xSql = xSql & "  TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計店舗金額] "
        Next
        xSql = xSql & " AS [合計店舗金額] "
    End If
    If apblnHyojiTanka_Honbu Then
        xSql = xSql & "  , "
        For xIdx = 1 to 13
            xSql = xSql & cfIIf( xIdx <> 1 ," + ","")
            xSql = xSql & "  TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計本部金額] "
        Next
        xSql = xSql & " AS [合計本部金額] "
    End If
    xSql = xSql & "  , "
    For xIdx = 1 to 13
        xSql = xSql & cfIIf( xIdx <> 1 ," + ","")
        xSql = xSql & "  TMP_実績.[月" & RIGHT("0" & xIdx,2) & "計数量] "
    Next
    xSql = xSql & " AS [合計数量] "
    xSql = xSql & "  , TMP_実績.単位名称 AS [単位] "
    xSql = xSql & "  , TMP_実績.規格 AS [規格] "
    xSql = xSql & "  FROM ( "
    '---TMP_実績クエリ生成
    xSql = xSql & " SELECT "
    If Not( aplngFcMode = G_CON_FC_MODE_SVR And vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_SOUGOKEI ) Then
        xSql = xSql & " 仕入月次実績集約.企業CD "
    Else
        xSql = xSql & " ? AS 企業CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE_KIGYO,8,0) 'CD MAX値, numeric(8,0))
    End If
    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        xSql = xSql & "  , M_企業.企業略称 AS 企業名称 "
    Else
        xSql = xSql & "  , '' AS 企業名称 "
    End If
    xSql = xSql & "  ," & xstrItemKigyoL_CD & " AS [企業CDL]"
    xSql = xSql & "  ," & xstrItemKigyoL_NM & " AS [企業名称L]"
    xSql = xSql & "  ," & xstrItemKigyoR_Disp & " AS [企業名称R]"
    xSql = xSql & "  , " & cfIIf(aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU,"M_地区.地区CD","M_業態.業態CD") & " AS 地区CD "
    xSql = xSql & "  , " & cfIIf(aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU,"M_地区.地区名称","M_業態.業態名称") & " AS 地区名称 "

    '店舗CD , 店舗名称
    xSql = xSql & ",仕入月次実績集約.店舗CD "
    xSql = xSql & ",M_店舗.店舗名称 "
    
    '部門CD , 部門名称
    Select Case vSyuyakuTanni
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON
        xSql = xSql & ",仕入月次実績集約.部門CD "
        xSql = xSql & ",ISNULL(M_部門.部門名称,'') AS 部門名称 "
    Case Else
        xSql = xSql & ", ? AS 部門CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        xSql = xSql & ",'' AS 部門名称 "
    End Select

    xSql = xSql & ",仕入月次実績集約.企業食材CD "
    xSql = xSql & ",仕入月次実績集約.企業食材名称 "
    xSql = xSql & ",仕入月次実績集約.大分類CD "
    xSql = xSql & ",仕入月次実績集約.中分類CD "

    For xIdx = 1 to 13
        xSql = xSql & ",SUM(仕入月次実績集約.月" & RIGHT("0" & xIdx,2) & "仕入実績金額) AS 月" & RIGHT("0" & xIdx,2) & "計金額 "
    Next
    For xIdx = 1 to 13
        xSql = xSql & ",SUM(仕入月次実績集約.月" & RIGHT("0" & xIdx,2) & "店舗仕入実績金額) AS 月" & RIGHT("0" & xIdx,2) & "計店舗金額 "
    Next
    For xIdx = 1 to 13
        xSql = xSql & ",SUM(仕入月次実績集約.月" & RIGHT("0" & xIdx,2) & "本部仕入実績金額) AS 月" & RIGHT("0" & xIdx,2) & "計本部金額 "
    Next
    For xIdx = 1 to 13
        xSql = xSql & ",SUM(仕入月次実績集約.月" & RIGHT("0" & xIdx,2) & "仕入実績数量) AS 月" & RIGHT("0" & xIdx,2) & "計数量 "
    Next
    For xIdx = 1 to 13
        If Left(DateAdd("m",xIdx-1,apdateShiireDateFrom),7) <= apdateShiireDateTo Then
            xSql = xSql & ",? AS 月" & RIGHT("0" & xIdx,2)
            Call xParameterList.AddNumeric(Mid(DateAdd("m",xIdx-1,apdateShiireDateFrom),6,2), 2,0) '仕入年月(From), numeric(2,0)
        Else
            xSql = xSql & ",0 AS 月" & RIGHT("0" & xIdx,2)
        End If
    Next
    xSql = xSql & "  , '' AS 単位名称 "
    xSql = xSql & "  , 0  AS 単価 "
    xSql = xSql & "  , '' AS 規格 "

    xSql = xsql & "  FROM ( SELECT "
    xSql = xsql & "         S_仕入月次実績F.[企業CD] "
    xSql = xsql & "       , S_仕入月次実績F.[店舗CD] "
    xSql = xsql & "       , S_仕入月次実績F.[部門CD] "
    xSql = xsql & "       , S_仕入月次実績F.[企業食材CD] "
    xSql = xSql & "       , '' AS 企業食材名称 "
    xSql = xSql & "       , 0 AS 大分類CD "
    xSql = xSql & "       , 0 AS 中分類CD "
    If Not ( apblnIsTenpo Or aplngFcMode = G_CON_FC_MODE_SVR ) Then
        For xIdx = 1 to 13
            xSql = xsql & "      , SUM( CASE WHEN 仕入年月 = ? "
            xSql = xsql & "             THEN S_仕入月次実績F.仕入実績金額 "
            xSql = xsql & "             ELSE 0 END "
            xSql = xsql & "        ) AS 月" & RIGHT("0" & xIdx,2) & "仕入実績金額 "
            Call xParameterList.AddVarchar(LEFT(DateAdd("m",xIdx-1,apdateShiireDateFrom),7), 7) '仕入年月(From), varchar(7))
        Next
    Else
        For xIdx = 1 to 13
            xSql = xsql & "      , SUM( CASE WHEN 仕入年月 = ? "
            xSql = xsql & "             THEN S_仕入月次実績F.店舗仕入実績金額 "
            xSql = xsql & "             ELSE 0 END "
            xSql = xsql & "        ) AS 月" & RIGHT("0" & xIdx,2) & "仕入実績金額 "
            Call xParameterList.AddVarchar(LEFT(DateAdd("m",xIdx-1,apdateShiireDateFrom),7), 7) '仕入年月(From), varchar(7))
        Next
    End If
    For xIdx = 1 to 13
            xSql = xsql & "      , SUM( CASE WHEN 仕入年月 = ? "
            xSql = xsql & "             THEN S_仕入月次実績F.店舗仕入実績金額 "
            xSql = xsql & "             ELSE 0 END "
            xSql = xsql & "        ) AS 月" & RIGHT("0" & xIdx,2) & "店舗仕入実績金額 "
            Call xParameterList.AddVarchar(LEFT(DateAdd("m",xIdx-1,apdateShiireDateFrom),7), 7) '仕入年月(From), varchar(7))
    Next
    For xIdx = 1 to 13
            xSql = xsql & "      , SUM( CASE WHEN 仕入年月 = ? "
            xSql = xsql & "             THEN S_仕入月次実績F.仕入実績金額 "
            xSql = xsql & "             ELSE 0 END "
            xSql = xsql & "        ) AS 月" & RIGHT("0" & xIdx,2) & "本部仕入実績金額 "
            Call xParameterList.AddVarchar(LEFT(DateAdd("m",xIdx-1,apdateShiireDateFrom),7), 7) '仕入年月(From), varchar(7))
    Next
    For xIdx = 1 to 13
        xSql = xSql & ",SUM(CASE WHEN 仕入年月 = ? THEN S_仕入月次実績F.仕入実績数量 ELSE 0 END) AS 月" & RIGHT("0" & xIdx,2) & "仕入実績数量 "
        Call xParameterList.AddVarchar(LEFT(DateAdd("m",xIdx-1,apdateShiireDateFrom),7), 7) '仕入年月(From), varchar(7))
    Next
    xSql = xSql & "     FROM S_仕入月次実績F WITH(NOLOCK) "
    '食材に関する検索条件が指定された場合にのみJOIN
    If apstrShokuzaiCodeFrom <> "" Or apstrShokuzaiCodeTo <> "" Or apstrShokuzaiCode <> "" Or apstrShokuzaiName <> "" Or LEFT(apstrDaiBunruiCodeCsv,1) <> "0" Then
        xSql = xSql & "  INNER JOIN M_企業食材 WITH(NOLOCK) "
        xSql = xSql & "   ON S_仕入月次実績F.企業CD     = M_企業食材.企業CD "
        xSql = xSql & "  AND S_仕入月次実績F.企業食材CD = M_企業食材.企業食材CD "
    End If

    xSql = xSql & "  INNER JOIN ( "
    xSql = xSql & "       SELECT 企業CD , 店舗CD FROM (  "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngKigyoCode, apstrTenpoCodeCsv, xParameterList)
    xSql = xSql & "       ) TMP GROUP BY 企業CD , 店舗CD   "
    xSql = xSql & "  ) WK_選択店舗 "
    xSql = xSql & "     ON S_仕入月次実績F.企業CD = WK_選択店舗.企業CD "
    xSql = xSql & "    AND S_仕入月次実績F.店舗CD = WK_選択店舗.店舗CD "
    'Where:仕入年月
    xSql = xSql & " WHERE S_仕入月次実績F.仕入年月 BETWEEN ? AND ? "
    Call xParameterList.AddVarchar(apdateShiireDateFrom, 7) '仕入年月(From), varchar(7)
    Call xParameterList.AddVarchar(apdateShiireDateTo, 7)   '仕入年月(To)  , varchar(7)
    
    'Where:仕入先CD
    If aplngShiiresakiCode <> 0 Then
        xSql = xSql & " AND S_仕入月次実績F.仕入先CD = ? "
	    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8, 0)		'仕入先CD:Numeric(8, 0)
    End If

    xSql = xSql & afGetWhereSql_Jisseki("M_企業食材",xParameterList)
    xSql = xsql & "     GROUP BY "
    xSql = xsql & "      S_仕入月次実績F.[企業CD] "
    xSql = xsql & "      , S_仕入月次実績F.[店舗CD] "
    xSql = xsql & "      , S_仕入月次実績F.[部門CD] "
    xSql = xsql & "      , S_仕入月次実績F.[企業食材CD] "
    xSql = xSql & " ) AS 仕入月次実績集約 "

    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        xSql = xSql & "  INNER JOIN M_企業 WITH(NOLOCK) "
        xSql = xSql & "   ON 仕入月次実績集約.企業CD = M_企業.企業CD "
    End If
    xSql = xSql & "  INNER JOIN M_店舗 WITH(NOLOCK) "
    xSql = xSql & "   ON 仕入月次実績集約.企業CD = M_店舗.企業CD "
    xSql = xSql & "  AND 仕入月次実績集約.店舗CD = M_店舗.店舗CD "
    xSql = xSql & xstrJoinSql
    If aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU Then
        '出力単位が「地区別」の場合
        xSql = xSql & "  INNER JOIN M_地区 WITH(NOLOCK) "
        xSql = xSql & "   ON 仕入月次実績集約.企業CD = M_地区.企業CD "
        xSql = xSql & "  AND          M_店舗.地区CD = M_地区.地区CD "
    Else
        '出力単位が「業態別」の場合
        xSql = xSql & "  INNER JOIN M_業態 WITH(NOLOCK) "
        xSql = xSql & "   ON 仕入月次実績集約.企業CD = M_業態.企業CD "
        xSql = xSql & "  AND          M_店舗.業態CD = M_業態.業態CD "
    End If
    
    If vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_BUMON Then
        xSql = xSql & "  LEFT JOIN M_部門 WITH(NOLOCK) "
        xSql = xSql & "   ON 仕入月次実績集約.企業CD     = M_部門.企業CD "
        xSql = xSql & "  AND 仕入月次実績集約.店舗CD     = M_部門.店舗CD "
        xSql = xSql & "  AND 仕入月次実績集約.部門CD     = M_部門.部門CD "
    End If

    xSql = xSql & "  INNER JOIN ( "
    xSql = xSql & "       SELECT 企業CD , 店舗CD FROM (  "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngKigyoCode, apstrTenpoCodeCsv, xParameterList)
    xSql = xSql & "       ) TMP GROUP BY 企業CD , 店舗CD   "
    xSql = xSql & "  ) WK_選択店舗 "
    xSql = xSql & "   ON M_店舗.企業CD = WK_選択店舗.企業CD "
    xSql = xSql & "  AND M_店舗.店舗CD = WK_選択店舗.店舗CD "

    xSql = xSql & " GROUP BY "
    xSql = xSql & "   仕入月次実績集約.企業CD "
    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        xSql = xSql & " ,M_企業.企業略称 "
    End If
    xSql = xSql & cfIIf( xstrItemKigyoL_CD <> "NULL","  ," & xstrItemKigyoL_CD,"")
    xSql = xSql & cfIIf( xstrItemKigyoL_NM <> "NULL","  ," & xstrItemKigyoL_NM,"")
    xSql = xSql & cfIIf( xstrItemKigyoR_Disp <> "NULL","  ," & xstrItemKigyoR_Disp,"")
    If aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU Then
        xSql = xSql & " ,M_地区.地区CD "
        xSql = xSql & " ,M_地区.地区名称 "
    Else
        xSql = xSql & " ,M_業態.業態CD "
        xSql = xSql & " ,M_業態.業態名称 "
    End If
    xSql = xSql & " ,仕入月次実績集約.店舗CD "
    xSql = xSql & " ,M_店舗.店舗名称 "
    If vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_BUMON Then
        xSql = xSql & " ,仕入月次実績集約.部門CD "
        xSql = xSql & " ,M_部門.部門名称 "
    End If
    xSql = xSql & " ,仕入月次実績集約.大分類CD "
    xSql = xSql & " ,仕入月次実績集約.中分類CD "
    xSql = xSql & " ,仕入月次実績集約.企業食材CD "
    xSql = xSql & " ,仕入月次実績集約.企業食材名称 "
    xSql = xSql & " ) AS TMP_実績 "
    
    '---TMP_集計クエリ生成
    xSql = xSql & " INNER LOOP JOIN ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " S_仕入月次実績F.企業CD "
    Select Case vSyuyakuTanni
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON
        xSql = xSql & "," & cfIIf(aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU,"M_店舗.地区CD","M_店舗.業態CD") & " AS 地区CD "
        xSql = xSql & ",S_仕入月次実績F.店舗CD "
        xSql = xSql & ",S_仕入月次実績F.部門CD "
    Case Else
        xSql = xSql & "," & cfIIf(aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU,"M_店舗.地区CD","M_店舗.業態CD") & " AS 地区CD "
        xSql = xSql & ",S_仕入月次実績F.店舗CD "
    End Select
    
    If Not ( apblnIsTenpo Or aplngFcMode = G_CON_FC_MODE_SVR ) Then
        xSql = xSql & ",SUM(S_仕入月次実績F.仕入実績金額) AS 構成比母数金額 "
    Else
        xSql = xSql & ",SUM(S_仕入月次実績F.店舗仕入実績金額) AS 構成比母数金額 "
    End If
    xSql = xSql & ",SUM(S_仕入月次実績F.店舗仕入実績金額) AS 店舗構成比母数金額 "
    xSql = xSql & ",SUM(S_仕入月次実績F.仕入実績金額) AS 本部構成比母数金額 "
    xSql = xSql & " FROM S_仕入月次実績F WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN M_店舗 WITH(NOLOCK) "
    xSql = xSql & "   ON S_仕入月次実績F.企業CD = M_店舗.企業CD "
    xSql = xSql & "  AND S_仕入月次実績F.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "  INNER JOIN ( "
    xSql = xSql & "       SELECT 企業CD , 店舗CD FROM (  "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngKigyoCode, apstrTenpoCodeCsv, xParameterList)
    xSql = xSql & "       ) TMP GROUP BY 企業CD , 店舗CD   "
    xSql = xSql & "  ) WK_選択店舗 "
    xSql = xSql & "   ON M_店舗.企業CD = WK_選択店舗.企業CD "
    xSql = xSql & "  AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
    
    If aplngKouseihi = P_CON_KOUSEIHI_KENSAKU_HANNI Then
	    xSql = xSql & "  INNER JOIN M_企業食材 WITH(NOLOCK) "
	    xSql = xSql & "   ON S_仕入月次実績F.企業CD     = M_企業食材.企業CD "
	    xSql = xSql & "  AND S_仕入月次実績F.企業食材CD = M_企業食材.企業食材CD "
    End If
	
    'Where:仕入年月
    xSql = xSql & " WHERE S_仕入月次実績F.仕入年月 BETWEEN ? AND ? "
    Call xParameterList.AddVarchar(apdateShiireDateFrom, 7) '仕入年月(From), varchar(7)
    Call xParameterList.AddVarchar(apdateShiireDateTo, 7)   '仕入年月(To)  , varchar(7)
    
    'Where:仕入先CD
    If aplngShiiresakiCode <> 0 Then
        xSql = xSql & " AND S_仕入月次実績F.仕入先CD = ? "
	    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8, 0)		'仕入先CD:Numeric(8, 0)
    End If

    '構成比に「検索範囲」が選ばれていたら選択された食材のみで集計を行う
    If aplngKouseihi = P_CON_KOUSEIHI_KENSAKU_HANNI Then
	    xSql = xSql & afGetWhereSql_Jisseki("M_企業食材",xParameterList)
	End If
    
    xSql = xSql & " GROUP BY "    
    xSql = xSql & " S_仕入月次実績F.企業CD "
    Select Case vSyuyakuTanni
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON
        xSql = xSql & cfIIf(aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU,",M_店舗.地区CD",",M_店舗.業態CD")
        xSql = xSql & ",S_仕入月次実績F.店舗CD "
        xSql = xSql & ",S_仕入月次実績F.部門CD "
    Case Else
        xSql = xSql & cfIIf(aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU,",M_店舗.地区CD",",M_店舗.業態CD")
        xSql = xSql & ",S_仕入月次実績F.店舗CD "
    End Select
    xSql = xSql & " ) TMP_集計 "
    xSql = xSql & "  ON TMP_実績.企業CD     = TMP_集計.企業CD "
    Select Case vSyuyakuTanni
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON
        xSql = xSql & " AND TMP_実績.地区CD     = TMP_集計.地区CD "
        xSql = xSql & " AND TMP_実績.店舗CD     = TMP_集計.店舗CD "
        xSql = xSql & " AND TMP_実績.部門CD     = TMP_集計.部門CD "
    Case Else
        xSql = xSql & " AND TMP_実績.地区CD     = TMP_集計.地区CD "
        xSql = xSql & " AND TMP_実績.店舗CD     = TMP_集計.店舗CD "
    End Select
    
    xParameterList.CommandTimeout = 60
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_FromJisseki(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '下のUpdate発行へと続く
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch_FromJisseki = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select


    '-----------------------------
    '------食材単価の更新---------
    '-----------------------------
    xParameterList.Clear()
	xSql = ""
	xSql = xSql & "  UPDATE SVS_食材別仕入高推移_2016 "
    If aplngFcMode=G_CON_FC_MODE_SEE Or apblnIsTenpo Then
	    xSql = xSql & "  SET 単価 = ROUND(TMP_企業店舗食材.店舗売価,0) "
    Else
	    xSql = xSql & "  SET 単価 = ROUND(TMP_企業店舗食材.本部売価,0) "
    End If
	xSql = xSql & "    , 食材名称 = M_企業食材.企業食材名称 "
	xSql = xSql & "    , 大分類CD = M_企業食材.大分類CD "
	xSql = xSql & "    , 中分類CD = M_企業食材.中分類CD "
	xSql = xSql & "    , 単位 = M_単位.単位名称 "
	xSql = xSql & "    , 規格 = TMP_企業店舗食材.規格 "
	xSql = xSql & "  FROM SVS_食材別仕入高推移_2016 AS MAIN "    
    xSql = xSql & "  INNER JOIN M_企業食材 WITH(NOLOCK) "
    xSql = xSql & "   ON MAIN.企業CD     = M_企業食材.企業CD "
    xSql = xSql & "  AND MAIN.食材CD = M_企業食材.企業食材CD "
    '---TMP_企業店舗食材クエリ生成
    xSql = xSql & " LEFT LOOP JOIN ( SELECT 企業CD , 店舗CD , 大分類CD , 中分類CD , 企業食材CD , 企業食材名称 , 開始日 , 終了日 , 規格 ,  単価単位 , 本部売価 , 店舗売価 FROM ( "
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
    xSql = xSql & "             ) AS TMP_食材 "
    xSql = xSql & "             GROUP BY 企業CD , 店舗CD ,  大分類CD , 中分類CD , 企業食材CD , 企業食材名称 , 開始日 , 終了日 , 規格 ,  単価単位 , 本部売価 , 店舗売価 "
    xSql = xSql & " ) AS TMP_企業店舗食材 "
    xSql = xSql & "  ON MAIN.企業CD = TMP_企業店舗食材.企業CD "
    xSql = xSql & " AND MAIN.店舗CD = TMP_企業店舗食材.店舗CD "
    xSql = xSql & " AND MAIN.食材CD = TMP_企業店舗食材.企業食材CD "
    xSql = xSql & " AND ? >= TMP_企業店舗食材.開始日 "
    xSql = xSql & " AND ? <  TMP_企業店舗食材.終了日 "
    Call xParameterList.AddVarchar(LEFT(apstrWorkCreateDate,10), 10) '作成日付, varchar(10)
    Call xParameterList.AddVarchar(LEFT(apstrWorkCreateDate,10), 10) '作成日付, varchar(10)
    
    '--M_単位
    xSql = xSql & " LEFT JOIN M_単位 "
    xSql = xSql & "  ON TMP_企業店舗食材.単価単位 = M_単位.単位CD "
    
    xSql = xSql & "  WHERE "
    xSql = xSql & "       MAIN.SESSIONID = ? "
    xSql = xSql & "   AND MAIN.作成日時  = ? "
    xSql = xSql & "   AND MAIN.ｻｰﾊﾞｰ名   = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_FromJisseki(kensakuLoad_meisai.asp):UPDATE:")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_FromJisseki = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch_FromJisseki = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    '実績から登録したタイミングを変数に保持
    aplngWorkRegistFirst_Jisseki = vSyuyakuTanni
    Set xParameterList = Nothing
    
End Function


Function afDeleteWork_MeisaiSearch_MeisaiTanni()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch_MeisaiTanni
'*  機能概要    : 実績ワーク作成後、集約まで作成完了後、明細が必要で無ければ削除する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch_MeisaiTanni = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [SVS_食材別仕入高推移_2016] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)
    '実績明細データを引っ張るための条件
    Select Case aplngWorkRegistFirst_Jisseki
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON
        xSql = xSql & " AND [SVS_食材別仕入高推移_2016].部門CD <> ? AND [SVS_食材別仕入高推移_2016].店舗CD <> ? AND [SVS_食材別仕入高推移_2016].地区CD <> ? "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 
    Case P_CON_REGIST_WORK_SYUYAKU_TENPO
        xSql = xSql & " AND [SVS_食材別仕入高推移_2016].店舗CD <> ? AND [SVS_食材別仕入高推移_2016].地区CD <> ?"
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 
    Case P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI
        xSql = xSql & " AND [SVS_食材別仕入高推移_2016].地区CD <> ?"
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
    End Select
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch_MeisaiTanni(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch_MeisaiTanni = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch_MeisaiTanni = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetWhereSql_Jisseki(ByVal vShokuzaiTableName , ByRef vParameterList)
'************************************************************************
'*  関数名      : Function afGetWhereSql_Jisseki
'*  機能概要    : 実績データのWHERE句を生成し返却
'*  引数        : vParameterList : ParameterList
'*  戻り値      : SQL文
'*  備考        :
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
	Dim xSql
    Dim xArray
    Dim xIdx
    
	xSql = ""
    
    'Where:大分類CD
    If LEFT(apstrDaiBunruiCodeCsv,1) <> "0" Then
        xSql = xSql & " AND " & vShokuzaiTableName & ".大分類CD IN ( "
        For xIdx = 0 To UBound(Split(apstrDaiBunruiCodeCsv,","))
            If xIdx > 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "?"
	    Call vParameterList.AddNumeric(Split(apstrDaiBunruiCodeCsv,",")(xIdx), 4, 0)     '仕入先CD:Numeric(4, 0)
        Next
        xSql = xSql & " ) "
    End If
    
    'Where:企業食材CD
    Select Case aplngShokuzaiCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrShokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND [" & vShokuzaiTableName & "].[企業食材CD] = ?"
            Call vParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)       '[企業食材CD], varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrShokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, [" & vShokuzaiTableName & "].[企業食材CD]) LIKE ?"
            Call vParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 14) '[企業食材CD], varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrShokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND [" & vShokuzaiTableName & "].[企業食材CD] >= ?"
            Call vParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)       '[企業食材CD], varchar(13)
        End If
        If apstrShokuzaiCodeTo <> "" Then
            xSql = xSql & " AND [" & vShokuzaiTableName & "].[企業食材CD] <= ?"
            Call vParameterList.AddVarchar(apstrShokuzaiCodeTo, 13)         '[企業食材CD], varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrShokuzaiCode <> "" Then
            xArray = Split(apstrShokuzaiCode, vbLf)
            xSql = xSql & " AND [" & vShokuzaiTableName & "].[企業食材CD] IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call vParameterList.AddVarchar(Trim(xArray(xIdx)), 13)        '[企業食材CD], varchar(13)
            Next
            xSql = xSql & ")"
        End If
    End Select
        
    'Where:企業食材名称
    If apstrShokuzaiName <> "" Then
        xSql = xSql & " AND " & vShokuzaiTableName & ".企業食材名称 LIKE ?"
        Call vParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)  '企業食材名称, varchar(50)
    End If

    afGetWhereSql_Jisseki = xSql

End Function


Function afInsertWork_MeisaiSearch_FromWkTbl(ByVal vSyuyakuTanni)
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_FromWkTbl
'*  機能概要    : 検索結果をワークデータより指定単位で集約しワークテーブルに登録
'*  引数        : vSyuyakuTanni : ワーク登録時の集約単位
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    Dim xObjSelectItem
    
    afInsertWork_MeisaiSearch_FromWkTbl = False

    '企業店舗食材サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_KigyoItem = True	
	xObjSelectItem.Select_ShiiresakiItem = True	
	xObjSelectItem.Select_BaikaItem = True	
    If aplngKigyoCode <> "0" Then
    	xObjSelectItem.Condition_KigyoCd = aplngKigyoCode
    End If
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVS_食材別仕入高推移_2016] ( "
    xSql = xSql & "  [SESSIONID] "
    xSql = xSql & "  , [作成日時] "
    xSql = xSql & "  , [ｻｰﾊﾞｰ名] "
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [企業名称] "
    xSql = xSql & "  , [企業CDL] "
    xSql = xSql & "  , [企業名称L] "
    xSql = xSql & "  , [地区CD] "
    xSql = xSql & "  , [地区名] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [店舗名] "
    xSql = xSql & "  , [企業名称R] "
    xSql = xSql & "  , [部門CD] "
    xSql = xSql & "  , [部門名] "
    xSql = xSql & "  , [大分類CD] "
    xSql = xSql & "  , [中分類CD] "
    xSql = xSql & "  , [食材CD] "
    xSql = xSql & "  , [食材名称] "
    If apblnIsTenpo Then
        xSql = xSql & "  , [構成比母数金額] "
    End If
    If apblnHyojiTanka_Tenpo Then
        xSql = xSql & "  , [店舗構成比母数金額] "
    End If
    If apblnHyojiTanka_Honbu Then
        xSql = xSql & "  , [本部構成比母数金額] "
    End If
    If apblnIsTenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計金額] "
        Next
    End If
    If apblnHyojiTanka_Tenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計店舗金額] "
        Next
    End If
    If apblnHyojiTanka_Honbu Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計本部金額] "
        Next
    End If
    For xIdx = 1 to 13
        xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計数量] "
    Next
    If apblnIsTenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計平均単価] "
        Next
    End If
    If apblnHyojiTanka_Tenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計平均店舗単価] "
        Next
    End If
    If apblnHyojiTanka_Honbu Then
        For xIdx = 1 to 13
            xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "計平均本部単価] "
        Next
    End If
    For xIdx = 1 to 13
        xSql = xSql & "  , [月" & RIGHT("0" & xIdx,2) & "] "
    Next
    xSql = xSql & "  , [単価] "
    xSql = xSql & "  , [種別名称] "
    xSql = xSql & "  , [明細名称] "
    If apblnIsTenpo Then
        xSql = xSql & "  , [合計金額] "
    End If
    If apblnHyojiTanka_Tenpo Then
        xSql = xSql & "  , [合計店舗金額] "
    End If
    If apblnHyojiTanka_Honbu Then
        xSql = xSql & "  , [合計本部金額] "
    End If
    xSql = xSql & "  , [合計数量] "
    xSql = xSql & "  , [単位] "
    xSql = xSql & "  , [規格] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "  [SVS_食材別仕入高推移_2016].[SESSIONID] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[作成日時] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[ｻｰﾊﾞｰ名] "
    If Not( aplngFcMode = G_CON_FC_MODE_SVR And vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_SOUGOKEI ) Then
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[企業CD] "
    Else
        xSql = xSql & "  , ? AS 企業CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE_KIGYO,8,0) 'CD MAX値, numeric(8,0))
    End If
    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].企業名称 "
    Else
        xSql = xSql & "  , '' AS 企業名称 "
    End If
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[企業CDL] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[企業名称L] "

    '地区CD , 地区名称
    Select Case vSyuyakuTanni
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON , P_CON_REGIST_WORK_SYUYAKU_TENPO , P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[地区CD] "
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[地区名] "
    Case Else
        xSql = xSql & ", ? AS 地区CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        xSql = xSql & ",'総合計' AS 地区名称 "
    End Select

    '店舗CD , 店舗名称
    Select Case vSyuyakuTanni
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON , P_CON_REGIST_WORK_SYUYAKU_TENPO
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[店舗CD] "
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[店舗名] "
    Case P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI
        xSql = xSql & ", ? AS 店舗CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        xSql = xSql & "  , " & cfIIf(aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU,"'地区計'","'業態計'") & " AS 店舗名称 "
    Case Else
        xSql = xSql & ", ? AS 店舗CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        xSql = xSql & ",'総合計' AS 店舗名称 "
    End Select
    
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[企業名称R] "

    '部門CD , 部門名称
    Select Case vSyuyakuTanni
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[部門CD] "
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[部門名] "
    Case P_CON_REGIST_WORK_SYUYAKU_TENPO
        xSql = xSql & ", ? AS 部門CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        xSql = xSql & ",'' AS 部門名称 "
    Case P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI
        xSql = xSql & ", ? AS 部門CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        xSql = xSql & "  , " & cfIIf(aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU,"'地区計'","'業態計'") & " AS 部門名称 "
    Case Else
        xSql = xSql & ", ? AS 部門CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        xSql = xSql & ",'総合計' AS 部門名称 "
    End Select
    
    If Not( aplngFcMode = G_CON_FC_MODE_SVR And vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_SOUGOKEI ) Then
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[大分類CD] "
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[中分類CD] "
    Else
        xSql = xSql & "  , 9999 AS [大分類CD] "
        xSql = xSql & "  , 9999 AS [中分類CD] "
    End If
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[食材CD] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[食材名称] "
    If apblnIsTenpo Then
        xSql = xSql & "  , MAX(TMP_集計.[構成比母数金額]) AS [構成比母数金額] "
    End If
    If apblnHyojiTanka_Tenpo Then
        xSql = xSql & "  , MAX(TMP_集計.[店舗構成比母数金額]) AS [店舗構成比母数金額] "
    End If
    If apblnHyojiTanka_Honbu Then
        xSql = xSql & "  , MAX(TMP_集計.[本部構成比母数金額]) AS [本部構成比母数金額] "
    End If
    If apblnIsTenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , SUM([SVS_食材別仕入高推移_2016].[月" & RIGHT("0" & xIdx,2) & "計金額]) "
        Next
    End If
    If apblnHyojiTanka_Tenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , SUM([SVS_食材別仕入高推移_2016].[月" & RIGHT("0" & xIdx,2) & "計店舗金額]) "
        Next
    End If
    If apblnHyojiTanka_Honbu Then
        For xIdx = 1 to 13
            xSql = xSql & "  , SUM([SVS_食材別仕入高推移_2016].[月" & RIGHT("0" & xIdx,2) & "計本部金額]) "
        Next
    End If
    For xIdx = 1 to 13
        xSql = xSql & "  , SUM([SVS_食材別仕入高推移_2016].[月" & RIGHT("0" & xIdx,2) & "計数量]) "
    Next
    If apblnIsTenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , CASE WHEN SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計金額]) <> 0 AND SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計数量]) <> 0"
            xSql = xSql & "         THEN ROUND(SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計金額]) / SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計数量]),0) "
            xSql = xSql & "         ELSE 0 "
            xSql = xSql & "         END    AS [月" & RIGHT("0" & xIdx,2) & "計平均単価] "
        Next
    End If
    If apblnHyojiTanka_Tenpo Then
        For xIdx = 1 to 13
            xSql = xSql & "  , CASE WHEN SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計店舗金額]) <> 0 AND SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計数量]) <> 0"
            xSql = xSql & "         THEN ROUND(SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計店舗金額]) / SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計数量]),0) "
            xSql = xSql & "         ELSE 0 "
            xSql = xSql & "         END    AS [月" & RIGHT("0" & xIdx,2) & "計平均店舗単価] "
        Next
    End If
    If apblnHyojiTanka_Honbu Then
        For xIdx = 1 to 13
            xSql = xSql & "  , CASE WHEN SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計本部金額]) <> 0 AND SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計数量]) <> 0"
            xSql = xSql & "         THEN ROUND(SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計本部金額]) / SUM(SVS_食材別仕入高推移_2016.[月" & RIGHT("0" & xIdx,2) & "計数量]),0) "
            xSql = xSql & "         ELSE 0 "
            xSql = xSql & "         END    AS [月" & RIGHT("0" & xIdx,2) & "計平均本部単価] "
        Next
    End If
    For xIdx = 1 to 13
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[月" & RIGHT("0" & xIdx,2) & "] "
    Next

    If aplngFcMode=G_CON_FC_MODE_SVR Then
        xSql = xSql & "  , MAX([SVS_食材別仕入高推移_2016].[単価]) AS [単価] "
    Else
        xSql = xSql & "  , ROUND(AVG([SVS_食材別仕入高推移_2016].[単価]),0) AS [単価] "
    End If

    xSql = xSql & "  , MAX([SVS_食材別仕入高推移_2016].[種別名称]) AS 種別名称 "    
    Select Case vSyuyakuTanni
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON
        xSql = xSql & "  , '部門' AS [明細名称] "
    Case P_CON_REGIST_WORK_SYUYAKU_TENPO
        xSql = xSql & "  , '店舗' AS [明細名称] "
    Case P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI
        xSql = xSql & "  , " & cfIIf(aplngSyutsuryokuTanni = P_CON_SYUTSURYOKU_CHIKUBETSU,"'地区'","'業態'") & " AS [明細名称] "
    Case Else
        xSql = xSql & "  , '総' AS [明細名称] "
    End Select
    If apblnIsTenpo Then
        xSql = xSql & "  , SUM([SVS_食材別仕入高推移_2016].[合計金額]) "
    End If
    If apblnHyojiTanka_Tenpo Then
        xSql = xSql & "  , SUM([SVS_食材別仕入高推移_2016].[合計店舗金額]) "
    End If
    If apblnHyojiTanka_Honbu Then
        xSql = xSql & "  , SUM([SVS_食材別仕入高推移_2016].[合計本部金額]) "
    End If
    xSql = xSql & "  , SUM([SVS_食材別仕入高推移_2016].[合計数量]) "
    xSql = xSql & "  , MAX([SVS_食材別仕入高推移_2016].[単位]) AS 単位 "
    xSql = xSql & "  , MAX([SVS_食材別仕入高推移_2016].[規格]) AS 規格 "
    xSql = xSql & "  FROM [SVS_食材別仕入高推移_2016] "

    '---TMP_集計クエリ生成
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & " SELECT "
    If Not( aplngFcMode = G_CON_FC_MODE_SVR And vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_SOUGOKEI) Then
        xSql = xSql & " 企業CD "
    Else
        xSql = xSql & " ? AS 企業CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE_KIGYO,8,0) 'CD MAX値, numeric(8,0))
    End If
    Select Case vSyuyakuTanni
    Case P_CON_REGIST_WORK_SYUYAKU_TENPO
        xSql = xSql & ",地区CD "
        xSql = xSql & ",店舗CD "
    Case P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI
        xSql = xSql & ",地区CD "
    End Select
    xSql = xSql & ", SUM(構成比母数金額) AS 構成比母数金額 "
    xSql = xSql & ", SUM(店舗構成比母数金額) AS 店舗構成比母数金額 "
    xSql = xSql & ", SUM(本部構成比母数金額) AS 本部構成比母数金額 "
    xSql = xSql & "  FROM (  "
    xSql = xSql & "    SELECT "
    If Not( aplngFcMode = G_CON_FC_MODE_SVR And vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_SOUGOKEI) Then
        xSql = xSql & " [SVS_食材別仕入高推移_2016].企業CD "
    Else
        xSql = xSql & " ? AS 企業CD "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE_KIGYO,8,0) 'CD MAX値, numeric(8,0))
    End If
    xSql = xSql & "      ,[SVS_食材別仕入高推移_2016].地区CD "
    xSql = xSql & "      ,[SVS_食材別仕入高推移_2016].店舗CD "
    xSql = xSql & "      ,[SVS_食材別仕入高推移_2016].部門CD "
    xSql = xSql & "     ,MAX([SVS_食材別仕入高推移_2016].構成比母数金額) AS 構成比母数金額 "
    xSql = xSql & "     ,MAX([SVS_食材別仕入高推移_2016].店舗構成比母数金額) AS 店舗構成比母数金額 "
    xSql = xSql & "     ,MAX([SVS_食材別仕入高推移_2016].本部構成比母数金額) AS 本部構成比母数金額 "
    xSql = xSql & " FROM [SVS_食材別仕入高推移_2016] WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "       [SVS_食材別仕入高推移_2016].SESSIONID = ? "
    xSql = xSql & "   AND [SVS_食材別仕入高推移_2016].作成日時  = ? "
    xSql = xSql & "   AND [SVS_食材別仕入高推移_2016].ｻｰﾊﾞｰ名   = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)

    Select Case aplngWorkRegistFirst_Jisseki
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON
        xSql = xSql & " AND [SVS_食材別仕入高推移_2016].部門CD <> ? AND [SVS_食材別仕入高推移_2016].店舗CD <> ? AND [SVS_食材別仕入高推移_2016].地区CD <> ? "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 
    Case P_CON_REGIST_WORK_SYUYAKU_TENPO
        xSql = xSql & " AND [SVS_食材別仕入高推移_2016].店舗CD <> ? AND [SVS_食材別仕入高推移_2016].地区CD <> ?"
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 
    Case P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI
        xSql = xSql & " AND [SVS_食材別仕入高推移_2016].地区CD <> ?"
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
    End Select
    xSql = xSql & " GROUP BY "
    xSql = xSql & "      [SVS_食材別仕入高推移_2016].企業CD "
    xSql = xSql & "      ,[SVS_食材別仕入高推移_2016].地区CD "
    xSql = xSql & "      ,[SVS_食材別仕入高推移_2016].店舗CD "
    xSql = xSql & "      ,[SVS_食材別仕入高推移_2016].部門CD "
    xSql = xSql & "  ) 明細別母数  "
    
    If Not( aplngFcMode = G_CON_FC_MODE_SVR And vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_SOUGOKEI) Then
        xSql = xSql & " GROUP BY "
        xSql = xSql & " 企業CD "
        Select Case vSyuyakuTanni
        Case P_CON_REGIST_WORK_SYUYAKU_TENPO
            xSql = xSql & ",地区CD "
            xSql = xSql & ",店舗CD "
        Case P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI
            xSql = xSql & ",地区CD "
        End Select
    End If
    xSql = xSql & " ) TMP_集計 "
    If Not( aplngFcMode = G_CON_FC_MODE_SVR And vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_SOUGOKEI) Then
        xSql = xSql & "  ON TMP_集計.企業CD = [SVS_食材別仕入高推移_2016].企業CD "
        Select Case vSyuyakuTanni
        Case P_CON_REGIST_WORK_SYUYAKU_TENPO
            xSql = xSql & " AND [SVS_食材別仕入高推移_2016].地区CD     = TMP_集計.地区CD "
            xSql = xSql & " AND [SVS_食材別仕入高推移_2016].店舗CD     = TMP_集計.店舗CD "
        Case P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI
            xSql = xSql & " AND [SVS_食材別仕入高推移_2016].地区CD     = TMP_集計.地区CD "
        End Select
    Else
        xSql = xSql & "  ON TMP_集計.企業CD = ?"
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE_KIGYO,8,0) 'CD MAX値, numeric(8,0))
    End If

    xSql = xSql & "  WHERE "
    xSql = xSql & "       [SVS_食材別仕入高推移_2016].SESSIONID = ? "
    xSql = xSql & "   AND [SVS_食材別仕入高推移_2016].作成日時  = ? "
    xSql = xSql & "   AND [SVS_食材別仕入高推移_2016].ｻｰﾊﾞｰ名   = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)

    Select Case aplngWorkRegistFirst_Jisseki
    Case P_CON_REGIST_WORK_SYUYAKU_BUMON
        xSql = xSql & " AND [SVS_食材別仕入高推移_2016].部門CD <> ? AND [SVS_食材別仕入高推移_2016].店舗CD <> ? AND [SVS_食材別仕入高推移_2016].地区CD <> ? "
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 
    Case P_CON_REGIST_WORK_SYUYAKU_TENPO
        xSql = xSql & " AND [SVS_食材別仕入高推移_2016].店舗CD <> ? AND [SVS_食材別仕入高推移_2016].地区CD <> ?"
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 
    Case P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI
        xSql = xSql & " AND [SVS_食材別仕入高推移_2016].地区CD <> ?"
        Call xParameterList.AddNumeric(P_CON_SYUKEI_VALUE,5,0) 'CD MAX値, numeric(5,0))
    End Select
    xSql = xSql & " GROUP BY "
    xSql = xSql & "  [SVS_食材別仕入高推移_2016].[SESSIONID] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[作成日時] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[ｻｰﾊﾞｰ名] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[企業CD] "
    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].企業名称 "
    End If
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[企業CDL] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[企業名称L] "
    If vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_BUMON Or vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_TENPO Or vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI Then
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[地区CD] "
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[地区名] "
    End If
    If vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_BUMON Or vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_TENPO Then
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[店舗CD] "
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[店舗名] "
    End If
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[企業名称R] "
    If vSyuyakuTanni = P_CON_REGIST_WORK_SYUYAKU_BUMON Then
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[部門CD] "
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[部門名] "
    End If
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[大分類CD] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[中分類CD] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[食材CD] "
    xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[食材名称] "
    For xIdx = 1 to 13
        xSql = xSql & "  , [SVS_食材別仕入高推移_2016].[月" & RIGHT("0" & xIdx,2) & "] "
    Next

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_FromWkTbl(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_FromWkTbl = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch_FromWkTbl = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing
    
End Function

Function afGetHyoujijun()
'************************************************************************
'*  関数名      : Function afGetHyoujijun
'*  機能概要    : 表示順を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.22 新規作成 by 福岡
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetHyoujijun = False
    
    Set xParameterList = New ParameterList

    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 表示順"
    xSql = xSql & " FROM [MT_店舗選択表示] WITH(NOLOCK)"
    xSql = xSql & " WHERE [表示企業CD] = ?"
     Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0) '企業CD, numeric(8,0)
    xSql = xSql & "   AND [表示店舗CD] = ?"
     Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4,0) '店舗CD, numeric(4,0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetHyoujijun(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrTenpoCodeCsv = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetHyoujijun = True
    
End Function

Function afGetHyoujiTanka()
'************************************************************************
'*  関数名      : Function afGetHyoujiTanka
'*  機能概要    : 表示単価の利用者区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetHyoujiTanka = False
    
    Set xParameterList = New ParameterList

    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 本部単価"
    xSql = xSql & ",店舗単価"
    xSql = xSql & " FROM [MNT_食材別推移表_SVR表示単価]"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,18,0) '企業CD, numeric(18,0)
    xSql = xSql & "   AND [利用者区分] = ?"
    Call xParameterList.AddNumeric(5,10,0) '利用者区分, numeric(10,0)
    xSql = xSql & "   AND [ﾕｰｻﾞID] = ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID, varchar(8)


    
    Set apHyojiTankaDBResult = cfSelectArrayData(xSql, xParameterList, "afGetHyoujiTanka(default_vbsfunction.asp)")
    Select Case apHyojiTankaDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apblnIsSvrExist = False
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
    
    afGetHyoujiTanka = True
    
End Function

%>
