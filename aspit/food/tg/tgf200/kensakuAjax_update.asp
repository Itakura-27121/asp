<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tgf200/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_tenposhokuzai.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.8.11  タイムアウトエラーにローカル一時テーブルの利用で対応 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応＆棚卸金額計算方法の変更 by 吉村
'*              : Rev 16.2.3   トランザクション範囲の見直し、在庫変動データの作成処理について、タイムアウトエラー対応でSQLの大幅な分割を実施 by 吉村
'*              : Rev 16.2.8   単価/本部単価有効桁数(3⇒2)バグ修正 by tamura
'*              : Rev.16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev 16.8.9   No.16_017 棚卸入力ユーザレスポンス対応 by 末永
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 23.8.07  V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName            = apRequestDataMap.GetStr("strLogName")
    aplngKigyo              = apRequestDataMap.GetLng("lngKigyo", 0)
    apintTenpoCd            = apRequestDataMap.GetInt("intTenpoCd", 0)
    aplngHacchuBunrui       = apRequestDataMap.GetLng("lngHacchuBunrui", 0)
    apstrTanaoroshiGatsudo  = apRequestDataMap.GetStr("strTanaoroshiGatsudo")
    apintKessanDay          = apRequestDataMap.GetInt("intKessanDay", 99)
    apintGatsudoFlg         = apRequestDataMap.GetInt("intGatsudoFlg", 0)
    apstrWorkCreateDate     = apRequestDataMap.GetStr("strWorkCreateDate")
    apstrUpdateDate         = cfSetDatetime()
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("明細更新")
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.3   トランザクション範囲の見直し by 吉村
'************************************************************************
    
    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If
    
    'トランザクション主処理
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
    'トランザクション後処理
    If Not afPostTransLogic() Then
        Exit Sub
    End If
    
End Sub


Function afPreTransLogic()
'************************************************************************
'*  関数名      : Function afPreTransLogic()
'*  機能概要    : トランザクション前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.2.3   トランザクション範囲の見直し by 吉村
'************************************************************************
    
    afPreTransLogic = False
    
    '--------------------------------------------------
    ' メイン処理の事前処理
    '--------------------------------------------------
    '画面の内容をワークテーブルに反映
    If afUpdateWork_Input() Then
        '[M_在庫ｺﾝﾄﾛｰﾙ]情報を取得
        If afGetZaikoCtl(aplngKigyo, apobjZaikoCtl) Then
            If apstrTanaoroshiGatsudo <= apobjZaikoCtl.strShimeYMNext Then
                '当月
                apblnIsTougetsu = True
            Else
                '翌月
                apblnIsTougetsu = False
            End If
        End If
    End If
    If apintResultCode <> G_CON_RESULT_CODE_SUCCESSFUL Then
        Exit Function
    End If
       
    If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        If apblnBikoDispFlg Then
            '備考表示ﾌﾗｸﾞがTrueの場合
            '・G_棚卸備考FのDELETE-INSERT
            If Not afUpdateGTanaoroshiBikouF_FromWork() Then
                Exit Function
            End If
        End If
    End If

    '--------------------------------------------------------
    ' ワークテーブルに更新処理用項目設定
    '--------------------------------------------------------
    If Not afUpdateWork_ForUpdate() Then
        Exit Function
    End If
    If afValidate_ExistForUpdate() <> SQL_SUCCESS Then
        ' 後処理(更新中フラグOFF)
        If Not afUpdateEditFlagOff() Then
            Exit Function
        End If    
        'エラーまたは更新対象なし
        Exit Function
    End If


    afPreTransLogic = True
    
End Function

Function afPostTransLogic()
'************************************************************************
'*  関数名      : Function afPostTransLogic()
'*  機能概要    : トランザクション後処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.2.3   トランザクション範囲の見直し by 吉村
'************************************************************************
    
    afPostTransLogic = False
    
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL And apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI Then
        '発注分類別棚卸の場合、単価違い棚卸チェックを行う
        Call afValidate_Exist_DifferenceOfTanka(apintResultCode)
    End If
    
    afPostTransLogic = True
    
End Function


Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*  更新履歴    : Rev 16.2.3   トランザクション範囲の見直し by 吉村
'*              : Rev.16.5.19  No.16_007 ホンダ開発  by 末永
'*              : Rev 16.8.9   No.16_017 棚卸入力ユーザレスポンス対応 by 末永   
'*              : Rev 23.8.7   G_棚卸F.棚卸金額の値をUPDATE by 山下
'************************************************************************
    Dim xExistsJidouSeisanBefore    '前回自動生産有無
    
    afMainTransLogic = False
    
    apintResultCode = G_CON_RESULT_CODE_NG
    
    '--------------------------------------------------------
    ' 実テーブルの登録・更新
    '--------------------------------------------------------
    '・G_棚卸FのDELETE-INSERT
    If Not afUpdateGTanaoroshiF_FromWork() Then
        Exit Function
    End If
    
    '・G_中間棚卸FのDELETE-INSERT
    If Not afUpdateGChukanTanaoroshi_FromWork() Then
        Exit Function
    End If
    
    If apobjZaikoCtl.intTanaMoneyCalcKubun = P_CON_TANA_MONEY_CALC_KUBUN_GCYUKAN_ADD Then
        '棚卸計算方法区分=2(中間棚卸の金額を集計)の場合
        '・G_棚卸FのUPDATE
        If Not afUpdateGChukanBunruiTanaoroshi_FromGChukanTanaoroshi() Then
            Exit Function
        End If
    End If
    
    If apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI Then
        '発注分類別棚卸の場合
        '・G_中間分類棚卸FのDELETE-INSERT
        If Not afUpdateGChukanBunruiTanaoroshi_FromWork() Then
            Exit Function
        End If
    End If

    '在庫計算処理用テーブルのDELETE-INSERT
    If Not afInsertTmpGZaikoCalc_Work() Then
        Exit Function
    End If


    '在庫データ更新バッチ起動処理
    If Not afExecuteBatch() Then
        Exit Function
    End If

    '更新対象外のレコード抽出
    If Not afGetNotUpdateRecords() Then
        Exit Function
    End If

    '更新不可のレコードがあった場合はメッセージ
    If apNotUpdateRecordsCnt <> 0 Then
        apintResultCode = P_CON_RESULT_CODE_NOT_UPDATE
    Else
        apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    End If
    '更新後の後処理
    If Not afUpdateEditFlagOff() Then
        Exit Function
    End If    
    afMainTransLogic = True
    
End Function


Function afUpdateWork_ForUpdate()
'************************************************************************
'*  関数名      : Function afUpdateWork_ForUpdate
'*  機能概要    : ワークテーブルに更新処理用項目設定
'*  　　　　    : 更新対象となる条件
'*              　棚卸入力された食材で
'*              　他のユーザが同じ食材を更新していないこと
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afUpdateWork_ForUpdate = False
    
    Set xParameterList = New ParameterList
    'SQL文(UPDATE・食材毎の更新要否判定)
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & "  更新要否フラグ = 1"
    xSql = xSql & " ,棚卸入力更新可否フラグ = 1"     
    xSql = xSql & " FROM [WG_棚卸入力2015] "
    '棚卸入力された食材が対象
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_中間棚卸2015]"
    xSql = xSql & " WHERE [WG_中間棚卸2015].[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & " AND [WG_中間棚卸2015].[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND (([WG_中間棚卸2015].[検索時棚卸数] IS NULL AND [WG_中間棚卸2015].[棚卸数] IS NOT NULL)"
    xSql = xSql & " OR ([WG_中間棚卸2015].[検索時棚卸数] IS NOT NULL AND [WG_中間棚卸2015].[棚卸数] IS NULL)"
    xSql = xSql & " OR ([WG_中間棚卸2015].[検索時棚卸数] IS NOT NULL AND [WG_中間棚卸2015].[棚卸数] IS NOT NULL AND [WG_中間棚卸2015].[検索時棚卸数] <> [WG_中間棚卸2015].[棚卸数])"
    xSql = xSql & " OR [WG_中間棚卸2015].[棚卸単価] <> [WG_中間棚卸2015].[検索時棚卸単価])"
    xSql = xSql & ")"
    xSql = xSql & "  AND [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & "  AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)

    xSql = xSql & ";"

    'SQL文(UPDATE・食材毎の更新要否判定)
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & "  更新要否フラグ = 0"
    xSql = xSql & " ,棚卸入力更新可否フラグ = 9"     
    xSql = xSql & " FROM [WG_棚卸入力2015] "
    '検索表示してから更新するまでに他のユーザが同食材を更新していないかチェック
 	xSql = xSql & " LEFT JOIN [WG_棚卸入力2015] OTHER "
 	xSql = xSql & " ON OTHER.企業CD = [WG_棚卸入力2015].企業CD "
 	xSql = xSql & " AND OTHER.店舗CD = [WG_棚卸入力2015].店舗CD "
 	xSql = xSql & " AND OTHER.部門CD = [WG_棚卸入力2015].部門CD "
 	xSql = xSql & " AND OTHER.年月日 = [WG_棚卸入力2015].年月日 "
 	xSql = xSql & " AND OTHER.企業食材CD = [WG_棚卸入力2015].企業食材CD "
    If apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI Then
        xSql = xSql & "   AND OTHER.[発注分類CD] = [WG_棚卸入力2015].[発注分類CD]"
    End If
	xSql = xSql & " AND OTHER.棚卸入力更新可否フラグ = 0 "
	xSql = xSql & " AND OTHER.更新要否フラグ = 1 "
    xSql = xSql & " INNER JOIN [WG_中間棚卸2015] OTHER2 " 
    xSql = xSql & " ON OTHER2.[作成日時] = OTHER.[作成日時] "
    xSql = xSql & " AND OTHER2.[AspitID] = OTHER.[AspitID] " 
    xSql = xSql & " AND OTHER2.[企業CD] = OTHER.[企業CD] "
    xSql = xSql & " AND OTHER2.[企業食材CD] = OTHER.[企業食材CD] " 
    xSql = xSql & " AND OTHER2.実績F更新日時 BETWEEN [WG_棚卸入力2015].作成日時 AND ? "
    Call xParameterList.AddVarchar(apstrUpdateDate, 19) 
    xSql = xSql & "WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & "  AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & "  AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
    xSql = xSql & "  AND [WG_棚卸入力2015].[棚卸入力更新可否フラグ] = 1"
      
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuAjax_update.asp", "afUpdateWork_ForUpdate")
    Call csSQLMonitorLog("kensakuAjax_update.asp", "afUpdateWork_ForUpdate", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_ForUpdate(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateWork_ForUpdate = True
    
End Function


Function afValidate_ExistForUpdate()
'************************************************************************
'*  関数名      : Function afValidate_ExistForUpdate
'*  機能概要    : 更新対象有無判定
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [WG_棚卸入力2015]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND ([WG_棚卸入力2015].[更新要否フラグ] = 1 OR 棚卸入力更新可否フラグ = 9)"        
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidate_ExistForUpdate(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        'OK
        afValidate_ExistForUpdate = SQL_SUCCESS
    Case SQL_DATA_NONE
        '更新対象なし
        afValidate_ExistForUpdate = SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        afValidate_ExistForUpdate = SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateGTanaoroshiF_FromWork()
'************************************************************************
'*  関数名      : Function afUpdateGTanaoroshiF_FromWork
'*  機能概要    : [G_棚卸F]の登録・更新(ワークより)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応＆棚卸金額計算方法の変更 by 吉村
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afUpdateGTanaoroshiF_FromWork = False
    
    Set xParameterList = New ParameterList
    'SQL文(DELETE)
    xSql = ""
    xSql = xSql & "DELETE FROM [G_棚卸F]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_棚卸入力2015]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = [G_棚卸F].[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = [G_棚卸F].[店舗CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = [G_棚卸F].[部門CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[年月日] = [G_棚卸F].[年月日]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = [G_棚卸F].[企業食材CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
    xSql = xSql & ")"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateGTanaoroshiF_FromWork(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Call xParameterList.Clear
    
    
    'SQL文(INSERT)
    xSql = ""
    xSql = xSql & "INSERT INTO [G_棚卸F] "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[棚卸数]"
    xSql = xSql & ",[棚卸金額]"
    xSql = xSql & ",[棚卸単価]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") "
    If apobjZaikoCtl.intTanaMoneyCalcKubun = P_CON_TANA_MONEY_CALC_KUBUN_GCYUKAN_ADD Then
        xSql = xSql & "SELECT"
        xSql = xSql & " 中間棚卸計算.[企業CD]"
        xSql = xSql & ",中間棚卸計算.[店舗CD]"
        xSql = xSql & ",中間棚卸計算.[部門CD]"
        xSql = xSql & ",中間棚卸計算.[年月日]"
        xSql = xSql & ",中間棚卸計算.[企業食材CD]"
        xSql = xSql & ",SUM(中間棚卸計算.棚卸数) AS [棚卸数]"
        xSql = xSql & ",SUM(中間棚卸計算.棚卸金額) AS [棚卸金額]"
        xSql = xSql & ",中間棚卸計算.[棚卸単価]"
        xSql = xSql & ",? AS [ﾕｰｻﾞID]"
        xSql = xSql & ",? AS [更新日付]"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID:Varchar(8)
        Call xParameterList.AddVarchar(apstrUpdateDate, 19) '更新日付:Varchar(19)
        xSql = xSql & " FROM ("
    End If
    xSql = xSql & "SELECT"
    xSql = xSql & " 中間棚卸.[企業CD]"
    xSql = xSql & ",中間棚卸.[店舗CD]"
    xSql = xSql & ",中間棚卸.[部門CD]"
    xSql = xSql & ",中間棚卸.[年月日]"
    xSql = xSql & ",中間棚卸.[企業食材CD]"
    xSql = xSql & ",CASE WHEN MAX(中間棚卸.入力有無フラグ) = 1"
    xSql = xSql & " THEN ROUND(SUM(中間棚卸.単価単位棚卸数), 3)"
    xSql = xSql & " ELSE NULL"
    xSql = xSql & " END AS 棚卸数"
    xSql = xSql & ",CASE WHEN MAX(中間棚卸.入力有無フラグ) = 1"
    xSql = xSql & " THEN ROUND(ROUND(SUM(中間棚卸.単価単位棚卸数), 3) * 中間棚卸.[棚卸単価], 0)"
    xSql = xSql & " ELSE NULL"
    xSql = xSql & " END AS 棚卸金額"
    xSql = xSql & ",中間棚卸.[棚卸単価]"
    If apobjZaikoCtl.intTanaMoneyCalcKubun <> P_CON_TANA_MONEY_CALC_KUBUN_GCYUKAN_ADD Then
        xSql = xSql & ",? AS [ﾕｰｻﾞID]"
        xSql = xSql & ",? AS [更新日付]"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID:Varchar(8)
        Call xParameterList.AddVarchar(apstrUpdateDate, 19) '更新日付:Varchar(19)
    End If
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[部門CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[年月日]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[棚卸単価]"
    xSql = xSql & ",[WG_中間棚卸2015].[棚卸数] / [WG_中間棚卸2015].[変換倍率] AS 単価単位棚卸数"
    xSql = xSql & ",CASE WHEN [WG_中間棚卸2015].[棚卸数] IS NULL THEN 0 ELSE 1 END AS 入力有無フラグ"
    If apobjZaikoCtl.intTanaMoneyCalcKubun = P_CON_TANA_MONEY_CALC_KUBUN_GCYUKAN_ADD Then
        xSql = xSql & ",[WG_中間棚卸2015].[変換倍率]"
        xSql = xSql & " FROM [WG_棚卸入力2015]"
        xSql = xSql & " INNER JOIN [WG_中間棚卸2015]"
    Else
        xSql = xSql & " FROM [WG_棚卸入力2015]"
        xSql = xSql & " LEFT JOIN [WG_中間棚卸2015]"
    End If
    xSql = xSql & " ON [WG_中間棚卸2015].[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & " AND [WG_中間棚卸2015].[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    If apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI Then
        '発注分類別棚卸の場合
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[部門CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[年月日]"
        xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[棚卸単価]"
        xSql = xSql & ",[G_中間分類棚卸F].[棚卸数] / [G_中間分類棚卸F].[変換倍率] AS 単価単位棚卸数"
        xSql = xSql & ",CASE WHEN [G_中間分類棚卸F].[棚卸数] IS NULL THEN 0 ELSE 1 END AS 入力有無フラグ"
        If apobjZaikoCtl.intTanaMoneyCalcKubun = P_CON_TANA_MONEY_CALC_KUBUN_GCYUKAN_ADD Then
            xSql = xSql & ",[G_中間分類棚卸F].[変換倍率]"
            xSql = xSql & " FROM [WG_棚卸入力2015]"
            xSql = xSql & " INNER JOIN [G_中間分類棚卸F]"
        Else
            xSql = xSql & " FROM [WG_棚卸入力2015]"
            xSql = xSql & " LEFT JOIN [G_中間分類棚卸F]"
        End If
        xSql = xSql & " ON [G_中間分類棚卸F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[年月日] = [WG_棚卸入力2015].[年月日]"
        xSql = xSql & " AND [G_中間分類棚卸F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & " AND NOT ([G_中間分類棚卸F].[発注分類CD] = ? AND [G_中間分類棚卸F].[登録区分] = ?)"
        If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 10000 Then
            Call xParameterList.AddNumeric(aplngHacchuBunrui, 4, 0)         '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(0)                               '登録区分:Integer
        ElseIf aplngHacchuBunrui > 10000 And aplngHacchuBunrui < 20000 Then
            Call xParameterList.AddNumeric(aplngHacchuBunrui - 10000, 4, 0) '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(1)                               '登録区分:Integer
        ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED Then
            '888888888:"いずれの発注分類にも含まれない食材"
            Call xParameterList.AddNumeric(0, 4, 0)                         '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(0)                               '登録区分:Integer
        End If
        xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    End If
    xSql = xSql & ") AS 中間棚卸"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 中間棚卸.[企業CD]"
    xSql = xSql & ",中間棚卸.[店舗CD]"
    xSql = xSql & ",中間棚卸.[部門CD]"
    xSql = xSql & ",中間棚卸.[年月日]"
    xSql = xSql & ",中間棚卸.[企業食材CD]"
    xSql = xSql & ",中間棚卸.[棚卸単価]"
    If apobjZaikoCtl.intTanaMoneyCalcKubun = P_CON_TANA_MONEY_CALC_KUBUN_GCYUKAN_ADD Then
        xSql = xSql & ",中間棚卸.[変換倍率]"
        xSql = xSql & ") AS 中間棚卸計算"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " 中間棚卸計算.[企業CD]"
        xSql = xSql & ",中間棚卸計算.[店舗CD]"
        xSql = xSql & ",中間棚卸計算.[部門CD]"
        xSql = xSql & ",中間棚卸計算.[年月日]"
        xSql = xSql & ",中間棚卸計算.[企業食材CD]"
        xSql = xSql & ",中間棚卸計算.[棚卸単価]"
    End If
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("kensakuAjax_update.asp", "afUpdateGTanaoroshiF_FromWork")
    Call csSQLMonitorLog("kensakuAjax_update.asp", "afUpdateGTanaoroshiF_FromWork", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateGTanaoroshiF_FromWork(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateGTanaoroshiF_FromWork = True
    
End Function


Function afUpdateGChukanTanaoroshi_FromWork()
'************************************************************************
'*  関数名      : Function afUpdateGChukanTanaoroshi_FromWork
'*  機能概要    : [G_中間棚卸F]のDELETE-INSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応＆棚卸金額計算方法の変更 by 吉村
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afUpdateGChukanTanaoroshi_FromWork = False
    
    Set xParameterList = New ParameterList
    'SQL文(DELETE)
    xSql = ""
    xSql = xSql & "DELETE FROM [G_中間棚卸F]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_棚卸入力2015]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = [G_中間棚卸F].[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = [G_中間棚卸F].[店舗CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = [G_中間棚卸F].[部門CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[年月日] = [G_中間棚卸F].[年月日]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = [G_中間棚卸F].[企業食材CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
    xSql = xSql & ")"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateGChukanTanaoroshi_FromWork(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Call xParameterList.Clear
    
    
    'SQL文(INSERT)
    xSql = ""
    xSql = xSql & "INSERT INTO [G_中間棚卸F] "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[棚卸数]"
    xSql = xSql & ",[棚卸金額]"
    xSql = xSql & ",[棚卸単価]"
    xSql = xSql & ",[変換倍率]"
    xSql = xSql & ",[単位CD]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " 中間棚卸.[企業CD]"
    xSql = xSql & ",中間棚卸.[店舗CD]"
    xSql = xSql & ",中間棚卸.[部門CD]"
    xSql = xSql & ",中間棚卸.[年月日]"
    xSql = xSql & ",中間棚卸.[企業食材CD]"
    xSql = xSql & ",ROUND(SUM(中間棚卸.棚卸数), 3) AS 棚卸数"
    xSql = xSql & ",ROUND(ROUND(SUM(中間棚卸.単価単位棚卸数), 3) * 中間棚卸.単価単位棚卸単価, 0) AS 棚卸金額"
    xSql = xSql & ",ISNULL(MAX(中間棚卸.洗替済棚卸単価), MAX(中間棚卸.[棚卸単価])) AS 棚卸単価"
    xSql = xSql & ",中間棚卸.[変換倍率]"
    xSql = xSql & ",中間棚卸.[単位CD]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID:Varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19) '更新日付:Varchar(19)
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[部門CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[年月日]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",[WG_中間棚卸2015].[棚卸数]"
    xSql = xSql & ",[WG_中間棚卸2015].[棚卸単価]"
    xSql = xSql & ",[WG_中間棚卸2015].[棚卸単価] AS 洗替済棚卸単価"
    xSql = xSql & ",[WG_中間棚卸2015].[変換倍率]"
    xSql = xSql & ",[WG_中間棚卸2015].[単位CD]"
    xSql = xSql & ",[WG_中間棚卸2015].[棚卸数] / [WG_中間棚卸2015].[変換倍率] AS 単価単位棚卸数"
    xSql = xSql & ",[WG_棚卸入力2015].[棚卸単価] AS 単価単位棚卸単価"
    xSql = xSql & " FROM [WG_棚卸入力2015]"
    xSql = xSql & " INNER JOIN [WG_中間棚卸2015]"
    xSql = xSql & " ON [WG_中間棚卸2015].[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & " AND [WG_中間棚卸2015].[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[棚卸数] IS NOT NULL"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    If apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI Then
        '発注分類別棚卸の場合
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[部門CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[年月日]"
        xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & ",[G_中間分類棚卸F].[棚卸数]"
        xSql = xSql & ",[G_中間分類棚卸F].[棚卸単価]"
        xSql = xSql & ",NULL AS 洗替済棚卸単価"
        xSql = xSql & ",[G_中間分類棚卸F].[変換倍率]"
        xSql = xSql & ",[G_中間分類棚卸F].[単位CD]"
        xSql = xSql & ",[G_中間分類棚卸F].[棚卸数] / [G_中間分類棚卸F].[変換倍率] AS 単価単位棚卸数"
        xSql = xSql & ",[WG_棚卸入力2015].[棚卸単価] AS 単価単位棚卸単価"
        xSql = xSql & " FROM [WG_棚卸入力2015]"
        xSql = xSql & " INNER JOIN [G_中間分類棚卸F]"
        xSql = xSql & " ON [G_中間分類棚卸F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[年月日] = [WG_棚卸入力2015].[年月日]"
        xSql = xSql & " AND [G_中間分類棚卸F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[棚卸数] IS NOT NULL"
        xSql = xSql & " AND NOT ([G_中間分類棚卸F].[発注分類CD] = ? AND [G_中間分類棚卸F].[登録区分] = ?)"
        If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 10000 Then
            Call xParameterList.AddNumeric(aplngHacchuBunrui, 4, 0)         '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(0)                               '登録区分:Integer
        ElseIf aplngHacchuBunrui > 10000 And aplngHacchuBunrui < 20000 Then
            Call xParameterList.AddNumeric(aplngHacchuBunrui - 10000, 4, 0) '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(1)                               '登録区分:Integer
        ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED Then
            '888888888:"いずれの発注分類にも含まれない食材"
            Call xParameterList.AddNumeric(0, 4, 0)                         '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(0)                               '登録区分:Integer
        End If
        xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    End If
    xSql = xSql & ") AS 中間棚卸"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 中間棚卸.[企業CD]"
    xSql = xSql & ",中間棚卸.[店舗CD]"
    xSql = xSql & ",中間棚卸.[部門CD]"
    xSql = xSql & ",中間棚卸.[年月日]"
    xSql = xSql & ",中間棚卸.[企業食材CD]"
    xSql = xSql & ",中間棚卸.[変換倍率]"
    xSql = xSql & ",中間棚卸.[単位CD]"
    xSql = xSql & ",中間棚卸.単価単位棚卸単価"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("kensakuAjax_update.asp", "afUpdateGChukanTanaoroshi_FromWork")
    Call csSQLMonitorLog("kensakuAjax_update.asp", "afUpdateGChukanTanaoroshi_FromWork", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateGChukanTanaoroshi_FromWork(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateGChukanTanaoroshi_FromWork = True
    
End Function

Function afUpdateGChukanBunruiTanaoroshi_FromGChukanTanaoroshi()
'************************************************************************
'*  関数名      : Function afUpdateGChukanBunruiTanaoroshi_FromGChukanTanaoroshi
'*  機能概要    : [G_棚卸F]のUPDATE
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 23.08.07 V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 新規作成 by 山下
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afUpdateGChukanBunruiTanaoroshi_FromGChukanTanaoroshi = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(UPDATE・G_棚卸F.棚卸金額=G_中間棚卸F.棚卸金額にする)
'    xSql = ""
'    xSql = xSql & "UPDATE [G_棚卸F] SET"
'    xSql = xSql & "  棚卸金額 = 1"    
'    xSql = xSql & " FROM [G_中間棚卸F] "
'    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
'    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
'    xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
'    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
'    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    
    afUpdateGChukanBunruiTanaoroshi_FromGChukanTanaoroshi = True
    
End Function

Function afUpdateGChukanBunruiTanaoroshi_FromWork()
'************************************************************************
'*  関数名      : Function afUpdateGChukanBunruiTanaoroshi_FromWork
'*  機能概要    : [G_中間分類棚卸F]のDELETE-INSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応＆棚卸金額計算方法の変更 by 吉村
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afUpdateGChukanBunruiTanaoroshi_FromWork = False
    
    Set xParameterList = New ParameterList
    'SQL文(DELETE)
    xSql = ""
    xSql = xSql & "DELETE FROM [G_中間分類棚卸F]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_棚卸入力2015]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = [G_中間分類棚卸F].[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = [G_中間分類棚卸F].[店舗CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = [G_中間分類棚卸F].[部門CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[年月日] = [G_中間分類棚卸F].[年月日]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = [G_中間分類棚卸F].[企業食材CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
    xSql = xSql & ")"
    xSql = xSql & " AND [G_中間分類棚卸F].[発注分類CD] = ?"
    xSql = xSql & " AND [G_中間分類棚卸F].[登録区分] = ?"
    If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 10000 Then
        Call xParameterList.AddNumeric(aplngHacchuBunrui, 4, 0)         '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(0)                               '登録区分:Integer
    ElseIf aplngHacchuBunrui > 10000 And aplngHacchuBunrui < 20000 Then
        Call xParameterList.AddNumeric(aplngHacchuBunrui - 10000, 4, 0) '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(1)                               '登録区分:Integer
    ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED Then
        '888888888:"いずれの発注分類にも含まれない食材"
        Call xParameterList.AddNumeric(0, 4, 0)                         '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(0)                               '登録区分:Integer
    End If
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateGChukanBunruiTanaoroshi_FromWork(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Call xParameterList.Clear
    
    
    'SQL文(INSERT)
    xSql = ""
    xSql = xSql & "INSERT INTO [G_中間分類棚卸F] "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[発注分類CD]"
    xSql = xSql & ",[登録区分]"
    xSql = xSql & ",[棚卸数]"
    xSql = xSql & ",[棚卸金額]"
    xSql = xSql & ",[棚卸単価]"
    xSql = xSql & ",[変換倍率]"
    xSql = xSql & ",[単位CD]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " 中間棚卸.[企業CD]"
    xSql = xSql & ",中間棚卸.[店舗CD]"
    xSql = xSql & ",中間棚卸.[部門CD]"
    xSql = xSql & ",中間棚卸.[年月日]"
    xSql = xSql & ",中間棚卸.[企業食材CD]"
    xSql = xSql & ",? AS [発注分類CD]"
    xSql = xSql & ",? AS [登録区分]"
    If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 10000 Then
        Call xParameterList.AddNumeric(aplngHacchuBunrui, 4, 0)         '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(0)                               '登録区分:Integer
    ElseIf aplngHacchuBunrui > 10000 And aplngHacchuBunrui < 20000 Then
        Call xParameterList.AddNumeric(aplngHacchuBunrui - 10000, 4, 0) '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(1)                               '登録区分:Integer
    ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED Then
        '888888888:"いずれの発注分類にも含まれない食材"
        Call xParameterList.AddNumeric(0, 4, 0)                         '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(0)                               '登録区分:Integer
    End If
    xSql = xSql & ",ROUND(SUM(中間棚卸.棚卸数), 3) AS 棚卸数"
    xSql = xSql & ",ROUND(ROUND(SUM(中間棚卸.単価単位棚卸数), 3) * 中間棚卸.単価単位棚卸単価, 0) AS 棚卸金額"
    xSql = xSql & ",ISNULL(MAX(中間棚卸.洗替済棚卸単価), MAX(中間棚卸.[棚卸単価])) AS 棚卸単価"
    xSql = xSql & ",中間棚卸.[変換倍率]"
    xSql = xSql & ",中間棚卸.[単位CD]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID:Varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19) '更新日付:Varchar(19)
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[部門CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[年月日]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",[WG_中間棚卸2015].[棚卸数]"
    xSql = xSql & ",[WG_中間棚卸2015].[棚卸単価]"
    xSql = xSql & ",[WG_中間棚卸2015].[棚卸単価] AS 洗替済棚卸単価"
    xSql = xSql & ",[WG_中間棚卸2015].[変換倍率]"
    xSql = xSql & ",[WG_中間棚卸2015].[単位CD]"
    xSql = xSql & ",[WG_中間棚卸2015].[棚卸数] / [WG_中間棚卸2015].[変換倍率] AS 単価単位棚卸数"
    xSql = xSql & ",[WG_棚卸入力2015].[棚卸単価] AS 単価単位棚卸単価"
    xSql = xSql & " FROM [WG_棚卸入力2015]"
    xSql = xSql & " INNER JOIN [WG_中間棚卸2015]"
    xSql = xSql & " ON [WG_中間棚卸2015].[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & " AND [WG_中間棚卸2015].[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[棚卸数] IS NOT NULL"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19) 
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)

    xSql = xSql & ") AS 中間棚卸"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 中間棚卸.[企業CD]"
    xSql = xSql & ",中間棚卸.[店舗CD]"
    xSql = xSql & ",中間棚卸.[部門CD]"
    xSql = xSql & ",中間棚卸.[年月日]"
    xSql = xSql & ",中間棚卸.[企業食材CD]"
    xSql = xSql & ",中間棚卸.[変換倍率]"
    xSql = xSql & ",中間棚卸.[単位CD]"
    xSql = xSql & ",中間棚卸.単価単位棚卸単価"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("kensakuAjax_update.asp", "afUpdateGChukanBunruiTanaoroshi_FromWork")
    Call csSQLMonitorLog("kensakuAjax_update.asp", "afUpdateGChukanBunruiTanaoroshi_FromWork", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateGChukanBunruiTanaoroshi_FromWork(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateGChukanBunruiTanaoroshi_FromWork = True
    
End Function

Function afUpdateGTanaoroshiBikouF_FromWork()
'************************************************************************
'*  関数名      : Function afUpdateGTanaoroshiBikouF_FromWork
'*  機能概要    : [G_棚卸備考F]のDELETE-INSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev.16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount

    afUpdateGTanaoroshiBikouF_FromWork = False

    Set xParameterList = New ParameterList
    'SQL文(DELETE)
    xSql = ""
    xSql = xSql & "DELETE FROM [G_棚卸備考F]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_棚卸入力2015]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = [G_棚卸備考F].[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = [G_棚卸備考F].[店舗CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = [G_棚卸備考F].[部門CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[年月日] = [G_棚卸備考F].[年月日]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = [G_棚卸備考F].[企業食材CD]"
    xSql = xSql & ")"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateGTanaoroshiBikouF_FromWork(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Call xParameterList.Clear


    'SQL文(INSERT)
    xSql = ""
    xSql = xSql & "INSERT INTO [G_棚卸備考F] "
    xSql = xSql & "([企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[発注分類CD]"
    xSql = xSql & ",[登録区分]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[賞味期限]"
    xSql = xSql & ",[変換倍率]"
    xSql = xSql & ",[単位CD]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " WG_棚卸入力2015.[企業CD]"
    xSql = xSql & ",WG_棚卸入力2015.[店舗CD]"
    xSql = xSql & ",WG_棚卸入力2015.[部門CD]"
    xSql = xSql & ",WG_棚卸入力2015.[年月日]"
    xSql = xSql & ",WG_棚卸入力2015.[企業食材CD]"
    xSql = xSql & ",? AS [発注分類CD]"
    xSql = xSql & ",? AS [登録区分]"
    If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 10000 Then
        Call xParameterList.AddNumeric(aplngHacchuBunrui, 4, 0)         '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(0)                               '登録区分:Integer
    ElseIf aplngHacchuBunrui > 10000 And aplngHacchuBunrui < 20000 Then
        Call xParameterList.AddNumeric(aplngHacchuBunrui - 10000, 4, 0) '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(1)                               '登録区分:Integer
    Else
        Call xParameterList.AddNumeric(0, 4, 0)                         '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(0)                               '登録区分:Integer
    End If
    xSql = xSql & ",中間棚卸.[納品日] AS 納品日"
    xSql = xSql & ",中間棚卸.[賞味期限] AS 賞味期限"
    xSql = xSql & ",中間棚卸.[変換倍率]"
    xSql = xSql & ",中間棚卸.[単位CD]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 'ﾕｰｻﾞID:Varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19) '更新日付:Varchar(19)
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [WG_中間棚卸2015] 中間棚卸 WITH(NOLOCK)"
    xSql = xSql & " ON 中間棚卸.[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & " AND 中間棚卸.[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & " AND 中間棚卸.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND 中間棚卸.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND 中間棚卸.[棚卸数] IS NOT NULL"
    xSql = xSql & " AND (中間棚卸.[納品日] <> '' OR 中間棚卸.[賞味期限] <> '')"

    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("kensakuAjax_update.asp", "afUpdateGTanaoroshiBikouF_FromWork")
    Call csSQLMonitorLog("kensakuAjax_update.asp", "afUpdateGTanaoroshiBikouF_FromWork", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateGTanaoroshiBikouF_FromWork(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afUpdateGTanaoroshiBikouF_FromWork = True

End Function


Function afValidate_Exist_DifferenceOfTanka(ByRef apintResultCode)
'************************************************************************
'*  関数名      : Function afValidate_Exist_DifferenceOfTanka
'*  機能概要    : [G_中間分類棚卸F]に発注分類CD違いで単価の異なる食材が存在するか検証する
'*  引数        : ByRef apintResultCode : 結果コード ※グローバル変数を編集する目印として
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    If apobjZaikoCtl.intBunruiBetsuTanaKubun <> P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI Then
        afValidate_Exist_DifferenceOfTanka = True
        Exit Function
    End If
    
    afValidate_Exist_DifferenceOfTanka = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [G_中間分類棚卸F]"
    xSql = xSql & " WHERE [G_中間分類棚卸F].[棚卸数] IS NOT NULL"
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [G_中間分類棚卸F] AS 今回更新対象"
    xSql = xSql & " WHERE 今回更新対象.[企業CD] = [G_中間分類棚卸F].[企業CD]"
    xSql = xSql & " AND 今回更新対象.[店舗CD] = [G_中間分類棚卸F].[店舗CD]"
    xSql = xSql & " AND 今回更新対象.[部門CD] = [G_中間分類棚卸F].[部門CD]"
    xSql = xSql & " AND 今回更新対象.[年月日] = [G_中間分類棚卸F].[年月日]"
    xSql = xSql & " AND 今回更新対象.[企業食材CD] = [G_中間分類棚卸F].[企業食材CD]"
    xSql = xSql & " AND 今回更新対象.[変換倍率] = [G_中間分類棚卸F].[変換倍率]"
    xSql = xSql & " AND 今回更新対象.[単位CD] = [G_中間分類棚卸F].[単位CD]"
    xSql = xSql & " AND 今回更新対象.[発注分類CD] = ?"
    xSql = xSql & " AND 今回更新対象.[登録区分] = ?"
    xSql = xSql & " AND 今回更新対象.[棚卸単価] <> [G_中間分類棚卸F].[棚卸単価]"
    If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 10000 Then
        Call xParameterList.AddNumeric(aplngHacchuBunrui, 4, 0)         '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(0)                               '登録区分:Integer
    ElseIf aplngHacchuBunrui > 10000 And aplngHacchuBunrui < 20000 Then
        Call xParameterList.AddNumeric(aplngHacchuBunrui - 10000, 4, 0) '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(1)                               '登録区分:Integer
    ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED Then
        '888888888:"いずれの発注分類にも含まれない食材"
        Call xParameterList.AddNumeric(0, 4, 0)                         '発注分類CD:Numeric(4, 0)
        Call xParameterList.AddInteger(0)                               '登録区分:Integer
    End If
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_棚卸入力2015]"
    xSql = xSql & " INNER JOIN [WG_中間棚卸2015]"
    xSql = xSql & " ON [WG_中間棚卸2015].[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & " AND [WG_中間棚卸2015].[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[企業CD] = 今回更新対象.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = 今回更新対象.[店舗CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = 今回更新対象.[部門CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[年月日] = 今回更新対象.[年月日]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = 今回更新対象.[企業食材CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[変換倍率] = 今回更新対象.[変換倍率]"
    xSql = xSql & " AND [WG_中間棚卸2015].[単位CD] = 今回更新対象.[単位CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
    xSql = xSql & ")"
    xSql = xSql & ")"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidate_Exist_DifferenceOfTanka(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '発注分類CD違いで単価の異なる食材が存在
        apintResultCode = P_CON_RESULT_CODE_SUCCESSFUL_EXIST_DIFFERENCE
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        'OK
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afValidate_Exist_DifferenceOfTanka = True
    
End Function

Function afInsertTmpGZaikoCalc_Work()
'************************************************************************
'*  関数名      : Function afInsertTmpGZaikoCalc_Work
'*  機能概要    : [TMP_G_在庫計算対象]のDELETE-INSERT
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.9   No.16_017 棚卸入力ユーザレスポンス対応 by 末永
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount

    afInsertTmpGZaikoCalc_Work = False

    Set xParameterList = New ParameterList
    'SQL文(DELETE)
    xSql = ""
    xSql = xSql & "DELETE FROM [TMP_G_在庫計算対象]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_棚卸入力2015]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = [TMP_G_在庫計算対象].[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = [TMP_G_在庫計算対象].[店舗CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = [TMP_G_在庫計算対象].[部門CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = [TMP_G_在庫計算対象].[企業食材CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[年月日] = [TMP_G_在庫計算対象].[年月日]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"
    xSql = xSql & " AND [TMP_G_在庫計算対象].[在庫変動項目区分] = 1"
    xSql = xSql & " AND [TMP_G_在庫計算対象].[処理対象起動区分] = 2"
    xSql = xSql & " AND [TMP_G_在庫計算対象].[処理中ﾌﾗｸﾞ] = 0"
    xSql = xSql & ")"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0) '店舗CD:Numeric(4, 0)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertTmpGZaikoCalc_Work(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Call xParameterList.Clear
    

    'SQL文(INSERT)
    xSql = ""
    xSql = xSql & "INSERT INTO [TMP_G_在庫計算対象] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[在庫変動項目区分]"
    xSql = xSql & ",[処理対象起動区分]"
    xSql = xSql & ",[処理中ﾌﾗｸﾞ]"
    xSql = xSql & ",[数量]"
    xSql = xSql & ",[単価]"
    xSql = xSql & ",[本部単価]"
    xSql = xSql & ",[金額]"
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "?"
    xSql = xSql & ",WG_棚卸入力2015.[作成日時]"
    xSql = xSql & ",?"

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)

    xSql = xSql & ",WG_棚卸入力2015.[企業CD]"
    xSql = xSql & ",WG_棚卸入力2015.[店舗CD]"
    xSql = xSql & ",WG_棚卸入力2015.[部門CD]"
    xSql = xSql & ",WG_棚卸入力2015.[企業食材CD]"
    xSql = xSql & ",WG_棚卸入力2015.[年月日]"
    xSql = xSql & ",1"
    xSql = xSql & ",1"
    xSql = xSql & ",0"
    xSql = xSql & ",WG_棚卸入力2015.[棚卸数]"
    xSql = xSql & ",WG_棚卸入力2015.[棚卸単価]"
    xSql = xSql & ",WG_棚卸入力2015.[本部単価]"
    xSql = xSql & ",WG_棚卸入力2015.[計算列_棚卸金額]"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[更新要否フラグ] = 1"

    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)

    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("kensakuAjax_update.asp", "afInsertTmpGZaikoCalc_Work")
    Call csSQLMonitorLog("kensakuAjax_update.asp", "afInsertTmpGZaikoCalc_Work", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertTmpGZaikoCalc_Work(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing


    afInsertTmpGZaikoCalc_Work = True

End Function


Function afExecuteBatch()
'************************************************************************
'*  関数名      : Function afExecuteBatch
'*  機能概要    : バッチ処理を実行
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.9   No.16_017 棚卸入力ユーザレスポンス対応 by 末永
'************************************************************************

    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    

    'TGP500.exe (SESSIONID) (作成日時) (サーバー名)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TGP500\TGP500.exe"
    xExe = xExe & " """ & Session.SessionID & """"
    xExe = xExe & " """ & apstrWorkCreateDate & """"
    xExe = xExe & " """ & apstrServerName & """"
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
		apintResultCode = G_CON_RESULT_CODE_NG
        Call csOutputLogTxt(err.number, "afExecuteBatch(kensakuAjax_update.asp):" & err.Description, "Error", Session("PROCID"))
        Exit Function
    End If    


    afExecuteBatch = True

End Function

Function afGetNotUpdateRecords()
'************************************************************************
'*  関数名      : Function afGetNotUpdateRecords
'*  機能概要    : 更新対象外のレコード抽出
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afGetNotUpdateRecords = False
    apNotUpdateRecordsCnt = 0
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT  "
    xSql = xSql & "  OTHER.企業食材CD "
    xSql = xSql & " ,MY.企業食材名称 "
    xSql = xSql & " ,OTHER.検索時棚卸数 "
    xSql = xSql & " ,MY.棚卸数 入力棚卸数 "
    xSql = xSql & " ,OTHER.棚卸数 他入力棚卸数 "
    xSql = xSql & " FROM WG_棚卸入力2015 MY "
    xSql = xSql & " INNER JOIN WG_中間棚卸2015 OTHER "
    xSql = xSql & " ON  OTHER.AspitID  <> ? "
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND OTHER.実績F更新日時 BETWEEN MY.作成日時 AND ? "   
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)  
    xSql = xSql & " AND OTHER.企業CD = MY.企業CD "
    xSql = xSql & " AND OTHER.企業食材CD = MY.企業食材CD "
    xSql = xSql & " WHERE MY.[作成日時] = ? "
    xSql = xSql & " AND MY.[AspitID] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND MY.棚卸入力更新可否フラグ = 9 "
    xSql = xSql & " AND MY.更新要否フラグ = 0 "
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apNotUpdateRecordsCnt, apNotUpdateRecords, "afGetNotUpdateRecords(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetNotUpdateRecords = True

End Function

Function afUpdateEditFlagOff()
'************************************************************************
'*  関数名      : Function afUpdateEditFlagOff
'*  機能概要    : [WG_棚卸入力2015]のOff更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afUpdateEditFlagOff = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸入力更新可否フラグ] = 0"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "  AND [AspitID] = ?"
    xSql = xSql & "  AND [棚卸入力更新可否フラグ] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuAjax_editflg_off.asp", "afUpdateEditFlagOff")
    Call csSQLMonitorLog("kensakuAjax_editflg_off.asp", "afUpdateEditFlagOff", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateEditFlagOff(kensakuAjax_editflg_off.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateEditFlagOff = True
    
End Function

Function afGetNotUpdateRecordsMsg()
'************************************************************************
'*  関数名      : Function afGetNotUpdateRecordsMsg
'*  機能概要    : 更新対象外のメッセージ生成
'*  引数        : 無し
'*  戻り値      : 更新不可食材の一覧情報
'*  備考        : 
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'************************************************************************
    Dim xRowIdx
    Dim xRtn
    xRowIdx = 0
    xRtn = "他ユーザが棚卸数を更新したため、以下食材は更新できませんでした。<br>以下食材以外は更新できています。<br>"
    Do While xRowIdx < apNotUpdateRecordsCnt
        xRtn = xRtn & "<br>・食材CD：" & apNotUpdateRecords(0, xRowIdx)
        xRtn = xRtn & "　"
        xRtn = xRtn & "食材名称：" & apNotUpdateRecords(1, xRowIdx)
        xRtn = xRtn & "<br>検索時棚卸数 " & cfIIf(isnull(apNotUpdateRecords(2, xRowIdx)),0,apNotUpdateRecords(2, xRowIdx))
        xRtn = xRtn & "　"
        If Not isnull(apNotUpdateRecords(4, xRowIdx)) Then
            xRtn = xRtn & "他ユーザー更新棚卸数 " & apNotUpdateRecords(4, xRowIdx)
        End If
        xRtn = xRtn & "　"
        xRtn = xRtn & "入力棚卸数 " & apNotUpdateRecords(3, xRowIdx)        
        xRowIdx = xRowIdx + 1
    Loop

    afGetNotUpdateRecordsMsg = xRtn
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*  更新履歴    : Rev 16.8.9   No.16_017 棚卸入力ユーザレスポンス対応 by 末永
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = "棚卸データの更新が終了しました。<br>在庫照会などの集計データ表示には数秒～１０分程度かかる場合があります。"
    Case G_CON_RESULT_CODE_NO_DATA
        '"更新対象のデータがありませんでした。"
        xMessage = MSG_INF023
    Case P_CON_RESULT_CODE_SUCCESSFUL_EXIST_DIFFERENCE
        xMessage = "棚卸データの更新が終了しました。<br>発注分類CD違いで単価の異なる食材が存在します。更新処理を行ってください。<br>在庫照会などの集計データ表示には数秒～１０分程度かかる場合があります。"
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_CODE_NOT_UPDATE
        '"更新不可レコードの生成"
        xMessage = afGetNotUpdateRecordsMsg()
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
