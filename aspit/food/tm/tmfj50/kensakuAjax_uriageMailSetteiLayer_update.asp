<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj50/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_uriageMailSetteiLayer_update.asp
'*  機能概要    : 売上報告メール送信設定レイヤの更新処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
Dim aplngUriageMailUpdateKbn  '0:登録, 1:更新, 2:削除
Dim aplngUriageMailTenpoKbn  '1:全ての店舗, 2:店舗指定

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngUriageMailUpdateKbn    = apRequestDataMap.GetLng("lngUpdateKubun", 0)
    aplngUriageMailTenpoKbn    = apRequestDataMap.GetLng("lngUriageMail_TenpoKubun", P_CON_KBN_TENPO_ALL)

    apintResultCode             = G_CON_RESULT_CODE_NG

    Call csCollectOperationLog("更新")
    
    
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
        apintResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_Update()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    
    'トランザクション主処理
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
End Sub

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    
    afMainTransLogic = False
    
    Select Case aplngUriageMailUpdateKbn
    '--------------------------------------------------------
    ' 登録
    '--------------------------------------------------------
    Case P_CON_KBN_MASTER_INSERT

        '①『M_売上報告ﾒｰﾙ設定』の登録
        If Not afInsertTable_UriageMailSettei() Then
            Exit Function
        End If

        '店舗指定の場合のみ
        If (aplngUriageMailTenpoKbn = P_CON_KBN_TENPO_SELECT) Then
            '②-2『M_売上報告ﾒｰﾙ設定_対象店舗』の登録
            If Not afInsertTable_UriageMailSettei_Tenpo() Then
                 Exit Function
            End If 
        End If

        '③『M_売上報告ﾒｰﾙ設定_送信時刻』の登録
        If Not afInsertTable_UriageMailSettei_Time() Then
            Exit Function
        End If

        '④『M_売上報告ﾒｰﾙ設定_出力項目』の登録
        If Not afInsertTable_UriageMailSettei_Item() Then
            Exit Function
        End If 


    '--------------------------------------------------------
    ' 更新
    '--------------------------------------------------------
    Case P_CON_KBN_MASTER_UPDATE

        '①『M_売上報告ﾒｰﾙ設定』の更新
        If Not afUpdateTable_UriageMailSettei() Then
            Exit Function
        End If

        '②-1『M_売上報告ﾒｰﾙ設定_対象店舗』の削除
        If Not afDeleteTable_UriageMailSettei_Tenpo() Then
             Exit Function
        End If 

        '店舗指定の場合のみ
        If (aplngUriageMailTenpoKbn = P_CON_KBN_TENPO_SELECT) Then
            '②-2『M_売上報告ﾒｰﾙ設定_対象店舗』の登録
            If Not afInsertTable_UriageMailSettei_Tenpo() Then
                 Exit Function
            End If 
        End If


        '③-1『M_売上報告ﾒｰﾙ設定_送信時刻』の削除
        If Not afDeleteTable_UriageMaiSetteil_Time() Then
            Exit Function
        End If    

        '③-2『M_売上報告ﾒｰﾙ設定_送信時刻』の登録
        If Not afInsertTable_UriageMailSettei_Time() Then
            Exit Function
        End If


        '④-1『M_売上報告ﾒｰﾙ設定_出力項目』の削除
        If Not afDeleteTable_UriageMailSettei_Item() Then
            Exit Function
        End If 

        '④-2『M_売上報告ﾒｰﾙ設定_出力項目』の登録
        If Not afInsertTable_UriageMailSettei_Item() Then
            Exit Function
        End If 


    '--------------------------------------------------------
    ' 削除
    '--------------------------------------------------------
    Case P_CON_KBN_MASTER_DELETE

        '①『M_売上報告ﾒｰﾙ設定』の削除
        If Not afDeleteTable_UriageMailSettei() Then
            Exit Function
        End If

        '②『M_売上報告ﾒｰﾙ設定_対象店舗』の削除
        If Not afDeleteTable_UriageMailSettei_Tenpo() Then
             Exit Function
        End If 

        '③『M_売上報告ﾒｰﾙ設定_送信時刻』の削除
        If Not afDeleteTable_UriageMaiSetteil_Time() Then
            Exit Function
        End If  

        '④『M_売上報告ﾒｰﾙ設定_出力項目』の削除
        If Not afDeleteTable_UriageMailSettei_Item() Then
            Exit Function
        End If 

        '⑤『M_履歴_送信ﾒｰﾙ管理』の登録
        If Not afInsertTable_UriageMailSettei_History() Then
            Exit Function
        End If
    
        '⑥『M_送信ﾒｰﾙ管理』の削除
        If Not afDeleteTable_UriageMailSettei_Adress() Then
            Exit Function
        End If

    End Select

    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function


Function afDeleteTable_UriageMailSettei()
'************************************************************************
'*  関数名      : Function afDeleteTable_UriageMailSettei
'*  機能概要    : M_売上報告ﾒｰﾙ設定テーブルの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afDeleteTable_UriageMailSettei = False
    
    Set xParameterList = New ParameterList

    'SQL文 
    xSql = ""
    xSql = xSql & "DELETE FROM [M_売上報告ﾒｰﾙ設定] "
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        '企業CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable_UriageMailSettei(kensakuAjax_uriageMailSetteiLayer_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afDeleteTable_UriageMailSettei = True
    
End Function

Function afInsertTable_UriageMailSettei()
'************************************************************************
'*  関数名      : Function afInsertTable_UriageMailSettei
'*  機能概要    : M_売上報告ﾒｰﾙ設定テーブルへの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afInsertTable_UriageMailSettei = False
    
    Set xParameterList = New ParameterList

    'SQL文 M_売上報告ﾒｰﾙ設定
    xSql = ""
    xSql = xSql & "INSERT INTO [M_売上報告ﾒｰﾙ設定] ( "
    xSql = xSql & "    [企業CD] "
    xSql = xSql & "  , [店舗選択区分] "
    xSql = xSql & "  , [明細順区分] "
    xSql = xSql & "  , [小計出力ﾌﾗｸﾞ] "
    xSql = xSql & "  , [総合計出力ﾌﾗｸﾞ] "
    xSql = xSql & "  , [出力方法区分] "
    xSql = xSql & "  , [基準時刻] "
    xSql = xSql & "  , [ﾕｰｻﾞID] "
    xSql = xSql & "  , [更新日付] "
    xSql = xSql & ") VALUES ( "
    xSql = xSql & "   ?  "  '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        
    xSql = xSql & " , ? "   '店舗選択区分, numeric(1, 0)
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_TenpoKubun", P_CON_KBN_TENPO_ALL), 1, 0)      
    xSql = xSql & " , ? "   '明細順区分, numeric(1, 0)
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_SortKubun", P_CON_KBN_SORT_TENPO), 1, 0)      
    xSql = xSql & " , ? "   '小計出力ﾌﾗｸﾞ, numeric(1, 0)
    xSql = xSql & " , ? "   '総合計出力ﾌﾗｸﾞ, numeric(1, 0)

    If (apRequestDataMap.GetLng("lngUriageMail_SortKubun", P_CON_KBN_SORT_TENPO) = P_CON_KBN_SORT_TENPO) Then
        '店舗CD順
        Call xParameterList.AddNumeric(P_CON_KBN_SHOKEI_OFF, 1, 0)   
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_SogokeiKubun", 0), 1, 0)      
    Else
        '店舗CD順以外
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_ShokeiKubun", 0), 1, 0)   
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_SogokeiKubun_GC", 0), 1, 0)      
    End If   
    xSql = xSql & " , ? "   '出力方法区分, numeric(1, 0)
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_OutputKubun", P_CON_KBN_OUTPUT_MAIL), 1, 0)      
    xSql = xSql & " , ? "   '基準時刻, varchar(5)
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("selUriageMail_SendingTime"), 5)            
    xSql = xSql & " , ? "   'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     
    xSql = xSql & " , ? "   '更新日付, varchar(19)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)            
    xSql = xSql & " ) "

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_UriageMailSettei(kensakuAjax_uriageMailSetteiLayer_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afInsertTable_UriageMailSettei = True
    
End Function
Function afUpdateTable_UriageMailSettei()
'************************************************************************
'*  関数名      : Function afUpdateTable_UriageMailSettei
'*  機能概要    : M_売上報告ﾒｰﾙ設定テーブルへの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afUpdateTable_UriageMailSettei = False
    
    Set xParameterList = New ParameterList

    'SQL文 
    xSql = ""
    xSql = xSql & "UPDATE [M_売上報告ﾒｰﾙ設定] SET"
    xSql = xSql & " [店舗選択区分] = ? "
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_TenpoKubun", P_CON_KBN_TENPO_ALL), 1, 0)      
    xSql = xSql & ",[明細順区分] = ?"
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_SortKubun", P_CON_KBN_SORT_TENPO), 1, 0)      
    xSql = xSql & ",[小計出力ﾌﾗｸﾞ] = ? "
    xSql = xSql & ",[総合計出力ﾌﾗｸﾞ] = ?"
    If (apRequestDataMap.GetLng("lngUriageMail_SortKubun", P_CON_KBN_SORT_TENPO) = P_CON_KBN_SORT_TENPO) Then
        '店舗CD順
        Call xParameterList.AddNumeric(P_CON_KBN_SHOKEI_OFF, 1, 0)   
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_SogokeiKubun", 0), 1, 0)      
    Else
        '店舗CD順以外
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_ShokeiKubun", 0), 1, 0)      
        Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_SogokeiKubun_GC", 0), 1, 0)      
    End If   
    xSql = xSql & ",[出力方法区分] = ? "
    Call xParameterList.AddNumeric(apRequestDataMap.GetLng("lngUriageMail_OutputKubun", P_CON_KBN_OUTPUT_MAIL), 1, 0)      
    xSql = xSql & ",[基準時刻] = ?"
    Call xParameterList.AddVarchar(apRequestDataMap.GetStr("selUriageMail_SendingTime"), 5)            
    xSql = xSql & ",[ﾕｰｻﾞID] = ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     
    xSql = xSql & ",[更新日付] = ?"
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)            

    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        '企業CD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable_UriageMailSettei(kensakuAjax_uriageMailSetteiLayer_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afUpdateTable_UriageMailSettei = True
    
End Function


Function afDeleteTable_UriageMailSettei_Tenpo()
'************************************************************************
'*  関数名      : Function afDeleteTable_UriageMailSettei_Tenpo
'*  機能概要    : M_売上報告ﾒｰﾙ設定_対象店舗テーブルの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afDeleteTable_UriageMailSettei_Tenpo = False
    
    Set xParameterList = New ParameterList

    'SQL文 
    xSql = ""
    xSql = xSql & "DELETE FROM [M_売上報告ﾒｰﾙ設定_対象店舗] "
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        '企業CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable_UriageMailSettei_Tenpo(kensakuAjax_uriageMailSetteiLayer_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afDeleteTable_UriageMailSettei_Tenpo = True
    
End Function

Function afInsertTable_UriageMailSettei_Tenpo()
'************************************************************************
'*  関数名      : Function afInsertTable_UriageMailSettei_Tenpo
'*  機能概要    : M_売上報告ﾒｰﾙ設定_対象店舗テーブルの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
 	Dim xArray

    afInsertTable_UriageMailSettei_Tenpo = False

    xArray = Split(apRequestDataMap.GetStr("strUriageSetteiTenpoCd"),",")

    Set xParameterList = New ParameterList

    For xIdx = 0 To UBound(xArray)

        xParameterList.Clear()

        'SQL文 
        xSql = ""
        xSql = xSql & "INSERT INTO [M_売上報告ﾒｰﾙ設定_対象店舗] ( "
        xSql = xSql & "    [企業CD] "
        xSql = xSql & "  , [店舗CD] "
        xSql = xSql & "  , [ﾕｰｻﾞID] "
        xSql = xSql & "  , [更新日付] "
        xSql = xSql & ") VALUES ( "
        xSql = xSql & "   ?  "  '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        
        xSql = xSql & " , ? "   '店舗CD, numeric(4, 0)
        Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)        
        xSql = xSql & " , ? "   'ﾕｰｻﾞID, varchar(8)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)     
        xSql = xSql & " , ? "   '更新日付, varchar(19)
        Call xParameterList.AddVarchar(cfSetDatetime(), 19)            
        xSql = xSql & " ) "

        'INSERT実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_UriageMailSettei_Tenpo(kensakuAjax_uriageMailSetteiLayer_update.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS

        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select

    Next
    
    Set xParameterList = Nothing

    afInsertTable_UriageMailSettei_Tenpo = True
    
End Function

Function afDeleteTable_UriageMaiSetteil_Time()
'************************************************************************
'*  関数名      : Function afDeleteTable_UriageMaiSetteil_Time
'*  機能概要    : M_売上報告ﾒｰﾙ設定_送信時刻テーブルの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afDeleteTable_UriageMaiSetteil_Time = False
    
    Set xParameterList = New ParameterList

    'SQL文 
    xSql = ""
    xSql = xSql & "DELETE FROM [M_売上報告ﾒｰﾙ設定_送信時刻] "
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        '企業CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable_UriageMaiSetteil_Time(kensakuAjax_uriageMailSetteiLayer_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afDeleteTable_UriageMaiSetteil_Time = True
    
End Function
Function afInsertTable_UriageMailSettei_Time()
'************************************************************************
'*  関数名      : Function afInsertTable_UriageMailSettei_Time
'*  機能概要    : M_売上報告ﾒｰﾙ設定_送信時刻テーブルの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afInsertTable_UriageMailSettei_Time = False
    
    Set xParameterList = New ParameterList

    For xIdx = 0 To 23

        If (apRequestDataMap.GetStr("chkUriageMail_TimeList_" & xIdx) = "1") Then

            xParameterList.Clear()

            'SQL文 
            xSql = ""
            xSql = xSql & "INSERT INTO [M_売上報告ﾒｰﾙ設定_送信時刻] ( "
            xSql = xSql & "    [企業CD] "
            xSql = xSql & "  , [送信時刻] "
            xSql = xSql & "  , [ﾕｰｻﾞID] "
            xSql = xSql & "  , [更新日付] "
            xSql = xSql & ") VALUES ( "
            xSql = xSql & "   ?  "  '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        
            xSql = xSql & " , ? "   '送信時刻, varchar(5)
            Call xParameterList.AddVarchar(apRequestDataMap.GetStr("strUriageMail_TimeList_" & xIdx), 5)            
            xSql = xSql & " , ? "   'ﾕｰｻﾞID, varchar(8)
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)     
            xSql = xSql & " , ? "   '更新日付, varchar(19)
            Call xParameterList.AddVarchar(cfSetDatetime(), 19)            
            xSql = xSql & " ) "

            'INSERT実行
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_UriageMailSettei_Time(kensakuAjax_uriageMailSetteiLayer_update.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS

            Case Else
                'SQL_NG
                If xDBResult.IsSystemRetryPossible() Then
                    apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    apintResultCode = G_CON_RESULT_CODE_NG
                End If
                Set xParameterList = Nothing
                Exit Function
            End Select

        End If
    Next
    
    Set xParameterList = Nothing

    afInsertTable_UriageMailSettei_Time = True
    
End Function
Function afDeleteTable_UriageMailSettei_Item()
'************************************************************************
'*  関数名      : Function afDeleteTable_UriageMailSettei_Item
'*  機能概要    : M_売上報告ﾒｰﾙ設定_出力項目テーブルの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afDeleteTable_UriageMailSettei_Item = False
    
    Set xParameterList = New ParameterList

    'SQL文 
    xSql = ""
    xSql = xSql & "DELETE FROM [M_売上報告ﾒｰﾙ設定_出力項目] "
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        '企業CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable_UriageMailSettei_Item(kensakuAjax_uriageMailSetteiLayer_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afDeleteTable_UriageMailSettei_Item = True
    
End Function

Function afInsertTable_UriageMailSettei_Item()
'************************************************************************
'*  関数名      : Function afInsertTable_UriageMailSettei_Item
'*  機能概要    : M_売上報告ﾒｰﾙ設定_出力項目テーブルの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
	Dim xArray


    afInsertTable_UriageMailSettei_Item = False

    xArray = Split(apRequestDataMap.GetStr("strUriageSetteiItemId"),",")
    
    Set xParameterList = New ParameterList

    For xIdx = 0 To UBound(xArray)

        xParameterList.Clear()

        'SQL文 
        xSql = ""
        xSql = xSql & "INSERT INTO [M_売上報告ﾒｰﾙ設定_出力項目] ( "
        xSql = xSql & "    [企業CD] "
        xSql = xSql & "  , [項目ID] "
        xSql = xSql & "  , [ﾕｰｻﾞID] "
        xSql = xSql & "  , [更新日付] "
        xSql = xSql & ") VALUES ( "
        xSql = xSql & "   ?  "  '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        
        xSql = xSql & " , ? "   '項目ID, varchar(3)
        Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 3, 0)        
        xSql = xSql & " , ? "   'ﾕｰｻﾞID, varchar(8)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)     
        xSql = xSql & " , ? "   '更新日付, varchar(19)
        Call xParameterList.AddVarchar(cfSetDatetime(), 19)            
        xSql = xSql & " ) "

        'INSERT実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_UriageMailSettei_Item(kensakuAjax_uriageMailSetteiLayer_update.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS

        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    Next
    
    Set xParameterList = Nothing

    afInsertTable_UriageMailSettei_Item = True
    
End Function

Function afDeleteTable_UriageMailSettei_Adress()
'************************************************************************
'*  関数名      : Function afDeleteTable_UriageMailSettei_Adress
'*  機能概要    : M_送信ﾒｰﾙ管理テーブルの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afDeleteTable_UriageMailSettei_Adress = False
    
    Set xParameterList = New ParameterList

    'SQL文 
    xSql = ""
    xSql = xSql & "DELETE FROM [M_送信ﾒｰﾙ管理] "
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        '企業CD, numeric(8, 0)

    xSql = xSql & " AND  [業務区分] = ? "
	Call xParameterList.AddNumeric(P_CON_KBN_GYOMU_URIAGE_MAIL, 1, 0)	'業務区分…numeric(1,0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable_UriageMailSettei_Adress(kensakuAjax_uriageMailSetteiLayer_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afDeleteTable_UriageMailSettei_Adress = True
    
End Function

Function afInsertTable_UriageMailSettei_History()
'************************************************************************
'*  関数名      : Function afInsertTable_UriageMailSettei_History
'*  機能概要    : M_履歴_送信ﾒｰﾙ管理の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
   
    afInsertTable_UriageMailSettei_History = False
    
    Set xParameterList = New ParameterList

    'SQL文 
    'M_履歴_送信ﾒｰﾙ管理を登録
	xSql = ""
	xSql = xSql & " INSERT INTO [M_履歴_送信ﾒｰﾙ管理] ("
	xSql = xSql & "	[業務区分]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[送信区分]"
	xSql = xSql & ",[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[送信時刻]"
	xSql = xSql & ",[受注お知らせ前回送信日時]"
	xSql = xSql & ",[前回起動日時]"
	xSql = xSql & ",[受注明細表示区分]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ",[変更日付]"
	xSql = xSql & ",[操作ﾕｰｻﾞID]"
	xSql = xSql & ") SELECT "
	xSql = xSql & "	[業務区分]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[送信区分]"
	xSql = xSql & ",[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[送信時刻]"
	xSql = xSql & ",[受注お知らせ前回送信日時]"
	xSql = xSql & ",[前回起動日時]"
	xSql = xSql & ",[受注明細表示区分]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)		            '変更日付…Varchar(19)	
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		            '操作ﾕｰｻﾞID…Varchar(8)	
    xSql = xSql & " FROM [M_送信ﾒｰﾙ管理]"
	xSql = xSql & " WHERE [業務区分] = ?"
	Call xParameterList.AddNumeric(P_CON_KBN_GYOMU_URIAGE_MAIL, 1, 0)	'業務区分…numeric(1,0)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		    'ﾛｸﾞｲﾝ企業CD…numeric(8,0)
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(0, 4,0)				                '店舗CD…numeric(4,0)
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(0, 8,0)			                    '仕入先CD, numeric(8,0)		
	xSql = xSql & " AND [営業所CD] = ?"
	Call xParameterList.AddNumeric(0, 4,0)			                    '営業所CD, numeric(4,0)

    'Insert実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_UriageMailSettei_History(kensakuAjax_uriageMailSetteiLayer_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afInsertTable_UriageMailSettei_History = True
    
End Function


Sub asCreateJSON_Update()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Update()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        Select Case aplngUriageMailUpdateKbn
        Case P_CON_KBN_MASTER_INSERT
            '"登録が終了しました。"
            xMessage = "売上報告メール送信設定の登録が完了しました。"
            xMessage = xMessage & "<BR>売上報告メールを受信するには、引き続き下記の設定を行ってください。"
            xMessage = xMessage & "<BR>①「検索実行」ボタンを押す"
            xMessage = xMessage & "<BR>②送信対象のメールアドレス欄で「売上報告メール」を選択し、「追加する」を押す"
        Case P_CON_KBN_MASTER_UPDATE
            '"更新が終了しました。"
            xMessage = MSG_INF003
        Case P_CON_KBN_MASTER_DELETE
            '"削除が終了しました。"
            xMessage = MSG_INF002
        End Select

    Case G_CON_RESULT_CODE_DUPLICATE
        '"コード「{1}」は登録済みです。"
        xMessage = Replace(Replace(MSG_ERR042, "{0}", ""), "{1}", apRequestDataMap.GetLng("lngPrototypeCode_Insert", 0))
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
