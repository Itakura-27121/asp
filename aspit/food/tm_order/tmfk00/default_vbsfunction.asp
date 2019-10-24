<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case 103
        xMessage = Replace(MSG_INF005, "{0}", "業態")
    Case 104
        xMessage = Replace(MSG_INF005, "{0}", "地区")
    Case 105
        xMessage = Replace(MSG_INF005, "{0}", "大分類")
    Case 106
        xMessage = Replace(MSG_INF005, "{0}", "中分類")
    Case 107
        xMessage = Replace(MSG_INF005, "{0}", "仕入先")
    Case 108
        xMessage = Replace(MSG_INF005, "{0}", "店舗仕入先選択")
    Case 201
        xMessage = P_CON_MSG_DENIED_TENPO
    Case Else
        xMessage = MSG_ERR001
    End Select
    Call csOutputLogDebug("afGetMessage(default_vbsfunction.asp)", xMessage, agblnDebugMode)

    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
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

Function afGetSiyoShokuzaiKubun(byVal vlngKigyoCd)
'************************************************************************
'*  関数名      : afGetSiyoShokuzaiKubun
'*  機能概要    : 使用食材設定区分の取得
'*  引数        : vlngKigyoCd：対象企業CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
	
	afGetSiyoShokuzaiKubun = False
	
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "    [使用食材設定区分] "
	xSql = xSql & "  , [業態取扱終了設定使用区分] "
	xSql = xSql & "FROM [M_企業修正] WITH (NOLOCK)  "
	xSql = xSql & "WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			'企業CD, numeric(8, 0)

    Set apSiyoShokuzaiKubun = cfSelectArrayData(xSql, xParameterList, "afGetSiyoShokuzaiKubun(default_vbsfunction.asp)")
    Select Case apSiyoShokuzaiKubun.Code
    Case SQL_SUCCESS
        aplngSiyoShokuzaiKubunValue  = cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0))
        aplngGyotaiEndSiyoKubunValue = cLng(apSiyoShokuzaiKubun.RecordTbl(1, 0))
    Case Else
        'SQL_NG
        If apSiyoShokuzaiKubun.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

	afGetSiyoShokuzaiKubun = True

End Function

Function afGetSiyoShokuzaiKubun_Shiiresaki(byVal vlngKigyoCd, byVal vstrShiirsakiCd)
'************************************************************************
'*  関数名      : afGetSiyoShokuzaiKubun_Shiiresaki
'*  機能概要    : 仕入先の使用食材設定区分の取得
'*  引数        : vlngKigyoCd：対象企業CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
	
	afGetSiyoShokuzaiKubun_Shiiresaki = False
	
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "    [仕入先使用食材設定可否区分] "
	xSql = xSql & "FROM [M_企業仕入先] WITH (NOLOCK)  "
	xSql = xSql & "WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    xSql = xSql & "  AND [仕入先CD] = ? "
    Call xParameterList.AddNumeric(vstrShiirsakiCd, 8, 0)		'業者CD, numeric(8, 0)


    Set apSiyoShokuzaiKubun_Shiiresaki = cfSelectArrayData(xSql, xParameterList, "afGetSiyoShokuzaiKubun_Shiiresaki(default_vbsfunction.asp)")
    Select Case apSiyoShokuzaiKubun_Shiiresaki.Code
    Case SQL_SUCCESS
        aplngSiyoShokuzaiKubunValue_Shiiresaki = cLng(apSiyoShokuzaiKubun_Shiiresaki.RecordTbl(0, 0))
    Case Else
        'SQL_NG
        If apSiyoShokuzaiKubun_Shiiresaki.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

	afGetSiyoShokuzaiKubun_Shiiresaki = True

End Function


Function afGetShokuzaiName(byVal vlngKigyoCd, byVal vstrKigyoShokuzaiCd)
'************************************************************************
'*  関数名      : afGetShokuzaiName
'*  機能概要    : 仕入先の使用食材設定区分の取得
'*  引数        : vlngKigyoCd         ：対象企業CD
'*              : vstrKigyoShokuzaiCd ：対象企業食材CD
'*  戻り値      : 正常時：食材名、異常時：""
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
	
	afGetShokuzaiName = ""
	
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "    [企業食材名称] "
	xSql = xSql & "FROM [M_企業食材] WITH (NOLOCK)  "
	xSql = xSql & "WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    xSql = xSql & "  AND [企業食材CD] = ? "
    Call xParameterList.AddVarchar(vstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetShokuzaiName(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetShokuzaiName = xDBResult.RecordTbl(0, 0)
    Case SQL_DATA_NONE
        '処理無し（空文字を返す）
    Case Else
        'SQL_NG
        '初期起動時に使う処理のため、エラーはaplngErrorCodeにセット
        aplngErrorCode = 9999
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            If (asCheck_Modify(xIdx)) Then
                If Not afUpdateWork_Input_Sub(xIdx) Then
                    Exit Function
                End If
                '「業態」なら、配下の店舗の業態情報を更新する
                If apRequestDataMap.GetLng("lngTenpoCode_" & xIdx, 0) = 0 Then
                    If Not afUpdateWork_GyotaiNoUseFlag_WithTenpo(xIdx) Then
                        Exit Function
                    End If
                End If
            End If
        Next
    End If
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
 	Dim xlngKigyoCode
 	Dim xlngGyotaiCode
	Dim xlngTenpoCode
    Dim xstrKigyoShokuzaiCd
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko_Edit
    Dim xlngUseOnOff_Edit
	Dim xSql
	Dim xParameterList
	Dim xDBResult
    
	afUpdateWork_Input_Sub = False
	
	xlngKigyoCode				= apRequestDataMap.GetLng("lngKigyoCode_" & vIdx, 0)
	xlngGyotaiCode				= apRequestDataMap.GetLng("lngGyotaiCode_" & vIdx, 0)
	xlngTenpoCode				= apRequestDataMap.GetLng("lngTenpoCode_" & vIdx, 0)
    xstrKigyoShokuzaiCd         = apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCode_" & vIdx, "")
    xdateEndDate_Hacchu_Edit	   = apRequestDataMap.GetStrNullToDefault("dateEndDate_Hacchu_Edit_" & vIdx, "9999/99/99")
	If apblnEnabledZaiko Then
		xdateEndDate_Zaiko_Edit       = apRequestDataMap.GetStrNullToDefault("dateEndDate_Zaiko_Edit_" & vIdx, "9999/99/99")
	Else
		xdateEndDate_Zaiko_Edit       = "9999/99/99"
	End If

    If apRequestDataMap.GetInt("rdoUseOnOff_" & vIdx, 1) = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then
        xlngUseOnOff_Edit = 0
    Else                
        xlngUseOnOff_Edit = 1
    End If

	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材使用可否取扱終了設定] SET"
    If xlngTenpoCode = 0 Then
        '業態更新
	    xSql = xSql & " [業態取扱終了日_発注仕入編集] = ?"
	    xSql = xSql & ",[業態取扱終了日_在庫編集] = ?"
	    xSql = xSql & ",[業態不使用ﾌﾗｸﾞ_編集] = ?"
    Else
        '店舗更新
	    xSql = xSql & " [店舗取扱終了日_発注仕入編集] = ?"
	    xSql = xSql & ",[店舗取扱終了日_在庫編集] = ?"
	    xSql = xSql & ",[店舗不使用ﾌﾗｸﾞ_編集] = ?"
    End If
	Call xParameterList.AddVarchar(xdateEndDate_Hacchu_Edit, 10)    '業態／店舗取扱終了日_発注仕入_編集, varchar(10)
	Call xParameterList.AddVarchar(xdateEndDate_Zaiko_Edit, 10)     '業態／店舗取扱終了日_在庫_編集, varchar(10)
	Call xParameterList.AddNumeric(xlngUseOnOff_Edit, 1, 0)         '業態／店舗不使用ﾌﾗｸﾞ_編集, numeric(1, 0)

	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)			'企業CD, numeric(8, 0)
	xSql = xSql & " AND [業態CD] = ?"
	Call xParameterList.AddNumeric(xlngGyotaiCode, 4, 0)	    '業態CD, numeric(4, 0)
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(xlngTenpoCode, 4, 0)			'店舗CD, numeric(4, 0)
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(xstrKigyoShokuzaiCd, 13)    '企業食材, varchar(13)

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Input_Sub = True
    Case Else
        'SQL_NG
        afUpdateWork_Input_Sub = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateWork_ShoriMode()
'************************************************************************
'*  関数名      : Function afUpdateWork_ShoriMode
'*  機能概要    : 処理モードに応じてワークテーブルの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    afUpdateWork_ShoriMode = False
    
    Select Case apstrSettingAllShoriMode
    Case "All_Set_Hacchu", "All_Set_Zaiko"
        '全終了（発注・仕入、在庫・棚卸）
        If Not afUpdateWork_AllSet(apstrSettingAllShoriMode = "All_Set_Hacchu") Then
            Exit Function
        End If

    Case "All_Clear_Hacchu", "All_Clear_Zaiko"
        '全クリア（発注・仕入、在庫・棚卸）
        If Not afUpdateWork_AllClear(apstrSettingAllShoriMode = "All_Clear_Hacchu") Then
            Exit Function
        End If

    Case "All_Set_HacchuZaiko"
        '全終了（発注仕入・在庫棚卸 両設定）発注仕入終了→在庫棚卸終了
        If Not afUpdateWork_AllSet(True) Then
            Exit Function
        End If
        If Not afUpdateWork_AllSet(False) Then
            Exit Function
        End If

    Case "All_Clear_HacchuZaiko"
        '全クリア（発注仕入・在庫棚卸 両設定）在庫棚卸クリア→発注仕入クリア
        If Not afUpdateWork_AllClear(False) Then
            Exit Function
        End If
        If Not afUpdateWork_AllClear(True) Then
            Exit Function
        End If

    Case "All_Set_Shokuzai", "All_Clear_Shokuzai"
        '全終了/クリア（食材）
        If Not afUpdateWork_Shokuzai(apstrSettingAllShoriMode = "All_Set_Shokuzai") Then
            Exit Function
        End If

    Case "All_Enable", "All_Disable"
        '全使用可/不可
        If Not afUpdateWork_UseOnOff(apstrSettingAllShoriMode = "All_Disable") Then
            Exit Function
        End If
    End Select

    afUpdateWork_ShoriMode = True
    
End Function

Function afUpdateWork_AllSet(ByVal vIsHacchu)
'************************************************************************
'*  関数名      : Function afUpdateWork_AllSet
'*  機能概要    : 全終了ボタン押下による取扱終了日の更新
'*  引数        : vIsHacchu : True:取扱終了日（発注・仕入）のとき、False:取扱終了日（在庫・棚卸）のとき
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
    
	afUpdateWork_AllSet = False
    
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材使用可否取扱終了設定] "

    If vIsHacchu Then
        '★ 以下条件を満たして在庫終了日が一緒にセットされるパターンは運用上発生し得ないが、既存に合わせて念のため実装 ★
        '取扱終了日（発注・仕入）に設定が無い かつ 取扱終了日（発注・仕入） ＞ 取扱終了日（在庫・棚卸） ならば 取扱終了日（在庫・棚卸）もセット
	    xSql = xSql & "  SET [店舗取扱終了日_発注仕入編集] = CASE WHEN [店舗取扱終了日_発注仕入編集] = '9999/99/99' THEN ? ELSE [店舗取扱終了日_発注仕入編集] END "
        xSql = xSql & "     ,[店舗取扱終了日_在庫編集]     = CASE WHEN [店舗取扱終了日_発注仕入編集] = '9999/99/99' "
        xSql = xSql & "                                           THEN CASE WHEN [店舗取扱終了日_在庫編集] < ? THEN ? ELSE [店舗取扱終了日_在庫編集] END "
        xSql = xSql & "                                           ELSE [店舗取扱終了日_在庫編集] "
        xSql = xSql & "                                      END "
        Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
        Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
        Call xParameterList.AddVarchar(apdateMeisaiDate, 10)

        If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE And aplngKensakuKijunKubun <> P_CON_DISPLAY_TENPO_BASE Then
            '業態取扱終了設定使用区分 = 1（利用する） かつ 店舗基準でない 場合、業態取扱終了日もセットする
            xSql = xSql & " ,[業態取扱終了日_発注仕入編集] = CASE WHEN [業態取扱終了日_発注仕入編集] = '9999/99/99' THEN ? ELSE [業態取扱終了日_発注仕入編集] END "
            xSql = xSql & " ,[業態取扱終了日_在庫編集]     = CASE WHEN [業態取扱終了日_発注仕入編集] = '9999/99/99' "
            xSql = xSql & "                                       THEN CASE WHEN [業態取扱終了日_在庫編集] < ? THEN ? ELSE [業態取扱終了日_在庫編集] END "
            xSql = xSql & "                                       ELSE [業態取扱終了日_在庫編集] "
            xSql = xSql & "                                  END "
            Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
            Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
            Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
        End If
    Else
        '取扱終了日（在庫・棚卸）に設定が無い かつ 取扱終了日（発注・仕入） ＞ 取扱終了日（在庫・棚卸） ならば 取扱終了日（発注・仕入）もセット
        xSql = xSql & "  SET [店舗取扱終了日_在庫編集]     = CASE WHEN [店舗取扱終了日_在庫編集] = '9999/99/99' THEN ? ELSE [店舗取扱終了日_在庫編集] END "
        xSql = xSql & "     ,[店舗取扱終了日_発注仕入編集] = CASE WHEN [店舗取扱終了日_在庫編集] = '9999/99/99' "
        xSql = xSql & "                                           THEN CASE WHEN [店舗取扱終了日_発注仕入編集] > ? THEN ? ELSE [店舗取扱終了日_発注仕入編集] END "
        xSql = xSql & "                                           ELSE [店舗取扱終了日_発注仕入編集] "
        xSql = xSql & "                                      END "
        Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
        Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
        Call xParameterList.AddVarchar(apdateMeisaiDate, 10)

        If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE And aplngKensakuKijunKubun <> P_CON_DISPLAY_TENPO_BASE Then
            '業態取扱終了設定使用区分 = 1（利用する） かつ 店舗基準でない 場合、業態取扱終了日もセットする
            xSql = xSql & "     ,[業態取扱終了日_在庫編集]     = CASE WHEN [業態取扱終了日_在庫編集] = '9999/99/99' THEN ? ELSE [業態取扱終了日_在庫編集] END "
            xSql = xSql & "     ,[業態取扱終了日_発注仕入編集] = CASE WHEN [業態取扱終了日_在庫編集] = '9999/99/99' "
            xSql = xSql & "                                           THEN CASE WHEN [業態取扱終了日_発注仕入編集] > ? THEN ? ELSE [業態取扱終了日_発注仕入編集] END "
            xSql = xSql & "                                           ELSE [業態取扱終了日_発注仕入編集] "
            xSql = xSql & "                                      END "
            Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
            Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
            Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
        End If
    End If

    xSql = xSql & "  FROM [WM_食材使用可否取扱終了設定] "
    xSql = xSql & "  LEFT JOIN [M_業者企業食材] "
    xSql = xSql & "    ON [M_業者企業食材].[食材ID] = [WM_食材使用可否取扱終了設定].[食材ID] "

	xSql = xSql & " WHERE [WM_食材使用可否取扱終了設定].[SESSIONID] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	  'SESSIONID, varchar(20)
	xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[作成日時] = ? "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	  '作成日時, varchar(19)
	xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[サーバー名] = ? "
	Call xParameterList.AddVarchar(apstrServerName, 20)		  'サーバー名, varchar(20)
    xSql = xSql & "   AND [業態不使用ﾌﾗｸﾞ_編集] = 0 "
    xSql = xSql & "   AND [店舗不使用ﾌﾗｸﾞ_編集] = 0 "
    xSql = xSql & "   AND ? <= [取扱終了日_食材ﾏｽﾀ編集] "
    Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
    If apstrWkComType = CON_SIIRE Then
        xSql = xSql & "   AND ? <= ISNULL([M_業者企業食材].[取扱終了日], '9999/99/99') "
        Call xParameterList.AddVarchar(apdateMeisaiDate, 10)
    End If
    '業態取扱終了設定使用区分 = 0（利用しない）場合、更新対象は店舗のみ
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Then
        xSql = xSql & " AND [WM_食材使用可否取扱終了設定].[店舗CD] <> 0 "
    End If

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_AllSet(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_AllSet = True
    Case Else
        'SQL_NG
        afUpdateWork_AllSet = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateWork_AllClear(ByVal vIsHacchu)
'************************************************************************
'*  関数名      : Function afUpdateWork_AllClear
'*  機能概要    : 全クリアボタン押下による取扱終了日の更新
'*  引数        : vIsSet : True:取扱終了日（発注・仕入）のとき、False:取扱終了日（在庫・棚卸）のとき
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
    
	afUpdateWork_AllClear = False
    
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材使用可否取扱終了設定] "

    If vIsHacchu Then
        '取扱終了日（在庫・棚卸）に設定があれば、それもクリアする
	    xSql = xSql & "  SET [店舗取扱終了日_発注仕入編集] = '9999/99/99' "
        xSql = xSql & "     ,[店舗取扱終了日_在庫編集]     = '9999/99/99' "
        If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE And aplngKensakuKijunKubun <> P_CON_DISPLAY_TENPO_BASE Then
            '業態取扱終了設定使用区分 = 1（利用する） かつ 店舗基準でない 場合、業態取扱終了日もセットする
            xSql = xSql & " ,[業態取扱終了日_発注仕入編集] = '9999/99/99' "
            xSql = xSql & " ,[業態取扱終了日_在庫編集]     = '9999/99/99' "
        End If
    Else
        xSql = xSql & "  SET [店舗取扱終了日_在庫編集] = '9999/99/99' "
        If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE And aplngKensakuKijunKubun <> P_CON_DISPLAY_TENPO_BASE Then
            '業態取扱終了設定使用区分 = 1（利用する） かつ 店舗基準でない 場合、業態取扱終了日もセットする
            xSql = xSql & " ,[業態取扱終了日_在庫編集] = '9999/99/99' "
        End If
    End If

	xSql = xSql & " WHERE [SESSIONID] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	  'SESSIONID, varchar(20)
	xSql = xSql & "   AND [作成日時] = ? "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	  '作成日時, varchar(19)
	xSql = xSql & "   AND [サーバー名] = ? "
	Call xParameterList.AddVarchar(apstrServerName, 20)		  'サーバー名, varchar(20)
    xSql = xSql & "   AND [業態不使用ﾌﾗｸﾞ_編集] = 0 "
    xSql = xSql & "   AND [店舗不使用ﾌﾗｸﾞ_編集] = 0 "
    '業態取扱終了設定使用区分 = 0（利用しない）場合、更新対象は店舗のみ
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Then
        xSql = xSql & " AND [店舗CD] <> 0 "
    End If

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_AllClear(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_AllClear = True
    Case Else
        'SQL_NG
        afUpdateWork_AllClear = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateWork_Shokuzai(ByVal vIsSet)
'************************************************************************
'*  関数名      : Function afUpdateWork_Shokuzai
'*  機能概要    : 食材取扱終了設定/クリアボタン押下による取扱終了日の更新
'*  引数        : vIsSet : True:終了設定ボタン押下時、False:終了クリア押下時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
    
	afUpdateWork_Shokuzai = False
    
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材使用可否取扱終了設定] "

	xSql = xSql & "   SET [取扱終了日_食材ﾏｽﾀ編集] = ? "
    Call xParameterList.AddVarchar(cfIIf(vIsSet, apdateMeisaiDate, "9999/99/99"), 10)

	xSql = xSql & " WHERE [SESSIONID] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	  'SESSIONID, varchar(20)
	xSql = xSql & "   AND [作成日時] = ? "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	  '作成日時, varchar(19)
	xSql = xSql & "   AND [サーバー名] = ? "
	Call xParameterList.AddVarchar(apstrServerName, 20)		  'サーバー名, varchar(20)

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Shokuzai(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Shokuzai = True
    Case Else
        'SQL_NG
        afUpdateWork_Shokuzai = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateWork_UseOnOff(ByVal vIsDisable)
'************************************************************************
'*  関数名      : Function afUpdateWork_UseOnOff
'*  機能概要    : 全使用可/不可ボタン押下による不使用フラグの更新
'*  引数        : vIsDisable : True:全使用不可ボタン押下時、False:全使用可ボタン押下時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
    
	afUpdateWork_UseOnOff = False
    
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材使用可否取扱終了設定] "

    '業態レコードに店舗不使用ﾌﾗｸﾞのセットは不要
	xSql = xSql & "SET "
    If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI Then
        xSql = xSql & "   [店舗不使用ﾌﾗｸﾞ_編集] = CASE WHEN [店舗CD] = 0 THEN 0 ELSE ? END "
        Call xParameterList.AddNumeric(cfIIf(vIsDisable, 1, 0), 1, 0)
    End If
    If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID Then
        xSql = xSql & " , "
    End If
    If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then
        xSql = xSql & "   [業態不使用ﾌﾗｸﾞ_編集] = "
        xSql = xSql & "       CASE WHEN EXISTS (  "
        xSql = xSql & "                         SELECT TOP 1 * "
        xSql = xSql & "                           FROM [WM_食材使用可否取扱終了設定] AS SUB WITH(NOLOCK) "
        xSql = xSql & "                          WHERE SUB.[作成日時] = ? "
	    xSql = xSql & "                            AND SUB.[SESSIONID] = ? "
	    xSql = xSql & "                            AND SUB.[サーバー名] = ? "
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	  '作成日時, varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)	  'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrServerName, 20)		  'サーバー名, varchar(20)
        xSql = xSql & "                            AND SUB.[店舗CD] = 0 "
        xSql = xSql & "                            AND SUB.[業態CD] = [WM_食材使用可否取扱終了設定].[業態CD] "
        If vIsDisable Then
            '使用不可とする場合、使用実績が存在しない場合のみ変更可能
            xSql = xSql & "                        AND SUB.[使用実績有無ﾌﾗｸﾞ] = 0 "
        End If
        xSql = xSql & "                        ) THEN ? ELSE [WM_食材使用可否取扱終了設定].[業態不使用ﾌﾗｸﾞ_編集] END "
        Call xParameterList.AddNumeric(cfIIf(vIsDisable, 1, 0), 1, 0)
    End If
	xSql = xSql & " WHERE [SESSIONID] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	  'SESSIONID, varchar(20)
	xSql = xSql & "   AND [作成日時] = ? "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	  '作成日時, varchar(19)
	xSql = xSql & "   AND [サーバー名] = ? "
	Call xParameterList.AddVarchar(apstrServerName, 20)		  'サーバー名, varchar(20)
    '使用不可とする場合、使用実績が存在しない場合のみ変更可能
    If vIsDisable Then
        xSql = xSql & " AND [使用実績有無ﾌﾗｸﾞ] = 0 "
    End If

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_UseOnOff(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_UseOnOff = True
    Case Else
        'SQL_NG
        afUpdateWork_UseOnOff = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateWork_GyotaiNoUseFlag_WithTenpo(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_GyotaiNoUseFlag_WithTenpo
'*  機能概要    : 「店舗」の業態不使用フラグを更新
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
 	Dim xlngKigyoCode
 	Dim xlngGyotaiCode
    Dim xstrKigyoShokuzaiCd
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko_Edit
    Dim xlngUseOnOff_Edit
	Dim xSql
	Dim xParameterList
	Dim xDBResult
    
	afUpdateWork_GyotaiNoUseFlag_WithTenpo = False
	
	xlngKigyoCode				= apRequestDataMap.GetLng("lngKigyoCode_" & vIdx, 0)
	xlngGyotaiCode				= apRequestDataMap.GetLng("lngGyotaiCode_" & vIdx, 0)
    xstrKigyoShokuzaiCd         = apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCode_" & vIdx, "")
    xdateEndDate_Hacchu_Edit	   = apRequestDataMap.GetStrNullToDefault("dateEndDate_Hacchu_Edit_" & vIdx, "9999/99/99")
	If apblnEnabledZaiko Then
		xdateEndDate_Zaiko_Edit       = apRequestDataMap.GetStrNullToDefault("dateEndDate_Zaiko_Edit_" & vIdx, "9999/99/99")
	Else
		xdateEndDate_Zaiko_Edit       = "9999/99/99"
	End If    
    If apRequestDataMap.GetInt("rdoUseOnOff_" & vIdx, 1) = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then
        xlngUseOnOff_Edit = 0
    Else                
        xlngUseOnOff_Edit = 1
    End If
    
    '「業態」の情報を取った上で、「店舗」の情報を更新しに行く
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材使用可否取扱終了設定] SET"

	xSql = xSql & " [業態取扱終了日_発注仕入編集] = ?"
	xSql = xSql & ",[業態取扱終了日_在庫編集] = ?"
	xSql = xSql & ",[業態不使用ﾌﾗｸﾞ_編集] = ?"
	Call xParameterList.AddVarchar(xdateEndDate_Hacchu_Edit, 10)    '業態／店舗取扱終了日_発注仕入_編集, varchar(10)
	Call xParameterList.AddVarchar(xdateEndDate_Zaiko_Edit, 10)     '業態／店舗取扱終了日_在庫_編集, varchar(10)
	Call xParameterList.AddNumeric(xlngUseOnOff_Edit, 1, 0)         '業態不使用ﾌﾗｸﾞ_編集, numeric(1, 0)

	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)			'企業CD, numeric(8, 0)
	xSql = xSql & " AND [業態CD] = ?"
	Call xParameterList.AddNumeric(xlngGyotaiCode, 4, 0)	    '業態CD, numeric(4, 0)
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(xstrKigyoShokuzaiCd, 13)     '企業食材, varchar(13)
	xSql = xSql & " AND [店舗CD] <> 0"                          '店舗CD <> 0…店舗のレコード

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_GyotaiNoUseFlag_WithTenpo(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_GyotaiNoUseFlag_WithTenpo = True
    Case Else
        'SQL_NG
        afUpdateWork_GyotaiNoUseFlag_WithTenpo = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function asCheck_Modify(ByVal vIdx)
'************************************************************************
'*  関数名      : Function asCheck_Modify
'*  機能概要    : 該当行の更新有無を確認
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:変更あり、False:変更なし
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    asCheck_Modify = False

	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko_Edit
    Dim xlngUseOnOff_Edit
	Dim xdateEndDate_Hacchu
	Dim xdateEndDate_Zaiko
    Dim xlngUseOnOff
	Dim xdateEndDate_Hacchu_JustBefore
	Dim xdateEndDate_Zaiko_JustBefore
    Dim xlngUseOnOff_JustBefore

    xdateEndDate_Hacchu_Edit	   = apRequestDataMap.GetStrNullToDefault("dateEndDate_Hacchu_Edit_" & vIdx, "9999/99/99")
    xdateEndDate_Hacchu_JustBefore = apRequestDataMap.GetStrNullToDefault("dateEndDate_Hacchu_JustBefore_" & vIdx, "9999/99/99")
    xdateEndDate_Hacchu       	   = apRequestDataMap.GetStrNullToDefault("dateEndDate_Hacchu_" & vIdx, "9999/99/99")
	If apblnEnabledZaiko Then
		xdateEndDate_Zaiko_Edit       = apRequestDataMap.GetStrNullToDefault("dateEndDate_Zaiko_Edit_" & vIdx, "9999/99/99")
		xdateEndDate_Zaiko_JustBefore = apRequestDataMap.GetStrNullToDefault("dateEndDate_Zaiko_JustBefore_" & vIdx, "9999/99/99")
		xdateEndDate_Zaiko            = apRequestDataMap.GetStrNullToDefault("dateEndDate_Zaiko_" & vIdx, "9999/99/99")
	Else
		xdateEndDate_Zaiko_Edit       = "9999/99/99"
        xdateEndDate_Zaiko_JustBefore = "9999/99/99"
		xdateEndDate_Zaiko            = "9999/99/99"
	End If

    If apRequestDataMap.GetInt("rdoUseOnOff_" & vIdx, apRequestDataMap.GetInt("rdoUseOnOff_" & vIdx & "_On", 1)) = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then
        xlngUseOnOff_Edit = 0
    Else                
        xlngUseOnOff_Edit = 1
    End If
    xlngUseOnOff            = cfIIf(LCase(apRequestDataMap.GetStrNullToDefault("blnUseOnOffFlag_" & vIdx, "false")) = "false", P_CON_CANUSE, P_CON_DISABLED)
    xlngUseOnOff_JustBefore = cfIIf(LCase(apRequestDataMap.GetStrNullToDefault("blnUseOnOffFlag_JustBefore_" & vIdx, "false")) = "false", P_CON_CANUSE, P_CON_DISABLED)

    '変更有無確認
    If xdateEndDate_Hacchu_Edit = xdateEndDate_Hacchu_JustBefore And _
       xdateEndDate_Zaiko_Edit  = xdateEndDate_Zaiko_JustBefore  And _
       xlngUseOnOff_Edit        = xlngUseOnOff_JustBefore Then
        '変更なしのためスキップ
        
        Exit Function
    End If

    asCheck_Modify = True

End Function

%>



