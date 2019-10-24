<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb30/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update_portalcomment.asp
'*  機能概要    : ポータルコメント更新処理時のajax処理
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 19.1.9  No.18_057  Be BLOOM様開発案件(s-900) by 松尾み
'************************************************************************
    Dim apstrPortalComment_Honbu
    Dim apstrPortalComment_Tenpo
    Dim apintKigyoTenpoFlg  '0:本部、1:店舗

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    apdateUriageDate            = apRequestDataMap.GetStr("hiddateUriageDate")
    aplngKigyoCd                = apRequestDataMap.GetLng("hidlngKigyoCd",0)
    apintGyotaiCd               = apRequestDataMap.GetInt("hidintGyotaiCd",0)
    apintTenpoCd                = apRequestDataMap.GetInt("hidintTenpoCd",0)
    apstrPortalComment_Honbu    = apRequestDataMap.GetStr("strPortalComment_Honbu")
    apstrPortalComment_Honbu    = afConvertCRLFTovbCrLf(apstrPortalComment_Honbu)
    apstrPortalComment_Tenpo    = apRequestDataMap.GetStr("strPortalComment_Tenpo")
    apstrPortalComment_Tenpo    = afConvertCRLFTovbCrLf(apstrPortalComment_Tenpo)
    apintKigyoTenpoFlg          = apRequestDataMap.GetInt("intKigyoTenpoFlg", 0)
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    If Not afMain_Update() Then
        apintResultCode = G_CON_RESULT_CODE_NG
    End If

    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase


    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing

Function afMain_Update()
'************************************************************************
'*  関数名      : Function afMain_Update()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    afMain_Update = False
    
    Call csMonitorLog("kensakuAjax_update_portalcomment.asp", "afMain_Update:BEGIN")

    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    Select Case afCheckPortalComment()
        Case SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            '--------------------------------------------------------
            ' 実テーブルの登録
            '--------------------------------------------------------
            If Not afInsertPortalComment() Then
                Exit Function
            End If
        Case Else
        'SQL_SUCCESS
            '--------------------------------------------------------
            ' 実テーブルの更新
            '--------------------------------------------------------
            If Not afUpdatePortalComment() Then
            Exit Function
        End If
    End Select
    
    Call csMonitorLog("kensakuAjax_update_portalcomment.asp", "afMain_Update:END")
    
    afMain_Update = True
End Function

Function afCheckPortalComment()
'************************************************************************
'*  関数名      : Function afCheckPortalComment
'*  機能概要    : ポータルコメントデータ存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT 企業CD "
    xSql = xSql & "   FROM A_日別ｺﾒﾝﾄF WITH(NOLOCK) "
	xSql = xSql & "  WHERE A_日別ｺﾒﾝﾄF.売上日 = ? "
	xSql = xSql & "    AND A_日別ｺﾒﾝﾄF.企業CD = ? "
	xSql = xSql & "    AND A_日別ｺﾒﾝﾄF.店舗CD = ? "
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)

    afCheckPortalComment = cfIsExistData_Param(xSql, xParameterList, "afCheckPortalComment(kensakuAjax_update_portalcomment.asp)", apstrLogName, apblnConst_DebugMode)

    Set xParameterList = Nothing

End Function


Function afUpdatePortalComment()
'************************************************************************
'*  関数名      : Function afUpdatePortalComment
'*  機能概要    : 日別ｺﾒﾝﾄFテーブルの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 19.1.9  No.18_057  Be BLOOM様開発案件(s-900) by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xUpdateTime

    xUpdateTime = cfSetDatetime()

    afUpdatePortalComment = False
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [A_日別ｺﾒﾝﾄF] SET"
    If apintKigyoTenpoFlg = 0 Then
    '本部データ
        xSql = xSql & " [本部ｺﾒﾝﾄ] = ?"
        xSql = xSql & ",[本部更新ﾕｰｻﾞID] = ?"
        xSql = xSql & ",[本部更新日付] = ?"
        Call xParameterList.AddVarchar(apstrPortalComment_Honbu, 600)   '本部ｺﾒﾝﾄ, varchar(600)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)           '本部更新ﾕｰｻﾞID, varchar(8)
        Call xParameterList.AddVarchar(xUpdateTime, 19)         '本部更新日付, varchar(19)
    Else
    '店舗データ
        xSql = xSql & " [店舗ｺﾒﾝﾄ] = ?"
        xSql = xSql & ",[店舗更新ﾕｰｻﾞID] = ?"
        xSql = xSql & ",[店舗更新日付] = ?"
        Call xParameterList.AddVarchar(apstrPortalComment_Tenpo, 200)   '店舗ｺﾒﾝﾄ, varchar(200)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)        '店舗ﾕｰｻﾞID, varchar(8)
        Call xParameterList.AddVarchar(xUpdateTime, 19)               '店舗更新日付, varchar(19)
    End If
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & "   AND [店舗CD] = ?"
    xSql = xSql & "   AND [売上日] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)       '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)       '店舗CD, numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)     '売上日, varchar(10)

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdatePortalComment(kensakuAjax_update_portalcomment.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afUpdatePortalComment = True

End Function


Function afInsertPortalComment()
'************************************************************************
'*  関数名      : Function afInsertPortalComment
'*  機能概要    : 日別ｺﾒﾝﾄFテーブルの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 19.1.9  No.18_057  Be BLOOM様開発案件(s-900) by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xUpdateTime

    xUpdateTime = cfSetDatetime()

    afInsertPortalComment = False
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [A_日別ｺﾒﾝﾄF] ( "
    xSql = xSql & "     [企業CD] "
    xSql = xSql & "    ,[店舗CD] "
    xSql = xSql & "    ,[売上日] "
    If apintKigyoTenpoFlg = 0 Then
    '本部データ
        xSql = xSql & ",[本部ｺﾒﾝﾄ] "
        xSql = xSql & ",[本部更新ﾕｰｻﾞID] "
        xSql = xSql & ",[本部更新日付] "
    Else
    '店舗データ
        xSql = xSql & ",[店舗ｺﾒﾝﾄ] "
        xSql = xSql & ",[店舗更新ﾕｰｻﾞID] "
        xSql = xSql & ",[店舗更新日付] "
    End If
    xSql = xSql & " ) "

    xSql = xSql & " VALUES ( "
    xSql = xSql & " ? "
    xSql = xSql & ", ?"
    xSql = xSql & ", ?"
    xSql = xSql & ", ?"
    xSql = xSql & ", ?"
    xSql = xSql & ", ?"
    xSql = xSql & " ) "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)       '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)       '店舗CD, numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)     '売上日, varchar(10)
    If apintKigyoTenpoFlg = 0 Then
    '本部データ
        Call xParameterList.AddVarchar(apstrPortalComment_Honbu, 600) '本部ｺﾒﾝﾄ, varchar(600)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)           '本部更新ﾕｰｻﾞID, varchar(8)
        Call xParameterList.AddVarchar(xUpdateTime, 19)         '      本部更新日付, varchar(19)
    Else
    '店舗データ
        Call xParameterList.AddVarchar(apstrPortalComment_Tenpo, 200) '店舗ｺﾒﾝﾄ, varchar(200)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)           '店舗ﾕｰｻﾞID, varchar(8)
        Call xParameterList.AddVarchar(xUpdateTime, 19)               '店舗更新日付, varchar(19)
    End If

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertPortalComment(kensakuAjax_update_portalcomment.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afInsertPortalComment = True

End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xMessage
    Dim xstrComment
    Dim xarrComment
    Dim xIdx
    
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select
    
    '改行変換
    If apintKigyoTenpoFlg = 0 Then
    '本部
        xarrComment = split(apstrPortalComment_Honbu,vbCrLf)
    Else
    '店舗
        xarrComment = split(apstrPortalComment_Tenpo,vbCrLf)
    End If
    
    
    xstrComment = "["
    For xIdx = 0 To UBound(xarrComment)
        If xIdx <> 0 Then
            xstrComment = xstrComment & ","
        End If
        xstrComment = xstrComment & """"
        xstrComment = xstrComment & xarrComment(xIdx)
        xstrComment = xstrComment & """"
    Next
    xstrComment = xstrComment & "]"
    xstrComment = replace(xstrComment,vbCrLf,"")

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strResultComment" : <% Response.Write xstrComment %>
}
<%
End Sub
%>
