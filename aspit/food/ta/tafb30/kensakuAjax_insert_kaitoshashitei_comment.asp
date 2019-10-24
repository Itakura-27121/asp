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
'*  ファイル名  : kensakuAjax_insert_kaitoshashitei_comment.asp
'*  機能概要    : 回答者指定コメント更新時のajax処理
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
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
    apstrCommentCreateDate      = apRequestDataMap.GetStr("strCommentCheckDate")
    apdateUriageDate            = apRequestDataMap.GetStr("hiddateUriageDate")
    aplngKigyoCd                = apRequestDataMap.GetLng("hidlngKigyoCd",0)
    apintGyotaiCd               = apRequestDataMap.GetInt("hidintGyotaiCd",0)
    apintTenpoCd                = apRequestDataMap.GetInt("hidintTenpoCd",0)
    aplngKaitoshaCount          = apRequestDataMap.GetInt("hidKaitoshaCount",0)
    apintUpdateMode             = apRequestDataMap.GetInt("intUpdateMode",0)
    '▼回答ｺﾒﾝﾄ用
    apintKaitoshaYouKaitoNum     = apRequestDataMap.GetInt("hidKaitoshaYouKaitoNum",1)
    apintKaitoshaYouKakuninNum   = apRequestDataMap.GetInt("hidKaitoshaYouKakuninNum",2)
    apintKaitoshaKakuninHuyoNum  = apRequestDataMap.GetInt("hidKaitoshaKakuninHuyoNum",3)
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
    'ﾄﾗﾝｻﾞｸｼｮﾝ開始
    objConn.BeginTrans

    If afMain_Update() Then
        'ｺﾐｯﾄ
        objConn.CommitTrans
    Else
        'ﾛｰﾙﾊﾞｯｸ
        objConn.RollbackTrans

        If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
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
    Dim xIdx
    Dim xKaitoshaKigyoCD
    Dim xKaitoshaUserId
    Dim xintKaitoKakuninKbn
    Dim xintKaitoshaFlg

    afMain_Update = False
    
    For xIdx = 0 To aplngKaitoshaCount - 1
        
        xKaitoshaKigyoCD      = apRequestDataMap.Getlng("hidKaitoshaShitei_KigyoCD_" & xIdx,0)
        xKaitoshaUserId       = apRequestDataMap.GetStr("hidKaitoshaShitei_UserId_" & xIdx)
        If apintUpdateMode = 0 Then
        'マスタ内容
            xintKaitoKakuninKbn   = apRequestDataMap.GetInt("intMaster_KaitoKakuninKbn_" & xIdx,0)
            xintKaitoshaFlg       = apRequestDataMap.GetInt("intMaster_KaitoshaFlg_" & xIdx,0)
            apstrCommentInfo_Comment     = ""
        Else
        '表示内容
            xintKaitoKakuninKbn   = apRequestDataMap.GetInt("intKaitoKakuninKbn_" & xIdx,0)
            xintKaitoshaFlg       = apRequestDataMap.GetInt("intKaitoshaFlg_" & xIdx,0)
            apstrCommentInfo_Comment     = apRequestDataMap.GetStr("strKaitoushaShiteiLayey_CommentText")
            apstrCommentInfo_Comment     = afConvertCRLFTovbCrLf(apstrCommentInfo_Comment)
        End If
        
        If xintKaitoshaFlg = 1 Then
            '--------------------------------------------------------
            ' 他ユーザチェック
            '--------------------------------------------------------
            Select Case afValidate_Exist_CommentJokyoTable(xKaitoshaKigyoCD, xKaitoshaUserId,apstrCommentCreateDate)
                 Case SQL_NG
                     Exit Function
                 Case SQL_SUCCESS
                     '他ユーザによる更新あり
                     apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
                     Exit Function
            End Select
            
            '--------------------------------------------------------
            ' コメントテーブルの更新
            '--------------------------------------------------------
            If Not afUpdateCommentJokyoTable_KakuninJotai(xKaitoshaKigyoCD, xKaitoshaUserId) Then
               Exit Function
            End If
            '--------------------------------------------------------
            ' 実テーブルの登録
            '--------------------------------------------------------
            If Not afInsertCommentJokyoTable(xKaitoshaKigyoCD, xKaitoshaUserId, aplngAllLogonKigyoCd, apstrLogonUserId, xintKaitoKakuninKbn, True, "", "") Then
               Exit Function
            End If
        End If
    Next

    afMain_Update = True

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
    Dim xUpdateTime
    
    xUpdateTime = cfSetDatetime()
    
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case G_CON_RESULT_CODE_UPDATED_OTHER
		'"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
		xMessage = MSG_ERR052
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strUpdateTime" : "<% Response.Write xUpdateTime %>"
}
<%
End Sub
%>
