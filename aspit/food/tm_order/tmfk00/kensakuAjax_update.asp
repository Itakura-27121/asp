<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk00/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    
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
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")

	Dim xstrSuffix
	apblnEnabledZaiko					= apRequestDataMap.GetBool("blnEnabledZaiko")
	apstrKigyoShokuzaiCd				= apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCd", "")
    aplngGyotaiCd                       = apRequestDataMap.GetLng("lngGyotaiCd", 0)
	aplngKensakuKijunKubun              = apRequestDataMap.GetLng("hidKensakuKijunKubun", P_CON_DISPLAY_SHOKUZAI_BASE)
    aplngSetteiTani(0)                  = apRequestDataMap.GetLng("intSetteiTani_0", apRequestDataMap.GetLng("hidSetteiTani_0", 0))
    aplngSetteiTani(1)                  = apRequestDataMap.GetLng("intSetteiTani_1", apRequestDataMap.GetLng("hidSetteiTani_1", 0))
    Select Case aplngKensakuKijunKubun
        Case P_CON_DISPLAY_SHOKUZAI_BASE
            xstrSuffix = ""
        Case P_CON_DISPLAY_GYOTAI_BASE
            xstrSuffix = "Gyotai"
        Case P_CON_DISPLAY_TENPO_BASE
            xstrSuffix = "Tenpo"
    End Select
    aplngSiyoShokuzaiKubunValue         = apRequestDataMap.GetLng("hidSiyoShokuzaiKubun" & xstrSuffix, -1)
    aplngGyotaiEndSiyoKubunValue        = apRequestDataMap.GetLng("hidGyotaiEndSiyoKubun" & xstrSuffix, -1)
	If apstrWkComType = CON_SIIRE Then
        aplngKigyoCd = apRequestDataMap.GetLng("lngKigyoCd", 0)
    Else
        aplngKigyoCd = aplngLogonKigyoCd
    End If
    aplngResultCode = G_CON_RESULT_CODE_NG
    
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
    Call asCreateHtml_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    
    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If
    
    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    
    afPreTransLogic = False



    afPreTransLogic = True
    
End Function


Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 他ユーザにより更新が行われていないかをチェック
    '--------------------------------------------------------
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON Or _
       aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        If Not afValidate_Exist_UpdateOtherUser_Gyotai() Then
            Exit Function
        End If
    End If

    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON Or _
       aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then
        If Not afValidate_Exist_UpdateOtherUser_Tenpo() Then
            Exit Function
        End If
    End If

    '--------------------------------------------------------
    ' 業態テーブルの更新、登録、削除
    '--------------------------------------------------------
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON Or _
       aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        If Not afHandleTable_Gyotai() Then
            Exit Function
        End If
    End If
        
    '--------------------------------------------------------
    ' 店舗テーブルの更新、登録、削除
    '--------------------------------------------------------
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON Or _
       aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then
        If Not afHandleTable_Tenpo() Then
            Exit Function
        End If
    End If

    '--------------------------------------------------------
    ' M_使用食材選択の登録・削除
    '--------------------------------------------------------
    If Not afHandleTable_Shokuzai() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' M_業者企業食材、M_企業食材の更新（食材取扱終了日の更新）
    '--------------------------------------------------------
    If Not afHandleTable_ShokuzaiEndDate() Then
        Exit Function
    End If

    If aplngResultCode <> P_CON_RESULT_CODE_SHONIN_ERROR Then
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    End If
    
    afMainTransLogic = True
    
End Function


Function afPostTransLogic()
'************************************************************************
'*  関数名      : Function afPostTransLogic()
'*  機能概要    : トランザクション後処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    
    afPostTransLogic = False
    
    '何か処理あれば
    If False Then
        'エラー時は必要に応じてaplngResultCodeにエラーコードを設定すること
        Exit Function
    End If
    
    afPostTransLogic = True
    
End Function



Function afValidate_Exist_UpdateOtherUser_Gyotai()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser_Gyotai
'*  機能概要    : 終了日設定データに対して、他ユーザにより更新が行われていないかをチェック（業態分）
'*  引数        : なし
'*  戻り値      : True:他ユーザ更新なし(OK)、False:何らかの異常時（他ユーザー更新ありもFalse）
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_UpdateOtherUser_Gyotai = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  TOP 1 *  "
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 AS W WITH (NOLOCK)  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  W.SESSIONID = ? "
    xSql = xSql & "  AND W.作成日時 = ? "
    xSql = xSql & "  AND W.ｻｰﾊﾞｰ名 = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & "  AND (  "
    xSql = xSql & "    W.業態取扱終了日_発注仕入 <> W.業態取扱終了日_発注仕入編集 "
    xSql = xSql & "    OR W.業態取扱終了日_在庫 <> W.業態取扱終了日_在庫編集 "
    xSql = xSql & "  )  "
    xSql = xSql & "  AND W.業態CD <> 0  "
    xSql = xSql & "  AND W.店舗CD = 0  "
    xSql = xSql & "  AND (  "
    xSql = xSql & "    EXISTS (  "
    xSql = xSql & "      SELECT "
    xSql = xSql & "        *  "
    xSql = xSql & "      FROM M_業態別食材終了日設定 M  "
    xSql = xSql & "      WHERE "
    xSql = xSql & "        W.企業CD = M.企業CD  "
    xSql = xSql & "        AND W.業態CD = M.業態CD  "
    xSql = xSql & "        AND W.企業食材CD = M.企業食材CD  "
    xSql = xSql & "        AND M.更新日付 > ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '更新日付, varchar(19)
    xSql = xSql & "    )  "
    xSql = xSql & "    OR EXISTS (  "
    xSql = xSql & "      SELECT "
    xSql = xSql & "        *  "
    xSql = xSql & "      FROM M_履歴_業態別食材終了日設定 R  "
    xSql = xSql & "      WHERE "
    xSql = xSql & "        W.企業CD = R.企業CD  "
    xSql = xSql & "        AND W.業態CD = R.業態CD  "
    xSql = xSql & "        AND W.企業食材CD = R.企業食材CD  "
    xSql = xSql & "        AND R.変更日付 > ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '更新日付, varchar(19)
    xSql = xSql & "    ) "
    xSql = xSql & "  )  "


    Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser_Gyotai(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '他ユーザによる更新あり
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
    Case SQL_DATA_NONE
        'OK
        afValidate_Exist_UpdateOtherUser_Gyotai = True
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


Function afValidate_Exist_UpdateOtherUser_Tenpo()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser_Tenpo
'*  機能概要    : 終了日設定データに対して、他ユーザにより更新が行われていないかをチェック（店舗分）
'*  引数        : なし
'*  戻り値      : True:他ユーザ更新なし(OK)、False:何らかの異常時（他ユーザー更新ありもFalse）
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_UpdateOtherUser_Tenpo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""

    xSql = xSql & "SELECT "
    xSql = xSql & "  TOP 1 *  "
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 AS W WITH (NOLOCK)  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  W.SESSIONID = ? "
    xSql = xSql & "  AND W.作成日時 = ? "
    xSql = xSql & "  AND W.ｻｰﾊﾞｰ名 = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & "  AND (  "
    xSql = xSql & "    W.店舗取扱終了日_発注仕入 <> W.店舗取扱終了日_発注仕入編集 "
    xSql = xSql & "    OR W.店舗取扱終了日_在庫 <> W.店舗取扱終了日_在庫編集 "
    xSql = xSql & "  )  "
    xSql = xSql & "  AND W.店舗CD <> 0  "
    xSql = xSql & "  AND (  "
    xSql = xSql & "    EXISTS (  "
    xSql = xSql & "      SELECT "
    xSql = xSql & "        *  "
    xSql = xSql & "      FROM M_店舗別食材終了日設定 M  "
    xSql = xSql & "      WHERE "
    xSql = xSql & "        W.企業CD = M.企業CD  "
    xSql = xSql & "        AND W.店舗CD = M.店舗CD  "
    xSql = xSql & "        AND W.企業食材CD = M.企業食材CD  "
    xSql = xSql & "        AND M.更新日付 > ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '更新日付, varchar(19)
    xSql = xSql & "    )  "
    xSql = xSql & "    OR EXISTS (  "
    xSql = xSql & "      SELECT "
    xSql = xSql & "        *  "
    xSql = xSql & "      FROM M_履歴_店舗別食材終了日設定 R  "
    xSql = xSql & "      WHERE "
    xSql = xSql & "        W.企業CD = R.企業CD  "
    xSql = xSql & "        AND W.店舗CD = R.店舗CD  "
    xSql = xSql & "        AND W.企業食材CD = R.企業食材CD  "
    xSql = xSql & "        AND R.変更日付 > ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '更新日付, varchar(19)
    xSql = xSql & "    ) "
    xSql = xSql & "  )  "

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser_Tenpo(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '他ユーザによる更新あり
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
    Case SQL_DATA_NONE
        'OK
        afValidate_Exist_UpdateOtherUser_Tenpo = True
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


Function afHandleTable_Gyotai()
'************************************************************************
'*  関数名      : Function afHandleTable_Gyotai
'*  機能概要    : 実テーブル（業態）の更新、追加、削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    afHandleTable_Gyotai = False
    If Not(afUpdateTable_Gyotai()) Then
        Exit Function
    End If
    If Not(afInsertTable_Gyotai()) Then
        Exit Function
    End If
    If Not(afDeleteTable_Gyotai()) Then
        Exit Function
    End If
    
    afHandleTable_Gyotai = True
    
End Function


Function afHandleTable_Tenpo()
'************************************************************************
'*  関数名      : Function afHandleTable_Tenpo
'*  機能概要    : 実テーブル（店舗）の更新、追加、削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    
    afHandleTable_Tenpo = False
    If Not(afUpdateTable_Tenpo()) Then
        Exit Function
    End If
    If Not(afInsertTable_Tenpo()) Then
        Exit Function
    End If
    If Not(afDeleteTable_Tenpo()) Then
        Exit Function
    End If
    
    afHandleTable_Tenpo = True
    
End Function


Function afHandleTable_Shokuzai()
'************************************************************************
'*  関数名      : Function afHandleTable_Tenpo
'*  機能概要    : 実テーブル（使用食材）の追加、削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************

    afHandleTable_Shokuzai = False

    If (aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI Or aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID) And _
       ((aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON) Or _
        (aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE)) Then 
        '業態処理
        If Not(afDeleteTable_Shokuzai(0)) Then
            Exit Function
        End If
        If Not(afInsertTable_Shokuzai(0)) Then
            Exit Function
        End If
    End If

    If (aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Or aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID) And _
       ((aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON) Or _
        (aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE)) Then 
        '店舗処理
        If Not(afDeleteTable_Shokuzai(1)) Then
            Exit Function
        End If
        If Not(afInsertTable_Shokuzai(1)) Then
            Exit Function
        End If
    End If

    
    afHandleTable_Shokuzai = True

End Function


Function afUpdateTable_Gyotai()
'************************************************************************
'*  関数名      : Function afUpdateTable_Gyotai
'*  機能概要    : 実テーブル（業態）の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateTable_Gyotai = False

    Set xParameterList = New ParameterList

	'UPDATE実行
    xSql = ""
    xSql = xSql & "UPDATE M_業態別食材終了日設定  "
    xSql = xSql & "SET "
    xSql = xSql & "    取扱終了日_発注仕入 = WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入編集 "
    xSql = xSql & "    , 取扱終了日_在庫 = WM_食材使用可否取扱終了設定.業態取扱終了日_在庫編集 "
    xSql = xSql & "    , ﾕｰｻﾞID = ? "
    xSql = xSql & "    , 更新日付 = ? "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM M_業態別食材終了日設定 "
    xSql = xSql & "  INNER JOIN WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "     ON WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.企業CD = M_業態別食材終了日設定.企業CD  "
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.業態CD = M_業態別食材終了日設定.業態CD  "
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.店舗CD = 0  "
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.企業食材CD = M_業態別食材終了日設定.企業食材CD  "
    xSql = xSql & "    AND (  "
    xSql = xSql & "      WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入編集 <> M_業態別食材終了日設定.取扱終了日_発注仕入"
    xSql = xSql & "      OR WM_食材使用可否取扱終了設定.業態取扱終了日_在庫編集 <> M_業態別食材終了日設定.取扱終了日_在庫 "
    xSql = xSql & "    ) "
    xSql = xSql & "    AND (  "
    xSql = xSql & "      WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入編集 <> '9999/99/99'  "
    xSql = xSql & "      OR WM_食材使用可否取扱終了設定.業態取扱終了日_在庫編集 <> '9999/99/99' "
    xSql = xSql & "    ) "

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afUpdateTable_Gyotai(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable_Gyotai(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, xDBResult.RecordCnt)
        afUpdateTable_Gyotai = True
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)
        afUpdateTable_Gyotai = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function


Function afInsertTable_Gyotai()
'************************************************************************
'*  関数名      : Function afInsertTable_Gyotai
'*  機能概要    : 実テーブル（業態）の追加
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTable_Gyotai = False

    Set xParameterList = New ParameterList

	'UPDATE実行
    xSql = ""
    xSql = xSql & "INSERT INTO M_業態別食材終了日設定 ( "
    xSql = xSql & "    企業CD "
    xSql = xSql & "    , 業態CD "
    xSql = xSql & "    , 企業食材CD "
    xSql = xSql & "    , 取扱終了日_発注仕入 "
    xSql = xSql & "    , 取扱終了日_在庫 "
    xSql = xSql & "    , ﾕｰｻﾞID "
    xSql = xSql & "    , 更新日付 "
    xSql = xSql & " ) "
    xSql = xSql & "SELECT "
    xSql = xSql & "    企業CD "
    xSql = xSql & "    , 業態CD "
    xSql = xSql & "    , 企業食材CD "
    xSql = xSql & "    , 業態取扱終了日_発注仕入編集 "
    xSql = xSql & "    , 業態取扱終了日_在庫編集 "
    xSql = xSql & "    , ? AS ﾕｰｻﾞID "
    xSql = xSql & "    , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "WHERE WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗CD = 0  "
    xSql = xSql & "  AND (  "
    xSql = xSql & "    WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入編集 <> WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入"
    xSql = xSql & "    OR WM_食材使用可否取扱終了設定.業態取扱終了日_在庫編集 <> WM_食材使用可否取扱終了設定.業態取扱終了日_在庫 "
    xSql = xSql & "  ) "
    xSql = xSql & "  AND (  "
    xSql = xSql & "    WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入編集 <> '9999/99/99'  "
    xSql = xSql & "    OR WM_食材使用可否取扱終了設定.業態取扱終了日_在庫編集 <> '9999/99/99' "
    xSql = xSql & "  ) "
    xSql = xSql & "  AND NOT EXISTS ( "
    xSql = xSql & "    SELECT * FROM M_業態別食材終了日設定 "
    xSql = xSql & "    WHERE M_業態別食材終了日設定.企業CD = WM_食材使用可否取扱終了設定.企業CD "
    xSql = xSql & "      AND M_業態別食材終了日設定.業態CD = WM_食材使用可否取扱終了設定.業態CD "
    xSql = xSql & "      AND M_業態別食材終了日設定.企業食材CD = WM_食材使用可否取扱終了設定.企業食材CD "
    xSql = xSql & "  ) "

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afInsertTable_Gyotai(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_Gyotai(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, xDBResult.RecordCnt)
        afInsertTable_Gyotai = True
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)        
        afInsertTable_Gyotai = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function


Function afDeleteTable_Gyotai()
'************************************************************************
'*  関数名      : Function afDeleteTable_Gyotai
'*  機能概要    : 実テーブル（業態）の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTable_Gyotai = False

    Set xParameterList = New ParameterList

	'UPDATE実行
    xSql = ""
    xSql = xSql & "DELETE FROM M_業態別食材終了日設定  "
    xSql = xSql & "WHERE EXISTS( "
    xSql = xSql & "SELECT * FROM WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "WHERE WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.企業CD = M_業態別食材終了日設定.企業CD  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.業態CD = M_業態別食材終了日設定.業態CD  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗CD = 0  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.企業食材CD = M_業態別食材終了日設定.企業食材CD  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入編集 = '9999/99/99'  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.業態取扱終了日_在庫編集 = '9999/99/99' "
    xSql = xSql & ") "

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afDeleteTable_Gyotai(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable_Gyotai(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, xDBResult.RecordCnt)
        afDeleteTable_Gyotai = True
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)        
        afDeleteTable_Gyotai = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function


Function afUpdateTable_Tenpo()
'************************************************************************
'*  関数名      : Function afUpdateTable_Tenpo
'*  機能概要    : 実テーブル（店舗）の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateTable_Tenpo = False

    Set xParameterList = New ParameterList

	'UPDATE実行
    xSql = ""
    xSql = xSql & "UPDATE M_店舗別食材終了日設定  "
    xSql = xSql & "SET "
    xSql = xSql & "    取扱終了日_発注仕入 = WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入編集 "
    xSql = xSql & "    , 取扱終了日_在庫 = WM_食材使用可否取扱終了設定.店舗取扱終了日_在庫編集 "
    xSql = xSql & "    , ﾕｰｻﾞID = ? "
    xSql = xSql & "    , 更新日付 = ? "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM M_店舗別食材終了日設定 "
    xSql = xSql & "  INNER JOIN WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "     ON WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.企業CD = M_店舗別食材終了日設定.企業CD  "
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.店舗CD = M_店舗別食材終了日設定.店舗CD  "
    xSql = xSql & "    AND WM_食材使用可否取扱終了設定.企業食材CD = M_店舗別食材終了日設定.企業食材CD  "
    xSql = xSql & "    AND ( "
    xSql = xSql & "      WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入編集 <> M_店舗別食材終了日設定.取扱終了日_発注仕入  "
    xSql = xSql & "      OR WM_食材使用可否取扱終了設定.店舗取扱終了日_在庫編集 <> M_店舗別食材終了日設定.取扱終了日_在庫  "
    xSql = xSql & "    ) "
    xSql = xSql & "    AND (  "
    xSql = xSql & "      WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入編集 <> '9999/99/99'  "
    xSql = xSql & "      OR WM_食材使用可否取扱終了設定.店舗取扱終了日_在庫編集 <> '9999/99/99' "
    xSql = xSql & "    ) "

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afUpdateTable_Tenpo(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable_Tenpo(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, xDBResult.RecordCnt)
        afUpdateTable_Tenpo = True
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)        
        afUpdateTable_Tenpo = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function


Function afInsertTable_Tenpo()
'************************************************************************
'*  関数名      : Function afInsertTable_Tenpo
'*  機能概要    : 実テーブル（店舗）の追加
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTable_Tenpo = False

    Set xParameterList = New ParameterList

	'UPDATE実行
    xSql = ""
    xSql = xSql & "INSERT INTO M_店舗別食材終了日設定 ( "
    xSql = xSql & "    企業CD "
    xSql = xSql & "    , 店舗CD "
    xSql = xSql & "    , 企業食材CD "
    xSql = xSql & "    , 取扱終了日_発注仕入 "
    xSql = xSql & "    , 取扱終了日_在庫 "
    xSql = xSql & "    , ﾕｰｻﾞID "
    xSql = xSql & "    , 更新日付 "
    xSql = xSql & " ) "
    xSql = xSql & "SELECT "
    xSql = xSql & "    企業CD "
    xSql = xSql & "    , 店舗CD "
    xSql = xSql & "    , 企業食材CD "
    xSql = xSql & "    , 店舗取扱終了日_発注仕入編集 "
    xSql = xSql & "    , 店舗取扱終了日_在庫編集 "
    xSql = xSql & "    , ? AS ﾕｰｻﾞID "
    xSql = xSql & "    , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "WHERE WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗CD <> 0  "
    xSql = xSql & "  AND ( "
    xSql = xSql & "    WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入編集 <> WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入  "
    xSql = xSql & "    OR WM_食材使用可否取扱終了設定.店舗取扱終了日_在庫編集 <> WM_食材使用可否取扱終了設定.店舗取扱終了日_在庫  "
    xSql = xSql & "  ) "
    xSql = xSql & "  AND (  "
    xSql = xSql & "    WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入編集 <> '9999/99/99'  "
    xSql = xSql & "    OR WM_食材使用可否取扱終了設定.店舗取扱終了日_在庫編集 <> '9999/99/99' "
    xSql = xSql & "  ) "
    xSql = xSql & "  AND NOT EXISTS ( "
    xSql = xSql & "    SELECT * FROM M_店舗別食材終了日設定 "
    xSql = xSql & "    WHERE M_店舗別食材終了日設定.企業CD = WM_食材使用可否取扱終了設定.企業CD "
    xSql = xSql & "      AND M_店舗別食材終了日設定.店舗CD = WM_食材使用可否取扱終了設定.店舗CD "
    xSql = xSql & "      AND M_店舗別食材終了日設定.企業食材CD = WM_食材使用可否取扱終了設定.企業食材CD "
    xSql = xSql & "  ) "

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afInsertTable_Tenpo(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_Tenpo(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, xDBResult.RecordCnt)
        afInsertTable_Tenpo = True
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)        
        afInsertTable_Tenpo = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function


Function afDeleteTable_Tenpo()
'************************************************************************
'*  関数名      : Function afDeleteTable_Tenpo
'*  機能概要    : 実テーブル（店舗）の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTable_Tenpo = False

    Set xParameterList = New ParameterList

	'UPDATE実行
    xSql = ""
    xSql = xSql & "DELETE FROM M_店舗別食材終了日設定  "
    xSql = xSql & "WHERE EXISTS( "
    xSql = xSql & "SELECT * FROM WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "WHERE WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.企業CD = M_店舗別食材終了日設定.企業CD  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗CD = M_店舗別食材終了日設定.店舗CD  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.企業食材CD = M_店舗別食材終了日設定.企業食材CD  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入編集 = '9999/99/99'  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗取扱終了日_在庫編集 = '9999/99/99' "
    xSql = xSql & ") "

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afDeleteTable_Tenpo(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable_Tenpo(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, xDBResult.RecordCnt)
        afDeleteTable_Tenpo = True
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)        
        afDeleteTable_Tenpo = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function


Function afDeleteTable_Shokuzai(byVal vlngTableType)
'************************************************************************
'*  関数名      : Function afDeleteTable_Shokuzai
'*  機能概要    : 実テーブル（食材）の削除
'*  引数        : byVal vlngTableType：0：業態、1：店舗
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xShoriMode      '0：業態／1：店舗
    
    afDeleteTable_Shokuzai = False

    '業態処理／店舗処理の判定


    Set xParameterList = New ParameterList

	'UPDATE実行
    xSql = ""
    xSql = xSql & "DELETE FROM M_使用食材選択  "
    xSql = xSql & "WHERE EXISTS( "
    xSql = xSql & "SELECT * FROM WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "WHERE WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
    xSql = xSql & "  AND  M_使用食材選択.企業CD     = WM_食材使用可否取扱終了設定.企業CD  "
    If vlngTableType = 0 Then
        xSql = xSql & "  AND  M_使用食材選択.KeyCD      = WM_食材使用可否取扱終了設定.業態CD  "
        xSql = xSql & "  AND  M_使用食材選択.区分       = 0  "
        xSql = xSql & "  AND  M_使用食材選択.企業食材CD = WM_食材使用可否取扱終了設定.企業食材CD  "
        xSql = xSql & "  AND  WM_食材使用可否取扱終了設定.業態不使用ﾌﾗｸﾞ      = 1  "
        xSql = xSql & "  AND  WM_食材使用可否取扱終了設定.業態不使用ﾌﾗｸﾞ_編集 = 0  "
    Else 
        xSql = xSql & "  AND  M_使用食材選択.KeyCD      = WM_食材使用可否取扱終了設定.店舗CD  "
        xSql = xSql & "  AND  M_使用食材選択.区分       = 1  "
        xSql = xSql & "  AND  M_使用食材選択.企業食材CD = WM_食材使用可否取扱終了設定.企業食材CD  "
        xSql = xSql & "  AND  WM_食材使用可否取扱終了設定.店舗不使用ﾌﾗｸﾞ      = 1  "
        xSql = xSql & "  AND  WM_食材使用可否取扱終了設定.店舗不使用ﾌﾗｸﾞ_編集 = 0  "
    End If
    xSql = xSql & ") "

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afDeleteTable_Shokuzai(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable_Shokuzai(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, xDBResult.RecordCnt)
        afDeleteTable_Shokuzai = True
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)        
        afDeleteTable_Shokuzai = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function


Function afInsertTable_Shokuzai(byVal vlngTableType)
'************************************************************************
'*  関数名      : Function afInsertTable_Tenpo
'*  機能概要    : 実テーブル（食材）の追加
'*  引数        : byVal vlngTableType：0：業態、1：店舗
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTable_Shokuzai = False

    Set xParameterList = New ParameterList

	'UPDATE実行
    xSql = ""
    xSql = xSql & "INSERT INTO M_使用食材選択 ( "
    xSql = xSql & "    企業CD "
    xSql = xSql & "    , KeyCD "
    xSql = xSql & "    , 区分 "
    xSql = xSql & "    , 企業食材CD "
    xSql = xSql & "    , ﾕｰｻﾞID "
    xSql = xSql & "    , 更新日付 "
    xSql = xSql & " ) "
    xSql = xSql & "SELECT "
    xSql = xSql & "    WM_食材使用可否取扱終了設定.企業CD "
    If vlngTableType = 0 Then
        xSql = xSql & "    , 業態CD AS KeyCD "
        xSql = xSql & "    , 0 AS 区分 "
    Else 
        xSql = xSql & "    , 店舗CD AS KeyCD "
        xSql = xSql & "    , 1 AS 区分 "
    End If
    xSql = xSql & "    , WM_食材使用可否取扱終了設定.企業食材CD "
    xSql = xSql & "    , ? AS ﾕｰｻﾞID "
    xSql = xSql & "    , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "WHERE WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
    If vlngTableType = 0 Then
        xSql = xSql & "  AND  WM_食材使用可否取扱終了設定.業態不使用ﾌﾗｸﾞ      = 0  "
        xSql = xSql & "  AND  WM_食材使用可否取扱終了設定.業態不使用ﾌﾗｸﾞ_編集 = 1  "
        xSql = xSql & "  AND  WM_食材使用可否取扱終了設定.店舗CD = 0 "
    Else 
        xSql = xSql & "  AND  WM_食材使用可否取扱終了設定.店舗不使用ﾌﾗｸﾞ      = 0  "
        xSql = xSql & "  AND  WM_食材使用可否取扱終了設定.店舗不使用ﾌﾗｸﾞ_編集 = 1  "
        xSql = xSql & "  AND  WM_食材使用可否取扱終了設定.店舗CD <> 0 "
    End If
    xSql = xSql & "AND NOT EXISTS ( "
    xSql = xSql & "  SELECT * FROM M_使用食材選択 "
    xSql = xSql & "  WHERE M_使用食材選択.企業CD     = WM_食材使用可否取扱終了設定.企業CD  "
    If vlngTableType = 0 Then
        xSql = xSql & "  AND  M_使用食材選択.KeyCD      = WM_食材使用可否取扱終了設定.業態CD  "
        xSql = xSql & "  AND  M_使用食材選択.区分       = 0  "
        xSql = xSql & "  AND  M_使用食材選択.企業食材CD = WM_食材使用可否取扱終了設定.企業食材CD  "
    Else 
        xSql = xSql & "  AND  M_使用食材選択.KeyCD      = WM_食材使用可否取扱終了設定.店舗CD  "
        xSql = xSql & "  AND  M_使用食材選択.区分       = 1  "
        xSql = xSql & "  AND  M_使用食材選択.企業食材CD = WM_食材使用可否取扱終了設定.企業食材CD  "
    End If
        xSql = xSql & "  ) "

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afInsertTable_Shokuzai(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_Shokuzai(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, xDBResult.RecordCnt)
        afInsertTable_Shokuzai = True
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)        
        afInsertTable_Shokuzai = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function

Function afHandleTable_ShokuzaiEndDate()
'************************************************************************
'*  関数名      : Function afHandleTable_ShokuzaiEndDate
'*  機能概要    : 食材取扱終了日の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xKigyoCode
    Dim xKigyoShokuzaiCode
    Dim xIsHanseihin
    Dim xIsAutoShonin
    Dim xShiiresakiCode
    Dim xShokuzaiId
    Dim xEndDate
    Dim xShoninStatus
    Dim xUpdateDateTime

    afHandleTable_ShokuzaiEndDate = False

    '食材基準検索の場合のみ処理を実行する
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        '処理対象の企業CD, 企業食材CD, 半製品区分を取得
        If Not afSelectUpdateTarget_ShokuzaiEndDate(xKigyoCode, xKigyoShokuzaiCode, xIsHanseihin, xIsAutoShonin, xShiiresakiCode, xShokuzaiId, xEndDate, xShoninStatus) Then
            Exit Function
        End If

        '処理対象があればマスタ更新処理
        If xKigyoCode <> "" Then
            'システム日付のセット
            xUpdateDateTime = cfSetdatetime()
            If xIsHanseihin Then
                '半製品の場合は[M_企業食材].[半製品取扱終了日]を更新
                If Not afUpdateShokuzaiEndDate_KigyoShokuzai(xIsHanseihin, xKigyoCode, xKigyoShokuzaiCode, xEndDate, xUpdateDateTime) Then
                    Exit Function
                End If
            Else
                '食材の場合はログオンユーザタイプによって分岐
                Dim xShoriType
                If apstrWkComType = CON_HONBU Then
                    '承認済みでなければ処理を抜ける（正常終了）
                    If CLng(xShoninStatus) <> P_CON_SHONIN_STATUS_APPROVED And CLng(xShoninStatus) <> P_CON_SHONIN_STATUS_CONFIRMED Then
                        afHandleTable_ShokuzaiEndDate = True
                        aplngResultCode = P_CON_RESULT_CODE_SHONIN_ERROR
                        Exit Function
                    End If
                    '企業ログオン時、[M_企業食材]、[M_業者企業食材]、[M_業者企業食材_単価]を更新
                    If Not afUpdateShokuzaiEndDate_KigyoShokuzai(xIsHanseihin, xKigyoCode, xKigyoShokuzaiCode, xEndDate, xUpdateDateTime) Then
                        Exit Function
                    End If
                    If Not afUpdateShokuzaiEndDate_GyoshaShokuzai(xKigyoCode, xShiiresakiCode, xShokuzaiId, xEndDate, xUpdateDateTime) Then
                        Exit Function
                    End If
                    'ストアドの実行タイプは 11
                    xShoriType = 11
                Else
                    '仕入先ログオン時
                    If xIsAutoShonin Then
                        '自動承認する場合のみ、[M_企業食材]の更新
                        If Not afUpdateShokuzaiEndDate_KigyoShokuzai(xIsHanseihin, xKigyoCode, xKigyoShokuzaiCode, xEndDate, xUpdateDateTime) Then
                            Exit Function
                        End If
                        '自動承認のとき、ストアドの実行タイプは 2
                        xShoriType = 2
                    Else
                        '自動承認でないとき、ストアドの実行タイプは 1
                        xShoriType = 1
                    End If
                    '自動承認の有無によらず[M_業者企業食材]、[M_業者企業食材_単価]の更新
                    If Not afUpdateShokuzaiEndDate_GyoshaShokuzai(xKigyoCode, xShiiresakiCode, xShokuzaiId, xEndDate, xUpdateDateTime) Then
                        Exit Function
                    End If
                End If
                'ストアド PM_業者企業食材_承認履歴_登録更新 を実行
                If Not afExecuteProcedure_ShoninHistory_Update(xShoriType, xShokuzaiId, xUpdateDateTime) Then
                    Exit Function
                End If
            End If
        End If
    End If
    
    afHandleTable_ShokuzaiEndDate = True

End Function

Function afSelectUpdateTarget_ShokuzaiEndDate(ByRef rKigyoCode, ByRef rKigyoShokuzaiCode, ByRef rIsHanseihin, ByRef rIsAutoShonin, _
                                              ByRef rShiiresakiCode, ByRef rShokuzaiId, ByRef rEndDate, ByRef rShoninStatus)
'************************************************************************
'*  関数名      : Function afSelectUpdateTarget_ShokuzaiEndDate
'*  機能概要    : 更新対象となる食材の企業CD, 企業食材CD, 半製品区分, 食材ID, 取扱終了日を取得する
'*  引数        : rKigyoCode         : 企業CD（OUT）
'*              : rKigyoShokuzaiCode : 企業食材CD（OUT）
'*              : rIsHanseihin       : 半製品区分（OUT）
'*              : rIsAutoShonin      : 食材自動承認フラグ（OUT）
'*              : rShiiresakiCode    : 仕入先CD（OUT）
'*              : rShokuzaiId        : 食材ID（OUT）
'*              : rEndDate           : 取扱終了日（OUT）
'*              : rShoninStatus      : 承認ステータス（OUT）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afSelectUpdateTarget_ShokuzaiEndDate = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 "
    xSql = xSql & "       WK.[企業CD] "
    xSql = xSql & "      ,WK.[企業食材CD] "
    xSql = xSql & "      ,[M_企業食材].[半製品区分] "
    xSql = xSql & "      ,ISNULL([M_企業仕入先].[食材自動承認区分], 0) "
    xSql = xSql & "      ,WK.[仕入先CD] "
    xSql = xSql & "      ,WK.[食材ID] "
    xSql = xSql & "      ,WK.[取扱終了日_食材ﾏｽﾀ編集] "
    xSql = xSql & "  FROM [M_企業食材] WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & "             SELECT TOP 1 * "
    xSql = xSql & "               FROM [WM_食材使用可否取扱終了設定] WITH(NOLOCK) "
    xSql = xSql & "              WHERE [作成日時]   = ? "
    xSql = xSql & "                AND [SESSIONID]  = ? "
    xSql = xSql & "                AND [サーバー名] = ? "
    xSql = xSql & "            ) AS WK "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & "    ON WK.[企業CD]     = [M_企業食材].[企業CD] "
    xSql = xSql & "   AND WK.[企業食材CD] = [M_企業食材].[企業食材CD] "
    xSql = xSql & "  LEFT JOIN [M_企業仕入先] WITH(NOLOCK) "
    xSql = xSql & "    ON [M_企業仕入先].[企業CD]   = WK.[企業CD] "
    xSql = xSql & "   AND [M_企業仕入先].[仕入先CD] = WK.[仕入先CD] "
    xSql = xSql & " WHERE WK.[取扱終了日_食材ﾏｽﾀ]  <> WK.[取扱終了日_食材ﾏｽﾀ編集] "

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectUpdateTarget_ShokuzaiEndDate(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '取得値のセット
        rKigyoCode         = xDBResult.RecordTbl(0, 0)
        rKigyoShokuzaiCode = xDBResult.RecordTbl(1, 0)
        rIsHanseihin       = (CLng(xDBResult.RecordTbl(2, 0)) = P_CON_HANSEIHIN_KUBUN_HANSEIHIN)
        rIsAutoShonin      = (CLng(xDBResult.RecordTbl(3, 0)) > 1)
        rShiiresakiCode    = xDBResult.RecordTbl(4, 0)
        rShokuzaiId        = xDBResult.RecordTbl(5, 0)
        rEndDate           = xDBResult.RecordTbl(6, 0)

        '承認ステータスの取得
        Set xParameterList = New ParameterList
        xSql = ""
        xSql = xSql & "SELECT TOP 1 [ステータス] "
        xSql = xSql & "  FROM [M_業者企業食材_承認履歴] WITH(NOLOCK) "
        xSql = xSql & " WHERE [M_業者企業食材_承認履歴].[企業CD]     = ? "
        xSql = xSql & "   AND [M_業者企業食材_承認履歴].[企業食材CD] = ? "
        Call xParameterList.AddNumeric(rKigyoCode, 8, 0)			'企業CD, numeric(8, 0)
	    Call xParameterList.AddVarchar(rKigyoShokuzaiCode, 13)		'企業食材CD, varchar(13)
        xSql = xSql & " ORDER BY [M_業者企業食材_承認履歴].[更新日時] DESC "

        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectUpdateTarget_ShokuzaiEndDate(kensakuAjax_update.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            '取得値のセット
            rShoninStatus = xDBResult.RecordTbl(0, 0)
        Case SQL_DATA_NONE
            '取得データ無し
            rShoninStatus = P_CON_SHONIN_STATUS_APPROVED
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

    Case SQL_DATA_NONE
        '処理対象無し
        rKigyoCode         = ""
        rKigyoShokuzaiCode = ""
        rIsHanseihin       = False
        rIsAutoShonin      = False
        rShiiresakiCode    = ""
        rShokuzaiId        = ""
        rEndDate           = ""
        rShoninStatus      = ""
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

    afSelectUpdateTarget_ShokuzaiEndDate = True
    Set xParameterList = Nothing

End Function

Function afUpdateShokuzaiEndDate_KigyoShokuzai(ByVal vIsHanseihin, ByVal vKigyoCode, ByVal vKigyoShokuzaiCode, ByVal vEndDate, ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : Function afUpdateShokuzaiEndDate_KigyoShokuzai
'*  機能概要    : 半製品の食材取扱終了日更新
'*  引数        : vIsHanseihin       : 半製品であるかどうか
'*              : vKigyoCode         : 企業CD
'*              : vKigyoShokuzaiCode : 企業食材CD
'*              : vEndDate           : 取扱終了日
'*              : vUpdateDateTime    : 更新日付
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 半製品でない場合も、更新日付などを更新する
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateShokuzaiEndDate_KigyoShokuzai = False

    Set xParameterList = New ParameterList

	'UPDATE実行
    xSql = ""
    xSql = xSql & "UPDATE [M_企業食材] "
    xSql = xSql & "   SET [ﾕｰｻﾞID] = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "      ,[更新日付] = ? "
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)		    '更新日付, varchar(19)
    xSql = xSql & "      ,[最終更新ﾕｰｻﾞID] = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    '最終更新ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "      ,[最終更新日付] = ? "
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)		    '最終更新日付, varchar(19)
    xSql = xSql & "      ,[最終更新利用者区分] = ? "
    Call xParameterList.AddNumeric(apstrWkComType, 1, 0)		'最終更新利用者区分, numeric(1, 0)
    xSql = xSql & "      ,[最終更新ｽﾃｰﾀｽ] = 10 "
    If vIsHanseihin Then
        xSql = xSql & "      ,[半製品取扱終了日] = ? "
        Call xParameterList.AddVarchar(vEndDate, 10)		        '取扱終了日, varchar(10)
    End If
    xSql = xSql & "  FROM [M_企業食材] WITH(NOLOCK) "
    xSql = xSql & " WHERE [M_企業食材].[企業CD]     = ? "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)		    '企業CD, numeric(8, 0)
    xSql = xSql & "   AND [M_企業食材].[企業食材CD] = ? "
    Call xParameterList.AddVarchar(vKigyoShokuzaiCode, 13)	    '企業食材CD, varchar(13)

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afUpdateShokuzaiEndDate_KigyoShokuzai(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateShokuzaiEndDate_KigyoShokuzai(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, xDBResult.RecordCnt)
        afUpdateShokuzaiEndDate_KigyoShokuzai = True
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)        
        afUpdateShokuzaiEndDate_KigyoShokuzai = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function

Function afUpdateShokuzaiEndDate_GyoshaShokuzai(ByVal vKigyoCode, ByVal vShiiresakiCode, ByVal vShokuzaiId, ByVal vEndDate, ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : Function afUpdateShokuzaiEndDate_GyoshaShokuzai
'*  機能概要    : 食材の食材取扱終了日更新
'*  引数        : vKigyoCode         : 企業CD
'*              : vShiiresakiCode    : 仕入先CD
'*              : vShokuzaiId        : 食材ID
'*              : vEndDate           : 取扱終了日
'*              : vUpdateDateTime    : 更新日付
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateShokuzaiEndDate_GyoshaShokuzai = False

    Set xParameterList = New ParameterList

	'UPDATE実行（M_業者企業食材）
    xSql = ""
    xSql = xSql & "UPDATE [M_業者企業食材] "
    If apstrWkComType = CON_HONBU Then
        xSql = xSql & "   SET [取扱終了日] = ? "
        Call xParameterList.AddVarchar(vEndDate, 10)            '取扱終了日, varchar(10)
        xSql = xSql & "      ,[業者取扱終了日] = "
        xSql = xSql & "           CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL "
        xSql = xSql & "           THEN ? ELSE [業者取扱終了日] END "
        Call xParameterList.AddVarchar(vEndDate, 10)            '取扱終了日, varchar(10)
        xSql = xSql & "      ,[企業更新ﾌﾗｸﾞ] = 1 "
        xSql = xSql & "      ,[企業反映日付] = ? "
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)	    '現在日時, varchar(19)
        xSql = xSql & "      ,[企業反映ﾕｰｻﾞID] = ? "
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	    'ﾕｰｻﾞID, varchar(8)
    Else
        xSql = xSql & "   SET [業者取扱終了日] = ? "
        Call xParameterList.AddVarchar(vEndDate, 10)            '取扱終了日, varchar(10)
        xSql = xSql & "      ,[取扱終了日] = "
        xSql = xSql & "           CASE WHEN [M_企業仕入先].[食材自動承認区分] > 1 "
        xSql = xSql & "           THEN ? ELSE [取扱終了日] END "
        Call xParameterList.AddVarchar(vEndDate, 10)            '取扱終了日, varchar(10)
        xSql = xSql & "      ,[修正日付] = ? "
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)	    '現在日時, varchar(19)
        xSql = xSql & "      ,[修正ﾕｰｻﾞID] = ? "
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	    'ﾕｰｻﾞID, varchar(8)
        xSql = xSql & "      ,[企業反映日付] = "
        xSql = xSql & "           CASE WHEN [M_企業仕入先].[食材自動承認区分] > 1 "
        xSql = xSql & "           THEN ? ELSE [企業反映日付] END "
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)	    '現在日時, varchar(19)
        xSql = xSql & "      ,[企業反映ﾕｰｻﾞID] = "
        xSql = xSql & "           CASE WHEN [M_企業仕入先].[食材自動承認区分] > 1 "
        xSql = xSql & "           THEN ? ELSE [企業反映ﾕｰｻﾞID] END "
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)	    'ﾕｰｻﾞID, varchar(8)
    End If
    xSql = xSql & "      ,[最終更新ﾕｰｻﾞID] = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)	    '最終更新ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "      ,[最終更新日付] = ? "
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)	    '最終更新日付, varchar(19)
    xSql = xSql & "      ,[最終更新利用者区分] = ? "
    Call xParameterList.AddNumeric(apstrWkComType, 1, 0)    '最終更新利用者区分, numeric(1, 0)
    xSql = xSql & "      ,[最終更新ｽﾃｰﾀｽ] = 10 "

    xSql = xSql & "  FROM [M_業者企業食材] WITH(NOLOCK) "

    xSql = xSql & " INNER JOIN [WM_食材使用可否取扱終了設定] WITH(NOLOCK) "
    xSql = xSql & "    ON [WM_食材使用可否取扱終了設定].[作成日時]   = ? "
    xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[SESSIONID]  = ? "
    xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[サーバー名] = ? "
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrServerName, 20)			'サーバー名, varchar(20)
    xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[企業CD] = [M_業者企業食材].[企業CD] "
    xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[企業食材CD] = [M_業者企業食材].[企業食材CD] "
    xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[仕入先CD] = [M_業者企業食材].[業者CD] "
    xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[業者食材CD] = [M_業者企業食材].[業者食材CD] "

    If apstrWkComType = CON_HONBU Then
        xSql = xSql & " INNER JOIN [M_仕入先] WITH(NOLOCK) "
        xSql = xSql & "    ON [M_仕入先].[仕入先CD] = [M_業者企業食材].[業者CD] "
    Else
        xSql = xSql & " INNER JOIN [M_企業仕入先] WITH(NOLOCK) "
        xSql = xSql & "    ON [M_企業仕入先].[企業CD]   = [M_業者企業食材].[企業CD] "
        xSql = xSql & "   AND [M_企業仕入先].[仕入先CD] = [M_業者企業食材].[業者CD] "
    End If
    xSql = xSql & " WHERE [M_業者企業食材].[食材ID] = ? "
    Call xParameterList.AddNumeric(vShokuzaiId, 12, 0)	        '食材ID, numeric(12, 0)

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afUpdateShokuzaiEndDate_GyoshaShokuzai(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateShokuzaiEndDate_GyoshaShokuzai(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)        
        afUpdateShokuzaiEndDate_GyoshaShokuzai = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = New ParameterList

	'UPDATE実行（M_業者企業食材_単価）
    xSql = ""
    xSql = xSql & "UPDATE [M_業者企業食材_単価] "
    If apstrWkComType = CON_HONBU Then
        xSql = xSql & "   SET [取扱終了日] = [M_業者企業食材].[取扱終了日] "
        xSql = xSql & "      ,[業者取扱終了日] = [M_業者企業食材].[業者取扱終了日] "
    Else
        xSql = xSql & "   SET [業者取扱終了日] = [M_業者企業食材].[業者取扱終了日] "
        xSql = xSql & "      ,[取扱終了日] = [M_業者企業食材].[取扱終了日] "
    End If
    xSql = xSql & "      ,[最終更新ﾕｰｻﾞID] = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    '最終更新ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "      ,[最終更新日付] = ? "
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)		    '最終更新日付, varchar(19)
    xSql = xSql & "      ,[最終更新利用者区分] = ? "
    Call xParameterList.AddNumeric(apstrWkComType, 1, 0)		'最終更新利用者区分, numeric(1, 0)
    xSql = xSql & "      ,[最終更新ｽﾃｰﾀｽ] = 10 "
    xSql = xSql & "  FROM [M_業者企業食材_単価] WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN [M_業者企業食材] WITH(NOLOCK) "
    xSql = xSql & "    ON [M_業者企業食材].[食材ID] = [M_業者企業食材].[食材ID] "
    xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = ? "
    Call xParameterList.AddNumeric(vShokuzaiId, 12, 0)	        '食材ID, numeric(12, 0)

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afUpdateShokuzaiEndDate_GyoshaShokuzai(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateShokuzaiEndDate_GyoshaShokuzai(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        call csInsLog_Param(P_CON_INS_UPD_DEL, xSql, xParameterList, 0)        
        afUpdateShokuzaiEndDate_GyoshaShokuzai = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afUpdateShokuzaiEndDate_GyoshaShokuzai = True

End Function

Function afExecuteProcedure_ShoninHistory_Update(ByVal vShoriType, ByVal vShokuzaiId, vUpdateDateTime)
'************************************************************************
'*  関数名      : Function afExecuteProcedure_ShoninHistory_Update
'*  機能概要    : ストアドプロシージャ「PM_業者企業食材_承認履歴_登録更新」の実行
'*  引数        : ByVal vShoriType    : 食材自動承認フラグ
'*  引数        : ByVal vShokuzaiId   : 食材ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
Dim xCommand
Dim xErrorCd
	
	afExecuteProcedure_ShoninHistory_Update = False
	
	Set xCommand = Server.CreateObject ("ADODB.Command")
	
	With xCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定
		.CommandText = "PM_業者企業食材_承認履歴_登録更新"
		
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("R_value", 3, 4)									'実行結果
		.Parameters.Append .CreateParameter("intActionType", 3, 1, 4, vShoriType)			    '処理タイプ
		.Parameters.Append .CreateParameter("numShokuzaiId", 3, 1, 12, vShokuzaiId)			    '食材ID
		.Parameters.Append .CreateParameter("varProgramId", 200, 1, 8, SESSION("PROCID"))		'プログラムID
		.Parameters.Append .CreateParameter("varUserId", 200, 1, 8, Session("LogonID"))			'ユーザID
		.Parameters.Append .CreateParameter("varUpdateDate", 200, 1, 19, vUpdateDateTime)	    '更新日時
		Call csOutputLogTxt(0, "afExecuteProcedure_ShoninHistory_Update(kensakuAjax_update.asp):【PM_業者企業食材_承認履歴_登録更新】intActionType=" & vShoriType & ",numShokuzaiId=" & vShokuzaiId, "Debug", SESSION("PROCID"))
		
		'実行
		.Execute
		
		'ｴﾗｰｺｰﾄﾞｾｯﾄ
		If .Parameters("R_Value").Value = "" Then
			xErrorCd = 99
		Else
			xErrorCd = .Parameters("R_Value").Value
		End If
		If xErrorCd <> 0 Then
			aplngResultCode = G_CON_RESULT_CODE_NG
			Call csOutputLogTxt(Err.Number, "afExecuteProcedure_ShoninHistory_Update(meisai.asp):" & xErrorCd & ":" & Err.Description, "Error", SESSION("PROCID"))
			Set xCommand = Nothing
			Exit Function
		End If
		
	End With
	
	Set xCommand = Nothing
	
	afExecuteProcedure_ShoninHistory_Update = True
	
End Function

Sub asCreateHtml_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiUpdate()
'*  機能概要    : 結果返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xIdx

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>

    <% Select Case aplngResultCode %>
        <% Case P_CON_RESULT_CODE_USED_GYOTAITENPO, P_CON_RESULT_CODE_USED_SHOKUZAI, P_CON_RESULT_CODE_ENDDATE_GYOTAITENPO, P_CON_RESULT_CODE_ENDDATE_SHOKUZAI %>
            <div style="text-align:center;width:900px">
        	<table class="tbl_radius tbl_shadow tbl_border" style="text-align:left;margin:auto;width:auto">
                <tr>
                    <td class="cell_header2 cell_center">
                        コード
                    </td>
                    <td class="cell_header2 cell_center">
                        名称
                    </td>
                    <% If aplngResultCode = P_CON_RESULT_CODE_ENDDATE_GYOTAITENPO Or aplngResultCode = P_CON_RESULT_CODE_ENDDATE_SHOKUZAI Then %>
                    <td class="cell_header2 cell_center">
                        最終納品日
                    </td>
                    <% End If %>
                </tr>
                <% 
                If aplngAchievementsCount_Gyotai > 0 Then 
                    Call asCreateHtml_MeisaiUpdateOneLine(aplngAchievementsCount_Gyotai, aparrAchievementsResult_Gyotai.RecordTbl) 
                End If    
                If aplngAchievementsCount_Tenpo > 0 Then 
                    Call asCreateHtml_MeisaiUpdateOneLine(aplngAchievementsCount_Tenpo, aparrAchievementsResult_Tenpo.RecordTbl) 
                End If    
                If aplngEndDateShokuzaiCount_Gyotai > 0 Then 
                    Call asCreateHtml_MeisaiUpdateOneLine(aparrEndDateShokuzaiResult_Gyotai.RecordCnt, aparrEndDateShokuzaiResult_Gyotai.RecordTbl) 
                End If    
                If aplngEndDateShokuzaiCount_Tenpo > 0 Then 
                    Call asCreateHtml_MeisaiUpdateOneLine(aparrEndDateShokuzaiResult_Tenpo.RecordCnt, aparrEndDateShokuzaiResult_Tenpo.RecordTbl) 
                End If    
                %>
            </table>
            </div>
    <% End Select %>

    <input type="hidden" id="hidUpdateResult" value="<% cwStr(aplngResultCode) %>" />
<%
End Sub
%>

<%
Sub asCreateHtml_MeisaiUpdateOneLine(byVal vlngRecordCnt, byVal varrRecordTbl())
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiUpdateOneLine()
'*  機能概要    : 結果返却処理、使用中データ１行描画
'*  引数        : 対象の配列
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xIdx
    Dim xstrTdClassName
%>
    <% For xIdx = 0 To vlngRecordCnt - 1 %>
        <% 
        If varrRecordTbl(P_CON_IDX_USED_KUBUN, xIdx) = 0 Then
            xstrTdClassName = "cell_break_level1"
        Else
            xstrTdClassName = "cell_field"
        End If
        %>
    <tr>
        <td class="<% cwStr(xstrTdClassName) %> cell_center">
            <% cwStr(varrRecordTbl(P_CON_IDX_USED_KEYCD, xIdx)) %>
        </td>
        <td class="<% cwStr(xstrTdClassName) %> ">
            <% cwStr(apstrGyotaiTenpoName(varrRecordTbl(P_CON_IDX_USED_KUBUN, xIdx)) & varrRecordTbl(P_CON_IDX_USED_NAME, xIdx)) %>
        </td>
        <% If aplngResultCode = P_CON_RESULT_CODE_ENDDATE_GYOTAITENPO Or aplngResultCode = P_CON_RESULT_CODE_ENDDATE_SHOKUZAI Then %>
            <td class="<% cwStr(xstrTdClassName) %> cell_center">
                <% cwStr(varrRecordTbl(P_CON_IDX_USED_ENDDATE, xIdx)) %>
            </td>
        <% End If %>

    </tr>
    <% Next %>
<%
End Sub
 %>

