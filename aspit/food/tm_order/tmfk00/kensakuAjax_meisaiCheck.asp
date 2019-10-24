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
'*  ファイル名  : kensakuAjax_meisaiCheck.asp
'*  機能概要    : 明細更新処理前のajaxチェック処理
'*  備考        : 
'*  更新履歴    : Rev 17.9.8 新規作成(No.17_020 発注締不正データ防止完全対応（s-14）) by 藤本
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
    apblnEnabledZaiko			= apRequestDataMap.GetBool("blnEnabledZaiko")
	aplngKensakuKijunKubun      = apRequestDataMap.GetLng("hidKensakuKijunKubun", P_CON_DISPLAY_SHOKUZAI_BASE)
    aplngSetteiTani(0)          = apRequestDataMap.GetLng("intSetteiTani_0", apRequestDataMap.GetLng("hidSetteiTani_0", 0))
    aplngSetteiTani(1)          = apRequestDataMap.GetLng("intSetteiTani_1", apRequestDataMap.GetLng("hidSetteiTani_1", 0))
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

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
    Call asCreateJSON()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.8 新規作成(No.17_020 発注締不正データ防止完全対応（s-14）) by 藤本
'************************************************************************
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 業態、店舗それぞれに実績有無を設定
    '--------------------------------------------------------
    aplngAchievementsCount_Gyotai = 0
    aplngAchievementsCount_Tenpo  = 0
    aparrEndDateShokuzaiResult_Gyotai = 0
    aparrEndDateShokuzaiResult_Tenpo  = 0
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON Or _
       aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        If Not afSetAchievements_Gyotai_Root() Then
            Exit Sub
        End If
    End If

    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON Or _
       aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then
        If Not afSetAchievements_Tenpo_Root() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    ' 業態、店舗それぞれに終了日設定食材を参照
    '--------------------------------------------------------
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON Or _
       aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        If Not afGetEndDateShokuzai_Gyotai() Then
            Exit Sub
        End If
    End If

    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON Or _
       aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then
        If Not afGetEndDateShokuzai_Tenpo() Then
            Exit Sub
        End If
    End If
    '双方処理自体は正常でも、実績があればその時点で終わり
    If aplngEndDateShokuzaiCount_Gyotai > 0 Or aplngEndDateShokuzaiCount_Tenpo > 0 Then
        Exit Sub
    End If 

End Sub

Function afSetAchievements_Tenpo_Root()
'************************************************************************
'*  関数名      : Function afSetAchievements_Tenpo_Root
'*  機能概要    : 業態での使用実績設定親処理
'*  引数        : 無し
'*  戻り値      : True:SQL成功、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(kensakuAjax_update.aspより移行) by 藤本
'************************************************************************

    afSetAchievements_Tenpo_Root = False

    '１．対象のリストをワークテーブルから取得
    If Not (afGetAchievements_Tenpo_Target()) Then
        Exit Function
    End If

    '２．対象を１件ずつ、各実績と照合
    If Not (afSetAchievements_Tenpo()) Then
        Exit Function
    End If

    afSetAchievements_Tenpo_Root = True

End Function


Function afGetAchievements_Tenpo_Target()
'************************************************************************
'*  関数名      : Function afGetAchievements_Tenpo_Target
'*  機能概要    : 業態での使用実績チェックの対象取得
'*  引数        : 無し
'*  戻り値      : True:SQL成功、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(kensakuAjax_update.aspより移行) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetAchievements_Tenpo_Target = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "   WM_食材使用可否取扱終了設定.企業CD  "
    xSql = xSql & " , WM_食材使用可否取扱終了設定.業態CD  "
    xSql = xSql & " , WM_食材使用可否取扱終了設定.店舗CD  "
    xSql = xSql & " , WM_食材使用可否取扱終了設定.企業食材CD "
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗不使用ﾌﾗｸﾞ = 0  "         '0：使用OK
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗不使用ﾌﾗｸﾞ_編集 = 1  "    '1：不使用設定
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗CD <> 0  "

    xSql = xSql & "ORDER BY "
    xSql = xSql & "  企業CD, 店舗CD, 企業食材CD "
    
    Set aparrAchievementsTarget_Tenpo = cfSelectArrayData(xSql, xParameterList, "afGetAchievements_Tenpo_Target(kensakuAjax_meisaiCheck.asp)")
    Select Case aparrAchievementsTarget_Tenpo.Code
    Case SQL_SUCCESS, SQL_DATA_NONE
        afGetAchievements_Tenpo_Target = True
    Case Else
        'SQL_NG
        If aparrAchievementsTarget_Tenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing


End Function



Function afSetAchievements_Tenpo()
'************************************************************************
'*  関数名      : Function afSetAchievements_Tenpo
'*  機能概要    : 業態での使用実績設定
'*  引数        : 無し
'*  戻り値      : True:SQL成功、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(kensakuAjax_update.aspより移行) by 藤本
'************************************************************************
    Dim xSql
    Dim xSqlCase
    Dim xParameterList
    Dim xSelectResult
    Dim xIdx_Work
    Dim xIdx_Jisseki
    Dim xlngKigyoCd
    Dim xlngTenpoCd
    Dim xstrKigyoShokuzaiCd
    Dim xlngCheckResult
    Dim xExistsHacchuMijimeFlg

    afSetAchievements_Tenpo = False
    Set xParameterList = New ParameterList

    For xIdx_Work = 0 To aparrAchievementsTarget_Tenpo.RecordCnt - 1

        '対象取得
        xlngKigyoCd         = cLng(aparrAchievementsTarget_Tenpo.RecordTbl(P_CON_IDX_TARGET_KIGYOCD, xIdx_Work))
        xlngTenpoCd         = cLng(aparrAchievementsTarget_Tenpo.RecordTbl(P_CON_IDX_TARGET_TENPOCD, xIdx_Work))
        xstrKigyoShokuzaiCd = cStr(aparrAchievementsTarget_Tenpo.RecordTbl(P_CON_IDX_TARGET_KIGYOSHOKUZAICD, xIdx_Work))

        '発注未締データチェック
        If Not afExistsHacchuMijimeData_Tenpo(xlngKigyoCd,xlngTenpoCd,xstrKigyoShokuzaiCd,xExistsHacchuMijimeFlg) Then
            Exit Function
        End If
        If xExistsHacchuMijimeFlg Then
            aplngResultCode = P_CON_RESULT_CODE_EXISTS_HACCHU_MISHIME_DATA
            Exit Function
        End If

        '実績チェック結果クリア
        xlngCheckResult = 0

        '●１．「実績の有無」を確認
        For xIdx_Jisseki = 0 To P_CON_LOOPCOUNT_MAX - 1

            If xlngCheckResult <> 0 Then
                'チェック結果実績有りの場合、スキップ
            Else
                'チェック結果実績無しの場合、実績チェック
                xSqlCase = ""
                Select Case xIdx_Jisseki
                Case P_CON_CHECK_ZAIKO
                    'G_在庫F
                    xSqlCase = xSqlCase & "SELECT TOP 1 G_在庫F.企業CD  "
                    xSqlCase = xSqlCase & "FROM G_在庫F WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  G_在庫F.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND G_在庫F.店舗CD = ?  "
                    xSqlCase = xSqlCase & "  AND G_在庫F.企業食材CD = ? "
                Case P_CON_CHECK_HACCHU
                    'H_発注F
                    xSqlCase = xSqlCase & "SELECT TOP 1 H_発注F.企業CD  "
                    xSqlCase = xSqlCase & "FROM H_発注F WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  H_発注F.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND H_発注F.店舗CD = ?  "
                    xSqlCase = xSqlCase & "  AND H_発注F.企業食材CD = ? "
                Case P_CON_CHECK_HACCHU_YOTEI
                    'H_発注予定F
                    xSqlCase = xSqlCase & "SELECT TOP 1 H_発注予定F.企業CD  "
                    xSqlCase = xSqlCase & "FROM H_発注予定F WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  H_発注予定F.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND H_発注予定F.店舗CD = ?  "
                    xSqlCase = xSqlCase & "  AND H_発注予定F.企業食材CD = ? "
                    xSqlCase = xSqlCase & "  AND H_発注予定F.発注日 = '' "
                Case  P_CON_CHECK_NYUKA_YOTEI
                    'G_入荷予定F
                    xSqlCase = xSqlCase & "SELECT TOP 1 G_入荷予定F.企業CD  "
                    xSqlCase = xSqlCase & "FROM G_入荷予定F WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  G_入荷予定F.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND G_入荷予定F.店舗CD = ?  "
                    xSqlCase = xSqlCase & "  AND G_入荷予定F.企業食材CD = ? "
                Case P_CON_CHECK_SIIRE_DENPYO
                    'S_仕入伝票MF,HF
                    xSqlCase = xSqlCase & "SELECT TOP 1 S_仕入伝票HF.企業CD  "
                    xSqlCase = xSqlCase & "FROM S_仕入伝票HF WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "  INNER JOIN S_仕入伝票MF WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "    ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD  "
                    xSqlCase = xSqlCase & "    AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号  "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  S_仕入伝票HF.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND S_仕入伝票HF.店舗CD = ?  "
                    xSqlCase = xSqlCase & "  AND S_仕入伝票MF.企業食材CD = ? "
                Case P_CON_CHECK_NYUSHUKKA_YOTEI_DENPYO
                    'S_入出荷予定伝票MF,HF
                    xSqlCase = xSqlCase & "SELECT TOP 1 S_入出荷予定伝票HF.企業CD  "
                    xSqlCase = xSqlCase & "FROM S_入出荷予定伝票HF WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "  INNER JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "    ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票HF.企業CD  "
                    xSqlCase = xSqlCase & "    AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号  "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  S_入出荷予定伝票HF.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND S_入出荷予定伝票HF.店舗CD = ?  "
                    xSqlCase = xSqlCase & "  AND S_入出荷予定伝票MF.企業食材CD = ? "
                End Select
                Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
	            Call xParameterList.AddNumeric(xlngTenpoCd, 4, 0)			'店舗CD, numeric(4, 0)
	            Call xParameterList.AddVarchar(xstrKigyoShokuzaiCd, 13)	    '企業食材CD, varchar(13)

                'RECOMPILE無しに設定する
                xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

                'チェック対象データの設定
                Set xSelectResult = cfSelectArrayData(xSqlCase, xParameterList, "afSetAchievements_Tenpo(kensakuAjax_meisaiCheck.asp)")

                Select Case xSelectResult.Code
                Case SQL_SUCCESS, SQL_DATA_NONE
                    'RecordCntがある場合は実績あり
                    xlngCheckResult = xSelectResult.RecordCnt
                Case Else
                    'SQL_NG
                    If xSelectResult.IsSystemRetryPossible() Then
                        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        aplngResultCode = G_CON_RESULT_CODE_NG
                    End If
                    Set xParameterList = Nothing
                    Exit Function
                End Select

                '実行後はパラメタクリア
                xParameterList.Clear()
            End If
        Next

        '●２．「実績の有り」の場合、コードを設定
        If xlngCheckResult <> 0 Then
            If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
                aplngResultCode = P_CON_RESULT_CODE_USED_GYOTAITENPO
            Else
                aplngResultCode = P_CON_RESULT_CODE_USED_SHOKUZAI
            End If
        End If
    Next

    Set xParameterList = Nothing
    afSetAchievements_Tenpo = True

End Function

Function afExistsHacchuMijimeData_Tenpo(vKigyoCode,vTenpoCode,vShokuzaiCode,vExistFlg)
'************************************************************************
'*  関数名      : Function afExistsHacchuMijimeData_Tenpo
'*  機能概要    : 店舗で発注未締のデータが存在するかチェック
'*  引数        : vKigyoCode    : 企業CD
'*              : vTenpoCode    : 店舗CD
'*              : vShokuzaiCode : 企業食材CD
'*              : vExistFlg     : 発注未締データ存在ﾌﾗｸﾞ
'*  戻り値      : True:SQL成功、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(kensakuAjax_update.aspより移行) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afExistsHacchuMijimeData_Tenpo = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1 "
    xSql = xSql & " [企業食材CD] "
    xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [H_発注F].[企業CD] = ?"
    xSql = xSql & " AND [H_発注F].[店舗CD] = ?"
    xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(vKigyoCode, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vTenpoCode, 8, 0)			'店舗CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(vShokuzaiCode, 13)		    '企業食材CD:Varchar(13)
    xSql = xSql & " AND [発注締ﾌﾗｸﾞ] = 0"
    xSql = xSql & " AND [発注数量] > 0"

    'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afExistsHacchuMijimeData_Tenpo(kensakuAjax_meisaiCheck.asp)")
    Select Case xDBResult.Code    
    Case SQL_SUCCESS
        vExistFlg = True
        afExistsHacchuMijimeData_Tenpo = True
    Case SQL_DATA_NONE
        vExistFlg = False
        afExistsHacchuMijimeData_Tenpo = True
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


Function afSetAchievements_Gyotai_Root()
'************************************************************************
'*  関数名      : Function afSetAchievements_Gyotai_Root
'*  機能概要    : 業態での使用実績設定親処理
'*  引数        : 無し
'*  戻り値      : True:SQL成功、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(kensakuAjax_update.aspより移行) by 藤本
'************************************************************************

    afSetAchievements_Gyotai_Root = False

    '１．対象のリストをワークテーブルから取得
    If Not (afGetAchievements_Gyotai_Target()) Then
        Exit Function
    End If

    '２．対象を１件ずつ、各実績と照合
    If Not (afSetAchievements_Gyotai()) Then
        Exit Function
    End If

    afSetAchievements_Gyotai_Root = True

End Function


Function afGetAchievements_Gyotai_Target()
'************************************************************************
'*  関数名      : Function afGetAchievements_Gyotai_Target
'*  機能概要    : 業態での使用実績チェックの対象取得
'*  引数        : 無し
'*  戻り値      : True:SQL成功、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(kensakuAjax_update.aspより移行) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetAchievements_Gyotai_Target = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "   WM_食材使用可否取扱終了設定.企業CD  "
    xSql = xSql & " , WM_食材使用可否取扱終了設定.業態CD  "
    xSql = xSql & " , 0 AS 店舗CD  "
    xSql = xSql & " , WM_食材使用可否取扱終了設定.企業食材CD "
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.業態不使用ﾌﾗｸﾞ = 0  "         '0：使用OK
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.業態不使用ﾌﾗｸﾞ_編集 = 1  "    '1：不使用設定
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗CD = 0  "

    xSql = xSql & "ORDER BY "
    xSql = xSql & "  企業CD, 業態CD, 企業食材CD "
    
    Set aparrAchievementsTarget_Gyotai = cfSelectArrayData(xSql, xParameterList, "afGetAchievements_Gyotai_Target(kensakuAjax_meisaiCheck.asp)")
    Select Case aparrAchievementsTarget_Gyotai.Code
    Case SQL_SUCCESS, SQL_DATA_NONE
        afGetAchievements_Gyotai_Target = True
    Case Else
        'SQL_NG
        If aparrAchievementsTarget_Gyotai.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afSetAchievements_Gyotai()
'************************************************************************
'*  関数名      : Function afSetAchievements_Gyotai
'*  機能概要    : 業態での使用実績設定
'*  引数        : 無し
'*  戻り値      : True:SQL成功、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(kensakuAjax_update.aspより移行) by 藤本
'************************************************************************
    Dim xSql
    Dim xSqlCase
    Dim xParameterList
    Dim xSelectResult
    Dim xIdx_Work
    Dim xIdx_Jisseki
    Dim xlngKigyoCd
    Dim xlngGyotaiCd
    Dim xstrKigyoShokuzaiCd
    Dim xlngCheckResult
    Dim xExistsHacchuMijimeFlg

    afSetAchievements_Gyotai = False
    Set xParameterList = New ParameterList

    For xIdx_Work = 0 To aparrAchievementsTarget_Gyotai.RecordCnt - 1

        '対象取得
        xlngKigyoCd         = cLng(aparrAchievementsTarget_Gyotai.RecordTbl(P_CON_IDX_TARGET_KIGYOCD, xIdx_Work))
        xlngGyotaiCd        = cLng(aparrAchievementsTarget_Gyotai.RecordTbl(P_CON_IDX_TARGET_GYOTAICD, xIdx_Work))
        xstrKigyoShokuzaiCd = cStr(aparrAchievementsTarget_Gyotai.RecordTbl(P_CON_IDX_TARGET_KIGYOSHOKUZAICD, xIdx_Work))

        '発注未締データチェック
        If Not afExistsHacchuMijimeData_Gyotai(xlngKigyoCd,xlngGyotaiCd,xstrKigyoShokuzaiCd,xExistsHacchuMijimeFlg) Then
            Exit Function
        End If
        If xExistsHacchuMijimeFlg Then
            aplngResultCode = P_CON_RESULT_CODE_EXISTS_HACCHU_MISHIME_DATA
            Exit Function
        End If

        '実績チェック結果クリア
        xlngCheckResult = 0

        '●１．「実績の有無」を確認
        For xIdx_Jisseki = 0 To P_CON_LOOPCOUNT_MAX - 1

            If xlngCheckResult <> 0 Then
                'チェック結果実績有りの場合、スキップ
            Else
                'チェック結果実績無しの場合、実績チェック
                xSqlCase = ""
                Select Case xIdx_Jisseki
                Case P_CON_CHECK_ZAIKO
                    'G_在庫F
                    xSqlCase = xSqlCase & "SELECT TOP 1 G_在庫F.企業CD  "
                    xSqlCase = xSqlCase & "FROM G_在庫F WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "INNER JOIN M_店舗 WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "   ON G_在庫F.企業CD = M_店舗.企業CD "
                    xSqlCase = xSqlCase & "  AND G_在庫F.店舗CD = M_店舗.店舗CD "
                    xSqlCase = xSqlCase & "  AND M_店舗.業態CD  = ? "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  G_在庫F.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND G_在庫F.企業食材CD = ? "
                Case P_CON_CHECK_HACCHU
                    'H_発注F
                    xSqlCase = xSqlCase & "SELECT TOP 1 H_発注F.企業CD  "
                    xSqlCase = xSqlCase & "FROM H_発注F WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "INNER JOIN M_店舗 WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "   ON H_発注F.企業CD = M_店舗.企業CD "
                    xSqlCase = xSqlCase & "  AND H_発注F.店舗CD = M_店舗.店舗CD "
                    xSqlCase = xSqlCase & "  AND M_店舗.業態CD  = ? "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  H_発注F.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND H_発注F.企業食材CD = ? "
                Case P_CON_CHECK_HACCHU_YOTEI
                    'H_発注予定F
                    xSqlCase = xSqlCase & "SELECT TOP 1 H_発注予定F.企業CD  "
                    xSqlCase = xSqlCase & "FROM H_発注予定F WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "INNER JOIN M_店舗 WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "   ON H_発注予定F.企業CD = M_店舗.企業CD "
                    xSqlCase = xSqlCase & "  AND H_発注予定F.店舗CD = M_店舗.店舗CD "
                    xSqlCase = xSqlCase & "  AND M_店舗.業態CD  = ? "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  H_発注予定F.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND H_発注予定F.企業食材CD = ? "
                    xSqlCase = xSqlCase & "  AND H_発注予定F.発注日 = '' "
                Case  P_CON_CHECK_NYUKA_YOTEI
                    'G_入荷予定F
                    xSqlCase = xSqlCase & "SELECT TOP 1 G_入荷予定F.企業CD  "
                    xSqlCase = xSqlCase & "FROM G_入荷予定F WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "INNER JOIN M_店舗 WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "   ON G_入荷予定F.企業CD = M_店舗.企業CD "
                    xSqlCase = xSqlCase & "  AND G_入荷予定F.店舗CD = M_店舗.店舗CD "
                    xSqlCase = xSqlCase & "  AND M_店舗.業態CD  = ? "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  G_入荷予定F.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND G_入荷予定F.企業食材CD = ? "
                Case P_CON_CHECK_SIIRE_DENPYO
                    'S_仕入伝票MF,HF
                    xSqlCase = xSqlCase & "SELECT TOP 1 S_仕入伝票HF.企業CD  "
                    xSqlCase = xSqlCase & "FROM S_仕入伝票HF WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "INNER JOIN M_店舗 WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "   ON S_仕入伝票HF.企業CD = M_店舗.企業CD "
                    xSqlCase = xSqlCase & "  AND S_仕入伝票HF.店舗CD = M_店舗.店舗CD "
                    xSqlCase = xSqlCase & "  AND M_店舗.業態CD  = ? "
                    xSqlCase = xSqlCase & "INNER JOIN S_仕入伝票MF WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "   ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD  "
                    xSqlCase = xSqlCase & "  AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号  "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  S_仕入伝票HF.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND S_仕入伝票MF.企業食材CD = ? "
                Case P_CON_CHECK_NYUSHUKKA_YOTEI_DENPYO
                    'S_入出荷予定伝票MF,HF
                    xSqlCase = xSqlCase & "SELECT TOP 1 S_入出荷予定伝票HF.企業CD  "
                    xSqlCase = xSqlCase & "FROM S_入出荷予定伝票HF WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "INNER JOIN M_店舗 WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "   ON S_入出荷予定伝票HF.企業CD = M_店舗.企業CD "
                    xSqlCase = xSqlCase & "  AND S_入出荷予定伝票HF.店舗CD = M_店舗.店舗CD "
                    xSqlCase = xSqlCase & "  AND M_店舗.業態CD  = ? "
                    xSqlCase = xSqlCase & "INNER JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
                    xSqlCase = xSqlCase & "   ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票HF.企業CD  "
                    xSqlCase = xSqlCase & "  AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号  "
                    xSqlCase = xSqlCase & "WHERE "
                    xSqlCase = xSqlCase & "  S_入出荷予定伝票HF.企業CD = ?  "
                    xSqlCase = xSqlCase & "  AND S_入出荷予定伝票MF.企業食材CD = ? "
                End Select
	            Call xParameterList.AddNumeric(xlngGyotaiCd, 4, 0)			'業態CD, numeric(4, 0)
                Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
	            Call xParameterList.AddVarchar(xstrKigyoShokuzaiCd, 13)	    '企業食材CD, varchar(13)

                'RECOMPILE無しに設定する
                xParameterList.RecompileOption = G_CON_RECOMPILE_NONE

                'チェック対象データの設定
                Set xSelectResult = cfSelectArrayData(xSqlCase, xParameterList, "afSetAchievements_Gyotai(kensakuAjax_meisaiCheck.asp)")

                Select Case xSelectResult.Code
                Case SQL_SUCCESS, SQL_DATA_NONE
                    'RecordCntがある場合は実績あり
                    xlngCheckResult = xSelectResult.RecordCnt
                Case Else
                    'SQL_NG
                    If xSelectResult.IsSystemRetryPossible() Then
                        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        aplngResultCode = G_CON_RESULT_CODE_NG
                    End If
                    Set xParameterList = Nothing
                    Exit Function
                End Select

                '実行後はパラメタクリア
                xParameterList.Clear()
            End If
        Next

        '●２．「実績の有り」の場合、コードを設定
        If xlngCheckResult <> 0 Then
            If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
                aplngResultCode = P_CON_RESULT_CODE_USED_GYOTAITENPO
            Else
                aplngResultCode = P_CON_RESULT_CODE_USED_SHOKUZAI
            End If
        End If
    Next

    Set xParameterList = Nothing
    afSetAchievements_Gyotai = True

End Function

Function afExistsHacchuMijimeData_Gyotai(vKigyoCode,vGyotaiCode,vShokuzaiCode,vExistFlg)
'************************************************************************
'*  関数名      : Function afExistsHacchuMijimeData_Gyotai
'*  機能概要    : 業態内店舗で発注未締のデータが存在するかチェック
'*  引数        : vKigyoCode    : 企業CD
'*              : vGyotaiCode   : 業態CD
'*              : vShokuzaiCode : 企業食材CD
'*              : vExistFlg     : 発注未締データ存在ﾌﾗｸﾞ
'*  戻り値      : True:SQL成功、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(kensakuAjax_update.aspより移行) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afExistsHacchuMijimeData_Gyotai = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1 "
    xSql = xSql & " [企業食材CD] "
    xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " ON [M_店舗].[企業CD] = [H_発注F].[企業CD]"
	xSql = xSql & " AND [M_店舗].[店舗CD] = [H_発注F].[店舗CD]"
    xSql = xSql & " WHERE [H_発注F].[企業CD] = ?"
    xSql = xSql & " AND [M_店舗].[業態CD] = ?"
    xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(vKigyoCode, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(vGyotaiCode, 8, 0)			'業態CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(vShokuzaiCode, 13)		    '企業食材CD:Varchar(13)
    xSql = xSql & " AND [発注締ﾌﾗｸﾞ] = 0"
    xSql = xSql & " AND [発注数量] > 0"

    'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afExistsHacchuMijimeData_Gyotai(kensakuAjax_meisaiCheck.asp)")
    Select Case xDBResult.Code    
    Case SQL_SUCCESS
        vExistFlg = True
        afExistsHacchuMijimeData_Gyotai = True
    Case SQL_DATA_NONE
        vExistFlg = False
        afExistsHacchuMijimeData_Gyotai = True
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


Function afGetEndDateShokuzai_Gyotai()
'************************************************************************
'*  関数名      : Function afGetEndDateShokuzai_Gyotai
'*  機能概要    : 業態での終了日設定食材取得
'*  引数        : 無し
'*  戻り値      : True:SQL成功、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(kensakuAjax_update.aspより移行) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetEndDateShokuzai_Gyotai = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        xSql = xSql & "  0 AS 区分 "
        xSql = xSql & "  , ISNULL(M_業態.業態CD, 0) AS KeyCD "
        xSql = xSql & "  , ISNULL(M_業態.業態名称, '') AS 名称 "
    Else
        xSql = xSql & "  2 AS 区分 "
        xSql = xSql & "  , ISNULL(WM_食材使用可否取扱終了設定.企業食材CD, 0) AS KeyCD "
        xSql = xSql & "  , ISNULL(WM_食材使用可否取扱終了設定.食材名称, '') AS 名称 "
    End If
    xSql = xSql & "  , MAX(H_発注F.納品日) AS 設定日 "
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "  INNER JOIN M_店舗 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_店舗.企業CD = WM_食材使用可否取扱終了設定.企業CD  "
    xSql = xSql & "    AND M_店舗.業態CD = WM_食材使用可否取扱終了設定.業態CD  "
    xSql = xSql & "  INNER JOIN M_業態 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_業態.企業CD = WM_食材使用可否取扱終了設定.企業CD  "
    xSql = xSql & "    AND M_業態.業態CD = WM_食材使用可否取扱終了設定.業態CD  "
    xSql = xSql & "  LEFT JOIN H_発注F WITH (NOLOCK)  "
    xSql = xSql & "    ON H_発注F.企業CD = WM_食材使用可否取扱終了設定.企業CD  "
    xSql = xSql & "    AND H_発注F.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "    AND H_発注F.企業食材CD = WM_食材使用可否取扱終了設定.企業食材CD  "
    xSql = xSql & "    AND H_発注F.発注数量 > 0  "
    xSql = xSql & "    AND H_発注F.発注締ﾌﾗｸﾞ = 0  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入編集 <> '9999/99/99'  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入編集 <> WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.業態取扱終了日_発注仕入編集 < H_発注F.納品日 "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗CD = 0 "
    xSql = xSql & "GROUP BY "
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        xSql = xSql & "  M_業態.業態CD "
        xSql = xSql & "  , M_業態.業態名称 "
    Else
        xSql = xSql & "  WM_食材使用可否取扱終了設定.企業食材CD "
        xSql = xSql & "  , 食材名称 "
    End If

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afGetEndDateShokuzai_Gyotai(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

    Set aparrEndDateShokuzaiResult_Gyotai = cfSelectArrayData(xSql, xParameterList, "afGetEndDateShokuzai_Gyotai(kensakuAjax_meisaiCheck.asp)")
    Select Case aparrEndDateShokuzaiResult_Gyotai.Code
    Case SQL_SUCCESS
        '終了日越えの発注あり
        aplngEndDateShokuzaiCount_Gyotai = aparrEndDateShokuzaiResult_Gyotai.RecordCnt
        If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
            aplngResultCode = P_CON_RESULT_CODE_ENDDATE_GYOTAITENPO
        Else
            aplngResultCode = P_CON_RESULT_CODE_ENDDATE_SHOKUZAI
        End If
        afGetEndDateShokuzai_Gyotai = True
    Case SQL_DATA_NONE
        'OK
        afGetEndDateShokuzai_Gyotai = True
    Case Else
        'SQL_NG
        If aparrEndDateShokuzaiResult_Gyotai.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function



Function afGetEndDateShokuzai_Tenpo()
'************************************************************************
'*  関数名      : Function afGetEndDateShokuzai_Tenpo
'*  機能概要    : 店舗での終了日設定食材取得
'*  引数        : 無し
'*  戻り値      : True:SQL成功、False:何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(kensakuAjax_update.aspより移行) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetEndDateShokuzai_Tenpo = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        xSql = xSql & "  1 AS 区分 "
        xSql = xSql & "  , ISNULL(WM_食材使用可否取扱終了設定.店舗CD, 0) AS KeyCD "
        xSql = xSql & "  , ISNULL(WM_食材使用可否取扱終了設定.店舗名称, '') AS 名称 "
    Else
        xSql = xSql & "  2 AS 区分 "
        xSql = xSql & "  , ISNULL(WM_食材使用可否取扱終了設定.企業食材CD, 0) AS KeyCD "
        xSql = xSql & "  , ISNULL(WM_食材使用可否取扱終了設定.食材名称, '') AS 名称 "
    End If
    xSql = xSql & "  , MAX(H_発注F.納品日) AS 設定日 "
    xSql = xSql & "FROM WM_食材使用可否取扱終了設定 WITH (NOLOCK)  "
    xSql = xSql & "  LEFT JOIN H_発注F WITH (NOLOCK)  "
    xSql = xSql & "    ON H_発注F.企業CD = WM_食材使用可否取扱終了設定.企業CD  "
    xSql = xSql & "    AND H_発注F.店舗CD = WM_食材使用可否取扱終了設定.店舗CD  "
    xSql = xSql & "    AND H_発注F.企業食材CD = WM_食材使用可否取扱終了設定.企業食材CD  "
    xSql = xSql & "    AND H_発注F.発注数量 > 0  "
    xSql = xSql & "    AND H_発注F.発注締ﾌﾗｸﾞ = 0  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  WM_食材使用可否取扱終了設定.SESSIONID = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.作成日時 = ?  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.ｻｰﾊﾞｰ名 = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入編集 <> '9999/99/99'  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入編集 <> WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗取扱終了日_発注仕入編集 < H_発注F.納品日  "
    xSql = xSql & "  AND WM_食材使用可否取扱終了設定.店舗CD <> 0 "
    xSql = xSql & "GROUP BY "
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        xSql = xSql & "  WM_食材使用可否取扱終了設定.店舗CD "
        xSql = xSql & "  , 店舗名称 "
    Else
        xSql = xSql & "  WM_食材使用可否取扱終了設定.企業食材CD "
        xSql = xSql & "  , 食材名称 "
    End If

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afGetEndDateShokuzai_Tenpo(kensakuAjax_update.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout,      agblnDebugMode)

    Set aparrEndDateShokuzaiResult_Tenpo = cfSelectArrayData(xSql, xParameterList, "afGetEndDateShokuzai_Tenpo(kensakuAjax_meisaiCheck.asp)")
    Select Case aparrEndDateShokuzaiResult_Tenpo.Code
    Case SQL_SUCCESS
        aplngEndDateShokuzaiCount_Tenpo = aparrEndDateShokuzaiResult_Tenpo.RecordCnt
        '終了日越えの発注あり
        If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
            aplngResultCode = P_CON_RESULT_CODE_ENDDATE_GYOTAITENPO
        Else
            aplngResultCode = P_CON_RESULT_CODE_ENDDATE_SHOKUZAI
        End If
        afGetEndDateShokuzai_Tenpo = true 
    Case SQL_DATA_NONE
        'OK
        afGetEndDateShokuzai_Tenpo = true 
    Case Else
        'SQL_NG
        If aparrEndDateShokuzaiResult_Tenpo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.8 新規作成(No.17_020 発注締不正データ防止完全対応（s-14）) by 藤本
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case P_CON_RESULT_CODE_USED_GYOTAITENPO , P_CON_RESULT_CODE_USED_SHOKUZAI
        xMessage = "食材使用設定情報にて食材利用不可にした業態・店舗の中に発注実績のある業態・店舗が存在します。更新してよろしいですか？"
    Case P_CON_RESULT_CODE_ENDDATE_GYOTAITENPO , P_CON_RESULT_CODE_ENDDATE_SHOKUZAI , P_CON_RESULT_CODE_EXISTS_HACCHU_MISHIME_DATA
        '発注実績データが既に存在
        xMessage = "食材使用設定情報にて食材利用不可にした業態・店舗の中に発注実績のある業態・店舗が存在します。\n\n発注を取り消すか、締め時間を過ぎてから改めて設定してください。"
    Case Else
        'エラーメッセージ
        xMessage = afGetMessage(aplngResultCode)
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub

 %>

