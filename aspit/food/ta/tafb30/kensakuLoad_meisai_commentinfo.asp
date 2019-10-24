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
'*  ファイル名  : kensakuLoad_meisai_commentinfo.asp
'*  機能概要    : コメント情報部再取得処理時のajax処理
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
    apdateUriageDate            = apRequestDataMap.GetStr("dateUriageDate")
    apintTenpoIndex             = apRequestDataMap.GetInt("intTenpo",0)
    aplngKigyoCd                = apRequestDataMap.GetLng("hidlngKigyoCd",0)
    apintGyotaiCd               = apRequestDataMap.GetInt("hidintGyotaiCd",0)
    apintTenpoCd                = apRequestDataMap.GetInt("hidintTenpoCd",0)
    apblnUriageInfoInputKengen  = apRequestDataMap.GetBool("hidUriageInfoInputKengen")
    apblnCommentInfoInputKengen = apRequestDataMap.GetBool("hidCommentInfoInputKengen")
    apstrCommentCreateDate     	= apRequestDataMap.GetStrNullToDefault("strCommentCheckDate", cfSetDatetime())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)
    apintTenpoKbn               = apRequestDataMap.GetInt("idSelect_Common_TenpoKubun",G_CON_TENPO_KBN_ALL)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintGatsudoFlg             = apRequestDataMap.GetInt("intGatsudoFlg",0)
    apintKessanDay              = apRequestDataMap.GetStr("intKessanDay")
    apstrUpdateDate             = apRequestDataMap.GetStr("hidstrLastUpdateDate")
    '▼コメント情報部関係
    apintCommentInfo_Hoko         = apRequestDataMap.GetInt("intCommentInfo_Hoko",0)
	aplngCommentInfo_NipoKigyoCD  = apRequestDataMap.GetLng("lngCommentInfo_NipoKigyoCD",0)
	apstrCommentInfo_NipoUserId   = apRequestDataMap.GetStr("strCommentInfo_NipoUserId")
	aplngCommentInfo_KaitoKigyoCD = apRequestDataMap.GetLng("lngCommentInfo_KaitoKigyoCD",0)
	apstrCommentInfo_KaitoUserId  = apRequestDataMap.GetStr("strCommentInfo_KaitoUserId")
	apstrCommentInfo_TourokuDate  = apRequestDataMap.GetStr("strCommentInfo_TourokuDate")
	apintJotaiShiborikomi         = apRequestDataMap.GetInt("intJotaiShiborikomi",P_CON_JOTAI_SHIBORIKOMI_ALL)
	apblnNipoInputFlg             = apRequestDataMap.GetBool("hidblnNipoInputFlg")
	apintCommentInfoInsertCnt     = apRequestDataMap.GetInt("hidintCommentInfoInsertCnt",0)
    apintCommentInfoFormerInsertCnt = apintCommentInfoInsertCnt
	'--------------------------------------------------------
    ' 初期値設定
    '--------------------------------------------------------
    apintResultCode              = G_CON_RESULT_CODE_SUCCESSFUL
    apblnCategoryDataFlg         = False

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    If Not asMain_MeisaiSearch() Then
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
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Or apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER Then
       If apintCommentInfoFormerInsertCnt > 0 Then
           apstrCommentCreateDate = cfSetDatetime()
           'コメント情報部：確認押下時、状態絞り込み時
            Call asCreateHtml_CommentInfo_MeisaiSearch_Result()
        Else
            '回答者初期登録時
            Call asCreateHtml_CommentInfo()%>
            <input type="hidden" id="hidKaitoshaSearchCnt"     value="<% cwStr(apintCommentInfoInsertCnt) %>" />
       <%
        End If
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing

Function asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Function asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
	asMain_MeisaiSearch = False
    
    Call csMonitorLog("kensakuLoad_meisai_commentinfo.asp", "asMain_MeisaiSearch:BEGIN")
    
    Select Case apstrSourceId
    Case "SET_KAKUNIN"
    'コメント情報部：確認ボタン押下時
        '--------------------------------------------------------
        ' 他ユーザチェック
        '--------------------------------------------------------
        Select Case afValidate_Exist_CommentJokyoTable(aplngCommentInfo_KaitoKigyoCD, apstrCommentInfo_KaitoUserId,apstrCommentCreateDate)
            Case SQL_NG
                Exit Function
            Case SQL_SUCCESS
                '--------------------------------------------------------
                ' コメント情報部　明細取得取得
                ' ※取得件数：apintCommentInfoInsertCnt、格納配列：apintCommentInfoInsert
                '--------------------------------------------------------
                If Not afGetCommentInfo_Meisai(False) Then
                    Exit Function
                End If
                
                '他ユーザによる更新あり
                apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
                Exit Function
        End Select
        
        '--------------------------------------------------------
        ' 確認状態変更
        '--------------------------------------------------------
        If Not afSetKakuninJotai() Then
            Exit Function
        End If

        '--------------------------------------------------------
        ' コメント情報部　明細取得取得
        ' ※取得件数：apintCommentInfoInsertCnt、格納配列：apintCommentInfoInsert
        '--------------------------------------------------------
        If Not afGetCommentInfo_Meisai(False) Then
            Exit Function
        End If

     Case "CHANGE_SHIBORIKOMI"
     'コメント情報部：絞り込みセレクト変更時
        '--------------------------------------------------------
        ' コメント情報部　明細取得取得
        ' ※取得件数：apintCommentInfoInsertCnt、格納配列：apintCommentInfoInsert
        '--------------------------------------------------------
        If Not afGetCommentInfo_Meisai(False) Then
            Exit Function
        End If
    End Select
    
    Call csMonitorLog("kensakuLoad_meisai_commentinfo.asp", "asMain_MeisaiSearch:END" & vbCrLf)
    
    asMain_MeisaiSearch = True
End Function

Function afSetKakuninJotai()
'************************************************************************
'*  関数名      : Function afSetKakuninJotai
'*  機能概要    : 確認状態変更
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xUpdateTime

    afSetKakuninJotai = False
    xUpdateTime = cfSetDatetime()

    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE A_営業日報_回答ｺﾒﾝﾄ状況F "
    xSql = xSql & "    SET 確認状態 = 1 "
    xSql = xSql & "      , 確認日時 = ? "
    xSql = xSql & "      , 更新ﾕｰｻﾞ企業CD = ? "
    xSql = xSql & "      , ﾕｰｻﾞID = ? "
    xSql = xSql & "      , 更新日付 = ? "
    Call xParameterList.AddVarchar(xUpdateTime, 19)             '確認日時, varchar(19)
    Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)  '更新ﾕｰｻﾞ企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(xUpdateTime, 19)             '更新日付, varchar(19)
    xSql = xSql & "  WHERE 企業CD = ? "
    xSql = xSql & "    AND 店舗CD = ? "
    xSql = xSql & "    AND 売上日 = ? "
    xSql = xSql & "    AND 回答方向 = ? "
    xSql = xSql & "    AND 日報入力者企業CD = ? "
    xSql = xSql & "    AND 日報入力者ﾕｰｻﾞID = ? "
    xSql = xSql & "    AND 回答者企業CD = ? "
    xSql = xSql & "    AND 回答者ﾕｰｻﾞID = ? "
    xSql = xSql & "    AND 登録日時 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                     '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)                     '店舗CD, Numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)                   '売上日, varchar(10)
    Call xParameterList.AddNumeric(apintCommentInfo_Hoko, 1, 0)            '回答方向, Numeric(1)
    Call xParameterList.AddNumeric(aplngCommentInfo_NipoKigyoCD, 8, 0)     '日報入力者企業CD, Numeric(8)
    Call xParameterList.AddVarchar(apstrCommentInfo_NipoUserId, 8)         '日報入力者ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddNumeric(aplngCommentInfo_KaitoKigyoCD, 8, 0)    '回答者企業CD, Numeric(8)
    Call xParameterList.AddVarchar(apstrCommentInfo_KaitoUserId, 8)        '回答者ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrCommentInfo_TourokuDate, 19)       '登録日時, varchar(19)

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afSetKakuninJotai(kensakuLoad_meisai_commentinfo.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afSetKakuninJotai = True

End Function

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult_CommentInfo" value="<% cwStr(apintResultCode) %>" />
<%
End Sub
%>
