<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb40/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai_jisseki.asp
'*  機能概要    : 検索処理時のajax処理(実績項目集計)
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
 Dim xTenpoArray
   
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
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)

    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    apintTenpoIndex             = apRequestDataMap.GetStr("intTenpo")
    apintChikuCd                = apRequestDataMap.GetStr("intChiku")
    apintGyotaiCd               = apRequestDataMap.GetStr("intGyotai")

    apintCommentState           = apRequestDataMap.GetInt("intCommentState", P_CON_COMMENT_ALL)
    
    If apstrSourceId = "" Then
        apintSearchContent          = apRequestDataMap.GetInt("intSearchContent", P_CON_SEARCH_CONTENT_ITIRAN)
        apblnIsShowContent          = apRequestDataMap.GetBool("blnIsShowContent")
        apintChikuSelect            = apRequestDataMap.GetInt("intChikuSelect", P_CON_OUTPUT_CHIKU_SELECT_MEISAI)
        apintGyotaiSelect           = apRequestDataMap.GetInt("intGyotaiSelect", P_CON_OUTPUT_GYOTAI_SELECT_MEISAI)
        apintTaishoKikan            = apRequestDataMap.GetInt("intTaishoKikan", P_CON_TAISHO_KIKAN_RANGE)
        apdateTaishoKikanFrom       = apRequestDataMap.GetStr("dateTaishoKikanFrom")
        apdateTaishoKikanTo         = apRequestDataMap.GetStr("dateTaishoKikanTo")
        apintOutPutKbn              = apRequestDataMap.GetInt("intOutPutKbn", P_CON_OUTPUT_KUBUN_TENPO)

        '出力区分
        Select Case apintOutPutKbn
        Case P_CON_OUTPUT_KUBUN_CHIKU
        '地区別
            apintTenpoIndex             = apRequestDataMap.GetStr("hidAllTenpo")
        Case P_CON_OUTPUT_KUBUN_GYOTAI
        '業態別
            apintTenpoIndex             = apRequestDataMap.GetStr("hidAllTenpo")
        Case P_CON_OUTPUT_KUBUN_TENPO
        '店舗別
            xTenpoArray = Split(apintTenpoIndex, ",")
            '選択無しが含まれる場合
            If xTenpoArray(0) = "0" Then
                If apblnIsTenpo Then
                    '店舗起動の場合は、閲覧店舗のみ
                    apintTenpoIndex             = apRequestDataMap.GetStr("hidAllTenpo")
                End If
            End If
        'Case P_CON_OUTPUT_KUBUN_KEI
        '総合計
        End Select
    Else
        apintSearchContent          = apRequestDataMap.GetInt("hidSearchContent", P_CON_SEARCH_CONTENT_ITIRAN)
        apblnIsShowContent          = apRequestDataMap.GetBool("hidIsShowContent")
        apintChikuSelect            = apRequestDataMap.GetInt("hidChikuSelect", P_CON_OUTPUT_CHIKU_SELECT_MEISAI)
        apintGyotaiSelect           = apRequestDataMap.GetInt("hidGyotaiSelect", P_CON_OUTPUT_GYOTAI_SELECT_MEISAI)
        apintTaishoKikan            = apRequestDataMap.GetInt("hidTaishoKikan", P_CON_TAISHO_KIKAN_RANGE)
        apdateTaishoKikanFrom       = apRequestDataMap.GetStr("hidTaishoKikanFrom")
        apdateTaishoKikanTo         = apRequestDataMap.GetStr("hidTaishoKikanTo")
        apintOutPutKbn              = apRequestDataMap.GetInt("hidOutPutKbn", P_CON_OUTPUT_KUBUN_TENPO)
    End If
    
    aplngSelKey                 = apRequestDataMap.GetCur("lngSelKey_jisseki", 0)
    apintCurrentPage            = apRequestDataMap.GetInt("hidCurrentPage", 0)
    'apintAllTenpo               = apRequestDataMap.GetStr("hidAllTenpo")
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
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
    
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    
    '--------------------------------------------------------
    ' ワークテーブルのデータ削除・データ作成
    '--------------------------------------------------------
    If apstrSourceId = "" Then
        ' ワークテーブル内のデータ事前削除
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '実績項目の登録
        If Not afInsertWork_Item() Then
            Exit Sub
        End If

        If Not apblnIsShowContent Then
            ' 検索結果を全てワークテーブルに登録
            If Not afInsertWork_MeisaiSearch() Then
                Exit Sub
            End If
        End If
    End If

    '--------------------------------------------------------
    ' 件数取得
    '--------------------------------------------------------
    If Not afGetDataCount() Then
        Exit Sub
    End If

    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 地区/業態/店舗リストを取得(出力区分 = 総合計 以外)
    '--------------------------------------------------------
    If apintOutPutKbn <> P_CON_OUTPUT_KUBUN_KEI Then
        If Not afGetKeyList() Then
            Exit Sub
        End If
        If apstrSourceId = "" Then
            aplngSelKey = aparrKeyRecordTbl(0, 0)
        End If
    End If
  
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not apblnIsShowContent Then
        ' 売上日リストを取得
        If Not afGetUriageList() Then
            Exit Sub
        End If
        If Not afGetWorkDataList() Then
            Exit Sub
        End If
    Else
        '集計値のみ
        If Not afGetWorkDataList_Sum() Then
            Exit Sub
        End If
    End If

    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If

    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除(WTA_営業日報_実績項目集計)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WTA_営業日報_実績項目集計] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDeleteWork_MeisaiSearch = True
    
End Function

Function afInsertWork_Item()
'************************************************************************
'*  関数名      : Function afInsertWork_Item()
'*  機能概要    : 実績項目の登録(WTA_営業日報_実績項目集計)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
    Dim xArrayTenpoSelect
    Dim xArrayGyotaiSelect
    Dim xArrayChikuSelect
    
    afInsertWork_Item = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WTA_営業日報_実績項目集計] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[KeyCD]"
    xSql = xSql & ",[Key名称]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[自由設定項目ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[項目名称]"
    xSql = xSql & ",[表示名称]"
    xSql = xSql & ",[単位名称]"
    xSql = xSql & ",[数量]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ") "

    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [ｻｰﾊﾞｰ名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)
    
    xSql = xSql & ",[A_営業日報_明細F].[企業CD]"

    Select Case apintOutPutKbn
    Case P_CON_OUTPUT_KUBUN_CHIKU
    '地区別
        If apintChikuSelect = P_CON_OUTPUT_CHIKU_SELECT_KEI Then
            xSql = xSql & ",[M_店舗].[地区CD] AS [KeyCD]"
            xSql = xSql & ",[M_地区].[地区名称] AS [Key名称]"
        Else
            xSql = xSql & ",[M_店舗].[店舗CD] AS [KeyCD]"
            xSql = xSql & ",[M_店舗].[店舗名称] AS [Key名称]"
        End If
    Case P_CON_OUTPUT_KUBUN_GYOTAI
    '業態別
        If apintGyotaiSelect = P_CON_OUTPUT_GYOTAI_SELECT_KEI Then
            xSql = xSql & ",[M_店舗].[業態CD] AS [KeyCD]"
            xSql = xSql & ",[M_業態].[業態名称] AS [Key名称]"
        Else
            xSql = xSql & ",[M_店舗].[店舗CD] AS [KeyCD]"
            xSql = xSql & ",[M_店舗].[店舗名称] AS [Key名称]"
        End If
    Case P_CON_OUTPUT_KUBUN_TENPO
    '店舗別
        xSql = xSql & ",[M_店舗].[店舗CD] AS [KeyCD]"
        xSql = xSql & ",[M_店舗].[店舗名称] AS [Key名称]"
    Case P_CON_OUTPUT_KUBUN_KEI
    '総合計
        xSql = xSql & ",99999 AS [KeyCD]"
        xSql = xSql & ",'' AS [Key名称]"
    End Select

    xSql = xSql & ",'9999/99/99'"
    xSql = xSql & ",[A_営業日報_明細F].[自由設定項目ﾌﾗｸﾞ]"
    xSql = xSql & ",[A_営業日報_明細F].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & ",[A_営業日報_明細F].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[A_営業日報_明細F].[ﾒﾆｭｰCD]"
    xSql = xSql & ",ISNULL([A_営業日報_明細F].[項目名称], '')"
    xSql = xSql & ", CASE"
	xSql = xSql & "    WHEN [A_営業日報_明細F].ﾒﾆｭｰｸﾞﾙｰﾌﾟCD <> 0 THEN ISNULL ( MAX ( A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 ), '' )"
    xSql = xSql & "    WHEN [A_営業日報_明細F].ﾒﾆｭｰ部門CD <> 0 THEN ISNULL ( MAX ( A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 ), '' )"
    xSql = xSql & "    WHEN [A_営業日報_明細F].ﾒﾆｭｰCD <> '' THEN ISNULL ( MAX ( A_日別ﾒﾆｭｰF.ﾒﾆｭｰ名称 ), '' )"
    xSql = xSql & "    ELSE ISNULL ( [A_営業日報_明細F].[項目名称], '' )"
    xSql = xSql & "  END"
    xSql = xSql & "	AS 表示名称"
    xSql = xSql & ",MAX([A_営業日報_明細F].[単位名称])"
    xSql = xSql & ",MAX([数量の合計].[数量]) AS 数量"
    xSql = xSql & ",[数量の合計].[表示順]"
    xSql = xSql & " FROM"
    xSql = xSql & "   [A_営業日報_明細F] WITH(NOLOCK) "

    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   [A_日別ﾒﾆｭｰF] WITH(NOLOCK) "
    xSql = xSql & " ON"
    xSql = xSql & "      [A_営業日報_明細F].[企業CD] = [A_日別ﾒﾆｭｰF].[企業CD]"
    xSql = xSql & "  AND [A_営業日報_明細F].[店舗CD] = [A_日別ﾒﾆｭｰF].[店舗CD]"
    xSql = xSql & "  AND [A_営業日報_明細F].[売上日] = [A_日別ﾒﾆｭｰF].[売上日]"
    xSql = xSql & "  AND [A_営業日報_明細F].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] ="
    xSql = xSql & "      CASE"
    xSql = xSql & "        WHEN [A_営業日報_明細F].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = 0 THEN 0"
    xSql = xSql & "        ELSE [A_日別ﾒﾆｭｰF].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "      END"
    xSql = xSql & "  AND [A_営業日報_明細F].[ﾒﾆｭｰ部門CD] ="
    xSql = xSql & "      CASE"
    xSql = xSql & "        WHEN [A_営業日報_明細F].[ﾒﾆｭｰ部門CD] = 0 THEN 0"
    xSql = xSql & "        ELSE [A_日別ﾒﾆｭｰF].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "      END"

    xSql = xSql & "  AND [A_営業日報_明細F].[ﾒﾆｭｰCD] ="
    xSql = xSql & "      CASE"
    xSql = xSql & "        WHEN [A_営業日報_明細F].[ﾒﾆｭｰCD] = '' THEN ''"
    xSql = xSql & "        ELSE [A_日別ﾒﾆｭｰF].[ﾒﾆｭｰCD]"
    xSql = xSql & "      END"

    xSql = xSql & " LEFT JOIN"
    xSql = xSql & "   [M_店舗] WITH(NOLOCK) "
    xSql = xSql & " ON"
    xSql = xSql & "      [A_営業日報_明細F].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & "  AND [A_営業日報_明細F].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " INNER JOIN ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", "0", xParameterList)
	xSql = xSql & " ) AS [WK_店舗]"
    xSql = xSql & " ON"
    xSql = xSql & "      [WK_店舗].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & "  AND [WK_店舗].[店舗CD] = [M_店舗].[店舗CD]"

    Select Case apintOutPutKbn
    Case P_CON_OUTPUT_KUBUN_CHIKU
    '地区別
        xSql = xSql & " LEFT JOIN"
        xSql = xSql & "  [M_地区] WITH(NOLOCK) "
        xSql = xSql & " ON"
        xSql = xSql & "      [M_店舗].[企業CD] = [M_地区].[企業CD]"
        xSql = xSql & "  AND [M_店舗].[地区CD] = [M_地区].[地区CD]"
    Case P_CON_OUTPUT_KUBUN_GYOTAI
    '業態別
        xSql = xSql & " LEFT JOIN"
        xSql = xSql & "  [M_業態] WITH(NOLOCK) "
        xSql = xSql & " ON"
        xSql = xSql & "      [M_店舗].[企業CD] = [M_業態].[企業CD]"
        xSql = xSql & "  AND [M_店舗].[業態CD] = [M_業態].[業態CD]"
    Case P_CON_OUTPUT_KUBUN_TENPO
    '店舗別
    End Select

    xSql = xSql & " LEFT JOIN"
    '--数量作成
    xSql = xSql & afCreateSql_Suryo(True, xParameterList)
    xSql = xSql & "   [数量の合計]"
    xSql = xSql & " ON"
    xSql = xSql & "      [数量の合計].[企業CD]       = [A_営業日報_明細F].[企業CD]"

    Select Case apintOutPutKbn
    Case P_CON_OUTPUT_KUBUN_CHIKU
    '地区別
        If apintChikuSelect = P_CON_OUTPUT_CHIKU_SELECT_KEI Then
            xSql = xSql & "  AND [数量の合計].[KeyCD] = [M_店舗].[地区CD]"
        Else
            xSql = xSql & "  AND [数量の合計].[KeyCD] = [M_店舗].[店舗CD]"
        End If
    Case P_CON_OUTPUT_KUBUN_GYOTAI
    '業態別
        If apintGyotaiSelect = P_CON_OUTPUT_GYOTAI_SELECT_KEI Then
            xSql = xSql & "  AND [数量の合計].[KeyCD] = [M_店舗].[業態CD]"
        Else
            xSql = xSql & "  AND [数量の合計].[KeyCD] = [M_店舗].[店舗CD]"
        End If
    Case P_CON_OUTPUT_KUBUN_TENPO
    '店舗別
        xSql = xSql & "  AND [数量の合計].[KeyCD] = [M_店舗].[店舗CD]"
    Case P_CON_OUTPUT_KUBUN_KEI
    '総合計
    End Select

    xSql = xSql & "  AND [数量の合計].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = [A_営業日報_明細F].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "  AND [数量の合計].[ﾒﾆｭｰ部門CD]   = [A_営業日報_明細F].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "  AND [数量の合計].[ﾒﾆｭｰCD]       = [A_営業日報_明細F].[ﾒﾆｭｰCD]"
    xSql = xSql & "  AND [数量の合計].[項目名称]     = ISNULL ( [A_営業日報_明細F].[項目名称], '' )"
    xSql = xSql & "  AND [数量の合計].[単位名称]     = ISNULL ( [A_営業日報_明細F].[単位名称], '' )"

    xSql = xSql & " WHERE "

    '対象期間
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " [A_営業日報_明細F].[売上日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " [A_営業日報_明細F].[売上日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If

    '出力区分
    Select Case apintOutPutKbn
    Case P_CON_OUTPUT_KUBUN_CHIKU
    '地区別
        xArrayChikuSelect =  Split(apintChikuCd, ",")
        If xArrayChikuSelect(0) <> "0" Then
            xSql = xSql & afGetWheretStr(apintChikuCd, "[M_店舗].[企業CD]", "[M_店舗].[地区CD]")
		End If
        If apblnIsTenpo Then
	        xSql = xSql & " AND [WK_店舗].[表示順] IN (" & apintTenpoIndex & ")"
	    End If
    Case P_CON_OUTPUT_KUBUN_GYOTAI
    '業態別
        xArrayGyotaiSelect = Split(apintGyotaiCd, ",")
        If xArrayGyotaiSelect(0) <> "0" Then
            xSql = xSql & afGetWheretStr(apintGyotaiCd, "[M_店舗].[企業CD]", "[M_店舗].[業態CD]")
		End If
        If apblnIsTenpo Then
	        xSql = xSql & " AND [WK_店舗].[表示順] IN (" & apintTenpoIndex & ")"
	    End If
    Case P_CON_OUTPUT_KUBUN_TENPO
    '店舗別
        xArrayTenpoSelect = Split(apintTenpoIndex, ",")
        If apblnIsTenpo Then
            xSql = xSql & " AND [WK_店舗].[表示順] IN (" & apintTenpoIndex & ")"
        Else
            If xArrayTenpoSelect(0) <> "0" Then
                xSql = xSql & afGetWheretStr(apintTenpoIndex, "", "[WK_店舗].[表示順]")
            End If
        End If
    'Case P_CON_OUTPUT_KUBUN_KEI
    '総合計
    End Select

    xSql = xSql & " GROUP BY "
    xSql = xSql & "          [A_営業日報_明細F].[企業CD]"
    Select Case apintOutPutKbn
    Case P_CON_OUTPUT_KUBUN_CHIKU
    '地区別
        If apintChikuSelect = P_CON_OUTPUT_CHIKU_SELECT_KEI Then
            xSql = xSql & ",[M_店舗].[地区CD]"
            xSql = xSql & ",[M_地区].[地区名称]"
        Else
            xSql = xSql & ",[M_店舗].[店舗CD]"
            xSql = xSql & ",[M_店舗].[店舗名称]"
        End If
    Case P_CON_OUTPUT_KUBUN_GYOTAI
    '業態別
        If apintGyotaiSelect = P_CON_OUTPUT_GYOTAI_SELECT_KEI Then
            xSql = xSql & ",[M_店舗].[業態CD]"
            xSql = xSql & ",[M_業態].[業態名称]"
        Else
            xSql = xSql & ",[M_店舗].[店舗CD]"
            xSql = xSql & ",[M_店舗].[店舗名称]"
        End If
    Case P_CON_OUTPUT_KUBUN_TENPO
    '店舗別
        xSql = xSql & ",[M_店舗].[店舗CD]"
        xSql = xSql & ",[M_店舗].[店舗名称]"
    End Select
    xSql = xSql & "         ,[A_営業日報_明細F].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "         ,[A_営業日報_明細F].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "         ,[A_営業日報_明細F].[ﾒﾆｭｰCD]"
    xSql = xSql & "         ,[A_営業日報_明細F].[項目名称]"
    xSql = xSql & "         ,[A_営業日報_明細F].[単位名称]"
    xSql = xSql & "         ,[A_営業日報_明細F].[自由設定項目ﾌﾗｸﾞ]"
    xSql = xSql & "         ,[数量の合計].[表示順]"

    xSql = xSql & " HAVING "
    xSql = xSql & "        CASE"
    xSql = xSql & "	         WHEN [A_営業日報_明細F].ﾒﾆｭｰｸﾞﾙｰﾌﾟCD <> 0 THEN SUM ( A_日別ﾒﾆｭｰF.[数量] )"
    xSql = xSql & "	         WHEN [A_営業日報_明細F].ﾒﾆｭｰ部門CD <> 0 THEN SUM ( A_日別ﾒﾆｭｰF.[数量] )"
    xSql = xSql & "	         WHEN [A_営業日報_明細F].ﾒﾆｭｰCD <> '' THEN SUM ( A_日別ﾒﾆｭｰF.[数量] )"
    xSql = xSql & "	         ELSE SUM ( [A_営業日報_明細F].[数量] )"
    xSql = xSql & "	       END"
    xSql = xSql & "	 IS NOT NULL"
   
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_Item(kensakuLoad_meisai_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Else
        If xRcdCount = 0 Then
            'データ無し
            apintResultCode = G_CON_RESULT_CODE_NO_DATA
            Set xParameterList = Nothing
            Exit Function
        End If
    End If
    
    Set xParameterList = Nothing
    
    afInsertWork_Item = True
    
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録(WTA_営業日報_実績項目集計)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WTA_営業日報_実績項目集計] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[KeyCD]"
    xSql = xSql & ",[Key名称]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[自由設定項目ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[項目名称]"
    xSql = xSql & ",[表示名称]"
    xSql = xSql & ",[単位名称]"
    xSql = xSql & ",[数量]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ") "

    xSql = xSql & "SELECT"
    xSql = xSql & " [WTA_営業日報_実績項目集計].[SESSIONID]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[作成日時]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[企業CD]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[KeyCD]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[Key名称]"
    xSql = xSql & ",[Z_年月日].[年月日]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[自由設定項目ﾌﾗｸﾞ]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[項目名称]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[表示名称]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[単位名称]"
    xSql = xSql & ",日別明細.数量"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[表示順]"
    xSql = xSql & " FROM"
    xSql = xSql & "   [WTA_営業日報_実績項目集計] WITH(NOLOCK) "

    xSql = xSql & " CROSS JOIN"
    xSql = xSql & "   [Z_年月日] WITH(NOLOCK) "
    
    xSql = xSql & " LEFT JOIN"
    '--数量作成
    xSql = xSql & afCreateSql_Suryo(False, xParameterList)
    xSql = xSql & "   [日別明細]"
    xSql = xSql & " ON"
    xSql = xSql & "      [日別明細].[売上日]       = [Z_年月日].[年月日]"
    xSql = xSql & "  AND [日別明細].[企業CD]       = [WTA_営業日報_実績項目集計].[企業CD]"
    xSql = xSql & "  AND [日別明細].[KeyCD]        = [WTA_営業日報_実績項目集計].[KeyCD]"
    xSql = xSql & "  AND [日別明細].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = [WTA_営業日報_実績項目集計].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "  AND [日別明細].[ﾒﾆｭｰ部門CD]   = [WTA_営業日報_実績項目集計].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "  AND [日別明細].[ﾒﾆｭｰCD]       = [WTA_営業日報_実績項目集計].[ﾒﾆｭｰCD]"
    xSql = xSql & "  AND [日別明細].[項目名称]     = [WTA_営業日報_実績項目集計].[項目名称]"
    xSql = xSql & "  AND [日別明細].[単位名称]     = [WTA_営業日報_実績項目集計].[単位名称]"

    xSql = xSql & " WHERE "

    '対象期間
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xSql = xSql & " [Z_年月日].[年月日] = ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " [Z_年月日].[年月日] BETWEEN ? AND ?"
        Call xParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If
   
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & " AND [WTA_営業日報_実績項目集計].[売上日] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)
    Call xParameterList.AddVarchar("9999/99/99", 10)                '売上日, varchar(10)

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(kensakuLoad_meisai_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsertWork_MeisaiSearch = True
    
End Function

Function afGetDataCount()
'************************************************************************
'*  関数名      : Function afGetDataCount
'*  機能概要    : データ件数を取得(WTA_営業日報_状況一覧)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp

    afGetDataCount = False

    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WTA_営業日報_実績項目集計] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetDataCount(kensakuLoad_meisai_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        aplngDataCount = 0
    Case Else
        'SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
    End Select
    Set xParameterList = Nothing
    
    afGetDataCount = True

End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得(WTA_営業日報_実績項目集計)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xIdx
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [WTA_営業日報_実績項目集計].[表示名称]"      '0
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[単位名称]"      '1
    xSql = xSql & ",[数量の合計].[数量] AS [数量の合計]"         '2
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[数量]"          '3
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[表示順]"        '4
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[売上日]"        '5
    xSql = xSql & " FROM [WTA_営業日報_実績項目集計] WITH(NOLOCK)"
    
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "   ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "     [SESSIONID] "
    xSql = xSql & "    ,[作成日時] "
    xSql = xSql & "    ,[ｻｰﾊﾞｰ名] "
    xSql = xSql & "    ,[企業CD] "
    xSql = xSql & "    ,[KeyCD] "
    xSql = xSql & "    ,[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] "
    xSql = xSql & "    ,[ﾒﾆｭｰ部門CD] "
    xSql = xSql & "    ,[ﾒﾆｭｰCD] "
    xSql = xSql & "    ,[項目名称] "
    xSql = xSql & "    ,[単位名称] "
    xSql = xSql & "    ,[数量] "
    xSql = xSql & "      FROM [WTA_営業日報_実績項目集計] WITH(NOLOCK) "
    xSql = xSql & "     WHERE [売上日] = ?"
    Call xParameterList.AddVarchar("9999/99/99", 10)                '売上日, varchar(10)
    xSql = xSql & "   ) [数量の合計] "

    xSql = xSql & " ON "
    xSql = xSql & "      [WTA_営業日報_実績項目集計].[SESSIONID]    = [数量の合計].[SESSIONID]"
    xSql = xSql & "  AND [WTA_営業日報_実績項目集計].[作成日時]     = [数量の合計].[作成日時]"
    xSql = xSql & "  AND [WTA_営業日報_実績項目集計].[ｻｰﾊﾞｰ名]      = [数量の合計].[ｻｰﾊﾞｰ名]"
    xSql = xSql & "  AND [WTA_営業日報_実績項目集計].[KeyCD]        = [数量の合計].[KeyCD]"
    xSql = xSql & "  AND [WTA_営業日報_実績項目集計].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = [数量の合計].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "  AND [WTA_営業日報_実績項目集計].[ﾒﾆｭｰ部門CD]   = [数量の合計].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "  AND [WTA_営業日報_実績項目集計].[ﾒﾆｭｰCD]       = [数量の合計].[ﾒﾆｭｰCD]"
    xSql = xSql & "  AND [WTA_営業日報_実績項目集計].[項目名称]     = [数量の合計].[項目名称]"
    xSql = xSql & "  AND [WTA_営業日報_実績項目集計].[単位名称]     = [数量の合計].[単位名称]"
    
    xSql = xSql & " WHERE [WTA_営業日報_実績項目集計].[SESSIONID] = ?"
    xSql = xSql & "   AND [WTA_営業日報_実績項目集計].[作成日時] = ?"
    xSql = xSql & "   AND [WTA_営業日報_実績項目集計].[ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & "   AND [WTA_営業日報_実績項目集計].[売上日] <> ?"      '合計値ではない
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)
    Call xParameterList.AddVarchar("9999/99/99", 10)                '売上日, varchar(10)

    If apintOutPutKbn <> P_CON_OUTPUT_KUBUN_KEI Then
		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,[WTA_営業日報_実績項目集計].[企業CD]),8)+RIGHT('0000' + CONVERT(VARCHAR,[WTA_営業日報_実績項目集計].[KeyCD]),4)) = " & aplngSelKey & " "
    End If

    xSql = xSql & " ORDER BY"
    xSql = xSql & " [WTA_営業日報_実績項目集計].[表示順]"
    xSql = xSql & ",CONVERT(int, CASE WHEN [WTA_営業日報_実績項目集計].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = 0 THEN 10000"
    xSql = xSql & "                   ELSE [WTA_営業日報_実績項目集計].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "              END"
    xSql = xSql & "        )"
    xSql = xSql & ",CONVERT(int, CASE WHEN [WTA_営業日報_実績項目集計].[ﾒﾆｭｰ部門CD] = 0 THEN 10000"
    xSql = xSql & "                   ELSE [WTA_営業日報_実績項目集計].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "              END"
    xSql = xSql & "        )"
    xSql = xSql & ",CASE WHEN [WTA_営業日報_実績項目集計].[ﾒﾆｭｰCD] = '' THEN 'ZZZZZZZZZZZZZZZZZZZZ'"
    xSql = xSql & "      ELSE [WTA_営業日報_実績項目集計].[ﾒﾆｭｰCD]"
    xSql = xSql & "      END"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[表示名称]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[単位名称]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[売上日]"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(kensakuLoad_meisai_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_DATA_NONE,SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function

Function afGetWorkDataList_Sum()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_Sum
'*  機能概要    : 明細表示用データを取得(WTA_営業日報_実績項目集計)
'*  　　　　    : 検索条件「表示内容」で「集計値のみ」選択時
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xIdx
    
    afGetWorkDataList_Sum = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [表示名称]"                                             '0
    xSql = xSql & ",[単位名称]"                                             '1
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[数量]"                     '2
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[数量] AS [数量の合計]"     '3
    xSql = xSql & ",[表示順]"                                               '4
    xSql = xSql & ",[売上日]"                                               '5
    xSql = xSql & " FROM [WTA_営業日報_実績項目集計] WITH(NOLOCK)"
    
    xSql = xSql & " WHERE [WTA_営業日報_実績項目集計].[SESSIONID] = ?"
    xSql = xSql & "   AND [WTA_営業日報_実績項目集計].[作成日時] = ?"
    xSql = xSql & "   AND [WTA_営業日報_実績項目集計].[ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)

    If apintOutPutKbn <> P_CON_OUTPUT_KUBUN_KEI Then
		xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,[WTA_営業日報_実績項目集計].[企業CD]),8)+RIGHT('0000' + CONVERT(VARCHAR,[WTA_営業日報_実績項目集計].[KeyCD]),4)) = " & aplngSelKey & " "
    End If

    xSql = xSql & " ORDER BY"
    xSql = xSql & " [WTA_営業日報_実績項目集計].[表示順]"
    xSql = xSql & ",CONVERT(int, CASE WHEN [WTA_営業日報_実績項目集計].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = 0 THEN 10000"
    xSql = xSql & "                   ELSE [WTA_営業日報_実績項目集計].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "              END"
    xSql = xSql & "        )"
    xSql = xSql & ",CONVERT(int, CASE WHEN [WTA_営業日報_実績項目集計].[ﾒﾆｭｰ部門CD] = 0 THEN 10000"
    xSql = xSql & "                   ELSE [WTA_営業日報_実績項目集計].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "              END"
    xSql = xSql & "        )"
    xSql = xSql & ",CASE WHEN [WTA_営業日報_実績項目集計].[ﾒﾆｭｰCD] = '' THEN 'ZZZZZZZZZZZZZZZZZZZZ'"
    xSql = xSql & "      ELSE [WTA_営業日報_実績項目集計].[ﾒﾆｭｰCD]"
    xSql = xSql & "      END"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[表示名称]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[単位名称]"
    xSql = xSql & ",[WTA_営業日報_実績項目集計].[売上日]"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList_Sum(kensakuLoad_meisai_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_DATA_NONE,SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList_Sum = True
    
End Function

Function afGetUriageList()
'************************************************************************
'*  関数名      : Function afGetUriageList()
'*  機能概要    : 売上日のリストを作成する(明細画面用)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx

    afGetUriageList = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [売上日]"

    '曜日文字色スタイル用クラス名を取得
	xSql = xSql & " , CASE WHEN [M_祝祭日].[年月日] IS NOT NULL "
	xSql = xSql & "        THEN 'colorHoliday' "
	xSql = xSql & "        ELSE 'colorWeekDay' + CONVERT(varchar, DATEPART(weekday, [WTA_営業日報_実績項目集計].[売上日])) "
	xSql = xSql & "    END AS [曜日文字色スタイル] "

    xSql = xSql & " FROM [WTA_営業日報_実績項目集計] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_祝祭日]"
    xSql = xSql & "        ON [M_祝祭日].[年月日] = [WTA_営業日報_実績項目集計].[売上日]"
    xSql = xSql & " WHERE [WTA_営業日報_実績項目集計].[SESSIONID] = ?"
    xSql = xSql & "   AND [WTA_営業日報_実績項目集計].[作成日時] = ?"
    xSql = xSql & "   AND [WTA_営業日報_実績項目集計].[ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & "   AND [WTA_営業日報_実績項目集計].[売上日] <> ?"    '合計値ではない
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)
    Call xParameterList.AddVarchar("9999/99/99", 10)                '売上日, varchar(10)

    If apintOutPutKbn <> P_CON_OUTPUT_KUBUN_KEI Then
	    xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,[WTA_営業日報_実績項目集計].[企業CD]),8)+"
	    xSql = xSql & "             RIGHT('0000' + CONVERT(VARCHAR,[WTA_営業日報_実績項目集計].[KeyCD]),4)) = " & aplngSelKey
    End If

    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WTA_営業日報_実績項目集計].[売上日]"
    xSql = xSql & ",[M_祝祭日].[年月日]"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngUriageRecordCnt, aparrUriageRecordTbl, "afGetUriageList(kensakuLoad_meisai_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_DATA_NONE,SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing

    afGetUriageList = True

End Function


Function afGetKeyList()
'************************************************************************
'*  関数名      : Function afGetKeyList()
'*  機能概要    : 地区/業態/店舗リストを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx

    afGetKeyList = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & " CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,[WTA_営業日報_実績項目集計].[企業CD]),8)+"
	xSql = xSql & "         RIGHT('0000' + CONVERT(VARCHAR,[WTA_営業日報_実績項目集計].[KeyCD]),4)) "
    xSql = xSql & ",[Key名称]"
    xSql = xSql & " FROM [WTA_営業日報_実績項目集計] WITH(NOLOCK)"

    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ?"
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'ｻｰﾊﾞｰ名, varchar(20)

    xSql = xSql & " GROUP BY"
    xSql = xSql & "   [企業CD]"
    xSql = xSql & "  ,[KeyCD]"
    xSql = xSql & "  ,[Key名称]"
    
    xSql = xSql & " ORDER BY"
    xSql = xSql & "   CASE WHEN [企業CD] = " & aplngLogonKigyoCd & " THEN  0 ELSE [企業CD] END"
    xSql = xSql & "  ,[KeyCD]"


    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngKeyRecordCnt, aparrKeyRecordTbl, "afGetKeyList(kensakuLoad_meisai_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_DATA_NONE,SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    Set xParameterList = Nothing

    afGetKeyList = True

End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xIdx
    Dim xUriageDate
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    
    If apintCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If aplngKeyRecordCnt > 1 And apintCurrentPage < aplngKeyRecordCnt Then
        xVisibleBtnNext = "visible"
    End If

%>
<div id="divResult_MeisaiSearch" style="width: 2000px;">
<% If xVisibleBtnPrev = "visible" Or xVisibleBtnNext = "visible" Then %>
</br>
<table id="tblPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_PREV_DATA) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
</tr>
</table>
<% End If %>

</br>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="width:700px">
        <table>
        <colgroup>
            <col width="65px">
            <col width="*">
            <col width="300px">
            <col width="50px">
            <col width="*">
            <col width="150px">
        </colgroup>
        <tr>
            <td>対象期間</td>
            <td>：</td>
            <td>
                <% If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then %>
                    <%= cfFormatDateNengappi(apdateTaishoKikanFrom) & "(" & Left(WeekdayName(WeekDay(apdateTaishoKikanFrom, 1)),1) & ")" %>
                <% Else %>
                    <%= cfFormatDateNengappi(apdateTaishoKikanFrom) & "(" & Left(WeekdayName(WeekDay(apdateTaishoKikanFrom, 1)),1) & ")" %>
                    ～
                    <%= cfFormatDateNengappi(apdateTaishoKikanTo) & "(" & Left(WeekdayName(WeekDay(apdateTaishoKikanTo, 1)),1) & ")" %>
                <% End If %>
            </td>
            <%
            '総合計のとき以外表示する
            If apintOutPutKbn <> P_CON_OUTPUT_KUBUN_KEI Then
            %>
                <td>
                <%
                '出力区分
                Select Case apintOutPutKbn
                Case P_CON_OUTPUT_KUBUN_CHIKU
                    '地区別
                    If apintChikuSelect = P_CON_OUTPUT_CHIKU_SELECT_KEI Then
                    %>
                        地区名
                    <%
                    Else
                    %>
                        店舗名
                    <%
                    End If
                    %>
                <%
                Case P_CON_OUTPUT_KUBUN_GYOTAI
                    '業態別
                    If apintGyotaiSelect = P_CON_OUTPUT_GYOTAI_SELECT_KEI Then
                    %>
                        業態名
                    <%
                    Else
                    %>
                        店舗名
                    <%
                    End If
                    %>
                <%
                Case P_CON_OUTPUT_KUBUN_TENPO
                    '業態別
                %>
                    店舗名
                <%
                End Select
                %>
                </td>
                <td>：</td>
                <td>
                    <select id="lngSelKey_jisseki" class="sel_MeisaiTenpo" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
                        <% Call csMakeTblList(aparrKeyRecordTbl, aplngKeyRecordCnt, 0, 1, aplngSelKey) %>
                    </select>
                </td>
            <%
            Else
            %>
                <input type="hidden" id="lngSelKey_jisseki" />
            <%
            End If
            %>
        </tr>
        </table>
    </div>
</div>
</br>
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xIdx
    
%>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If aplngRecordCnt > 0 Then
    aplngIdx_Meisai = 0
    Do Until aplngIdx_Meisai > aplngRecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(aplngIdx_Meisai)
    Loop
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="hidSearchContent"      value="<% cwStr(apintSearchContent) %>" />
<input type="hidden" id="hidIsShowContent"      value="<% cwStr(cfIIf(apblnIsShowContent, "1", "0")) %>" />
<input type="hidden" id="hidChikuSelect"        value="<% cwStr(apintChikuSelect) %>" />
<input type="hidden" id="hidGyotaiSelect"       value="<% cwStr(apintGyotaiSelect) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidTaishoKikan"        value="<% cwStr(apintTaishoKikan) %>" />
<input type="hidden" id="hidTaishoKikanFrom"    value="<% cwStr(apdateTaishoKikanFrom) %>" />
<input type="hidden" id="hidTaishoKikanTo"      value="<% cwStr(apdateTaishoKikanTo) %>" />
<input type="hidden" id="hidOutPutKbn"          value="<% cwStr(apintOutPutKbn) %>" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xIdx

%>
<colgroup>
    <col width="260px"><%'実績項目%>
    <col width="60px"><%'単位%>
    <col width="60px"><%'合計%>
    <%
    '「集計値のみ」がチェックされていた場合、表示しない
    If Not apblnIsShowContent Then
        For xIdx = 0 To aplngUriageRecordCnt - 1
        %>
            <col width="40px"><%'日付%>
        <%
        Next
    End If
    %>
</colgroup>
<tr>
    <td class="cell_header cell_center" nowrap>項目名</td>
    <td class="cell_header cell_center" nowrap>単位</td>
    <td class="cell_header cell_center" nowrap>合計</td>
    <%
    '「集計値のみ」がチェックされていた場合、表示しない
    If Not apblnIsShowContent Then
        For xIdx = 0 To aplngUriageRecordCnt - 1
        %>
            <td class="cell_header cell_center" nowrap>
                <span><% = Right("0" & DatePart("m",aparrUriageRecordTbl(0, xIdx)), 2) & "/" & Right("0" & DatePart("d",aparrUriageRecordTbl(0, xIdx)), 2) %></span></br>(<span class="<% = aparrUriageRecordTbl(1, xIdx) %>"><% = Left(WeekdayName(WeekDay(aparrUriageRecordTbl(0, xIdx), 1)),1) %></span>)
            </td>
        <%
        Next
    End If
    %>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xIdxUriage
    Dim xIdxRecordCnt
    Dim xDispFlg

    Dim xOrderDisplay_Wk        '表示順
    Dim xUriageDate_Wk          '売上日

    Const IDX_ITEM_NAME                   = 0
    Const IDX_UNIT_NAME                   = 1
    Const IDX_GOKEI                       = 2
    Const IDX_SURYO                       = 3
    Const IDX_ORDER_DISPLAY               = 4
    Const IDX_URIAGE_DATE                 = 5

%>
<tr>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(aparrRecordTbl(IDX_ITEM_NAME, aplngIdx_Meisai)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(aparrRecordTbl(IDX_UNIT_NAME, aplngIdx_Meisai)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(cfCommaEditing(cfNullToDefault(aparrRecordTbl(IDX_GOKEI, aplngIdx_Meisai),"0"), 0)) %>
    </td>
    <%

    '「集計値のみ」がチェックされていた場合、表示しない
    If Not apblnIsShowContent Then
        '-------売上日のループ---------
        For xIdxUriage = 0 To aplngUriageRecordCnt - 1
        %>
            <td class="cell_field cell_right" nowrap>
                <% cwStr(cfCommaEditing(cfNullToDefault(aparrRecordTbl(IDX_SURYO, aplngIdx_Meisai),""), 0)) %>
            </td>
        <%
            aplngIdx_Meisai = aplngIdx_Meisai + 1
        Next
        '-------売上日のループ---------
    Else
        aplngIdx_Meisai = aplngIdx_Meisai + 1
    End If
    %>

</tr>
<%
End Sub

Function afGetWheretStr(ByVal vSelectCd, ByVal vKigyoCd, ByVal vItemCd)
'************************************************************************
'*  関数名      : Function afGetWheretStr() As String
'*  機能概要    : 店舗・地区・業態セレクトボックスの選択値を取得する
'*  引数        : ByVal vSelectCd       : 選択されているCD(IN)
'*  　　        : ByVal vKigyoCd        : 企業CD(IN)
'*  　　        : ByVal vItemCd         : SQL項目名(CD)(IN)
'*  戻り値      : SQL文字列
'*  備考        : 店舗・地区・業態でほぼ同じなため、共通化
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xArraySelect
    Dim xStr
    Dim xIdx

    afGetWheretStr = ""
    xStr = ""

    xArraySelect = Split(vSelectCd, ",")
    xStr = " AND "
    If vKigyoCd <> "" Then
        xStr = xStr & " " & "CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR," & vKigyoCd & "),8)+"
	    xStr = xStr & "RIGHT('0000' + CONVERT(VARCHAR," & vItemCd & "),4))"
	Else
	    xStr = xStr & vItemCd
	End If
    xStr = xStr & " IN ("
    
    For xIdx = 0 To Ubound(xArraySelect)
        If xIdx <> 0 Then
            xStr = xStr & ","
        End If
		xStr = xStr & xArraySelect(xIdx)
    Next 
    xStr = xStr & ")"
    
    afGetWheretStr = xStr

End Function

Function afGetSelectItem(vFlg)
'************************************************************************
'*  関数名      : Function afGetSelectItem() As String
'*  機能概要    : 店舗・地区・業態の値を取得する
'*  引数        : ByVal vFlg       : True:項目指定時、False:Group By指定時(IN)
'*  戻り値      : SQL文字列
'*  備考        : 店舗・地区・業態でほぼ同じなため、共通化
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xStr

    afGetSelectItem = ""
    xStr = ""

    Select Case apintOutPutKbn
    Case P_CON_OUTPUT_KUBUN_CHIKU
    '地区別
        If apintChikuSelect = P_CON_OUTPUT_CHIKU_SELECT_KEI Then
            xStr = ",[M_店舗].[地区CD]"
        Else
            xStr = ",[M_店舗].[店舗CD]"
        End If
    Case P_CON_OUTPUT_KUBUN_GYOTAI
    '業態別
        If apintGyotaiSelect = P_CON_OUTPUT_GYOTAI_SELECT_KEI Then
            xStr = ",[M_店舗].[業態CD]"
        Else
            xStr = ",[M_店舗].[店舗CD]"
        End If
    Case P_CON_OUTPUT_KUBUN_TENPO
    '店舗別
        xStr = ",[M_店舗].[店舗CD]"
    Case P_CON_OUTPUT_KUBUN_KEI
        xStr = ",99999"
    '総合計
    End Select

    If vFlg Then
        xStr = xStr & " AS [KeyCD]"
    Else
        If apintOutPutKbn = P_CON_OUTPUT_KUBUN_KEI Then
            xStr = ""
        End If
    End If
    
    afGetSelectItem = xStr

End Function

Function afCreateSql_Suryo(vFlg, vParameterList)
'************************************************************************
'*  関数名      : Function afCreateSql_Suryo(vFlg, vParameterList) As String
'*  機能概要    : 店舗・地区・業態の値を取得する
'*  引数        : ByVal vFlg           : True:項目指定時、False:Group By指定時(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*  戻り値      : SQL文字列
'*  備考        : 店舗・地区・業態でほぼ同じなため、共通化
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    Dim xStr
    
    afCreateSql_Suryo = ""

    xStr = ""
    xStr = xStr & "   ("
    '--メニューグループ分の集計
    xStr = xStr & "          SELECT"
    xStr = xStr & "		       [A_日別ﾒﾆｭｰF].[企業CD]"
    xStr = xStr & afGetSelectItem(True)
    If Not vFlg Then
        xStr = xStr & "           ,[A_営業日報_明細F].[売上日]"
    End If
    xStr = xStr & "           ,[A_営業日報_明細F].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xStr = xStr & "           ,0 AS [ﾒﾆｭｰ部門CD]"
    xStr = xStr & "           ,'' AS [ﾒﾆｭｰCD]"
    xStr = xStr & "           ,'' AS [項目名称]"
    xStr = xStr & "           ,MAX([A_営業日報_明細F].[単位名称]) AS [単位名称]"
    xStr = xStr & "           ,SUM ([A_日別ﾒﾆｭｰF].[数量]) AS [数量]"
    xStr = xStr & "           ,AVG ([A_営業日報_明細F].[表示順]) AS [表示順]"
    xStr = xStr & "          FROM"
    xStr = xStr & "		       [A_営業日報_明細F] WITH(NOLOCK) "
    xStr = xStr & "	         LEFT JOIN"
    xStr = xStr & "		       [M_店舗] WITH(NOLOCK) "
    xStr = xStr & "	         ON"
    xStr = xStr & "	              [A_営業日報_明細F].[企業CD] = [M_店舗].[企業CD]"
    xStr = xStr & "	          AND [A_営業日報_明細F].[店舗CD] = [M_店舗].[店舗CD]"
    xStr = xStr & "	         LEFT JOIN"
    xStr = xStr & "	           [A_日別ﾒﾆｭｰF] WITH(NOLOCK) "
    xStr = xStr & "	         ON"
    xStr = xStr & "	              [A_日別ﾒﾆｭｰF].[企業CD] = [A_営業日報_明細F].[企業CD]"
    xStr = xStr & "	          AND [A_日別ﾒﾆｭｰF].[店舗CD] = [A_営業日報_明細F].[店舗CD]"
    xStr = xStr & "	          AND [A_日別ﾒﾆｭｰF].[売上日] = [A_営業日報_明細F].[売上日]"
    xStr = xStr & "	          AND [A_日別ﾒﾆｭｰF].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = [A_営業日報_明細F].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"

    xStr = xStr & "          WHERE "
    '対象期間
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xStr = xStr & "        [A_営業日報_明細F].[売上日] = ?"
        Call vParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xStr = xStr & "        [A_営業日報_明細F].[売上日] BETWEEN ? AND ?"
        Call vParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call vParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If

    xStr = xStr & "	         GROUP BY"
    xStr = xStr & "	           [A_日別ﾒﾆｭｰF].[企業CD]"
    xStr = xStr & afGetSelectItem(False)
    If Not vFlg Then
        xStr = xStr & "	          ,[A_営業日報_明細F].[売上日]"
    End If
    xStr = xStr & "	          ,[A_営業日報_明細F].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xStr = xStr & "	          ,[A_営業日報_明細F].[単位名称]"
    '--メニュー部門分の集計
    xStr = xStr & "          UNION"
    xStr = xStr & "          SELECT"
    xStr = xStr & "		       [A_日別ﾒﾆｭｰF].[企業CD]"
    xStr = xStr & afGetSelectItem(True)
    If Not vFlg Then
        xStr = xStr & "           ,[A_営業日報_明細F].[売上日]"
    End If
    xStr = xStr & "           ,0 AS [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xStr = xStr & "           ,[A_営業日報_明細F].[ﾒﾆｭｰ部門CD]"
    xStr = xStr & "           ,'' AS [ﾒﾆｭｰCD]"
    xStr = xStr & "           ,'' AS [項目名称]"
    xStr = xStr & "           ,[A_営業日報_明細F].[単位名称]"
    xStr = xStr & "           ,SUM ([A_日別ﾒﾆｭｰF].[数量]) AS [数量]"
    xStr = xStr & "           ,AVG ([A_営業日報_明細F].[表示順]) AS [表示順]"
    xStr = xStr & "          FROM"
    xStr = xStr & "		       [A_営業日報_明細F] WITH(NOLOCK) "
    xStr = xStr & "	         LEFT JOIN"
    xStr = xStr & "		       [M_店舗] WITH(NOLOCK) "
    xStr = xStr & "	         ON"
    xStr = xStr & "	              [A_営業日報_明細F].[企業CD] = [M_店舗].[企業CD]"
    xStr = xStr & "	          AND [A_営業日報_明細F].[店舗CD] = [M_店舗].[店舗CD]"
    xStr = xStr & "	         LEFT JOIN"
    xStr = xStr & "	           [A_日別ﾒﾆｭｰF] WITH(NOLOCK) "
    xStr = xStr & "	         ON"
    xStr = xStr & "	              [A_日別ﾒﾆｭｰF].[企業CD] = [A_営業日報_明細F].[企業CD]"
    xStr = xStr & "	          AND [A_日別ﾒﾆｭｰF].[店舗CD] = [A_営業日報_明細F].[店舗CD]"
    xStr = xStr & "	          AND [A_日別ﾒﾆｭｰF].[売上日] = [A_営業日報_明細F].[売上日]"
    xStr = xStr & "	          AND [A_日別ﾒﾆｭｰF].[ﾒﾆｭｰ部門CD] = [A_営業日報_明細F].[ﾒﾆｭｰ部門CD]"

    xStr = xStr & "          WHERE "
    '対象期間
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xStr = xStr & "        [A_営業日報_明細F].[売上日] = ?"
        Call vParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xStr = xStr & "        [A_営業日報_明細F].[売上日] BETWEEN ? AND ?"
        Call vParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call vParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If

    xStr = xStr & "	         GROUP BY"
    xStr = xStr & "	           [A_日別ﾒﾆｭｰF].[企業CD]"
    xStr = xStr & afGetSelectItem(False)
    If Not vFlg Then
        xStr = xStr & "	          ,[A_営業日報_明細F].[売上日]"
    End If
    xStr = xStr & "	          ,[A_営業日報_明細F].[ﾒﾆｭｰ部門CD]"
    xStr = xStr & "	          ,[A_営業日報_明細F].[単位名称]"
    '--メニュー分の集計
    xStr = xStr & "          UNION"
    xStr = xStr & "          SELECT"
    xStr = xStr & "		       [A_日別ﾒﾆｭｰF].[企業CD]"
    xStr = xStr & afGetSelectItem(True)
    If Not vFlg Then
        xStr = xStr & "           ,[A_営業日報_明細F].[売上日]"
    End If
    xStr = xStr & "           ,0 AS [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xStr = xStr & "           ,0 AS [ﾒﾆｭｰ部門CD]"
    xStr = xStr & "           ,[A_営業日報_明細F].[ﾒﾆｭｰCD]"
    xStr = xStr & "           ,'' AS [項目名称]"
    xStr = xStr & "           ,MAX([A_営業日報_明細F].[単位名称]) AS [単位名称]"
    xStr = xStr & "           ,SUM ([A_日別ﾒﾆｭｰF].[数量]) AS [数量]"
    xStr = xStr & "           ,AVG ([A_営業日報_明細F].[表示順]) AS [表示順]"
    xStr = xStr & "          FROM"
    xStr = xStr & "		       [A_営業日報_明細F] WITH(NOLOCK) "
    xStr = xStr & "	         LEFT JOIN"
    xStr = xStr & "		       [M_店舗] WITH(NOLOCK) "
    xStr = xStr & "	         ON"
    xStr = xStr & "	              [A_営業日報_明細F].[企業CD] = [M_店舗].[企業CD]"
    xStr = xStr & "	          AND [A_営業日報_明細F].[店舗CD] = [M_店舗].[店舗CD]"
    xStr = xStr & "	         LEFT JOIN"
    xStr = xStr & "	           [A_日別ﾒﾆｭｰF] WITH(NOLOCK) "
    xStr = xStr & "	         ON"
    xStr = xStr & "	              [A_日別ﾒﾆｭｰF].[企業CD] = [A_営業日報_明細F].[企業CD]"
    xStr = xStr & "	          AND [A_日別ﾒﾆｭｰF].[店舗CD] = [A_営業日報_明細F].[店舗CD]"
    xStr = xStr & "	          AND [A_日別ﾒﾆｭｰF].[売上日] = [A_営業日報_明細F].[売上日]"
    xStr = xStr & "	          AND [A_日別ﾒﾆｭｰF].[ﾒﾆｭｰCD] = [A_営業日報_明細F].[ﾒﾆｭｰCD]"

    xStr = xStr & "          WHERE "
    '対象期間
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xStr = xStr & "        [A_営業日報_明細F].[売上日] = ?"
        Call vParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xStr = xStr & "        [A_営業日報_明細F].[売上日] BETWEEN ? AND ?"
        Call vParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call vParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If

    xStr = xStr & "	         GROUP BY"
    xStr = xStr & "	           [A_日別ﾒﾆｭｰF].[企業CD]"
    xStr = xStr & afGetSelectItem(False)
    If Not vFlg Then
        xStr = xStr & "	          ,[A_営業日報_明細F].[売上日]"
    End If
    xStr = xStr & "	          ,[A_営業日報_明細F].[ﾒﾆｭｰCD]"
    xStr = xStr & "	          ,[A_営業日報_明細F].[単位名称]"
    '--項目明細分の集計
    xStr = xStr & "          UNION"
    xStr = xStr & "          SELECT"
    xStr = xStr & "		       [A_営業日報_明細F].[企業CD]"
    xStr = xStr & afGetSelectItem(True)
    If Not vFlg Then
        xStr = xStr & "           ,[A_営業日報_明細F].[売上日]"
    End If
    xStr = xStr & "           ,0 AS [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xStr = xStr & "           ,0 AS [ﾒﾆｭｰ部門CD]"
    xStr = xStr & "           ,'' AS [ﾒﾆｭｰCD]"
    xStr = xStr & "           ,[A_営業日報_明細F].[項目名称]"
    xStr = xStr & "           ,[A_営業日報_明細F].[単位名称]"
    xStr = xStr & "           ,SUM ([A_営業日報_明細F].[数量]) AS [数量]"
    xStr = xStr & "           ,AVG ([A_営業日報_明細F].[表示順]) AS [表示順]"
    xStr = xStr & "          FROM"
    xStr = xStr & "	           [A_営業日報_明細F] WITH(NOLOCK) "
    xStr = xStr & "	         LEFT JOIN"
    xStr = xStr & "		       [M_店舗] WITH(NOLOCK) "
    xStr = xStr & "	         ON"
    xStr = xStr & "	              [A_営業日報_明細F].[企業CD] = [M_店舗].[企業CD]"
    xStr = xStr & "	          AND [A_営業日報_明細F].[店舗CD] = [M_店舗].[店舗CD]"

    xStr = xStr & "          WHERE "
    '対象期間
    If apintTaishoKikan = P_CON_TAISHO_KIKAN_VALUE Then
    '単日指定
        xStr = xStr & "        [A_営業日報_明細F].[売上日] = ?"
        Call vParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
    Else
    '範囲指定
        xStr = xStr & "        [A_営業日報_明細F].[売上日] BETWEEN ? AND ?"
        Call vParameterList.AddVarchar(apdateTaishoKikanFrom, 10)           '対象期間From, varchar(10)
        Call vParameterList.AddVarchar(apdateTaishoKikanTo, 10)             '対象期間To, varchar(10)
    End If
    xStr = xStr & "	          AND [A_営業日報_明細F].[項目名称] IS NOT NULL"

    xStr = xStr & "	         GROUP BY"
    xStr = xStr & "	           [A_営業日報_明細F].[企業CD]"
    xStr = xStr & afGetSelectItem(False)
    If Not vFlg Then
        xStr = xStr & "	          ,[A_営業日報_明細F].[売上日]"
    End If
    xStr = xStr & "	          ,[A_営業日報_明細F].[項目名称]"
    xStr = xStr & "	          ,[A_営業日報_明細F].[単位名称]"
    xStr = xStr & "   )"

    afCreateSql_Suryo = xStr


End Function

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>

