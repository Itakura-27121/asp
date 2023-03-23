<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcr040/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
    Dim xTempFrom
    Dim xTempTo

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
    aplngKessanDay              = apRequestDataMap.GetLng("idKessanDay", 0)
    aplngGatsudoFlg             = apRequestDataMap.GetLng("idGatsudoFlg", 0)
    apstrMenuCodeFrom           = apRequestDataMap.GetStr("strMenuCodeFrom")
    apstrMenuCodeTo             = apRequestDataMap.GetStr("strMenuCodeTo")
    apstrMenuCode               = apRequestDataMap.GetStr("strMenuCode")
    aplngMenuCodeMethod         = apRequestDataMap.GetLng("lngMenuCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrMenuName               = apRequestDataMap.GetStr("strMenuName")
    aplngSelectChikuCd          = apRequestDataMap.GetLng("lngChiku", 0)
    aplngSelectGyotaiCd         = apRequestDataMap.GetLng("lngGyotai", 0)
    apstrSelectTenpoCdCsv       = cfIIf(apblnIsTenpo, "0", apRequestDataMap.GetStr("lngTenpo"))
    aplngSelectMenuGroupCd      = cfTryCLng(Left(apRequestDataMap.GetStr("lngMenuGroup"),4),0)
    aplngSelectMenuBumonCd      = cfTryCLng(Left(apRequestDataMap.GetStr("lngMenuBumon"),4),0)
    aplngKikanKbn               = apRequestDataMap.GetLng("rdoKikanKubun", P_CON_KBN_KIKAN_GATSUDO)
    aplngShiteiKbn              = apRequestDataMap.GetLng("rdoShiteiKubun", P_CON_KBN_SHITEI_SINGLE)
    apdateRangeDateFrom         = apRequestDataMap.GetStr("dateRangeDateFrom")
    apdateRangeDateTo           = apRequestDataMap.GetStr("dateRangeDateTo")
    apstrKijiName               = apRequestDataMap.GetStr("strKijiName")
    aplngHyojiKbn               = apRequestDataMap.GetLng("rdoHyojiJun", 1)
    aplngSortKbn                = apRequestDataMap.GetLng("rdoSortJun", 1)
    aplngOutputKbn              = apRequestDataMap.GetLng("rdoOutputKubun", P_CON_KBN_OUTPUT_TENPO_MEISAI)

    aplngCurrentTenpoCd         = apRequestDataMap.GetLng("hidTenpoCd", 0)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apstrRangeDate              = afFormatShiteiKikan(aplngKikanKbn, aplngShiteiKbn, apdateRangeDateFrom, apdateRangeDateTo)
    apblnExpandRecipeFlg        = False
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    

    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")

        If aplngKikanKbn = P_CON_KBN_KIKAN_GATSUDO Then
            '月度開始日を取得
            If aplngShiteiKbn = P_CON_KBN_SHITEI_SINGLE Then
                Call csGetGetudoDate(apdateRangeDateFrom, aplngKessanDay, aplngGatsudoFlg, apdateRangeDateFrom, apdateRangeDateTo)
            Else
                Call csGetGetudoDate(apdateRangeDateFrom, aplngKessanDay, aplngGatsudoFlg, apdateRangeDateFrom, xTempTo)
                Call csGetGetudoDate(apdateRangeDateTo, aplngKessanDay, aplngGatsudoFlg, xTempFrom, apdateRangeDateTo)
            End If
        End If
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apstrSourceId = "" Then
            '操作監視履歴作成処理（開始）
            Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        End If

        'メイン処理呼び出し
        Call asAjaxMain()

        If apstrSourceId = "" Then
            '操作監視履歴作成処理（終了）
            Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)
        End If        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************

    If apstrSourceId = "" Then

        '帳票表示設定を取得
	    If Not cfGetRptDispConf(aplngLogonKigyoCd, aplngLogonTenpoCd, apstrWkComType, "M_店舗", "企業CD", "店舗CD" _
						    , apJoinSql, apItemKigyoL_CD, apItemKigyoL_NM, apItemKigyoR_NM _
						    , apItemTenpoNM, False) Then
		    'エラー
            aplngResultCode = G_CON_RESULT_CODE_NG
		    Exit Sub
	    End If
	
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' レシピ展開処理
        '--------------------------------------------------------
        'レシピ展開対象登録
        If Not afInsertExpandRecipe() Then
            Exit Sub
        End If

        If apblnExpandRecipeFlg Then
            'レシピ展開実行
            If Not afExpandRecipe_Menu() Then
                Exit Sub
            End If
        End If
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If

        If aplngOutputKbn = P_CON_KBN_OUTPUT_ALL Then
            '--------------------------------------------------------
            ' 総合計を取得
            '--------------------------------------------------------
            If Not afInsertWork_MeisaiSearch_Sum() Then
                Exit Sub
            End If
        End If

        '--------------------------------------------------------
        ' 明細罫線ﾌﾗｸﾞ更新
        '--------------------------------------------------------        
        If Not afUpdateWork_MeisaiSearch_Gyo() Then
            Exit Sub
        End If

    End If
    

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    
End Sub



Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        :
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    
    Set xParameterList = New ParameterList

    If apblnIsTenpo Then
        aplngCurrentTenpoCd = aplngLogonTenpoCd
    Else
        xSql = ""
        xSql = xSql & " SELECT DISTINCT"
        xSql = xSql & " [店舗CD]"
        xSql = xSql & ",[店舗名称]"
        xSql = xSql & " FROM [SVC_生産実績表] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
        xSql = xSql & " ORDER BY [店舗CD]"

        Set apTenpoDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
        Select Case apTenpoDBResult.Code
        Case SQL_SUCCESS
            If apstrSourceId = "" Then
                aplngCurrentTenpoCd = CLng(apTenpoDBResult.RecordTbl(0, 0))
            End If
        Case SQL_DATA_NONE
            Call csWriteErrorLog("afGetWorkDataList(kensakuLoad_meisai.asp)", "DATA_NONE")
            aplngResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        Case Else
            'SQL_NG
            If apTenpoDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If


    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"

    xSql = xSql & " [ﾒﾆｭｰCD]"                                   '0
    xSql = xSql & ",[生地名称]"                                 '1
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"                             '2
    xSql = xSql & ",[ﾒﾆｭｰ名称]"                                 '3
    xSql = xSql & ",[売価]"                                     '4
    xSql = xSql & ",[生産原価]"                                 '5
    xSql = xSql & ",[持込み原価]"                               '6
    xSql = xSql & ",[持込み数]"                                 '7
    xSql = xSql & ",[店内生産数]"                               '8
    xSql = xSql & ",[持出し数]"                                 '9
    xSql = xSql & ",[合計数]"                                   '10
    xSql = xSql & ",[合計金額]"                                 '11
    xSql = xSql & ",[ﾛｽ1数]"                                    '12
    xSql = xSql & ",[ﾛｽ2数]"                                    '13
    xSql = xSql & ",[ﾛｽ3数]"                                    '14
    xSql = xSql & ",[ﾛｽ合計金額]"                               '15
    xSql = xSql & ",ROUND(ISNULL([ﾛｽ率],0),1)"                  '16
    xSql = xSql & ",[販売数量]"                                 '17
    xSql = xSql & ",[売上金額]"                                 '18
    xSql = xSql & ",[原価金額]"                                 '19
    xSql = xSql & ",ROUND(ISNULL([原価率],0),1)"                '20
    xSql = xSql & ",[ﾒﾆｭｰ廃棄理由名称1]"                        '21
    xSql = xSql & ",[ﾒﾆｭｰ廃棄理由名称2]"                        '22
    xSql = xSql & ",[ﾒﾆｭｰ廃棄理由名称3]"                        '23
    xSql = xSql & " FROM [SVC_生産実績表] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [MNT_生産管理ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " ON [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD] = [SVC_生産実績表].[企業CD]"
    xSql = xSql & " WHERE [SVC_生産実績表].[SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND [SVC_生産実績表].[作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND [SVC_生産実績表].[サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " AND [SVC_生産実績表].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    xSql = xSql & " AND [SVC_生産実績表].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngCurrentTenpoCd, 5, 0)       '明細表示対象店舗CD, numeric(4,0)

    
    xSql = xSql & " ORDER BY"
    Select Case aplngHyojiKbn
    Case P_CON_KBN_SORT_KIJI            '生地・分類順
        xSql = xSql & " 生地CD, ﾒﾆｭｰ分類1, ﾒﾆｭｰCD"
    Case P_CON_KBN_SORT_MENUCODE        'ﾒﾆｭｰｺｰﾄﾞ順
        xSql = xSql & " ﾒﾆｭｰCD"
    Case P_CON_KBN_SORT_TENPO           '店舗生産数量順
        xSql = xSql & " 店内生産数"
    Case P_CON_KBN_SORT_SELL            '販売数量順
        xSql = xSql & " 販売数量"
    Case P_CON_KBN_SORT_SEND            '持出し数量順
        xSql = xSql & " 持出し数"
    Case P_CON_KBN_SORT_RECEIVE         '持込み数量順
        xSql = xSql & " 持込み数"
    Case P_CON_KBN_SORT_GENKA_KINGAKU   '原価金額順
        xSql = xSql & " 原価金額"
    Case P_CON_KBN_SORT_GENKA_RATE      '原価率順
        xSql = xSql & " 原価率"
    Case P_CON_KBN_SORT_LOSS_KINGAKU    'ロス金額順
        xSql = xSql & " ロス合計金額"
    Case P_CON_KBN_SORT_LOSS_AMOUNT     'ロス率順
        xSql = xSql & " ロス合計数"
    End Select
    If aplngSortKbn = P_CON_KBN_SORT_ASC Then
        xSql = xSql & " ASC"
    Else
        xSql = xSql & " DESC"
    End If
    If aplngHyojiKbn <> P_CON_KBN_SORT_KIJI Then
        xSql = xSql & ", 生地CD, ﾒﾆｭｰ分類1"
        If aplngHyojiKbn <> P_CON_KBN_SORT_MENUCODE Then
            xSql = xSql & ", ﾒﾆｭｰCD"
        End If
    End If

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetWorkDataList(kensakuLoad_meisai.asp)", "DATA_NONE")
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()


    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " SUM([持込み数])"                                        '0
    xSql = xSql & ",SUM([店内生産数])"                                      '1
    xSql = xSql & ",SUM([持出し数])"                                        '2
    xSql = xSql & ",SUM([合計数])"                                          '3   
    xSql = xSql & ",SUM([合計金額])"                                        '4
    xSql = xSql & ",SUM([ﾛｽ1数])"                                           '5
    xSql = xSql & ",SUM([ﾛｽ2数])"                                           '6
    xSql = xSql & ",SUM([ﾛｽ3数])"                                           '7
    xSql = xSql & ",SUM([ﾛｽ合計金額])"                                      '8
    xSql = xSql & ",ROUND(convert(numeric(12, 2), SUM([ﾛｽ合計数])) / NULLIF(SUM([合計数]), 0) * 100,1)"   '9
    xSql = xSql & ",SUM([販売数量])"                                        '10
    xSql = xSql & ",SUM([売上金額])"                                        '11
    xSql = xSql & ",SUM([原価金額])"                                        '12
    xSql = xSql & ",ROUND(convert(numeric(12, 2), SUM([原価金額])) / NULLIF(SUM([売上金額]), 0) * 100,1)" '13
    xSql = xSql & " FROM [SVC_生産実績表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " AND [企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngCurrentTenpoCd, 5, 0)       '明細表示対象店舗CD, numeric(4,0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apMochikomiSuuGoukei    = CLng(xDBResult.RecordTbl(0,0))
        apSeisanSuuGoukei       = CLng(xDBResult.RecordTbl(1,0))
        apMochidashiSuuGoukei   = CLng(xDBResult.RecordTbl(2,0))
        apGoukeiSuuGoukei       = CLng(xDBResult.RecordTbl(3,0))
        apGoukeiKingakuGoukei   = CLng(xDBResult.RecordTbl(4,0))
        apLoss1SuuGoukei        = CLng(xDBResult.RecordTbl(5,0))
        apLoss2SuuGoukei        = CLng(xDBResult.RecordTbl(6,0))
        apLoss3SuuGoukei        = CLng(xDBResult.RecordTbl(7,0))
        apLossKingakuGoukei     = CLng(xDBResult.RecordTbl(8,0))
        apLossLateGoukei        = CDbl(cfNullToDefault(xDBResult.RecordTbl(9,0),0))
        apSellSuuGoukei         = CLng(xDBResult.RecordTbl(10,0))
        apUriageKingakuGoukei   = CLng(xDBResult.RecordTbl(11,0))
        apGenkaKingakuGoukei    = CLng(xDBResult.RecordTbl(12,0))
        apGenkaRateGoukei       = CDbl(cfNullToDefault(xDBResult.RecordTbl(13,0),0))
    Case SQL_DATA_NONE
        Call csWriteErrorLog("afGetWorkDataList(kensakuLoad_meisai.asp)", "DATA_NONE")
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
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
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xVisibleBtnAllPrint '全データ出力ボタン表示スタイル
    Dim xIdx
    

    xVisibleBtnAllPrint = "hidden"
    If Not apblnIsTenpo Then

        If apTenpoDBResult.RecordCnt > 1 Then
            xVisibleBtnAllPrint  = "visible"
        End If
    End If
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<table id="tblPageButtons">
<tr>
    <td width="100px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_PREV_DATA) %>" id="imgPagePrev_MeisaiSearch" name="imgPagePrev_MeisaiSearch" class="img_button" style="padding:5px;" alt="前のデータ" title="前のデータ"/>
    </td>

    <td width="100px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA) %>" id="imgPageNext_MeisaiSearch" name="imgPageNext_MeisaiSearch" class="img_button" style="padding:5px;" alt="次のデータ" title="次のデータ"/>
    </td>
</tr>
</table>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin : 5px;">
        <table>
        <tr>
            <td width="80px">
                対象期間
            </td>
            <td>：</td>
            <td width="300px">
                <% cwStr(apstrRangeDate) %>
            </td>
        </tr>
        <% If Not apblnIsTenpo Then%>
        <tr>
            <td width="80px">
                店舗名
            </td>
            <td>：</td>
            <td width="300px">
			    <select id="idResultTenpoSelector" style="width:250px;">
				    <% Call csMakeTblList(apTenpoDBResult.RecordTbl, apTenpoDBResult.RecordCnt, 0, 1, NULL) %>
			    </select>              
            </td>
        </tr>
        <% End If %>
        </table>
    </div>
</div>
<table id="tblPdfButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_ALLDATA_PDF) %>" id="imgAllData_PDF_MeisaiSearch" class="img_button" style="padding:5px;visibility:<% cwStr(xVisibleBtnAllPrint) %>;" alt="全データ出力" title="全データ出力"
         onclick="asPreview(this);" />
    </td>

    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_SELECTDATA_PDF) %>" id="imgSelectData_PDF_MeisaiSearch" style="padding:5px;" class="img_button" alt="選択データ出力" title="選択データ出力"
         onclick="asPreview(this, <% cwStr(aplngCurrentTenpoCd) %>);" />
    </td>
</tr>
</table>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xIdx
%>

<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    Call asCreateHtml_MeisaiSearch_TableField_Gokei()
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
    Call asCreateHtml_MeisaiSearch_TableField_Gokei()
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidTenpoCd"        value="<% cwStr(aplngCurrentTenpoCd) %>" />
<input type="hidden" id="hidHyojiJun" value="<% cwStr(aplngHyojiKbn) %>"/>
<input type="hidden" id="hidSortJun" value="<% cwStr(aplngSortKbn) %>"/>
<% If apblnIsTenpo Then %>
<input type="hidden" id="hidTenpoCdList_First" value="<% cwStr(aplngCurrentTenpoCd) %>"/>
<input type="hidden" id="hidTenpoCdList_Last" value="<% cwStr(aplngCurrentTenpoCd) %>"/>
<% Else %>
<input type="hidden" id="hidTenpoCdList_First" value="<% cwStr(apTenpoDBResult.RecordTbl(0, 0)) %>"/>
<input type="hidden" id="hidTenpoCdList_Last" value="<% cwStr(apTenpoDBResult.RecordTbl(0, apTenpoDBResult.RecordCnt - 1)) %>"/>
<% End If %>
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" style="white-space:nowrap; width:80px;">メニューコード</td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:80px;">生地</td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:80px;">メニュー部門</td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:120px;">メニュー名</td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_Baika')">
            売価
        </span>
    </td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_SeisanGenka')">
            生産原価
        </span>
    </td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_MochikomiGenka')">
            持込み原価
        </span>
    </td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">持込み数</td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">店内生産数</td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">持出し数</td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_GoukeiSuu')">
            合計数
        </span>
    </td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_GoukeiKingaku')">
            合計金額
        </span>
    </td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;"><% cwStr(apMeisaiDBResult.RecordTbl(21,0)) %></td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;"><% cwStr(apMeisaiDBResult.RecordTbl(22,0)) %></td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;"><% cwStr(apMeisaiDBResult.RecordTbl(23,0)) %></td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_LossKingaku')">
            ロス金額
        </span>
    </td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_LossRate')">
            ロス率
        </span>
    </td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_HanbaiSuu')">
            販売数量
        </span>
    </td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_UriageKingaku')">
            売上金額
        </span>
    </td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_GenkaKingaku')">
            原価金額
        </span>
    </td>
    <td class="cell_header cell_center" style="white-space:nowrap; width:70px;">
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TCR040_GenkaRate')">
            原価率
        </span>
    </td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_Gokei()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Gokei()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(合計明細行)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
<tr>
    <td class="cell_header2 cell_right" colspan="7" nowrap>
        合計
    </td>

    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apMochikomiSuuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apSeisanSuuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apMochidashiSuuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apGoukeiSuuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apGoukeiKingakuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apLoss1SuuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apLoss2SuuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apLoss3SuuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apLossKingakuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apLossLateGoukei,1) & "%") %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apSellSuuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apUriageKingakuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apGenkaKingakuGoukei,0)) %>
    </td>
    <td class="cell_header2 cell_right" nowrap>
        <% cwStr(FormatNumber(apGenkaRateGoukei,1) & "%") %>
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Const IDX_MENU_CODE             = 0
    Const IDX_KIJI_NAME             = 1
    Const IDX_MENU_BUMON_NAME       = 2
    Const IDX_MENU_NAME             = 3
    Const IDX_BAIKA                 = 4
    Const IDX_SEISAN_GENKA          = 5
    Const IDX_MOCHIKOMI_GENKA       = 6
    Const IDX_MOCHIKOMI_SUU         = 7
    Const IDX_TENNAI_SEISAN_SUU     = 8
    Const IDX_MOCHIDASHI_SUU        = 9
    Const IDX_GOKEI_SUU             = 10
    Const IDX_GOKEI_KINGAKU         = 11
    Const IDX_LOSS1_SUU             = 12
    Const IDX_LOSS2_SUU             = 13
    Const IDX_LOSS3_SUU             = 14
    Const IDX_LOSS_GOKEI_KINGAKU    = 15
    Const IDX_LOSS_RATE             = 16
    Const IDX_HANBAI_SUU            = 17
    Const IDX_URIAGE_KINGAKU        = 18
    Const IDX_GENKA_KINGAKU         = 19
    Const IDX_GENKA_RATE            = 20

    Dim xClass
    If vIdx Mod 2 = 0 Then
        xClass = "cell_field2"
    Else
        xClass = "cell_field"
    End If
    If apMeisaiDBResult.RecordTbl(IDX_MENU_NAME, vIdx) = "値引金額" Then
%>
<tr>
    <td class="<% cwStr(xClass) %> cell_left" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_left" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_left" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_URIAGE_KINGAKU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap></td>
</tr>
<%
    Else
%>
<tr>
    <td class="<% cwStr(xClass) %> cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_CODE, vIdx)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIJI_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_BUMON_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_BAIKA, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_SEISAN_GENKA, vIdx),2)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_GENKA, vIdx),2)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_MOCHIKOMI_SUU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_TENNAI_SEISAN_SUU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_MOCHIDASHI_SUU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_GOKEI_SUU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_GOKEI_KINGAKU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_LOSS1_SUU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_LOSS2_SUU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_LOSS3_SUU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_LOSS_GOKEI_KINGAKU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_LOSS_RATE, vIdx),1) & "%") %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_HANBAI_SUU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_URIAGE_KINGAKU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_GENKA_KINGAKU, vIdx),0)) %>
    </td>
    <td class="<% cwStr(xClass) %> cell_right" nowrap>
        <% cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_GENKA_RATE, vIdx),1) & "%") %>
    </td>
</tr>
<%
    End If
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
