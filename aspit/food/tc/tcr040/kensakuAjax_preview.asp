<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcr040/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 帳票出力処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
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
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apstrRangeDate              = afFormatShiteiKikan(aplngKikanKbn, aplngShiteiKbn, apdateRangeDateFrom, apdateRangeDateTo)
    aplngCurrentTenpoCd         = apRequestDataMap.GetLng("lngCurrentTenpoCd", 0)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If aplngKikanKbn = P_CON_KBN_KIKAN_GATSUDO Then
        '月度開始日を取得
        If aplngShiteiKbn = P_CON_KBN_SHITEI_SINGLE Then
            Call csGetGetudoDate(Left(apdateRangeDateFrom,7), aplngKessanDay, aplngGatsudoFlg, apdateRangeDateFrom, apdateRangeDateTo)
        Else
            Call csGetGetudoDate(Left(apdateRangeDateFrom,7), aplngKessanDay, aplngGatsudoFlg, apdateRangeDateFrom, xTempTo)
            Call csGetGetudoDate(Left(apdateRangeDateTo,7), aplngKessanDay, aplngGatsudoFlg, xTempFrom, apdateRangeDateTo)
        End If
    End If

    Call csCollectOperationLog("帳票出力")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apdateRangeDateFrom＝【" & apdateRangeDateFrom & "】")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apdateRangeDateTo＝【" & apdateRangeDateTo & "】")
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        '操作監視履歴作成処理（開始）
        Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        
        'メイン処理呼び出し
        Call asAjaxMain()
        
        '操作監視履歴作成処理（終了）
        Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_Preview()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    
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
    ' ワーク抽出ＳＱＬ構築
    ' 【注意】
    '   ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
    '--------------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " *"
    xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,実績表.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,実績表.店舗CD), 4) AS 改ページキー "
    xSql = xSql & " FROM SVC_生産実績表 実績表 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [MNT_生産管理ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " ON [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD] = 実績表.[企業CD]"
    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & " SELECT "
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",SUM([ﾛｽ1数]) AS ﾛｽ1数合計"
    xSql = xSql & ",SUM([ﾛｽ1金額]) AS ﾛｽ1金額合計"
    xSql = xSql & ",SUM([ﾛｽ2数]) AS ﾛｽ2数合計"
    xSql = xSql & ",SUM([ﾛｽ2金額]) AS ﾛｽ2金額合計"
    xSql = xSql & ",SUM([ﾛｽ3数]) AS ﾛｽ3数合計"
    xSql = xSql & ",SUM([ﾛｽ3金額]) AS ﾛｽ3金額合計"
    xSql = xSql & " FROM [SVC_生産実績表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
    xSql = xSql & " AND [サーバー名] = '" & apstrServerName & "'"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & " ) WK_集計"
    xSql = xSql & " ON WK_集計.[SESSIONID] = 実績表.[SESSIONID]"
    xSql = xSql & " AND WK_集計.[作成日時] = 実績表.[作成日時]"
    xSql = xSql & " AND WK_集計.[サーバー名] = 実績表.[サーバー名]"
    xSql = xSql & " AND WK_集計.[企業CD] = 実績表.[企業CD]"
    xSql = xSql & " AND WK_集計.[店舗CD] = 実績表.[店舗CD]"
    xSql = xSql & " WHERE 実績表.[SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND 実績表.[作成日時] = '" & apstrWorkCreateDate & "'"
    xSql = xSql & " AND 実績表.[サーバー名] = '" & apstrServerName & "'"
    If aplngCurrentTenpoCd <> 0 Then
        xSql = xSql & " AND 実績表.[店舗CD] = " & aplngCurrentTenpoCd
    End If
    xSql = xSql & " ORDER BY 改ページキー"
    Select Case aplngHyojiKbn
    Case P_CON_KBN_SORT_KIJI            '生地・分類順
        xSql = xSql & ",生地CD, ﾒﾆｭｰ分類1, ﾒﾆｭｰCD"
    Case P_CON_KBN_SORT_MENUCODE        'ﾒﾆｭｰｺｰﾄﾞ順
        xSql = xSql & ",ﾒﾆｭｰCD"
    Case P_CON_KBN_SORT_TENPO           '店舗生産数量順
        xSql = xSql & ",店内生産数"
    Case P_CON_KBN_SORT_SELL            '販売数量順
        xSql = xSql & ",販売数量"
    Case P_CON_KBN_SORT_SEND            '持出し数量順
        xSql = xSql & ",持出し数"
    Case P_CON_KBN_SORT_RECEIVE         '持込み数量順
        xSql = xSql & ",持込み数"
    Case P_CON_KBN_SORT_GENKA_KINGAKU   '原価金額順
        xSql = xSql & ",原価金額"
    Case P_CON_KBN_SORT_GENKA_RATE      '原価率順
        xSql = xSql & ",原価率"
    Case P_CON_KBN_SORT_LOSS_KINGAKU    'ロス金額順
        xSql = xSql & ",ロス合計金額"
    Case P_CON_KBN_SORT_LOSS_AMOUNT     'ロス率順
        xSql = xSql & ",ロス合計数"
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
    xSql = xSql & ",ﾒﾆｭｰ部門CD"
    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    Set xDBResult = cfIsExistData(xSql, Nothing, "asAjaxMain(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    
    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor
    xobjSvfAccessor.pLayoutFileName = "tcr040.xml"
    xobjSvfAccessor.pSql = xSql
    xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    apstrPdfName = xobjSvfAccessor.Execute()
    xWhichRpt = CLng(Request.QueryString("cboReport"))
    Call csWriteDebugLog("asAjaxMain(kensakuAjax_preview.asp)", "apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt)
    Set xobjSvfAccessor = Nothing
    
    If apstrPdfName = "" Then
        '出力エラー
        aplngResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
    Else
        '正常終了
    End If
    
End Sub

Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.25  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        xMessage = "対象期間内で生産実績入力データはありませんでした。"
    Case G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        '"エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<br>詳細は、サーバーのアプリケーションイベントログを確認してください。"
        xMessage = MSG_ERR055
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
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strPdfName"       : "<% cwStr(apstrPdfName) %>"
}
<%
End Sub
%>
