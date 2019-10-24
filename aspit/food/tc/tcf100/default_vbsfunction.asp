<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Function afGetCategoryName(ByVal vCategoryNumber)
'************************************************************************
'*  関数名      : Function afGetCategoryName
'*  機能概要    : カテゴリ名を取得
'*  引数        : ByVal vCategoryNumber : カテゴリ番号(IN)
'*  戻り値      : カテゴリ名
'*  備考        :
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
    Dim xCategoryName
    
    Select Case vCategoryNumber
    Case P_CON_CATEGORY_NUMBER_KIHON
        xCategoryName = "基本情報"
    Case P_CON_CATEGORY_NUMBER_USE_SHOKUZAI
        xCategoryName = "使用食材情報"
    Case P_CON_CATEGORY_NUMBER_CHOURI_KOUTEI
        xCategoryName = "調理工程"
    Case P_CON_CATEGORY_NUMBER_ALLERGEN
        xCategoryName = "アレルゲン情報"
    Case Else
        xCategoryName = ""
    End Select
    
    afGetCategoryName = xCategoryName
    
End Function

Function afGetAllergenKubunLabel(ByVal vstrAllergenValue)
'************************************************************************
'*  関数名      : Function afGetAllergenKubunLabel
'*  機能概要    : アレルゲン情報の登録内容をラベルで取得
'*  引数        : ByVal vstrAllergenValue : アレルゲン情報の入力値(IN)
'*  戻り値      : アレルゲン情報の登録内容ラベル（0:"－" 1:"○" 2:"×" *:"＊"）
'*  備考        :
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'************************************************************************
    Dim xTempLabel

    Select Case vstrAllergenValue
    Case P_CON_ALLERGEN_KUBUN_INCLUDE
        xTempLabel = "○"
    Case P_CON_ALLERGEN_KUBUN_NOT_INCLUDE
        xTempLabel = "×"
    Case P_CON_ALLERGEN_KUBUN_GOJITSU
        xTempLabel = "＊"
    Case Else
        xTempLabel = "－"
    End Select

    afGetAllergenKubunLabel = xTempLabel

End Function

Function afConvertTextForHtml(ByVal vstrText)
'************************************************************************
'*  関数名      : Function afConvertTextForHtml()
'*  機能概要    : 改行が入りうる文字列の変換処理
'*  引数        : ByVal vstrText  : 文字列
'*  戻り値      : 変換済み文字列
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
	afConvertTextForHtml = Replace(Replace(cfHtmlEncode(vstrText), vbCrLf, "<br>"), vbLf, "<br>")
End Function

Function afFormatDate_StartEndDate(ByVal vstrDate)
'************************************************************************
'*  関数名      : Function afFormatDate_StartEndDate
'*  機能概要    : 開始日／終了日の日付フォーマット
'*  引数        : ByVal vstrDate : 日付
'*  戻り値      : 表示用に整形した開始日／終了日
'*  備考        : "0000/00/00","9999/99/99"は非表示とする
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************

    If vstrDate = "0000/00/00" Then
        afFormatDate_StartEndDate = ""
        Exit Function
    End If

    If vstrDate = "9999/99/99" Then
        afFormatDate_StartEndDate = ""
        Exit Function
    End If
    
    afFormatDate_StartEndDate = vstrDate

End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub


Function afGetWorkDataList(ByVal vlngCompareGeneration)
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : ByVal vlngCompareGeneration : 比較データの世代（1:1世代前 2:2世代前）(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Dim xCompareKoukaiDatetime  '比較データの公開日付

    If vlngCompareGeneration = 1 Then
        xCompareKoukaiDatetime = apstrRirekiKoukaiDatetime_1
    Else
        xCompareKoukaiDatetime = apstrRirekiKoukaiDatetime_2
    End If
    
    afGetWorkDataList = False
    
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    '公開日時の取得
    xSql = xSql & "SELECT"
    xSql = xSql & "  '公開日時' AS 帳票項目名"
    xSql = xSql & "  , ? AS 最新データ"
    xSql = xSql & "  , ? AS 比較データ"
    xSql = xSql & "  , 0 AS カテゴリ番号"
    xSql = xSql & "  , 0 AS 表示順"
    xSql = xSql & "  , 0 AS 枝番 "
    xSql = xSql & "  , '' AS 帳票項目ID "
    xSql = xSql & "  , '' AS 表示内容ID "
    xSql = xSql & "  , " & G_CON_HASU_SHORI_METHOD_NONE & " AS 端数処理区分 "
    xSql = xSql & "  , 0 AS 端数処理有効桁数 "
    xSql = xSql & "  , " & P_CON_OUTPUT_FORMAT_YMDHM & " AS 出力書式 "  'YYYY/MM/DD HH:MM
    xSql = xSql & "  , 0 AS 削除ﾌﾗｸﾞ "
    
    xSql = xSql & "UNION ALL "
    '最新の調理工程表レイアウトに紐づくデータを取得
    xSql = xSql & "SELECT"
    xSql = xSql & "  TEMP最新.[帳票項目名]"
    xSql = xSql & "  , TEMP最新.[入力値] AS 最新データ"
    xSql = xSql & "  , TEMP比較.[入力値] AS 比較データ"
    xSql = xSql & "  , TEMP最新.[カテゴリ番号]"
    xSql = xSql & "  , TEMP最新.[項目No] AS 表示順"
    xSql = xSql & "  , TEMP最新.[枝番] "
    xSql = xSql & "  , TEMP最新.[帳票項目ID] "
    xSql = xSql & "  , TEMP最新.[表示内容ID] "
    xSql = xSql & "  , TEMP最新.[端数処理区分] "
    xSql = xSql & "  , TEMP最新.[端数処理有効桁数] "
    xSql = xSql & "  , TEMP最新.[出力書式] "
    xSql = xSql & "  , 0 AS 削除ﾌﾗｸﾞ "
    xSql = xSql & "FROM [WC_調理工程表変更履歴] AS TEMP最新 WITH (NOLOCK) "
    xSql = xSql & "  LEFT JOIN [WC_調理工程表変更履歴] AS TEMP比較 WITH (NOLOCK) "
    xSql = xSql & "    ON TEMP最新.[SESSIONID] = TEMP比較.[SESSIONID] "
    xSql = xSql & "    AND TEMP最新.[作成日時] = TEMP比較.[作成日時] "
    xSql = xSql & "    AND TEMP最新.[サーバー名] = TEMP比較.[サーバー名] "
    xSql = xSql & "    AND TEMP最新.[表示内容ID] = TEMP比較.[表示内容ID] "
    xSql = xSql & "    AND TEMP最新.[枝番] = TEMP比較.[枝番] "
    xSql = xSql & "    AND TEMP比較.[世代] = ? "
    xSql = xSql & "WHERE"
    xSql = xSql & "  TEMP最新.[SESSIONID] = ? "
    xSql = xSql & "  AND TEMP最新.[作成日時] = ? "
    xSql = xSql & "  AND TEMP最新.[サーバー名] = ? "
    xSql = xSql & "  AND TEMP最新.[世代] = 0 "
    xSql = xSql & "  AND TEMP最新.[項目非表示化] = 0 "
    If apblnIsTenpo Then
        xSql = xSql & "  AND TEMP最新.[店舗非表示化] = 0 "
    End If
    xSql = xSql & "  AND TEMP最新.[カテゴリ番号] <> 9 "
    
    xSql = xSql & "UNION ALL "
    '削除された食材、削除された工程の取得
    xSql = xSql & "SELECT"
    xSql = xSql & "  TEMP比較_削除データ.[帳票項目名]"
    xSql = xSql & "  , '' AS 最新データ"
    xSql = xSql & "  , TEMP比較_削除データ.[入力値] AS 比較データ"
    xSql = xSql & "  , TEMP比較_削除データ.[カテゴリ番号]"
    xSql = xSql & "  , TEMP比較_削除データ.[項目No] AS 表示順"
    xSql = xSql & "  , TEMP比較_削除データ.[枝番]"
    xSql = xSql & "  , TEMP比較_削除データ.[帳票項目ID]"
    xSql = xSql & "  , TEMP比較_削除データ.[表示内容ID] "
    xSql = xSql & "  , TEMP比較_削除データ.[端数処理区分] "
    xSql = xSql & "  , TEMP比較_削除データ.[端数処理有効桁数] "
    xSql = xSql & "  , TEMP比較_削除データ.[出力書式] "
    xSql = xSql & "  , 1 AS 削除ﾌﾗｸﾞ "
    xSql = xSql & "FROM [WC_調理工程表変更履歴] AS TEMP比較_削除データ WITH (NOLOCK) "
    xSql = xSql & "WHERE"
    xSql = xSql & "  TEMP比較_削除データ.[SESSIONID] = ?"
    xSql = xSql & "  AND TEMP比較_削除データ.[作成日時] = ?"
    xSql = xSql & "  AND TEMP比較_削除データ.[サーバー名] = ?"
    xSql = xSql & "  AND TEMP比較_削除データ.[世代] = ? "
    xSql = xSql & "  AND TEMP比較_削除データ.[カテゴリ番号] in (" & P_CON_CATEGORY_NUMBER_USE_SHOKUZAI & "," & P_CON_CATEGORY_NUMBER_CHOURI_KOUTEI & ")"
    xSql = xSql & "  AND NOT EXISTS( "
    xSql = xSql & "    SELECT"
    xSql = xSql & "      * "
    xSql = xSql & "    FROM"
    xSql = xSql & "      [WC_調理工程表変更履歴] "
    xSql = xSql & "    WHERE"
    xSql = xSql & "      [SESSIONID] = TEMP比較_削除データ.[SESSIONID] "
    xSql = xSql & "      AND [作成日時] = TEMP比較_削除データ.[作成日時] "
    xSql = xSql & "      AND [サーバー名] = TEMP比較_削除データ.[サーバー名] "
    xSql = xSql & "      AND [世代] = 0 "
    xSql = xSql & "      AND [カテゴリ番号] = TEMP比較_削除データ.[カテゴリ番号] "
    xSql = xSql & "      AND [枝番] = TEMP比較_削除データ.[枝番]"
    xSql = xSql & "  ) "
    xSql = xSql & "  AND TEMP比較_削除データ.[項目非表示化] = 0 "
    If apblnIsTenpo Then
        xSql = xSql & "  AND TEMP比較_削除データ.[店舗非表示化] = 0 "
    End If
    
    xSql = xSql & "ORDER BY"
    xSql = xSql & "  [カテゴリ番号]"
    xSql = xSql & "  , [枝番]"
    xSql = xSql & "  , [表示順]"
    xSql = xSql & "  , [表示内容ID]"

    Call xParameterList.AddVarchar(apstrRirekiKoukaiDatetime_0, 20)   '公開日時(最新), varchar(19)
    Call xParameterList.AddVarchar(xCompareKoukaiDatetime, 20)   '公開日時(比較), varchar(19)
    Call xParameterList.AddNumeric(vlngCompareGeneration, 1, 0)   '比較データの世代, Numeric(1, 0)
    
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(vlngCompareGeneration, 1, 0)   '比較データの世代, Numeric(1, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(default_vbsfunction.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngErrorCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function
%>
