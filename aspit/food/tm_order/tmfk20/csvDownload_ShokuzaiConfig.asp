<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk20/include_ajax.asp"-->
<%
'************************************************************************
'*  ファイル名	: csvDownload_ShokuzaiConfig.asp
'*  機能概要	: 食材設定のCSVダウンロード処理
'*  備考		: 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'************************************************************************
    Const P_CON_UNIT_COUNT = 1000
	Dim xlngOutputDataCount
    Dim xIdx

	agstrLogName		    = cfRequestToCStr("hidLogName")
    apstrWorkCreateDate     = cfRequestToCStr("strWorkCreateDate_CSV")

    aplngKensakuKijunKubun  = cfRequestToCLng("hidKensakuKijunKubun_CSV", 0)
    apblnEnabledZaiko       = cfRequestToCLng("hidEnabledZaiko_CSV", 0)

    apintSortOrder          = cfRequestToCLng("hidSortOrder_CSV", 0)
    aplngOutputCondition    = cfRequestToCLng("hidOutputCondition_CSV", 0)
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
    Call csCollectOperationLog("食材設定CSVダウンロード実施")
    Call csOutputLogDebug("MAIN(csvDownload_ShokuzaiConfig.asp)", "CSVダウンロード開始", agblnDebugMode)

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
        Call csOutputLogDebug("MAIN(csvDownload_ShokuzaiConfig.asp)", "DB接続失敗", agblnDebugMode)
		Response.End
	End If

	'--------------------------------------------------
	' 件数取得
	'--------------------------------------------------
    xlngOutputDataCount = afGetCSVOutputDataCount()
	
	
	'--------------------------------------------------------
	' HTTPレスポンスの生成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "application/octet-stream"
	Response.AddHeader "Content-disposition", "attachment; filename=" & P_CON_CSV_FILENAME

    Call asWriteHeader(vbCrLf)
    For xIdx = 0 To (xlngOutputDataCount / P_CON_UNIT_COUNT) 

        If Not(afGetCSVOutputData_FromTo(xIdx * P_CON_UNIT_COUNT, (xIdx + 1) * P_CON_UNIT_COUNT)) Then
            Response.End
        End If
        Call asWriteData(vbCrLf)
    Next

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	Response.End()


Function afGetCSVOutputDataCount()
'************************************************************************
'*  関数名      : afGetCSVOutputDataCount()
'*  機能概要    : 出力データ件数の取得
'*  引数        : なし
'*  戻り値      : 件数
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************

	Dim xSql
	Dim xParameterList
    Dim xobjResult
    afGetCSVOutputDataCount = 0
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT TOP 1 [行番号] "
    xSql = xSql & "  FROM [WM_食材設定状況確認] WITH(NOLOCK) "
    xSql = xSql & "WHERE  "
    xSql = xSql & "  [SESSIONID] = ? "
    xSql = xSql & "  AND [作成日時] = ? "
    xSql = xSql & "  AND [サーバー名] = ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "   [行番号] DESC "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)

    Set xobjResult = cfSelectArrayData(xSql, xParameterList, "afGetCSVOutputDataCount(csvDownload_ShokuzaiConfig.asp)")
    Select Case xobjResult.Code
        Case SQL_SUCCESS
            afGetCSVOutputDataCount = cLng(xobjResult.RecordTbl(0, 0))
        Case Else
            'SQL_NG
            If xobjResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
    End Select

    Set xParameterList = Nothing
End Function

Function afGetCSVOutputData_FromTo(ByVal aplngFromNo, ByVal aplngToNo)
'************************************************************************
'*  関数名      : afGetCSVOutputData_FromTo()
'*  機能概要    : 出力データ取得
'*  引数        : aplngFromNo：行番号（FROM）
'*              : aplngToNo  ：行番号（TO）
'*  戻り値      : TRUE（正常）／FALSE（エラー）
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	'--------------------------------------------------
	' CSVデータ取得
	'--------------------------------------------------
    afGetCSVOutputData_FromTo = False
	Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[企業食材CD] "
    xSql = xSql & "      ,[業者食材CD] "
    xSql = xSql & "      ,[業態CD] "
    xSql = xSql & "      ,[地区CD] "
    xSql = xSql & "      ,[食材ID] "
    xSql = xSql & "      ,[店舗名称] "
    xSql = xSql & "      ,[食材名称] "
    xSql = xSql & "      ,[業態名称] "
    xSql = xSql & "      ,[半製品区分] "
    xSql = xSql & "      ,[承認ステータス] "
    xSql = xSql & "      ,[単価] "
    xSql = xSql & "      ,[本部売価] "
    xSql = xSql & "      ,[店舗売価] "
    xSql = xSql & "      ,[単価単位] "
    xSql = xSql & "      ,[発注単位] "
    xSql = xSql & "      ,[発注入数] "
    xSql = xSql & "      ,[発注単価] "
    xSql = xSql & "      ,[仕入先CD] "
    xSql = xSql & "      ,[仕入先名称] "
    xSql = xSql & "      ,[配送部門CD] "
    xSql = xSql & "      ,[配送部門名称] "
    xSql = xSql & "      ,[営業所CD] "
    xSql = xSql & "      ,[営業所名称] "
    xSql = xSql & "      ,[店舗仕入先選択存在ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[業態不使用ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[店舗不使用ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[仕入先取引終了日] "
    xSql = xSql & "      ,[取扱開始日] "
    xSql = xSql & "      ,[取扱終了日_食材ﾏｽﾀ] "
    xSql = xSql & "      ,[取扱終了日_発注仕入] "
    xSql = xSql & "      ,[取扱終了日_在庫] "
    xSql = xSql & "      ,[店舗終了日ﾌﾗｸﾞ_発注] "
    xSql = xSql & "      ,[店舗終了日ﾌﾗｸﾞ_在庫] "
    xSql = xSql & "      ,[OB登録] "
    xSql = xSql & "      ,[発注分類CD] "
    xSql = xSql & "      ,[発注分類名称] "
    xSql = xSql & "      ,[企業食材マスタ関連付けﾌﾗｸﾞ] "
    xSql = xSql & "      ,[大分類CD] "
    xSql = xSql & "      ,[中分類CD] "
    xSql = xSql & "      ,[更新日] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "      ,[行番号] "
    xSql = xSql & "  FROM [WM_食材設定状況確認] WITH(NOLOCK) "
    xSql = xSql & "WHERE  "
    xSql = xSql & "  [SESSIONID] = ? "
    xSql = xSql & "  AND [作成日時] = ? "
    xSql = xSql & "  AND [サーバー名] = ? "
    xSql = xSql & "  AND [行番号] >= ? "
    xSql = xSql & "  AND [行番号] < ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "   [行番号] "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngFromNo, 6, 0)       '行番号, numeric(6, 0)
    Call xParameterList.AddNumeric(aplngToNo, 6, 0)         '行番号, numeric(6, 0)

    'タイムアウト値変更（120秒）
    xParameterList.CommandTimeout = SQL_TIMEOUT

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "MAIN(csvDownload_ShokuzaiConfig.asp)")
    Select Case apMeisaiDBResult.Code
        Case SQL_SUCCESS
            Call csOutputLogDebug("MAIN(csvDownload_ShokuzaiConfig.asp)", "SQL発行OK：" & xSql, agblnDebugMode)
            afGetCSVOutputData_FromTo = True
        Case Else
            'SQL_NG
            Call csOutputLogDebug("MAIN(csvDownload_ShokuzaiConfig.asp)", "SQLエラー：エラーコード：" & apMeisaiDBResult.Code, agblnDebugMode)
            If apMeisaiDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
    End Select
    Set xParameterList = Nothing

End Function


Sub asWriteHeader(ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : asWriteHeader()
'*  機能概要    : ヘッダ出力（振り分け処理）
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xlngOutputDataON    '項目ごとの出力有無判定
    Dim xstrLine
    xstrLine = ""
    xlngOutputDataON = 0
    For xIdx = 0 to UBound(aparrCSVTitle)      '出力する項目の範囲

		If xIdx > 0 And xlngOutputDataON = 1 Then
            '２件目以降、前カラムが出力されていれば、セパレータ記載
			xstrLine = xstrLine & ","
		End If

        '【１．出力有無判定】
        xlngOutputDataON = afCheck_CsvColumunOutput(xIdx)

        '【２．タイトル項目】
        If xlngOutputDataON = 1 Then
            xstrLine = xstrLine & aparrCSVTitle(xIdx)
        End If
    Next
    Call Response.Write(xstrLine & vstrLineEnd)

End Sub


Sub asWriteData(ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : asWriteData()
'*  機能概要    : データ部出力
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xstrLine
    If apMeisaiDBResult.RecordCnt = 0 Then
		'データ無し
	Else
		For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            If xIdx > 0 Then
                xstrLine = xstrLine & ","
            End If
    		Response.Write afReadLine(vstrLineEnd, xIdx)
		Next
	End If

End Sub


Function afReadLine(ByVal vstrLineEnd, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub afReadLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*              : ByVal vIdx        : SQLヒット行
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	Dim xIdx                '項目数カウンタ
    Dim xlngOutputDataON    '項目ごとの出力有無判定
	Dim xstrLine
    Dim xstrData
    Dim xlngStatus

	xstrLine = ""
    xlngOutputDataON = 0
	For xIdx = 0 To UBound(aparrCSVTitle)   'CSVのヘッダタイトル配列と同じ回数ループ
        xstrData = ""
		If xIdx > 0 And xlngOutputDataON = 1 Then
            '２件目以降、前カラムが出力されていれば、セパレータ記載
			xstrLine = xstrLine & ","
		End If

        '【１．出力有無判定】
        xlngOutputDataON = afCheck_CsvColumunOutput(xIdx)

        '【２．項目編集】
        If xlngOutputDataON = 1 Then
            '基本は「aparrOutputColumun」に定義している項目を取得
            xstrData = apMeisaiDBResult.Recordtbl(aparrOutputColumun(xIdx), vIdx)

            '特殊編集処理
            Select Case xIdx
                Case 5          '発注分類CD
                    '文字列の右４桁を切って、それを数値（頭ゼロとって）、さらに文字列で出力
                    xstrData = cStr(cLng(Right("0000" & xstrData, 4)))
                Case 7, 8       '食材CD
                    If xstrData <> "" Then
                        xstrData = "[" & xstrData & "]"
                    End If
                Case 10         '承認ステータス
                    If xstrData < "0" Or xstrData > "9" Then
                        xstrData = ""
                    Else
                        xlngStatus = cLng(xstrData)
                        xstrData = aparrApproveStatusNameJyoken(xlngStatus)
                    End If
                Case 15             '発注単価
                    Dim xlngTanka
                    Dim xlngIrisu
                    xlngTanka = cLng(apMeisaiDBResult.Recordtbl(P_CON_MEISAI_IDX_UNIT_PRICE, vIdx))
                    xlngIrisu = cLng(apMeisaiDBResult.Recordtbl(P_CON_MEISAI_IDX_HACCHU_IRISU, vIdx))
                    xstrData  = cStr(xlngTanka * xlngIrisu)
                Case 22, 25         '店舗仕入先選択存在ﾌﾗｸﾞ、食材仕入先設定
                    If xstrData = False Then
                        xstrData = "設定無し"
                    Else
                        xstrData = ""
                    End If
                Case 24         '使用食材選択
                    '複数項目使用のためデータとりなおし
                    Dim xblnGyotaiNoUse
                    Dim xblnTenpoNoUse
                    xblnGyotaiNoUse = apMeisaiDBResult.Recordtbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx)
                    xblnTenpoNoUse  = apMeisaiDBResult.Recordtbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG,  vIdx)
                    If xblnGyotaiNoUse And xblnTenpoNoUse Then
                        xstrData = P_CON_SHOKUZAI_NOUSE_DOUBLE
                    ElseIf xblnGyotaiNoUse = False And xblnTenpoNoUse Then
                        If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
                            xstrData = P_CON_SHOKUZAI_NOUSE_A_PORTION
                        Else
                            xstrData = P_CON_SHOKUZAI_NOUSE_TENPO_ONLY
                        End If
                    ElseIf xblnGyotaiNoUse And xblnTenpoNoUse = False Then
                        xstrData = P_CON_SHOKUZAI_NOUSE_GYOTAI_ONLY
                    Else
                        xstrData = ""
                    End If
                Case 28         '発注仕入取扱終了日
                    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
                        If cLng(apMeisaiDBResult.Recordtbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU,vIdx)) = 1 Then
                            xstrData = xstrData & "（" & P_CON_END_A_PORTION_OF_TENPO & "）"
                        End If
                    End If
                Case 29         '在庫取扱終了日
                    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
                        If cLng(apMeisaiDBResult.Recordtbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO,vIdx)) = 1 Then
                            xstrData = xstrData & "（" & P_CON_END_A_PORTION_OF_TENPO & "）"
                        End If
                    End If
                Case 30         'OB登録
                    If xstrData Then
                        xstrData = P_CON_OB_REGISTRATION_EXISTS
                    Else
                        xstrData = ""
                    End If
            End Select
            xstrLine = xstrLine & xstrData
        End If
    Next

	afReadLine = xstrLine & vstrLineEnd
End Function

Function afCheck_CsvColumunOutput(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afCheck_CsvColumunOutput()
'*  機能概要    : CSV項目の出力有無判定
'*  引数        : ByVal vIdx        : 項目の順番
'*  戻り値      : 0：出力なし／1：出力あり
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xlngOutputDataON    '項目ごとの出力有無判定

    afCheck_CsvColumunOutput = 0
    '【１．出力有無判定】
    Select Case vIdx
        Case 1, 2       '店舗CD、店舗名称
            '店舗・食材基準時のみ
            If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
                xlngOutputDataON = 1
            End If
        Case 3, 4       '業態CD、業態名称
            '業態基準時のみ
            If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
                xlngOutputDataON = 1
            End If
        Case 5, 6       '発注分類CD、発注分類名称
            'ｵｰﾀﾞｰﾌﾞｯｸ、食材単位の場合のみ
            If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
                apintSortOrder = P_CON_SORT_OB_PRIORITY Then
                xlngOutputDataON = 1
            End If
        Case 18, 19     '配送部門CD、配送部門名称
            '本部ログイン時のみ
            If apstrWkComType = CON_HONBU Then
                xlngOutputDataON = 1
            End If
        Case 20, 21, 25 '営業所CD、営業所名称、食材仕入先設定
            '仕入先ログイン時のみ
            If apstrWkComType = CON_SIIRE Then
                xlngOutputDataON = 1
            End If
        Case 29         '在庫取扱終了日
            '在庫有り時のみ
            If apblnEnabledZaiko = 1 Then
                xlngOutputDataON = 1
            End If
        Case Else
            'その他
            xlngOutputDataON = 1
    End Select

    afCheck_CsvColumunOutput = xlngOutputDataON

End Function

Function afGetStringByTorikomiUmu(byVal vstrBase, byVal vobjTorikomi, byVal vlngStatus)
'************************************************************************
'*  関数名      : Function afGetStringByTorikomiUmu()
'*  機能概要    : CSVの文字変換、取込設定をもとに詳細ﾌﾗｸﾞ設定
'*  引数        : ByVal vstrBase      : 詳細ﾌﾗｸﾞの値
'*              : ByVal vobjTorikomi  : 取込設定の有無（NULLがあるのでOBJ）
'*              : ByVal vngStatus     : 対象のｽﾃｰﾀｽ値
'*  戻り値      : 文字列
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************    
    afGetStringByTorikomiUmu = vstrBase

    If IsNull(vobjTorikomi) Then
        'NULL→全店準拠
        afGetStringByTorikomiUmu = aparrStatusName(P_CON_STATUS_FOLLOW_ZENTEN)
    Else
        If vlngStatus = P_CON_STATUS_FOLLOW_ZENTEN Then
            'ステータスが全店準拠でも全店準拠
            afGetStringByTorikomiUmu = aparrStatusName(P_CON_STATUS_FOLLOW_ZENTEN)
        ElseIf cLng(vobjTorikomi) = P_CON_KUBUN_NO_USE Or cLng(vobjTorikomi) = P_CON_KUBUN_NOT_COVERED Then
            afGetStringByTorikomiUmu = "無効"
        End If
    End If
End Function

%>
