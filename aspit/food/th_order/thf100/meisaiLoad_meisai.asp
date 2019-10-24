<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf100/include_ajax.asp"-->
<!--#INCLUDE FILE="../thf100/meisaiLoad_meisai_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 旧：meisai_ajax_search.asp
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.10.23 MonitorLog出力 by 森川
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 部門選択対応、レスポンス改善 by 吉村
'*              : Rev 16.11.9  No.16_028 スマホ一発発注　他 リリース後対応 by 吉村
'*              : Rev 17.2.8   配送部門の即受け分が表示されないバグ対応 by 高木
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************
    
    Call csMonitorLog("meisaiLoad_meisai.asp", "START")
    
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
    apstrLogName                    = apRequestDataMap.GetStr("strLogName")
    apstrHachubiChangeTime          = apRequestDataMap.GetStr("strHachubiChangeTime")           '発注日切替時刻
    apintReqTenpoCd                 = apRequestDataMap.GetLng("hidTenpoCD", 0)                  '店舗コード
    apintReqBumonCd                 = apRequestDataMap.GetLng("lngBumonCd", 0)                  '部門コード(※Rev 16.9.8からは画面指定値)
    apintReqZenBumonFlag            = apRequestDataMap.GetLng("lngZenBumonFlag", 0)             '全部門フラグ
    apstrReqHatchuSoteibi           = apRequestDataMap.GetStr("strHacchuSouteiDate")            '発注想定日
    apstrBaseDay                    = apRequestDataMap.GetStr("strBaseDate")                    '基点日
    aplngShiiresakiGroupCd          = apRequestDataMap.GetLng("lngHacchuShiiresakiGroup", 0)    '仕入先グループCD
    apstrShiiresaki                 = apRequestDataMap.GetStr("strShiiresaki")                  '仕入先 or 配送部門
    apstrReqHaisoPatternCD          = apRequestDataMap.GetStr("lngHaisouPatternCd")             '配送パターンCD（※…空:選択なし、0:基本配送）
    aplngDisplayCount               = apRequestDataMap.GetLng("lngDisplayCount", 10)            '表示件数
    apblnShowTuikaHaisouDesc        = apRequestDataMap.GetBool("blnShowTuikaHaisouDesc")        '追加配送関連項目画面説明の表示可否
    apstrSourceId                   = apRequestDataMap.GetStr("strSourceId")                    'イベント起動元ID
    aplngRcdNumber                  = apRequestDataMap.GetLng("lngRcdNumber", 0)                'レコード位置
    aplngPageHoukou                 = apRequestDataMap.GetLng("lngPageHoukou", 0)               'ページ方向
    apstrHachubi                    = apRequestDataMap.GetStr("strHachubi")                     '発注日
    apstrReqWorkCreateDateTime_THF100   = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())    '発注状況一覧ワーク作成日時
    apintDefault_ErrCd  = G_CON_RESULT_CODE_SUCCESSFUL
    agblnDebugMode      = apblnConst_DebugMode
    agstrLogName        = apstrLogName
    aplngShiiresakiType = cfTryCLng(Left(apstrShiiresaki, 1), 0)
    Select Case aplngShiiresakiType
    Case P_CON_SHIIRESAKI_TYPE_SHIIRESAKI
        apstrReqShiiresakiCD = Mid(apstrShiiresaki, 2)
        apstrReqHaisoBumonCD = ""
    Case P_CON_SHIIRESAKI_TYPE_HAISOUBUMON
        apstrReqShiiresakiCD = ""
        apstrReqHaisoBumonCD = Mid(apstrShiiresaki, 2)
    Case Else
        apstrReqShiiresakiCD = ""
        apstrReqHaisoBumonCD = ""
    End Select
    
    Call csWriteDebugLog("(meisaiLoad_meisai.asp)", "apstrSourceId=" & apstrSourceId)
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apstrSourceId = "" Then
            '操作監視履歴作成処理（開始）
            Call cfSrchWriteLog_Param(apstrReqWorkCreateDateTime_THF100)
        End If
        
        'メイン処理呼び出し
        Call asAjaxMain()
        
        If apstrSourceId = "" Then
            '操作監視履歴作成処理（終了）
            Call cfSrchWriteEndLog_Param(apstrReqWorkCreateDateTime_THF100)
        End If
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL Then
        '★画面遷移時戻ってくるためにPageMoveUtilにデータを設定する
        Set apPageMoveUtil = New PageMoveUtil
        Call apPageMoveUtil.SetItem("strHachubiChangeTime", apstrHachubiChangeTime)
        Call apPageMoveUtil.SetItem("hidTenpoCD", apRequestDataMap.GetStr("hidTenpoCD"))
        Call apPageMoveUtil.SetItem("hidBumonCD", apRequestDataMap.GetStr("hidBumonCD"))
        Call apPageMoveUtil.SetItem("lngBumonCd", apintReqBumonCd)
        Call apPageMoveUtil.SetItem("lngZenBumonFlag", apintReqZenBumonFlag)
        Call apPageMoveUtil.SetItem("strHacchuSouteiDate", apstrReqHatchuSoteibi)
        Call apPageMoveUtil.SetItem("strBaseDate", apstrBaseDay)
        Call apPageMoveUtil.SetItem("lngHacchuShiiresakiGroup", aplngShiiresakiGroupCd)
        Call apPageMoveUtil.SetItem("strShiiresaki", apstrShiiresaki)
        Call apPageMoveUtil.SetItem("lngHaisouPatternCd", apstrReqHaisoPatternCD)
        Call apPageMoveUtil.SetItem("lngDisplayCount", aplngDisplayCount)
        Call apPageMoveUtil.SetBoolItem("blnShowTuikaHaisouDesc", apblnShowTuikaHaisouDesc)
        Call apPageMoveUtil.SetItem("lngRcdNumber", aplngRcdNumber)
        Call apPageMoveUtil.SetItem("lngPageHoukou", aplngPageHoukou)
        Call apPageMoveUtil.SetItem("strHachubi", apstrHachubi)
        Call apPageMoveUtil.SetItem("strWorkCreateDate", apstrReqWorkCreateDateTime_THF100)
        Call csWriteDebugLog("(meisaiLoad_meisai.asp)", "apPageMoveUtil.GetStringPageInfo()=" & apPageMoveUtil.GetStringPageInfo())
        
        '検索結果明細画面HTMLを出力する
        Call asCreateHtml_Meisai_Search()
        Set apPageMoveUtil = Nothing
    Else
        Select Case apintDefault_ErrCd
        Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE    'エラー（リトライ可能）
            Response.Write("retry_possible")
        Case G_CON_RESULT_CODE_NO_DATA          '検索結果無し
            Response.Write("data_none")
        Case P_CON_MEISAI_KENSAKU_SENTAKU_NONE  '選択データなし
            Response.Write("check_none")
        Case Else
            Response.Write("err")
        End Select
    End If
    Set apRequestDataMap = Nothing
    Call csMonitorLog("meisaiLoad_meisai.asp", "END" & vbCrLf)
    
    Call csWriteDebugLog("(meisaiLoad_meisai.asp)", "apintDefault_ErrCd=" & apintDefault_ErrCd & vbCrLf & vbCrLf)

'************************************************************************
'*  関数名      : asAjaxMain()
'*  機能概要    : メイン
'*  引数        : 無し
'*  備考        : 旧：asMain
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 戻り値-88への対応 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 部門選択対応、レスポンス改善 by 吉村
'*              : Rev 16.11.9  No.16_028 スマホ一発発注　他 リリース後対応 by 吉村
'************************************************************************
Sub asAjaxMain()
    
    Call csMonitorLog("meisaiLoad_meisai.asp", "asAjaxMain")
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        Set apObjVbs_Order = New vbs_order_cpt
        Call apObjVbs_Order.SetRequiredItem(apstrLogName, apblnConst_DebugMode)
        If Not afInsertWork_MeisaiSearch() Then
            Set apObjVbs_Order = Nothing
            Exit Sub
        End If
        Set apObjVbs_Order = Nothing
    ElseIf apstrSourceId = "FromTHF020" Then
        '--------------------------------------------------------
        ' 現在のワークテーブルを件数・金額だけ更新して使う
        '--------------------------------------------------------
        If Not afUpdateWork_KensuKingaku() Then
            Exit Sub
        End If
    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映（※配送パターンリスト未登録ならばそれも登録）
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWkData() Then
        Exit Sub
    End If
    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRecordCount
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WH_発注状況一覧2014] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecordCount, "afDeleteWork_MeisaiSearch(meisaiLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 旧：asMainの処理を移動して大幅に整理
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    
    afInsertWork_MeisaiSearch = False
    
    '・発注日を取得
    apstrNowDate = cfSetDatetime()
    If Mid(apstrNowDate, 12, 5) <= apstrHachubiChangeTime Then
        'システム時刻 ≦ "04:00"→前日
        apstrHachubi = cfFormatDateYMD(DateAdd("d", -1, CDate(apstrNowDate)))
    Else
        'システム時刻 ＞ "04:00"→当日
        apstrHachubi = Left(apstrNowDate,10)
    End If
    
    '■■■■■操作ログ出力(検索開始時)■■■■■
    Call asPutUserActionLog_Search_Start(aplngDisplayCount, apstrHachubi, apstrBaseDay, apintReqTenpoCd, apintReqBumonCd, "")
    
    '検索結果をワークテーブルに登録
    If aplngShiiresakiType = P_CON_SHIIRESAKI_TYPE_ALL Or aplngShiiresakiType = P_CON_SHIIRESAKI_TYPE_HAISOUBUMON Then
        '・配送部門の検索結果をワークテーブルに登録
        If Not afInsertWork_MeisaiSearch_Sub(P_CON_SHIIRESAKI_TYPE_HAISOUBUMON) Then
            Exit Function
        End If
    End If
    If aplngShiiresakiType = P_CON_SHIIRESAKI_TYPE_ALL Or aplngShiiresakiType = P_CON_SHIIRESAKI_TYPE_SHIIRESAKI Then
        '・仕入先の検索結果をワークテーブルに登録
        If Not afInsertWork_MeisaiSearch_Sub(P_CON_SHIIRESAKI_TYPE_SHIIRESAKI) Then
            Exit Function
        End If
    End If
    
    '行番号を採番
    If Not afUpdateWork_RowNumber() Then
        Exit Function
    End If
    
    '先頭ページ分のデータを取得し、納品日などのデータを設定
    If Not afUpdateWork_ForMeisaiData(1, aplngDisplayCount) Then
        Exit Function
    End If
    
    afInsertWork_MeisaiSearch = True
    
End Function


'******
'*----- afInsertWork_MeisaiSearch から呼ばれる関数群ココカラ
'******

Function afInsertWork_MeisaiSearch_Sub(ByVal vlngShiiresakiType)
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Sub
'*  機能概要    : 仕入先 or 配送部門の検索結果をワークテーブルに登録
'*  引数        : ByVal vlngShiiresakiType : 仕入先 or 配送部門
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 旧：asMainの処理を移動して大幅に整理
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xHaisoPatternList_Normal()  '配送パターン(通常配送)
    Dim xHaisoPatternList_Tuika()   '配送パターン(追加配送)
    Dim xTempCount  '件数の一時変数
    
    afInsertWork_MeisaiSearch_Sub = False
    
    Call csWriteDebugLog("afInsertWork_MeisaiSearch_Sub(meisaiLoad_meisai.asp)", "vlngShiiresakiType=" & vlngShiiresakiType)
    
    '--------------------------------------------------------
    ' 通常配送データ
    '--------------------------------------------------------
    '・配送パターンデータ取得
    If Not afGetHaisoPatternDetail_Normal(vlngShiiresakiType, xHaisoPatternList_Normal, xTempCount) Then
        Exit Function
    End If
    If xTempCount <= 0 Then
        'データ無し
        afInsertWork_MeisaiSearch_Sub = True
        Exit Function
    End If
    '・配送パターンリストを[WH_発注状況一覧2014]へ登録
    If Not afInsertWork_ByHaisouPatternList(vlngShiiresakiType, P_CON_TUIKAHAISO_KUBUN_NORMAL, xHaisoPatternList_Normal) Then
        Exit Function
    End If
    
    
    
    '--------------------------------------------------------
    ' 追加配送データ
    '--------------------------------------------------------
    '・追加配送パターンデータ取得
    If Not afGetHaisoPatternDetail_Tuika(vlngShiiresakiType, xHaisoPatternList_Tuika, xTempCount) Then
        Exit Function
    End If
    If xTempCount <= 0 Then
        'データ無し
        afInsertWork_MeisaiSearch_Sub = True
        Exit Function
    End If
    '・配送パターンリストを[WH_発注状況一覧2014]へ登録
    If Not afInsertWork_ByHaisouPatternList(vlngShiiresakiType, P_CON_TUIKAHAISO_KUBUN_ADDITIONAL, xHaisoPatternList_Tuika) Then
        Exit Function
    End If
    
    afInsertWork_MeisaiSearch_Sub = True
    
End Function


Function afGetHaisoPatternDetail_Normal(ByVal vlngShiiresakiType, ByRef rHaisoPatternList(), ByRef rTempCount)
'************************************************************************
'*  関数名      : Function afGetHaisoPatternDetail_Normal
'*  機能概要    : 通常配送パターンデータ取得
'*  引数        : ByVal vlngShiiresakiType : 仕入先 or 配送部門(IN)
'*              : ByVal rHaisoPatternList  : 配送パターンデータ（臨時締時間設定区分）(OUT)
'*              :       rHaisoPatternList( 0, xIdx) : 仕入先CD or 配送部門CD
'*              :       rHaisoPatternList( 1, xIdx) : 配送ﾊﾟﾀｰﾝCD
'*              :       rHaisoPatternList( 2, xIdx) : 配送ﾊﾟﾀｰﾝ営業所CD or 配送ﾊﾟﾀｰﾝ地区CD
'*              :       rHaisoPatternList( 3, xIdx) : 配送ﾊﾟﾀｰﾝ店舗CD
'*              :       rHaisoPatternList( 4, xIdx) : 祝祭日休業設定
'*              :       rHaisoPatternList( 5, xIdx) : 仕入先名 or 配送部門名
'*              :       rHaisoPatternList( 6, xIdx) : 店舗営業所CD or 店舗地区CD
'*              :       rHaisoPatternList( 7, xIdx) : 配送区分(1 or 2)
'*              :       rHaisoPatternList( 8, xIdx) : 配送ﾊﾟﾀｰﾝ名称
'*              :       rHaisoPatternList( 9, xIdx) : 取引終了日
'*              :       rHaisoPatternList(10, xIdx) : 優先順位
'*              :       rHaisoPatternList(11, xIdx) : 納品日1
'*              :       rHaisoPatternList(12, xIdx) : 納品日2
'*              :       rHaisoPatternList(13, xIdx) : 納品日3
'*              :       rHaisoPatternList(14, xIdx) : 納品日4
'*              :       rHaisoPatternList(15, xIdx) : 納品日5
'*              :       rHaisoPatternList(16, xIdx) : 納品日6
'*              :       rHaisoPatternList(17, xIdx) : 納品日7
'*              : ByRef rTempCount              : 件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    
    afGetHaisoPatternDetail_Normal = False
    
    Select Case vlngShiiresakiType
    Case P_CON_SHIIRESAKI_TYPE_SHIIRESAKI
        '・仕入先データ取得
        Call csWriteDebugLog("afGetHaisoPatternDetail_Normal(meisaiLoad_meisai.asp)", "cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup(" & aplngLogonKigyoCd & ", " & apintReqTenpoCd & ", " & apintReqBumonCd & ", """ & apstrReqHatchuSoteibi & """, " & aplngShiiresakiGroupCd & ", """ & apstrReqShiiresakiCD & """, """ & apstrReqHaisoPatternCD & """, """", rHaisoPatternList)")
        rTempCount = apObjVbs_Order.cfGetShiiresakiHaisoPatternDetail_ShiiresakiGroup(aplngLogonKigyoCd _
                                                                                     ,apintReqTenpoCd _
                                                                                     ,apintReqBumonCd _
                                                                                     ,apstrReqHatchuSoteibi _
                                                                                     ,aplngShiiresakiGroupCd _
                                                                                     ,apstrReqShiiresakiCD _
                                                                                     ,apstrReqHaisoPatternCD _
                                                                                     ,"" _
                                                                                     ,rHaisoPatternList)
    Case P_CON_SHIIRESAKI_TYPE_HAISOUBUMON
        '・配送部門データ取得
        Call csWriteDebugLog("afGetHaisoPatternDetail_Normal(meisaiLoad_meisai.asp)", "cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup(" & aplngLogonKigyoCd & ", " & apintReqTenpoCd & ", " & apintReqBumonCd & ", """ & apstrReqHatchuSoteibi & """, " & aplngShiiresakiGroupCd & ", """ & apstrReqHaisoBumonCD & """, """ & apstrReqHaisoPatternCD & """, """", rHaisoPatternList)")
        rTempCount = apObjVbs_Order.cfGetHaisobumonHaisoPatternDetail_ShiiresakiGroup(aplngLogonKigyoCd _
                                                                                     ,apintReqTenpoCd _
                                                                                     ,apintReqBumonCd _
                                                                                     ,apstrReqHatchuSoteibi _
                                                                                     ,aplngShiiresakiGroupCd _
                                                                                     ,apstrReqHaisoBumonCD _
                                                                                     ,apstrReqHaisoPatternCD _
                                                                                     ,"" _
                                                                                     ,rHaisoPatternList)
    End Select
    
    Select Case rTempCount
    Case -99
        '処理エラー
        Call csWriteErrorLog("afGetHaisoPatternDetail_Normal(meisaiLoad_meisai.asp)", "処理エラー：vlngShiiresakiType=" & vlngShiiresakiType & ", apintReqTenpoCd=" & apintReqTenpoCd & _
                                ", apintReqBumonCd=" & apintReqBumonCd & ", apstrReqHatchuSoteibi=" & apstrReqHatchuSoteibi & ", aplngShiiresakiGroupCd=" & aplngShiiresakiGroupCd & _
                                ", apstrReqShiiresakiCD=" & apstrReqShiiresakiCD & ", apstrReqHaisoBumonCD=" & apstrReqHaisoBumonCD & ", apstrReqHaisoPatternCD=" & apstrReqHaisoPatternCD)
        apintDefault_ErrCd = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    Case 0
        'データ無し
    Case Else
        'データ有り
    End Select
    
    afGetHaisoPatternDetail_Normal = True
    
End Function


Function afGetHaisoPatternDetail_Tuika(ByVal vlngShiiresakiType, ByRef rHaisoPatternList_Tuika, ByRef rTempCount)
'************************************************************************
'*  関数名      : Function afGetHaisoPatternDetail_Tuika
'*  機能概要    : 追加配送パターンデータ取得
'*  引数        : ByVal vlngShiiresakiType      : 仕入先 or 配送部門(IN)
'*              : ByRef rHaisoPatternList_Tuika : 追加配送パターンデータ(OUT)
'*              :       rHaisoPatternList_Tuika( 0, xIdx) : 仕入先CD or 配送部門CD
'*              :       rHaisoPatternList_Tuika( 1, xIdx) : 配送ﾊﾟﾀｰﾝCD
'*              :       rHaisoPatternList_Tuika( 2, xIdx) : 配送ﾊﾟﾀｰﾝ営業所CD or 配送ﾊﾟﾀｰﾝ地区CD
'*              :       rHaisoPatternList_Tuika( 3, xIdx) : 配送ﾊﾟﾀｰﾝ店舗CD
'*              :       rHaisoPatternList_Tuika( 4, xIdx) : 祝祭日休業設定
'*              :       rHaisoPatternList_Tuika( 5, xIdx) : 仕入先名 or 配送部門名
'*              :       rHaisoPatternList_Tuika( 6, xIdx) : 店舗営業所CD or 店舗地区CD
'*              :       rHaisoPatternList_Tuika( 7, xIdx) : 配送区分(1 or 2)
'*              :       rHaisoPatternList_Tuika( 8, xIdx) : 配送ﾊﾟﾀｰﾝ名称
'*              :       rHaisoPatternList_Tuika( 9, xIdx) : 取引終了日
'*              :       rHaisoPatternList_Tuika(10, xIdx) : 優先順位
'*              :       rHaisoPatternList_Tuika(11, xIdx) : 納品日1
'*              :       rHaisoPatternList_Tuika(12, xIdx) : 納品日2
'*              :       rHaisoPatternList_Tuika(13, xIdx) : 納品日3
'*              :       rHaisoPatternList_Tuika(14, xIdx) : 納品日4
'*              :       rHaisoPatternList_Tuika(15, xIdx) : 納品日5
'*              :       rHaisoPatternList_Tuika(16, xIdx) : 納品日6
'*              :       rHaisoPatternList_Tuika(17, xIdx) : 納品日7
'*              : ByRef rTempCount              : 件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : afGetShiiresakiHaisoPatternDetail_Tuikaおよび、afGetHaisobumonHaisoPatternDetail_Tuikaを元に作成
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 17.2.8   配送部門の即受け分が表示されないバグ対応 by 高木
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetHaisoPatternDetail_Tuika = False
    
    Call csMonitorLog("meisaiLoad_meisai.asp", "afGetHaisoPatternDetail_Tuika")
    
    Set xParameterList = New ParameterList
    xSql = ""
    Select Case vlngShiiresakiType
    Case P_CON_SHIIRESAKI_TYPE_SHIIRESAKI
        '・仕入先（追加）データ取得（通常設定が取得できた場合のみ）
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_配送基本2014_追加].[仕入先CD]"
        xSql = xSql & ",[M_配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝ営業所地区CD]"
        xSql = xSql & ",[WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝ店舗CD]"
        xSql = xSql & ",[WH_発注状況一覧2014].[祝祭日休業設定]"
        xSql = xSql & ",[WH_発注状況一覧2014].[仕入先名]"
        xSql = xSql & ",[WH_発注状況一覧2014].[店舗営業所地区CD]"
        xSql = xSql & ",1 AS 配送区分"
        xSql = xSql & ",[WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝ名]"
        xSql = xSql & ",[WH_発注状況一覧2014].[取引終了日]"
        xSql = xSql & ",[WH_発注状況一覧2014].[優先順位]"
        xSql = xSql & ",[M_配送基本2014_追加].[納品日1]"
        xSql = xSql & ",[M_配送基本2014_追加].[納品日2]"
        xSql = xSql & ",[M_配送基本2014_追加].[納品日3]"
        xSql = xSql & ",[M_配送基本2014_追加].[納品日4]"
        xSql = xSql & ",[M_配送基本2014_追加].[納品日5]"
        xSql = xSql & ",[M_配送基本2014_追加].[納品日6]"
        xSql = xSql & ",[M_配送基本2014_追加].[納品日7]"
        xSql = xSql & " FROM [M_配送基本2014_追加] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [WH_発注状況一覧2014] WITH(NOLOCK)"
        xSql = xSql & " ON [WH_発注状況一覧2014].[企業CD] = [M_配送基本2014_追加].[企業CD]"
        xSql = xSql & " AND [WH_発注状況一覧2014].[仕入先CD] = [M_配送基本2014_追加].[仕入先CD]"
        xSql = xSql & " AND [WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝ営業所地区CD] = [M_配送基本2014_追加].[営業所CD]"
        xSql = xSql & " AND [WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝ店舗CD] = [M_配送基本2014_追加].[店舗CD]"
        xSql = xSql & " AND [WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝCD] = [M_配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " WHERE [WH_発注状況一覧2014].[SESSIONID] = ?"
        xSql = xSql & " AND [WH_発注状況一覧2014].[作成日時] = ?"
        xSql = xSql & " AND [WH_発注状況一覧2014].[サーバー名] = ?"
        xSql = xSql & " AND [WH_発注状況一覧2014].[仕入先CD] < 999999999"
        xSql = xSql & " AND [WH_発注状況一覧2014].[追加配送区分] = 0"
    Case P_CON_SHIIRESAKI_TYPE_HAISOUBUMON
        '・配送部門（追加）データ取得（通常設定が取得できた場合のみ）
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_配送部門用配送基本2014_追加].[配送部門CD]"
        xSql = xSql & ",[M_配送部門用配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝ営業所地区CD]"
        xSql = xSql & ",[WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝ店舗CD]"
        xSql = xSql & ",[WH_発注状況一覧2014].[祝祭日休業設定]"
        xSql = xSql & ",[WH_発注状況一覧2014].[仕入先名]"
        xSql = xSql & ",[WH_発注状況一覧2014].[店舗営業所地区CD]"
        xSql = xSql & ",2 AS 配送区分"
        xSql = xSql & ",[WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝ名]"
        xSql = xSql & ",[WH_発注状況一覧2014].[取引終了日]"
        xSql = xSql & ",999999 AS 優先順位"
        xSql = xSql & ",[M_配送部門用配送基本2014_追加].[納品日1]"
        xSql = xSql & ",[M_配送部門用配送基本2014_追加].[納品日2]"
        xSql = xSql & ",[M_配送部門用配送基本2014_追加].[納品日3]"
        xSql = xSql & ",[M_配送部門用配送基本2014_追加].[納品日4]"
        xSql = xSql & ",[M_配送部門用配送基本2014_追加].[納品日5]"
        xSql = xSql & ",[M_配送部門用配送基本2014_追加].[納品日6]"
        xSql = xSql & ",[M_配送部門用配送基本2014_追加].[納品日7]"
        xSql = xSql & " FROM [M_配送部門用配送基本2014_追加] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [WH_発注状況一覧2014] WITH(NOLOCK)"
        xSql = xSql & " ON [WH_発注状況一覧2014].[企業CD] = [M_配送部門用配送基本2014_追加].[企業CD]"
        xSql = xSql & " AND [WH_発注状況一覧2014].[配送部門CD] = [M_配送部門用配送基本2014_追加].[配送部門CD]"
        xSql = xSql & " AND [WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝ営業所地区CD] = [M_配送部門用配送基本2014_追加].[地区CD]"
        xSql = xSql & " AND [WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝ店舗CD] = [M_配送部門用配送基本2014_追加].[店舗CD]"
        xSql = xSql & " AND [WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝCD] = [M_配送部門用配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & " WHERE [WH_発注状況一覧2014].[SESSIONID] = ?"
        xSql = xSql & " AND [WH_発注状況一覧2014].[作成日時] = ?"
        xSql = xSql & " AND [WH_発注状況一覧2014].[サーバー名] = ?"
        xSql = xSql & " AND [WH_発注状況一覧2014].[仕入先CD] = 999999999"
        xSql = xSql & " AND [WH_発注状況一覧2014].[追加配送区分] = 0"
    End Select
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    
    Call csSQLMonitorLog("meisaiLoad_meisai.asp", "afGetHaisoPatternDetail_Tuika", xSql, xParameterList)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rTempCount, rHaisoPatternList_Tuika, "afGetHaisoPatternDetail_Tuika(meisaiLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '取得成功
    Case SQL_DATA_NONE
        Erase rHaisoPatternList_Tuika
        rTempCount = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    afGetHaisoPatternDetail_Tuika = True
    
End Function


Function afInsertWork_ByHaisouPatternList(ByVal vlngShiiresakiType, ByVal vTuikaHaisoKubun, ByVal vHaisoPatternList())
'************************************************************************
'*  関数名      : afInsertWork_ByHaisouPatternList
'*  機能概要    : 配送パターンリストを[WH_発注状況一覧2014]へ登録
'*  引数        : ByVal vlngShiiresakiType  : 仕入先 or 配送部門(IN)
'*              : ByVal vTuikaHaisoKubun    : 追加配送区分（0(通常)、1(追加)）(IN)
'*              : ByVal vHaisoPatternList() : 取得した配送パターンリスト(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRecordCount
    Dim xHaisouPatternCode
    Dim xHaisouPatternName
    Dim xCount
    Dim xIdx
    
    afInsertWork_ByHaisouPatternList = False
    
    Call csMonitorLog("meisaiLoad_meisai.asp", "afInsertWork_ByHaisouPatternList")
    Call csWriteDebugLog("afInsertWork_ByHaisouPatternList(meisaiLoad_meisai.asp)", "vlngShiiresakiType=" & vlngShiiresakiType & ", vTuikaHaisoKubun=" & vTuikaHaisoKubun)
    
    Set xParameterList = New ParameterList
    xIdx = 0
    Do While xIdx <= Ubound(vHaisoPatternList, 2)
        xCount = 0
        xSql = ""
        xSql = xSql & "INSERT INTO [WH_発注状況一覧2014] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[配送部門CD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[優先順位]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[追加配送区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ営業所地区CD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ店舗CD]"
        xSql = xSql & ",[店舗営業所地区CD]"
        xSql = xSql & ",[取引終了日]"
        xSql = xSql & ",[祝祭日休業設定]"
        xSql = xSql & ")"
        xSql = xSql & " VALUES "
        Do
            If xCount > 0 Then
                xSql = xSql & ","
            End If
            xSql = xSql & "(?"      '<SESSIONID, varchar(20),>
            xSql = xSql & ",?"      '<作成日時, varchar(19),>
            xSql = xSql & ",?"      '<サーバー名, varchar(20),>
            Call xParameterList.AddVarchar(Session.SessionID, 20)
            Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)
            Call xParameterList.AddVarchar(apstrServerName, 20)
            
            xSql = xSql & ",?"      '<発注日, varchar(10),>
            Call xParameterList.AddVarchar(apstrReqHatchuSoteibi, 10)
            
            xSql = xSql & ",?"      '<仕入先CD, numeric(9,0),>
            xSql = xSql & ",?"      '<配送部門CD, numeric(4,0),>
            Select Case vlngShiiresakiType
            Case P_CON_SHIIRESAKI_TYPE_SHIIRESAKI
                Call xParameterList.AddNumeric(vHaisoPatternList(0,xIdx), 9, 0)
                Call xParameterList.AddNumeric(0, 4, 0)
            Case P_CON_SHIIRESAKI_TYPE_HAISOUBUMON
                Call xParameterList.AddNumeric(999999999, 9, 0)
                Call xParameterList.AddNumeric(vHaisoPatternList(0,xIdx), 4, 0)
            End Select
            
            xHaisouPatternCode = CLng(vHaisoPatternList(1,xIdx))
            If vTuikaHaisoKubun = P_CON_TUIKAHAISO_KUBUN_ADDITIONAL Then
                xHaisouPatternName = "　即受追加"
            Else
                If xHaisouPatternCode = 0 Then
                    xHaisouPatternName = "基本配送"
                Else
                    xHaisouPatternName = vHaisoPatternList(8,xIdx)
                End If
            End If
            xSql = xSql & ",?"      '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
            xSql = xSql & ",?"      '<配送ﾊﾟﾀｰﾝ名, varchar(50),>
            Call xParameterList.AddNumeric(xHaisouPatternCode, 4, 0)
            Call xParameterList.AddVarchar(xHaisouPatternName, 50)
            
            xSql = xSql & ",?"      '<仕入先名, varchar(50),>
            Select Case vlngShiiresakiType
            Case P_CON_SHIIRESAKI_TYPE_SHIIRESAKI
                Call xParameterList.AddVarchar(vHaisoPatternList(5,xIdx), 50)
            Case P_CON_SHIIRESAKI_TYPE_HAISOUBUMON
                Call xParameterList.AddVarchar("(配送)" & vHaisoPatternList(5,xIdx), 50)
            End Select
            
            xSql = xSql & ",?"      '<優先順位, numeric(6,0),>
            Call xParameterList.AddNumeric(vHaisoPatternList(10,xIdx), 6, 0)
            
            xSql = xSql & ",?"      '<企業CD, numeric(8,0),>
            xSql = xSql & ",?"      '<店舗CD, numeric(4,0),>
            xSql = xSql & ",?"      '<部門CD, numeric(4,0),>
            xSql = xSql & ",?"      '<追加配送区分, numeric(1,0),>
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
            Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)
            Call xParameterList.AddNumeric(apintReqBumonCd, 4, 0)
            Call xParameterList.AddNumeric(vTuikaHaisoKubun, 1, 0)
            xSql = xSql & ",?"      '<配送ﾊﾟﾀｰﾝ営業所地区CD, numeric(4,0),>
            xSql = xSql & ",?"      '<配送ﾊﾟﾀｰﾝ店舗CD, numeric(4,0),>
            xSql = xSql & ",?"      '<店舗営業所地区CD, numeric(4,0),>
            xSql = xSql & ",?"      '<取引終了日, varchar(10),>
            xSql = xSql & ",?"      '<祝祭日休業設定, numeric(1,0),>
            Call xParameterList.AddNumeric(vHaisoPatternList(2,xIdx), 4, 0)
            Call xParameterList.AddNumeric(vHaisoPatternList(3,xIdx), 4, 0)
            Call xParameterList.AddNumeric(vHaisoPatternList(6,xIdx), 4, 0)
            Call xParameterList.AddVarchar(vHaisoPatternList(9,xIdx), 10)
            Call xParameterList.AddNumeric(vHaisoPatternList(4,xIdx), 1, 0)
            xSql = xSql & ")"
            xIdx = xIdx + 1
            xCount = xCount + 19
        Loop While xIdx <= Ubound(vHaisoPatternList, 2) And xCount < 2100 - 19 '2100＝パラメータ上限
        
        Call csSQLMonitorLog("meisaiLoad_meisai.asp", "afInsertWork_ByHaisouPatternList" & xIdx, xSql, xParameterList)
        
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE   'RECOMPILE無し
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecordCount, "afInsertWork_ByHaisouPatternList(meisaiLoad_meisai.asp)" & vlngShiiresakiType, apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            If cfSystemRetryPossible(xResultCode) Then
                apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintDefault_ErrCd = G_CON_RESULT_CODE_NG
            End If
            Exit Function
        End Select
        
        xParameterList.Clear()
    Loop
    Set xParameterList = Nothing
    
    afInsertWork_ByHaisouPatternList = True
    
End Function

Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : afUpdateWork_RowNumber
'*  機能概要    : 行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRecordCount
    
    afUpdateWork_RowNumber = False
    
    Call csMonitorLog("meisaiLoad_meisai.asp", "afUpdateWork_RowNumber")
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注状況一覧2014] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WH_発注状況一覧2014].[SESSIONID]"
    xSql = xSql & ",[WH_発注状況一覧2014].[作成日時]"
    xSql = xSql & ",[WH_発注状況一覧2014].[サーバー名]"
    xSql = xSql & ",[WH_発注状況一覧2014].[仕入先CD]"
    xSql = xSql & ",[WH_発注状況一覧2014].[配送部門CD]"
    xSql = xSql & ",[WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[WH_発注状況一覧2014].[追加配送区分]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    xSql = xSql & " [WH_発注状況一覧2014].[優先順位]"
    xSql = xSql & ",[WH_発注状況一覧2014].[仕入先CD]"
    xSql = xSql & ",[WH_発注状況一覧2014].[配送部門CD]"
    xSql = xSql & ",[WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[WH_発注状況一覧2014].[追加配送区分]"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WH_発注状況一覧2014]"
    xSql = xSql & " WHERE [WH_発注状況一覧2014].[SESSIONID] = ?"
    xSql = xSql & " AND [WH_発注状況一覧2014].[作成日時] = ?"
    xSql = xSql & " AND [WH_発注状況一覧2014].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WH_発注状況一覧2014].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WH_発注状況一覧2014].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WH_発注状況一覧2014].[サーバー名]"
    xSql = xSql & " AND TMP.[仕入先CD] = [WH_発注状況一覧2014].[仕入先CD]"
    xSql = xSql & " AND TMP.[配送部門CD] = [WH_発注状況一覧2014].[配送部門CD]"
    xSql = xSql & " AND TMP.[配送ﾊﾟﾀｰﾝCD] = [WH_発注状況一覧2014].[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & " AND TMP.[追加配送区分] = [WH_発注状況一覧2014].[追加配送区分]"
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecordCount, "afUpdateWork_RowNumber(meisaiLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateWork_RowNumber = True
    
End Function





'******
'*----- ワークデータ取得関数
'******

Function afGetWkData()
'************************************************************************
'*  関数名      : afGetWkData
'*  機能概要    : ワークデータ取得
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE or G_CON_RESULT_CODE_NG or G_CON_RESULT_CODE_NO_DATA)
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 サーバー名追加 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTable()
    Dim xIdx
    
    afGetWkData = False
    
    Call csMonitorLog("meisaiLoad_meisai.asp", "afGetWkData1")
    Call csWriteDebugLog("afGetWkData(meisaiLoad_meisai.asp)", "aplngPageHoukou=" & aplngPageHoukou & ", aplngDisplayCount=" & aplngDisplayCount & ", aplngRcdNumber=" & aplngRcdNumber)
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "  WH_発注状況一覧2014.仕入先CD "
    xSql = xSql & " ,WH_発注状況一覧2014.仕入先名 "
    xSql = xSql & " ,WH_発注状況一覧2014.選択 "
    xSql = xSql & " ,WH_発注状況一覧2014.締時間 "
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        xSql = xSql & " , CASE WHEN WH_発注状況一覧2014.追加配送区分 = 0"
        xSql = xSql & "        THEN WH_発注状況一覧2014.件数 "
        xSql = xSql & "        ELSE TBL_発注状況一覧_通常.件数 "
        xSql = xSql & "   END AS 件数"
        xSql = xSql & " , CASE WHEN WH_発注状況一覧2014.追加配送区分 = 0"
        xSql = xSql & "        THEN WH_発注状況一覧2014.金額 "
        xSql = xSql & "        ELSE TBL_発注状況一覧_通常.金額 "
        xSql = xSql & "   END AS 金額"
    Else
        xSql = xSql & " ,TBL_CNT.件数 "
        xSql = xSql & " ,TBL_CNT.金額 "
    End If
    xSql = xSql & " ,WH_発注状況一覧2014.当日納品日 "
    xSql = xSql & " ,WH_発注状況一覧2014.納品日1 "
    xSql = xSql & " ,WH_発注状況一覧2014.納品日2 "
    xSql = xSql & " ,WH_発注状況一覧2014.納品日3 "
    xSql = xSql & " ,WH_発注状況一覧2014.納品日4 "
    xSql = xSql & " ,WH_発注状況一覧2014.納品日5 "
    xSql = xSql & " ,WH_発注状況一覧2014.納品日6 "
    xSql = xSql & " ,WH_発注状況一覧2014.納品日7 "
    xSql = xSql & " ,WH_発注状況一覧2014.配送部門CD "
    xSql = xSql & " ,WH_発注状況一覧2014.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & " ,TBL_CNT.配送件数 "
    xSql = xSql & " ,WH_発注状況一覧2014.配送ﾊﾟﾀｰﾝ名 "
    xSql = xSql & " ,WH_発注状況一覧2014.当日ｺﾒﾝﾄ "
    xSql = xSql & " ,WH_発注状況一覧2014.発注ｺﾒﾝﾄ1 "
    xSql = xSql & " ,WH_発注状況一覧2014.発注ｺﾒﾝﾄ2 "
    xSql = xSql & " ,WH_発注状況一覧2014.発注ｺﾒﾝﾄ3 "
    xSql = xSql & " ,WH_発注状況一覧2014.発注ｺﾒﾝﾄ4 "
    xSql = xSql & " ,WH_発注状況一覧2014.発注ｺﾒﾝﾄ5 "
    xSql = xSql & " ,WH_発注状況一覧2014.発注ｺﾒﾝﾄ6 "
    xSql = xSql & " ,WH_発注状況一覧2014.発注ｺﾒﾝﾄ7 "
    xSql = xSql & " ,WH_発注状況一覧2014.発注ｺﾒﾝﾄ使用ﾌﾗｸﾞ "
    xSql = xSql & " ,WH_発注状況一覧2014.追加配送区分 "
    xSql = xSql & " ,TBL_TUIKA_HAISO_CNT.追加配送件数 "
    xSql = xSql & " ,TBL_発注状況一覧_通常.配送ﾊﾟﾀｰﾝ名 "
    xSql = xSql & " ,TBL_発注状況一覧_通常.当日納品日 "
    xSql = xSql & " ,TBL_発注状況一覧_通常.納品日1 "
    xSql = xSql & " ,TBL_発注状況一覧_通常.納品日2 "
    xSql = xSql & " ,TBL_発注状況一覧_通常.納品日3 "
    xSql = xSql & " ,TBL_発注状況一覧_通常.納品日4 "
    xSql = xSql & " ,TBL_発注状況一覧_通常.納品日5 "
    xSql = xSql & " ,TBL_発注状況一覧_通常.納品日6 "
    xSql = xSql & " ,TBL_発注状況一覧_通常.納品日7 "
    xSql = xSql & " FROM WH_発注状況一覧2014 WITH (NOLOCK)"
    xSql = xSql & " LEFT JOIN  "
    xSql = xSql & " (SELECT  "
    xSql = xSql & "  COUNT(配送ﾊﾟﾀｰﾝCD) AS 配送件数 "
    If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
        xSql = xSql & " ,SUM(件数) AS 件数 "
        xSql = xSql & " ,SUM(金額) AS 金額 "
    End If
    xSql = xSql & " ,SESSIONID,作成日時,仕入先CD,配送部門CD "
    xSql = xSql & "  FROM WH_発注状況一覧2014 WITH (NOLOCK) "
    xSql = xSql & "  WHERE SESSIONID = ? "
    xSql = xSql & "    AND 作成日時 = ? "
    xSql = xSql & "    AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID
    Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名
    xSql = xSql & "  GROUP BY SESSIONID,作成日時,仕入先CD,配送部門CD "
    xSql = xSql & " ) TBL_CNT "
    xSql = xSql & " ON WH_発注状況一覧2014.SESSIONID=TBL_CNT.SESSIONID "
    xSql = xSql & " AND WH_発注状況一覧2014.作成日時=TBL_CNT.作成日時 "
    xSql = xSql & " AND WH_発注状況一覧2014.仕入先CD=TBL_CNT.仕入先CD "
    xSql = xSql & " AND WH_発注状況一覧2014.配送部門CD=TBL_CNT.配送部門CD "
    xSql = xSql & " LEFT JOIN  "
    xSql = xSql & " (SELECT  "
    xSql = xSql & "  COUNT(追加配送区分) AS 追加配送件数 "
    xSql = xSql & " ,SESSIONID "
    xSql = xSql & " ,作成日時 "
    xSql = xSql & " ,仕入先CD "
    xSql = xSql & " ,配送部門CD "
    xSql = xSql & " ,配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "  FROM WH_発注状況一覧2014 WITH (NOLOCK) "
    xSql = xSql & "  WHERE SESSIONID = ? "
    xSql = xSql & "    AND 作成日時 = ? "
    xSql = xSql & "    AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID
    Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名
    xSql = xSql & "  GROUP BY "
    xSql = xSql & "  SESSIONID "
    xSql = xSql & " ,作成日時 "
    xSql = xSql & " ,仕入先CD "
    xSql = xSql & " ,配送部門CD "
    xSql = xSql & " ,配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & " ) TBL_TUIKA_HAISO_CNT "
    xSql = xSql & " ON WH_発注状況一覧2014.SESSIONID=TBL_TUIKA_HAISO_CNT.SESSIONID "
    xSql = xSql & " AND WH_発注状況一覧2014.作成日時=TBL_TUIKA_HAISO_CNT.作成日時 "
    xSql = xSql & " AND WH_発注状況一覧2014.仕入先CD=TBL_TUIKA_HAISO_CNT.仕入先CD "
    xSql = xSql & " AND WH_発注状況一覧2014.配送部門CD=TBL_TUIKA_HAISO_CNT.配送部門CD "
    xSql = xSql & " AND WH_発注状況一覧2014.配送ﾊﾟﾀｰﾝCD=TBL_TUIKA_HAISO_CNT.配送ﾊﾟﾀｰﾝCD "
    
    xSql = xSql & " LEFT JOIN WH_発注状況一覧2014 AS TBL_発注状況一覧_通常 WITH(NOLOCK) "
    xSql = xSql & " ON WH_発注状況一覧2014.SESSIONID=TBL_発注状況一覧_通常.SESSIONID "
    xSql = xSql & " AND WH_発注状況一覧2014.作成日時=TBL_発注状況一覧_通常.作成日時 "
    xSql = xSql & " AND WH_発注状況一覧2014.仕入先CD=TBL_発注状況一覧_通常.仕入先CD "
    xSql = xSql & " AND WH_発注状況一覧2014.配送部門CD=TBL_発注状況一覧_通常.配送部門CD "
    xSql = xSql & " AND WH_発注状況一覧2014.配送ﾊﾟﾀｰﾝCD=TBL_発注状況一覧_通常.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & " AND TBL_発注状況一覧_通常.追加配送区分 = 0"
    
    xSql = xSql & " WHERE WH_発注状況一覧2014.SESSIONID=?"
    xSql = xSql & "   AND WH_発注状況一覧2014.作成日時=?"
    xSql = xSql & "   AND WH_発注状況一覧2014.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'SESSIONID
    Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名
    
    xSql = xSql & " ORDER BY "
    xSql = xSql & " WH_発注状況一覧2014.優先順位"
    xSql = xSql & ",WH_発注状況一覧2014.仕入先CD"
    xSql = xSql & ",WH_発注状況一覧2014.配送部門CD"
    xSql = xSql & ",WH_発注状況一覧2014.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & ",WH_発注状況一覧2014.追加配送区分"
    
    Call csSQLMonitorLog("meisaiLoad_meisai.asp", "afGetWkData", xSql, xParameterList)
    
    apintMeisai_SqlResult = cfSelectPageData_CPT(xSql, xParameterList, aplngPageHoukou, aplngDisplayCount, aplngRcdNumber, apintRcdCount, aparrMeisaiData, "afGetWkData(meisaiLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintMeisai_SqlResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        '次ページに跨ったときの表示件数変更処理
        if CLng(aparrMeisaiData(CON_HAISOKENSU,0))>1 then
            for xIdx=0 to ubound(aparrMeisaiData,2)
                if (right("000000000" & cstr(aparrMeisaiData(CON_SHIIRESAKICD,0)),9) & right("0000" & cstr(aparrMeisaiData(CON_HAISOBUMONCD,0)),4)) <> (right("000000000" & cstr(aparrMeisaiData(CON_SHIIRESAKICD,xIdx)),9) & right("0000" & cstr(aparrMeisaiData(CON_HAISOBUMONCD,xIdx)),4)) then
                    aparrMeisaiData(CON_HAISOKENSU,0)=xIdx
                    exit for
                end if
            next
        end if
        If CLng(aparrMeisaiData(CON_TUIKAHAISOKUBUN,0))= 1 then
            aparrMeisaiData(CON_TUIKAHAISO_CNT,0) = 1
        End If
        
        afGetWkData = True
        
    Case SQL_DATA_NONE
        'データなし
        apintDefault_ErrCd = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG、SQL_DATA_DEL
        If cfSystemRetryPossible(apintMeisai_SqlResult) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function
%>
