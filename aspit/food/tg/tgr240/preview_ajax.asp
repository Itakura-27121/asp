<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->        <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgr240/const.asp"-->
<!--#INCLUDE FILE="../tgr240/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tgr240/default_html.asp"-->
<!--#INCLUDE FILE="../tgr240/WorkCreate_funcion_vbs.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->

<%
'************************************************************************
'*  ファイル名  : preview_ajax.asp
'*  機能概要    : 帳票出力処理のajax処理
'*  備考        : ・縦の帳票も横の帳票もこのファイルで同じように処理するが、
'*              : 　最終的にAjaxコールバックから呼ばれるpop_pdf.asp内で処理が分岐する
'*              : ・ワーク作成用の関数は"WorkCreate_funcion_vbs.asp"に分離(Rev 15.3.6)
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 14.10.24 ログインユーザーがアメイズの場合、月別総平均単価の計算方法をアメイズ仕様に変更 by 佐藤
'*              : Rev 14.11.07 ログインユーザーがアメイズの場合、翌月棚卸単価計算時の不具合を修正 by 佐藤
'*              : Rev 15.3.6 新在庫棚卸管理システム対応 by 森川
'*              : Rev 20.3.2 棚卸集計表にて「プレビュー」と「全データ出力」で表示される帳票に差異がある不具合対応 by 廣瀬
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    '■変数宣言
    Dim bHeaderAdded        'SendHTMLHeader内で使用するグローバル変数・
    Dim apstrPdfName        'PDFファイル名
    Dim apstrMessage        '結果メッセージ（正常時は空文字）
    
    Call csMonitorLog("preview_ajax.asp", "START")
    
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------
    'POSTされた値を取得
    '--------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apstrPdfName                = ""
    aplngSelKigyo               = apRequestDataMap.GetLng("idKigyoSelector", 0)
    apintTenpoIndex             = apRequestDataMap.GetInt("idTenpoSelector", 0)
    apintHeaderKey_1            = apRequestDataMap.GetInt("intHeaderKey1", P_CON_HEADER_KEY_TENPO)
    apintHeaderKey_2            = apRequestDataMap.GetInt("intHeaderKey2", P_CON_HEADER_KEY_NONE)
    apintHeaderKey_3            = apRequestDataMap.GetInt("intHeaderKey3", P_CON_HEADER_KEY_NONE)
    apintKikanShiteiKubun       = apRequestDataMap.GetInt("intKikanShiteiKubun", P_CON_KIKANSHITEI_KUBUN_GATSUDO)
    apstrTaishoMonth            = Left(apRequestDataMap.GetStr("idTaishoGatsudo"),7)
    apdatePrevTanaoroshiDate    = apRequestDataMap.GetStr("datePrevTanaoroshiDate")
    apdateThisTanaoroshiDate    = apRequestDataMap.GetStr("dateThisTanaoroshiDate")
    apintNotInputDisplay        = apRequestDataMap.GetInt("intNotInputDisplay", P_CON_NOTINPUT_IGNORE)
    apintOutputFormat           = apRequestDataMap.GetInt("intOutputFormat", P_CON_OUTPUT_FORMAT_YOKO)
    apblnIsKaiPage              = apRequestDataMap.GetBool("blnIsKaiPage")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStr("strExeKickDateTime")
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngMeisaiSelKigyo         = apRequestDataMap.GetLng("hidMeisaiSelKigyo", P_CON_MEISAI_NO_SELECT)
    apstrSelKeyCD               = apRequestDataMap.GetStrNullToDefault("hidMeisaiSelHeaderKey", CStr(P_CON_MEISAI_NO_SELECT))
    
    
    apstrMessage            = MSG_ERR001
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_Preview()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_Preview()
    
    Call csMonitorLog("preview_ajax.asp", "END" & vbCrLf)
    
Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 20.3.2 棚卸集計表にて「プレビュー」と「全データ出力」で表示される帳票に差異がある不具合対応 by 廣瀬
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xstrWorkCreateDate          '操作監視履歴 記録用 日時
    Dim xintHeaderType              'ﾍｯﾀﾞｰﾀｲﾌﾟ
    Dim xintPrevPrevTanaMessageFlg  '前々回棚卸注意書きﾌﾗｸﾞ
    
    Dim xSql
    Dim xWhichRpt
    Dim objSvfAccessor
    
    Call csMonitorLog("preview_ajax.asp", "asMain_Preview1")
    
    'フラグ初期化
    xintPrevPrevTanaMessageFlg = 0
    
    '直前で在庫単価計算共通バッチが実行された場合、apstrExeKickDateTime で操作監視履歴が開始済み
    xstrWorkCreateDate = cfIIf(apstrExeKickDateTime <> "", Left(apstrExeKickDateTime, 19), cfSetDatetime())

    
    If apstrSourceId ="" Then
    
        '--------------------------------------------------------
        ' ワーク作成
        '--------------------------------------------------------
        
        If Not afDeleteWork_TanaoroshiShukeihyo() Then
            apstrMessage = MSG_ERR001
            Exit Sub
        End If
        
        If Not afMake_WorkData() Then
            If apstrMessage = "" Then
                apstrMessage = MSG_ERR001
            End If
            
            Exit Sub
        End If
    Else

        '操作監視履歴(検索開始)
        If PG_KANSHI = "ON" Then
            Call cfSrchWriteLog_Param(xstrWorkCreateDate)
        End If

    End If
    
    
    '--------------------------------------------------------
    ' ワーク抽出ＳＱＬ構築
    ' 【注意】
    '   ワーク抽出SQLはSVFに渡すため、パラメータクエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
    '--------------------------------------------------------
        
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SVG_棚卸集計表2014].*"
    xSql = xSql & ",CASE WHEN [SVG_棚卸集計表2014].[前回棚卸金額] IS NULL THEN 1 ELSE 0 END AS 前回棚卸未入力"
    xSql = xSql & ",CASE WHEN [SVG_棚卸集計表2014].[今回棚卸金額] IS NULL THEN 1 ELSE 0 END AS 今回棚卸未入力"
    xSql = xSql & ",CASE WHEN [SVG_棚卸集計表2014].[前々回棚卸金額] IS NULL THEN 1 ELSE 0 END AS 前々回棚卸未入力"
    Call csMonitorLog("preview_ajax.asp", "asMain_Preview2")

    
    xSql = xSql & " FROM [SVG_棚卸集計表2014] WITH(NOLOCK)"
        
    
    '===WHERE===
    xSql = xSql & " WHERE [SVG_棚卸集計表2014].[作成日時] = '" & apstrWorkCreateDate & "'"
    xSql = xSql & " AND [SVG_棚卸集計表2014].[AspitID] = '" & SESSION("AspitID") & "'"
    If apintOutputFormat = P_CON_OUTPUT_FORMAT_YOKO Then
        xSql = xSql &   " AND (IsNull([前回棚卸金額],0)<> 0 OR IsNull([今回棚卸金額],0)<>0 OR [仕入入庫金額]<>0 OR [振替入庫金額]<>0 OR [売上出庫金額]<>0 OR [入力出庫金額]<>0 OR [振替出庫金額]<>0 OR [廃棄出庫金額]<>0)"
        Call csMonitorLog("preview_ajax.asp", "asMain_Preview4")
    Else
        xSql = xSql &   " AND (IsNull([前々回棚卸金額],0)<> 0 OR IsNull([前回棚卸金額],0)<> 0 OR IsNull([今回棚卸金額],0)<>0 OR [仕入入庫金額]<>0 OR [振替入庫金額]<>0 )"
        Call csMonitorLog("preview_ajax.asp", "asMain_Preview5")
    End If
    
    If aplngMeisaiSelKigyo <> P_CON_MEISAI_NO_SELECT Then
        '企業CDで絞り込み
        xSql = xSql & " AND [企業CD] = " & aplngMeisaiSelKigyo
        Call csMonitorLog("preview_ajax.asp", "asMain_Preview6")
    End If
    If apstrSelKeyCD <> CStr(P_CON_MEISAI_NO_SELECT) Then
        '第一キーCDで絞り込み
        xSql = xSql & " AND [改ページキー] = '" & apstrSelKeyCD & "'"
    End If
    
    '===ORDER BY===
    xSql = xSql & " ORDER BY"
    xSql = xSql & afCreate_OrderBySQL(apintHeaderKey_1, apintHeaderKey_2, apintHeaderKey_3)
    
    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    Call csSQLMonitorLog("preview_ajax.asp", "asMain_Preview", xSql, Nothing)
    Select Case cfIsExistData_Param(xSql, Nothing, "asMain_Preview(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apstrMessage = MSG_ERR001
        Exit Sub
    Case SQL_DATA_NONE
        apstrMessage = MSG_INF007
        Exit Sub
    End Select
    
    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set objSvfAccessor = New SvfAccessor
    If apintOutputFormat = P_CON_OUTPUT_FORMAT_YOKO Then
        objSvfAccessor.pLayoutFileName = "tgr240_1.xml"
    Else
        objSvfAccessor.pLayoutFileName = "tgr240_2.xml"
    End If
    
    objSvfAccessor.pSql = xSql
    objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    
    '項目追加
    '前々回棚卸注意書きの表示判断
    If apintOutputFormat = P_CON_OUTPUT_FORMAT_TATE Then
        If apintKikanShiteiKubun = P_CON_KIKANSHITEI_KUBUN_RANGE And apintTenpoIndex = 0 Then
            '日付範囲指定で検索 And 店舗選択無し の場合→前々回棚卸の注意書きを表示
            xintPrevPrevTanaMessageFlg = 1
        End If
    End If
    
    objSvfAccessor.AddItemAssign "総合計出力ﾌﾗｸﾞ", cfIIf(apblnIsKaiPage And apstrSourceId="btnOutPDFSelect",0,1)   '※第一キーでの改ページあり And『選択データ出力』時は総合計を出力しない
    objSvfAccessor.AddItemAssign "注意メッセージ", cfIIf(xintPrevPrevTanaMessageFlg = 1,P_CON_ATTENTION_MESSAGE_PREV_PREV_TANAOROSHI,P_CON_ATTENTION_MESSAGE_THEORETICALSTOCK)
    If apintOutputFormat = P_CON_OUTPUT_FORMAT_TATE Then
        objSvfAccessor.AddItemAssign "前々回棚卸注意書きﾌﾗｸﾞ", xintPrevPrevTanaMessageFlg
    End If
    
    apstrPdfName = objSvfAccessor.Execute()
    xWhichRpt = CInt(Request.QueryString("cboReport"))
    Call csOutputLogDebug("asMain_Preview(preview_ajax.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
    Set objSvfAccessor = Nothing
    
    '操作監視履歴(検索終了)
    If PG_KANSHI="ON" Then
        Call cfSrchWriteEndLog_Param(xstrWorkCreateDate)
    End If
    
    If apstrPdfName = "" Then
        '出力エラー
        apstrMessage = MSG_ERR055
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
    Else
        '正常終了
        apstrMessage = ""
    End If
    
End Sub






Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6　新規作成 by森川
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
"strMessage" : "<% = apstrMessage %>",
"strPdfName" : "<% = apstrPdfName %>",
"strPdfType" : "<%=cfIIf(apintOutputFormat = P_CON_OUTPUT_FORMAT_TATE, "tgr240_2", "tgr240_1") %>"
}
<%
End Sub
%>
