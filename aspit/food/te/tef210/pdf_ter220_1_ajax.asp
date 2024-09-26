<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tef210/const.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : pdf_ter220_1_ajax.asp
'*  機能概要    : 期間シフト表出力のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 24hシフトの時間帯判定バグ対応 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.03 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 18.6.4  タイムアウトエラー改善(help-2604) by 末永
'*              : Rev 21.10.6  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 松尾
'*              : Rev 24.9.5   V2A9-1121 help-12327 期間シフト入力のカウントがどのように計算されているのか by 吉村
'************************************************************************
    '■変数宣言
    Dim bHeaderAdded        'SendHTMLHeader内で使用するグローバル変数・
    Dim apstrPdfName        'PDFファイル名
    Dim apstrMessage        '結果メッセージ（正常時は空文字）
    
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
    apstrLogName          = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate   = apRequestDataMap.GetStr("strWorkCreateDate")
    apdateTargetKikanFrom = apRequestDataMap.GetStr("targetKikanFrom")
    apdateTargetKikanTo   = apRequestDataMap.GetStr("targetKikanTo")
    apintTargetDays       = apRequestDataMap.GetInt("intTargetKikanDays", 31)
    aplngKigyo            = apRequestDataMap.GetLng("lngKigyo", aplngLogonKigyoCd)
    apintTenpoCd          = apRequestDataMap.GetInt("intTenpoCd", 0)
    apintFcMode           = apRequestDataMap.GetInt("intFcMode", G_CON_FC_MODE_NORMAL)
    apstrShiftBeginTime   = apRequestDataMap.GetStrNullToDefault("strShiftBeginTime", "00:00")
    apstrPdfName          = ""
    apstrMessage          = MSG_ERR001
    apstrLastUpdateDate   = ""

    'データ取得時アクセスログの出力
    Call csWriteAccessLog("期間シフト入力（帳票）")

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
    
Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.03 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
    Dim xstrWorkCreateDate          'ワーク作成日時
    Dim xSql
    Dim xParameterList
    Dim xWhichRpt
    Dim objSvfAccessor
    Dim xstrOuenFlg
    
    Call csMonitorLog("pdf_ter220_1_ajax.asp", "asMain_Preview:BEGIN")
    xstrWorkCreateDate = cfSetDatetime()
    
    '操作監視履歴に開始を記録
    If PG_KANSHI = "ON" Then
        Call cfSrchWriteLog(False, xstrWorkCreateDate)
    End If
    
    '--------------------------------------------------------
    ' ワーク作成
    '--------------------------------------------------------
    If Not(afCreateSVFWork(xstrWorkCreateDate)) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 応援説明ﾌﾗｸﾞの取得
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT * FROM [SVE_ｼﾌﾄ表期間指定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & " AND [応援ﾌﾗｸﾞ] = 1"
    Call xParameterList.AddVarchar(xstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)
    Select Case cfIsExistData_Param(xSql, xParameterList, "asMain_Preview(pdf_ter220_1_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apstrMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Sub
    Case SQL_DATA_NONE
        xstrOuenFlg = "0"
    Case Else
        xstrOuenFlg = "1"
    End Select
    Set xParameterList = Nothing
    Call csMonitorLog("pdf_ter220_1_ajax.asp", "asMain_Preview:GetOuenFlg")
    
    '--------------------------------------------------------
    ' ワーク抽出ＳＱＬ構築
    ' 【注意】
    '   ワーク抽出SQLはSVFに渡すため、パラメータクエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
    '--------------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SVE_ｼﾌﾄ表期間指定].*"
	xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,[SVE_ｼﾌﾄ表期間指定].企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,[SVE_ｼﾌﾄ表期間指定].店舗CD), 4) AS 改ページキー "
    xSql = xSql & "," & apintTargetDays & " AS 日数 "
	xSql = xSql & " , [VM_店舗別勤怠設定].時間表示方法 "
	xSql = xSql & "," & cfConvertDecimalToSexagesimalSql("[SVE_ｼﾌﾄ表期間指定].[ｼﾌﾄ時間]","ｼﾌﾄ時間_60進")

    xSql = xSql & " FROM [SVE_ｼﾌﾄ表期間指定] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [VM_店舗別勤怠設定] "
    xSql = xSql & "        ON [VM_店舗別勤怠設定].[企業CD] = [SVE_ｼﾌﾄ表期間指定].[企業CD] "
    xSql = xSql & "       AND [VM_店舗別勤怠設定].[店舗CD] = [SVE_ｼﾌﾄ表期間指定].[店舗CD] "

    xSql = xSql & " LEFT JOIN [M_店舗部署設定] "
    xSql = xSql & "        ON [M_店舗部署設定].[企業CD] = [SVE_ｼﾌﾄ表期間指定].[企業CD] "
    xSql = xSql & "       AND [M_店舗部署設定].[店舗CD] = [SVE_ｼﾌﾄ表期間指定].[店舗CD] "
    xSql = xSql & "       AND [M_店舗部署設定].[部署CD] = [SVE_ｼﾌﾄ表期間指定].[部署CD] "

    xSql = xSql & " WHERE [作成日時] = '" & xstrWorkCreateDate & "'"
    xSql = xSql & " AND [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = '" & cfGetServerName() & "'"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
	xSql = xSql & ", CASE WHEN [VM_店舗別勤怠設定].部署管理単位 = 1 THEN ISNULL(M_店舗部署設定.部署表示順,9999) ELSE 0 END "
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[表示用社員CD]"
    
    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    Select Case cfIsExistData_Param(xSql, Nothing, "asMain_Preview(pdf_ter220_1_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apstrMessage = MSG_ERR001
        Exit Sub
    Case SQL_DATA_NONE
        apstrMessage = MSG_INF007
        Exit Sub
    End Select
    Call csMonitorLog("pdf_ter220_1_ajax.asp", "asMain_Preview:CheckExistData")
    
    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set objSvfAccessor = New SvfAccessor
    objSvfAccessor.pLayoutFileName = "ter220_1.xml"
    objSvfAccessor.pSql = xSql
    objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    objSvfAccessor.AddItemAssign "応援説明ﾌﾗｸﾞ", xstrOuenFlg
    
    apstrPdfName = objSvfAccessor.Execute()
    Call csMonitorLog("pdf_ter220_1_ajax.asp", "asMain_Preview:objSvfAccessor.Execute")
    xWhichRpt = CLng(Request.QueryString("cboReport"))
    Call csOutputLogDebug("asMain_Preview(pdf_ter220_1_ajax.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
    Set objSvfAccessor = Nothing
    
    '操作監視履歴(検索終了)
    If PG_KANSHI="ON" Then
        Call cfSrchWriteEndLog(False, xstrWorkCreateDate)
    End If
    
    If apstrPdfName = "" Then
        '出力エラー
        apstrMessage = MSG_ERR055
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
    Else
        '正常終了
        apstrMessage = ""
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("期間シフト入力（帳票）")
    End If
    Call csMonitorLog("pdf_ter220_1_ajax.asp", "asMain_Preview:END")
    
End Sub


Function afCreateSVFWork(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVFWork
'*  機能概要    : [SVE_ｼﾌﾄ表期間指定]作成
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.9.03 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
    '帳票設定取得用
    Dim xJoinSql
    Dim xItemKigyoL_CD
    Dim xItemKigyoL_NM
    Dim xItemKigyoR_NM
    Dim xItemTenpoNM
    Dim xTimeZoneTbl()
    Dim xTimeZoneCnt
    Dim xIdx
    
    afCreateSVFWork = False
    
    '----------------------------------------------
    '帳票表示設定を取得
    '----------------------------------------------
    If Not cfGetRptDispConf(aplngLogonKigyoCd, apintLogonTenpoCd, apstrWkComType, "従業員データ", "企業CD", "店舗CD", _
                            xJoinSql, xItemKigyoL_CD, xItemKigyoL_NM, xItemKigyoR_NM, xItemTenpoNM, False) Then
        Exit Function
    End If
    Call csMonitorLog("pdf_ter220_1_ajax.asp", "afCreateSVFWork:cfGetRptDispConf")
    
    '----------------------------------------------
    '最終シフト作成日時を取得
    '----------------------------------------------
    If Not cfGetLastUpdateDate() Then
        Exit Function
    End If
    Call csMonitorLog("pdf_ter220_1_ajax.asp", "afCreateSVFWork:cfGetLastUpdateDate")
    
    '----------------------------------------------
    '従業員単位データを作成
    '----------------------------------------------
    If Not afInsertSVFWork_Jyugyoin(vstrWorkCreateDate, xJoinSql, xItemKigyoL_CD, xItemKigyoL_NM, xItemKigyoR_NM) Then
        Exit Function
    End If
    Call csMonitorLog("pdf_ter220_1_ajax.asp", "afCreateSVFWork:afInsertSVFWork_Jyugyoin")
    
    '----------------------------------------------
    '必要人数のUPDATE
    '----------------------------------------------
    If Not afUpdateSVFWork_RequireNumber(vstrWorkCreateDate) Then
        Exit Function
    End If
    Call csMonitorLog("pdf_ter220_1_ajax.asp", "afCreateSVFWork:afUpdateSVFWork_RequireNumber")
    
    '----------------------------------------------
    '時間帯ごとに正味人数を登録
    '----------------------------------------------
    If Not afGetTimeZoneList(xTimeZoneCnt, xTimeZoneTbl) Then
        Exit Function
    End If
    Call csMonitorLog("pdf_ter220_1_ajax.asp", "afCreateSVFWork:afGetTimeZoneList")
    For xIdx = 0 To xTimeZoneCnt - 1
        If Not afInsertSVFWork_NetNumber(vstrWorkCreateDate, xTimeZoneTbl(0, xIdx), xTimeZoneTbl(1, xIdx), xTimeZoneTbl(2, xIdx), (xIdx + 1)) Then
            Exit Function
        End If
        Call csMonitorLog("pdf_ter220_1_ajax.asp", "afCreateSVFWork:afInsertSVFWork_NetNumber:" & xIdx)
    Next
    
	'--------------------------------------------------------
	' 曜日区分を更新する
	'--------------------------------------------------------
	If Not afUpdateWeekKubun(vstrWorkCreateDate) Then
		Exit Function
	End If



    afCreateSVFWork = True
    
End Function


Function cfGetLastUpdateDate()
'************************************************************************
'*  関数名      : Function cfGetLastUpdateDate
'*  機能概要    : 最終シフト作成日時を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    cfGetLastUpdateDate = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL(MAX([更新日付]), '') AS 最終シフト作成日時"
    xSql = xSql & " FROM [E_人員配置F]"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = [E_人員配置F].[企業CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = [E_人員配置F].[社員CD]"
    xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = [E_人員配置F].[年月日]"
    xSql = xSql & ")"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, apstrLastUpdateDate, "cfGetLastUpdateDate(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        apstrLastUpdateDate = ""
        cfGetLastUpdateDate = True
    Case Else
        'SQL_SUCCESS
        apstrLastUpdateDate = CStr(apstrLastUpdateDate)
        cfGetLastUpdateDate = True
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertSVFWork_Jyugyoin(ByVal vstrWorkCreateDate, ByVal vJoinSql, ByVal vItemKigyoL_CD, ByVal vItemKigyoL_NM, ByVal vItemKigyoR_NM)
'************************************************************************
'*  関数名      : Function afCreateSVFWork
'*  機能概要    : 従業員単位データを作成
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*              : ByVal vJoinSql           : 帳票表示設定情報取得用の結合SQL
'*              : ByVal vItemKigyoL_CD     : 表示項目名_企業Lコード
'*              : ByVal vItemKigyoL_NM     : 表示項目名_企業L名称
'*              : ByVal vItemKigyoR_NM     : 表示項目名_企業R名称
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 18.6.4  タイムアウトエラー改善(help-2604) by 末永
'*              : Rev 24.9.26  V2A9-1121 期間シフト入力 シフト時間帯修正対応(help-12327) by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xDate
    Dim xTempStr
    Dim xIdx
    
    afInsertSVFWork_Jyugyoin = False
    
    Set xParameterList = New ParameterList

    If apstrLastUpdateDate = "" Then
        xTempStr = "『未確定のシフトデータ』"
    Else
        xDate = CDate(apstrLastUpdateDate)
        xTempStr = "最終シフト作成日時："
        xTempStr = xTempStr & DatePart("yyyy",xDate) & "年" & Right("0" & DatePart("m",xDate), 2) & "月" & Right("0" & DatePart("d",xDate), 2) & "日 "
        xTempStr = xTempStr & Right("0" & DatePart("h",xDate), 2) & ":" & Right("0" & DatePart("n",xDate), 2) & ":" & Right("0" & DatePart("s",xDate), 2)
        xTempStr = xTempStr & "『未確定のシフトデータを含む』"
    End If

    'Insert文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVE_ｼﾌﾄ表期間指定] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[部署名称]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[氏名]"
    xSql = xSql & ",[入社年月日]"
    xSql = xSql & ",[退社年月日]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ｼﾌﾄ作成日時]"
    xSql = xSql & ",[店舗ﾌﾗｸﾞ]"
    xSql = xSql & ",[ｼﾌﾄ時間]"
    xSql = xSql & ",[ｼﾌﾄ日数]"
    xSql = xSql & ",[ﾃﾞｰﾀ区分]"
    xSql = xSql & ",[時間帯]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ",[応援ﾌﾗｸﾞ]"
    xSql = xSql & ",[表示用社員CD]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & " ? AS [作成日時]"
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)      '作成日時:Varchar(19)
    xSql = xSql & ",従業員データ.[SESSIONID]"
    xSql = xSql & ",従業員データ.[サーバー名]"
    xSql = xSql & ",従業員データ.[企業CD]"
    xSql = xSql & "," & vItemKigyoL_CD & " AS [企業CDL]"
    xSql = xSql & "," & vItemKigyoL_NM & " AS [企業名称L]"
    xSql = xSql & "," & vItemKigyoR_NM & " AS [企業名称R]"
    xSql = xSql & ",従業員データ.[店舗CD]"
    xSql = xSql & ",従業員データ.[店舗名称]"
    xSql = xSql & ",従業員データ.[部署CD]"
    xSql = xSql & ",従業員データ.[部署名称]"
    xSql = xSql & ",従業員データ.[社員CD]"
    xSql = xSql & ",従業員データ.[氏名]"
    xSql = xSql & ",従業員データ.[入社年月日]"
    xSql = xSql & ",従業員データ.[退社年月日]"
    xSql = xSql & ",? AS [年月日]"
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    xSql = xSql & ",? AS [ｼﾌﾄ作成日時]"
    Call xParameterList.AddVarchar(xTempStr, 100)   'ｼﾌﾄ作成日時:Varchar(100)
    xSql = xSql & ",3 AS [店舗ﾌﾗｸﾞ]"
    xSql = xSql & ",0 AS [ｼﾌﾄ時間]"
    xSql = xSql & ",0 AS [ｼﾌﾄ日数]"
    xSql = xSql & ",0 AS [ﾃﾞｰﾀ区分]"
    xSql = xSql & ",'' AS [時間帯]"
    xSql = xSql & ",0 AS [表示順]"
    xSql = xSql & ",従業員データ.[応援ﾌﾗｸﾞ]"
    xSql = xSql & ",従業員データ.[表示用社員CD]"
    'FROM句
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT DISTINCT"
    xSql = xSql & " シフトデータ.[作成日時]"
    xSql = xSql & ",シフトデータ.[SESSIONID]"
    xSql = xSql & ",シフトデータ.[サーバー名]"
    xSql = xSql & ",シフトデータ.[企業CD]"
    xSql = xSql & ",シフトデータ.[店舗CD]"
    xSql = xSql & ",シフトデータ.[部署CD]"
    xSql = xSql & ",[M_店舗].[店舗名称]"
    xSql = xSql & ",[M_部署].[部署名称]"
    xSql = xSql & ",シフトデータ.[社員CD]"
    xSql = xSql & ",シフトデータ.[氏名]"
    xSql = xSql & ",[M_社員].[入社年月日]"
    xSql = xSql & ",[M_社員].[退社年月日]"
    xSql = xSql & ",MAX(CASE WHEN シフトデータ.[店舗CD] = シフトデータ.[所属店舗CD] AND シフトデータ.[部署CD] = シフトデータ.[所属部署CD]"
    xSql = xSql & " THEN 0" '通常データ
    xSql = xSql & " ELSE 1" '応援入データ
    xSql = xSql & " END) AS 応援ﾌﾗｸﾞ"
    xSql = xSql & ",[M_社員].[表示用社員CD]"
    xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS シフトデータ WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_社員] WITH(NOLOCK)"
    xSql = xSql & " ON [M_社員].[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND [M_社員].[社員CD] = シフトデータ.[社員CD]"
    xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = シフトデータ.[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_部署] WITH(NOLOCK)"
    xSql = xSql & " ON [M_部署].[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND [M_部署].[部署CD] = シフトデータ.[部署CD]"
    xSql = xSql & " WHERE シフトデータ.[作成日時] = ?"
    xSql = xSql & " AND シフトデータ.[SESSIONID] = ?"
    xSql = xSql & " AND シフトデータ.[サーバー名] = ?"
    xSql = xSql & " AND シフトデータ.[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS 従業員単位データ WITH(NOLOCK)"
    xSql = xSql & " WHERE 従業員単位データ.[作成日時] = シフトデータ.[作成日時]"
    xSql = xSql & " AND 従業員単位データ.[SESSIONID] = シフトデータ.[SESSIONID]"
    xSql = xSql & " AND 従業員単位データ.[サーバー名] = シフトデータ.[サーバー名]"
    xSql = xSql & " AND 従業員単位データ.[企業CD] = シフトデータ.[企業CD]"
    xSql = xSql & " AND 従業員単位データ.[社員CD] = シフトデータ.[社員CD]"
    xSql = xSql & " AND 従業員単位データ.[店舗CD] = シフトデータ.[店舗CD]"
    xSql = xSql & " AND 従業員単位データ.[部署CD] = シフトデータ.[部署CD]"
    xSql = xSql & " AND 従業員単位データ.[年月日] = '9999/99/99'"
    xSql = xSql & " AND 従業員単位データ.[ｼﾌﾄ順] = 0"
    xSql = xSql & ")"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    Call xParameterList.AddVarchar(apdateTargetKikanFrom, 10)   '年月日:Varchar(10)
    Call xParameterList.AddVarchar(apdateTargetKikanTo, 10)     '年月日:Varchar(10)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " シフトデータ.[作成日時]"
    xSql = xSql & ",シフトデータ.[SESSIONID]"
    xSql = xSql & ",シフトデータ.[サーバー名]"
    xSql = xSql & ",シフトデータ.[企業CD]"
    xSql = xSql & ",シフトデータ.[店舗CD]"
    xSql = xSql & ",シフトデータ.[部署CD]"
    xSql = xSql & ",[M_店舗].[店舗名称]"
    xSql = xSql & ",[M_部署].[部署名称]"
    xSql = xSql & ",シフトデータ.[社員CD]"
    xSql = xSql & ",シフトデータ.[氏名]"
    xSql = xSql & ",[M_社員].[入社年月日]"
    xSql = xSql & ",[M_社員].[退社年月日]"
    xSql = xSql & ",[M_社員].[表示用社員CD]"
    xSql = xSql & ") AS 従業員データ"
    xSql = xSql & vJoinSql
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertSVFWork_Jyugyoin(pdf_ter220_1_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    xDate = CDate(apdateTargetKikanFrom)

    For xIdx = 1 To apintTargetDays

        xParameterList.Clear()

        'SQL文
        xSql = ""
        xSql = xSql & "UPDATE [SVE_ｼﾌﾄ表期間指定] "
        xSql = xSql & "SET "
        xSql = xSql & "[時間帯出勤" & xIdx & "] = NULLIF(シフト出勤時間_" & xIdx & ".[出勤時間], '')"
        xSql = xSql & ",[時間帯退勤" & xIdx & "] = NULLIF(シフト退勤時間_" & xIdx & ".[退勤時間], '')"
        xSql = xSql & ",[ｼﾌﾄ時間" & xIdx & "] = シフト労働時間_" & xIdx & ".労働時間 "
        xSql = xSql & ",[ｼﾌﾄ時間] = [ｼﾌﾄ時間] + ISNULL(シフト労働時間_" & xIdx & ".労働時間, 0)"
        xSql = xSql & ",[ｼﾌﾄ日数] = [ｼﾌﾄ日数] + CASE WHEN ISNULL(シフト労働時間_" & xIdx & ".労働時間, 0) > 0 THEN 1 ELSE 0 END"

        xSql = xSql & " FROM [SVE_ｼﾌﾄ表期間指定] AS 従業員データ"
    
        xSql = xSql & " LEFT JOIN [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS シフト出勤時間_" & xIdx & " WITH(NOLOCK)"
        xSql = xSql & " ON シフト出勤時間_" & xIdx & ".[作成日時] = ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
        xSql = xSql & " AND シフト出勤時間_" & xIdx & ".[SESSIONID] = 従業員データ.[SESSIONID]"
        xSql = xSql & " AND シフト出勤時間_" & xIdx & ".[サーバー名] = 従業員データ.[サーバー名]"
        xSql = xSql & " AND シフト出勤時間_" & xIdx & ".[企業CD] = 従業員データ.[企業CD]"
        xSql = xSql & " AND シフト出勤時間_" & xIdx & ".[社員CD] = 従業員データ.[社員CD]"
        xSql = xSql & " AND シフト出勤時間_" & xIdx & ".[店舗CD] = 従業員データ.[店舗CD]"
        xSql = xSql & " AND シフト出勤時間_" & xIdx & ".[部署CD] = 従業員データ.[部署CD]"
        xSql = xSql & " AND シフト出勤時間_" & xIdx & ".[年月日] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = シフト出勤時間_" & xIdx & ".[作成日時]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = シフト出勤時間_" & xIdx & ".[SESSIONID]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = シフト出勤時間_" & xIdx & ".[サーバー名]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = シフト出勤時間_" & xIdx & ".[企業CD]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = シフト出勤時間_" & xIdx & ".[社員CD]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[店舗CD] = シフト出勤時間_" & xIdx & ".[店舗CD]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[部署CD] = シフト出勤時間_" & xIdx & ".[部署CD]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = シフト出勤時間_" & xIdx & ".[年月日]"
        xSql = xSql & " AND (CASE WHEN [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[出勤時間] < ? THEN '1' ELSE '0' END) + [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[出勤時間]"
        xSql = xSql & " < (CASE WHEN シフト出勤時間_" & xIdx & ".[出勤時間] < ? THEN '1' ELSE '0' END) + シフト出勤時間_" & xIdx & ".[出勤時間]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(cfFormatDateYMD(xDate), 10)  '年月日:Varchar(10)
        Call xParameterList.AddVarchar(apstrShiftBeginTime, 5)      'シフト開始時間:Varchar(5)
        Call xParameterList.AddVarchar(apstrShiftBeginTime, 5)      'シフト開始時間:Varchar(5)
        xSql = xSql & " LEFT JOIN [WE_ｼﾌﾄﾃﾞｰﾀ更新F] AS シフト退勤時間_" & xIdx & " WITH(NOLOCK)"
        xSql = xSql & " ON シフト退勤時間_" & xIdx & ".[作成日時] = ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
        xSql = xSql & " AND シフト退勤時間_" & xIdx & ".[SESSIONID] = 従業員データ.[SESSIONID]"
        xSql = xSql & " AND シフト退勤時間_" & xIdx & ".[サーバー名] = 従業員データ.[サーバー名]"
        xSql = xSql & " AND シフト退勤時間_" & xIdx & ".[企業CD] = 従業員データ.[企業CD]"
        xSql = xSql & " AND シフト退勤時間_" & xIdx & ".[社員CD] = 従業員データ.[社員CD]"
        xSql = xSql & " AND シフト退勤時間_" & xIdx & ".[店舗CD] = 従業員データ.[店舗CD]"
        xSql = xSql & " AND シフト退勤時間_" & xIdx & ".[部署CD] = 従業員データ.[部署CD]"
        xSql = xSql & " AND シフト退勤時間_" & xIdx & ".[年月日] = ?"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[作成日時] = シフト退勤時間_" & xIdx & ".[作成日時]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[SESSIONID] = シフト退勤時間_" & xIdx & ".[SESSIONID]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[サーバー名] = シフト退勤時間_" & xIdx & ".[サーバー名]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[企業CD] = シフト退勤時間_" & xIdx & ".[企業CD]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[社員CD] = シフト退勤時間_" & xIdx & ".[社員CD]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[店舗CD] = シフト退勤時間_" & xIdx & ".[店舗CD]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[部署CD] = シフト退勤時間_" & xIdx & ".[部署CD]"
        xSql = xSql & " AND [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[年月日] = シフト退勤時間_" & xIdx & ".[年月日]"
        xSql = xSql & " AND (CASE WHEN [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[退勤時間] <= ? THEN '1' ELSE '0' END) + [WE_ｼﾌﾄﾃﾞｰﾀ更新F].[退勤時間]"
        xSql = xSql & " > (CASE WHEN シフト退勤時間_" & xIdx & ".[退勤時間] <= ? THEN '1' ELSE '0' END) + シフト退勤時間_" & xIdx & ".[退勤時間]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(cfFormatDateYMD(xDate), 10)  '年月日:Varchar(10)
        Call xParameterList.AddVarchar(apstrShiftBeginTime, 5)      'シフト開始時間:Varchar(5)
        Call xParameterList.AddVarchar(apstrShiftBeginTime, 5)      'シフト開始時間:Varchar(5)
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [作成日時]"
        xSql = xSql & ",[SESSIONID]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[社員CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部署CD]"
        xSql = xSql & ",SUM([労働時間]) AS 労働時間"
        xSql = xSql & " FROM [WE_ｼﾌﾄﾃﾞｰﾀ更新F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [年月日] = ?"
        Call xParameterList.AddVarchar(cfFormatDateYMD(xDate), 10)  '年月日:Varchar(10)
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [作成日時]"
        xSql = xSql & ",[SESSIONID]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[社員CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部署CD]"
        xSql = xSql & ") AS シフト労働時間_" & xIdx
        xSql = xSql & " ON シフト労働時間_" & xIdx & ".[作成日時] = ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時:Varchar(19)
        xSql = xSql & " AND シフト労働時間_" & xIdx & ".[SESSIONID] = 従業員データ.[SESSIONID]"
        xSql = xSql & " AND シフト労働時間_" & xIdx & ".[サーバー名] = 従業員データ.[サーバー名]"
        xSql = xSql & " AND シフト労働時間_" & xIdx & ".[企業CD] = 従業員データ.[企業CD]"
        xSql = xSql & " AND シフト労働時間_" & xIdx & ".[社員CD] = 従業員データ.[社員CD]"
        xSql = xSql & " AND シフト労働時間_" & xIdx & ".[店舗CD] = 従業員データ.[店舗CD]"
        xSql = xSql & " AND シフト労働時間_" & xIdx & ".[部署CD] = 従業員データ.[部署CD]"

        xSql = xSql & " WHERE  従業員データ.[作成日時] = ?"
        xSql = xSql & " AND 従業員データ.[SESSIONID] = ?"
        xSql = xSql & " AND 従業員データ.[サーバー名] = ?"
        Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)      '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)

        'UPDATE実行
        If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertSVFWork_Jyugyoin(pdf_ter220_1_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            Exit Function
        End If

        xDate = DateAdd("d", 1, xDate)

    Next

    Set xParameterList = Nothing
    
    afInsertSVFWork_Jyugyoin = True
    
End Function


Function afUpdateSVFWork_RequireNumber(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVFWork
'*  機能概要    : 必要人数の算出・UPDATE処理
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xDate
    Dim xIdx
    
    afUpdateSVFWork_RequireNumber = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = " UPDATE [SVE_ｼﾌﾄ表期間指定] SET "
    xDate = CDate(apdateTargetKikanFrom)
    For xIdx = 1 To apintTargetDays
        If xIdx > 1 Then
            xSql = xSql & ","
        End If
        xSql = xSql & "[必要人数" & xIdx & "] = "
        xSql = xSql & "ISNULL((SELECT"
        xSql = xSql & " SUM(日別人員.人数)"
        xSql = xSql & " FROM [E_日別時間別人員F] AS 日別人員"
        xSql = xSql & " WHERE 日別人員.[企業CD] = [SVE_ｼﾌﾄ表期間指定].[企業CD]"
        xSql = xSql & " AND 日別人員.[店舗CD] = [SVE_ｼﾌﾄ表期間指定].[店舗CD]"
        xSql = xSql & " AND 日別人員.[部署CD] = [SVE_ｼﾌﾄ表期間指定].[部署CD]"
        xSql = xSql & " AND 日別人員.[年月日] = ?"
        xSql = xSql & " AND 日別人員.[時間] = 99"
        xSql = xSql & " AND 日別人員.[分] = 99"
        xSql = xSql & "), 0)"
        Call xParameterList.AddVarchar(cfFormatDateYMD(xDate), 10)  '年月日:Varchar(10)
        xDate = DateAdd("d", 1, xDate)
    Next
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)      '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)
    
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateSVFWork_RequireNumber(pdf_ter220_1_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdateSVFWork_RequireNumber = True
    
End Function


Function afInsertSVFWork_NetNumber(ByVal vstrWorkCreateDate, ByVal vTimeZone, ByVal vTime_F, ByVal vTime_T, ByVal vSortOrder)
'************************************************************************
'*  関数名      : Function afCreateSVFWork
'*  機能概要    : 時間帯ごとに正味人数を登録
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*              : ByVal vTimeZone          : 時間帯
'*              : ByVal vTime_F            : 開始時刻
'*              : ByVal vTime_T            : 終了時刻
'*              : ByVal vSortOrder         : 表示順
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 24hシフトの時間帯判定バグ対応 by 吉村
'*              : Rev 24.9.5   V2A9-1121 help-12327 期間シフト入力のカウントがどのように計算されているのか by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
    
    afInsertSVFWork_NetNumber = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVE_ｼﾌﾄ表期間指定] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[SESSIONID]"
    xSql = xSql & ",[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[ｼﾌﾄ作成日時]"
    xSql = xSql & ",[店舗ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾃﾞｰﾀ区分]"
    xSql = xSql & ",[時間帯]"
    xSql = xSql & ",[表示順]"
    For xIdx = 1 To apintTargetDays
        xSql = xSql & ",[正味人数" & xIdx & "]"
    Next
    xSql = xSql & ",[正味人数計]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ワークデータ.[作成日時]"
    xSql = xSql & ",ワークデータ.[SESSIONID]"
    xSql = xSql & ",ワークデータ.[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",ワークデータ.[企業CD]"
    xSql = xSql & ",ワークデータ.[企業CDL]"
    xSql = xSql & ",ワークデータ.[企業名称L]"
    xSql = xSql & ",ワークデータ.[企業名称R]"
    xSql = xSql & ",ワークデータ.[店舗CD]"
    xSql = xSql & ",ワークデータ.[店舗名称]"
    xSql = xSql & ",99999 AS [部署CD]"
    xSql = xSql & ",0 AS [社員CD]"
    xSql = xSql & ",ワークデータ.[年月日]"
    xSql = xSql & ",ワークデータ.[ｼﾌﾄ作成日時]"
    xSql = xSql & ",ワークデータ.[店舗ﾌﾗｸﾞ]"
    xSql = xSql & ",1 AS [ﾃﾞｰﾀ区分]"
    xSql = xSql & ",? AS [時間帯]"
    Call xParameterList.AddVarchar(vTimeZone, 20)       '時間帯:Varchar(20)
    xSql = xSql & ",? AS [表示順]"
    Call xParameterList.AddNumeric(vSortOrder, 4, 0)    '表示順:Numeric(4, 0)
    For xIdx = 1 To apintTargetDays
        xSql = xSql & ",SUM("
        If vTime_F = vTime_T Then
            xSql = xSql & "CASE WHEN "
            xSql = xSql & " 時間帯出勤" & xIdx & " > '' AND 時間帯退勤" & xIdx & " > ''"
            xSql = xSql & " THEN 1"
            xSql = xSql & " ELSE 0"
            xSql = xSql & " END"
        ElseIf vTime_F < vTime_T Then
            '「時間帯の開始時刻＜時間帯の終了時刻」なので以下のいずれかでカウント
            '・出勤が時間帯の期間に含まれる(時間帯の開始時刻≦出勤＜時間帯の終了時刻)
            '・退勤が時間帯の期間に含まれる(時間帯の開始時刻＜退勤≦時間帯の終了時刻)
            '・出勤～退勤が時間帯を含んでいるケース
            '→(出勤≦時間帯の開始時刻＜時間帯の終了時刻≦退勤)
            '→(退勤＜出勤≦時間帯の開始時刻＜時間帯の終了時刻≦24:00)
            '→(00:00≦時間帯の開始時刻＜時間帯の終了時刻≦退勤＜出勤)
            xSql = xSql & "CASE WHEN "
            xSql = xSql & " (? <= 時間帯出勤" & xIdx & " AND 時間帯出勤" & xIdx & " < ?)"
            Call xParameterList.AddVarchar(vTime_F, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vTime_T, 5)  '終了時刻:Varchar(5)
            xSql = xSql & " OR (? < 時間帯退勤" & xIdx & " AND 時間帯退勤" & xIdx & " <= ?)"
            Call xParameterList.AddVarchar(vTime_F, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vTime_T, 5)  '終了時刻:Varchar(5)
            xSql = xSql & " OR (時間帯出勤" & xIdx & " <= ? AND ? <= 時間帯退勤" & xIdx & ")"
            Call xParameterList.AddVarchar(vTime_F, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vTime_T, 5)  '終了時刻:Varchar(5)
            xSql = xSql & " OR (時間帯退勤" & xIdx & " < 時間帯出勤" & xIdx & " AND (時間帯出勤" & xIdx & " <= ? OR ? <= 時間帯退勤" & xIdx & "))"
            Call xParameterList.AddVarchar(vTime_F, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vTime_T, 5)  '終了時刻:Varchar(5)
            xSql = xSql & " THEN 1"
            xSql = xSql & " ELSE 0"
            xSql = xSql & " END"
        Else
            xSql = xSql & "CASE WHEN "
            '出勤 ≧ 退勤
            xSql = xSql & "(時間帯出勤" & xIdx & " >= " & "時間帯退勤" & xIdx & ")"
            '時間帯の開始時刻 ＜ 退勤 ≦ 24:00
            xSql = xSql & " OR "
            xSql = xSql & "(? < 時間帯退勤" & xIdx & " AND 時間帯退勤" & xIdx & " <= '24:00')"
            Call xParameterList.AddVarchar(vTime_F, 5)  '開始時刻:Varchar(5)
            '00:00 ≦ 出勤 ＜ 時間帯の終了時刻
            xSql = xSql & " OR "
            xSql = xSql & "('00:00' <= 時間帯出勤" & xIdx & " AND 時間帯出勤" & xIdx & " < ?)"
            Call xParameterList.AddVarchar(vTime_T, 5)  '終了時刻:Varchar(5)
            xSql = xSql & " THEN 1"
            xSql = xSql & " ELSE 0"
            xSql = xSql & " END"
        End If
        xSql = xSql & ") AS [正味人数" & xIdx & "]"
    Next
    xSql = xSql & ",SUM("
    For xIdx = 1 To apintTargetDays
        If xIdx > 1 Then
            xSql = xSql & " + "
        End If
        If vTime_F = vTime_T Then
            xSql = xSql & "CASE WHEN "
            xSql = xSql & " 時間帯出勤" & xIdx & " > '' AND 時間帯退勤" & xIdx & " > ''"
            xSql = xSql & " THEN 1"
            xSql = xSql & " ELSE 0"
            xSql = xSql & " END"
        ElseIf vTime_F < vTime_T Then
            '「時間帯の開始時刻＜時間帯の終了時刻」なので以下のいずれかでカウント
            '・出勤が時間帯の期間に含まれる(時間帯の開始時刻≦出勤＜時間帯の終了時刻)
            '・退勤が時間帯の期間に含まれる(時間帯の開始時刻＜退勤≦時間帯の終了時刻)
            '・出勤～退勤が時間帯を含んでいるケース
            '→(出勤≦時間帯の開始時刻＜時間帯の終了時刻≦退勤)
            '→(退勤＜出勤≦時間帯の開始時刻＜時間帯の終了時刻≦24:00)
            '→(00:00≦時間帯の開始時刻＜時間帯の終了時刻≦退勤＜出勤)
            xSql = xSql & "CASE WHEN "
            xSql = xSql & " (? <= 時間帯出勤" & xIdx & " AND 時間帯出勤" & xIdx & " < ?)"
            Call xParameterList.AddVarchar(vTime_F, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vTime_T, 5)  '終了時刻:Varchar(5)
            xSql = xSql & " OR (? < 時間帯退勤" & xIdx & " AND 時間帯退勤" & xIdx & " <= ?)"
            Call xParameterList.AddVarchar(vTime_F, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vTime_T, 5)  '終了時刻:Varchar(5)
            xSql = xSql & " OR (時間帯出勤" & xIdx & " <= ? AND ? <= 時間帯退勤" & xIdx & ")"
            Call xParameterList.AddVarchar(vTime_F, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vTime_T, 5)  '終了時刻:Varchar(5)
            xSql = xSql & " OR (時間帯退勤" & xIdx & " < 時間帯出勤" & xIdx & " AND (時間帯出勤" & xIdx & " <= ? OR ? <= 時間帯退勤" & xIdx & "))"
            Call xParameterList.AddVarchar(vTime_F, 5)  '開始時刻:Varchar(5)
            Call xParameterList.AddVarchar(vTime_T, 5)  '終了時刻:Varchar(5)
            xSql = xSql & " THEN 1"
            xSql = xSql & " ELSE 0"
            xSql = xSql & " END"
        Else
            xSql = xSql & "CASE WHEN "
            '出勤 ＞ 退勤
            xSql = xSql & "(時間帯出勤" & xIdx & " > " & "時間帯退勤" & xIdx & ")"
            '時間帯の開始時刻 ＜ 退勤 ≦ 24:00
            xSql = xSql & " OR "
            xSql = xSql & "(? < 時間帯退勤" & xIdx & " AND 時間帯退勤" & xIdx & " <= '24:00')"
            Call xParameterList.AddVarchar(vTime_F, 5)  '開始時刻:Varchar(5)
            '00:00 ≦ 出勤 ＜ 時間帯の終了時刻
            xSql = xSql & " OR "
            xSql = xSql & "('00:00' <= 時間帯出勤" & xIdx & " AND 時間帯出勤" & xIdx & " < ?)"
            Call xParameterList.AddVarchar(vTime_T, 5)  '終了時刻:Varchar(5)
            xSql = xSql & " THEN 1"
            xSql = xSql & " ELSE 0"
            xSql = xSql & " END"
        End If
    Next
    xSql = xSql & ") AS [正味人数計]"
    xSql = xSql & " FROM [SVE_ｼﾌﾄ表期間指定] AS ワークデータ WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)  '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " ワークデータ.[作成日時]"
    xSql = xSql & ",ワークデータ.[SESSIONID]"
    xSql = xSql & ",ワークデータ.[ｻｰﾊﾞｰ名]"
    xSql = xSql & ",ワークデータ.[企業CD]"
    xSql = xSql & ",ワークデータ.[企業CDL]"
    xSql = xSql & ",ワークデータ.[企業名称L]"
    xSql = xSql & ",ワークデータ.[企業名称R]"
    xSql = xSql & ",ワークデータ.[店舗CD]"
    xSql = xSql & ",ワークデータ.[店舗名称]"
    xSql = xSql & ",ワークデータ.[年月日]"
    xSql = xSql & ",ワークデータ.[ｼﾌﾄ作成日時]"
    xSql = xSql & ",ワークデータ.[店舗ﾌﾗｸﾞ]"
    
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertSVFWork_NetNumber(pdf_ter220_1_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsertSVFWork_NetNumber = True
    
End Function

Function afUpdateWeekKubun(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afUpdateWeekKubun
'*  機能概要    : 曜日区分の更新
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*              : Rev 15.9.03 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx

	afUpdateWeekKubun = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " UPDATE SVE_ｼﾌﾄ表期間指定 "
	xSql = xSql & " SET "
	For xIdx = 1 To apintTargetDays
		If xIdx <> 1 Then
			xSql = xSql & " , "
		End If
		xSql = xSql & " 曜日区分" & xIdx
        xSql = xSql & " = CASE WHEN EXISTS ( SELECT * FROM M_祝祭日 WHERE M_祝祭日.年月日 = DATEADD(day, " & xIdx - 1 & ", SVE_ｼﾌﾄ表期間指定.年月日) )"
        xSql = xSql & "        THEN 2 "
        xSql = xSql & "        ELSE "
        xSql = xSql & "            CASE DATEPART(DW, DATEADD(day, " & xIdx - 1 & ", SVE_ｼﾌﾄ表期間指定.年月日)) "
        xSql = xSql & "            WHEN 7 THEN 1 "
        xSql = xSql & "            WHEN 1 THEN 2 "
        xSql = xSql & "                   ELSE 0 "
        xSql = xSql & "            END "
        xSql = xSql & "        END "
	Next
	xSql = xSql & "  FROM SVE_ｼﾌﾄ表期間指定 "
    xSql = xSql & "  LEFT JOIN M_祝祭日 "
    xSql = xSql & "         ON M_祝祭日.年月日 = SVE_ｼﾌﾄ表期間指定.年月日 "
	xSql = xSql & "  WHERE 作成日時 = ? "
	xSql = xSql & "   AND SESSIONID = ? "
	xSql = xSql & "   AND ｻｰﾊﾞｰ名 = ? "
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)      '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名:Varchar(20)

	'Update実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWeekKubun(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing
	afUpdateWeekKubun = True

End Function

Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{" & afWrapStr("strMessage") & ":" & afWrapStr(apstrMessage)
    Response.Write "," & afWrapStr("strPdfName") & ":" & afWrapStr(apstrPdfName)
    Response.Write "}"
End Sub
%>
