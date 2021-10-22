<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tef050/include_ajax.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名  : create_preview_ajax.asp
'*  機能概要    : 帳票作成を行うajax処理
'*  備考        : tef210(期間シフト入力)から帳票を表示する際に使用
'*  更新履歴    : Rev 14.10.29 新規作成 by森川
'*              : Rev 15.10.5 №15_035 店舗ごとに部署作成・時間表記対応 INCLUDE修正 by 藤本
'*              : Rev 15.10.5  include_ajax.aspに修正 by 吉村
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
    '■変数宣言
    Dim bHeaderAdded        'SendHTMLHeader内で使用するグローバル変数・
    Dim apstrPdfName        'PDFファイル名
    Dim apstrMessage        '結果メッセージ（正常時は空文字）
    Dim apRequestDataMap
    
    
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
    apstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrKensakuJouken      = apRequestDataMap.GetStr("hidKensakuJouken")                   '検索条件[1:年月日/2:月度]
    apstrSelGatsudo         = apRequestDataMap.GetStr("hidSelDateGatsudo")                  '月度[yyyy/mm]
    apstrSelDateFrom        = apRequestDataMap.GetStr("hidSelDateFrom")                     '年月日From[yyyy/mm/dd]
    apstrSelDateTo          = apRequestDataMap.GetStr("hidSelDateTo")                       '年月日To[yyyy/mm/dd]
    apstrSelBushoCode       = apRequestDataMap.GetStr("hidselBusho")                        '部署CD
    apstrJugyouinKubun      = apRequestDataMap.GetStr("hidJugyouinKubun")                   '従業員区分
    apstrShainCode          = apRequestDataMap.GetStr("hidShainCode")                       '従業員CD
    apstrKensakuTenpoCD     = apRequestDataMap.GetStr("hidKensakuTenpoCode")                '店舗CD
    apstrKitenbi            = apRequestDataMap.GetStr("hidKitenDay")                        '基点日
    apintFcMode             = apRequestDataMap.GetInt("hidFcMode",G_CON_FC_MODE_NORMAL)     'FCモード
    aplngSelKigyoCD         = apRequestDataMap.GetStr("hidSelKigyoCode")                    '選択企業CD（ｼﾞｰﾛｸﾞｲﾝ時のみ使用）
    
    
    '--固定項目をセット--
    apstrOutputType         = "2"       '出力条件：申請内容を確認
    apstrDisplayOrder       = "1"       '出力単位ラジオ：従業員
    apstrDisplayPage        = "0"       '出力単位チェック:選択した出力単位で改頁しない
    apstrShinseiData        = "1"       '申請データ：有
    apstrKinmuKeitai        = "3"       '勤務形態：全て
    apstrCommentInput       = "3"       'コメント入力：全て
    
    apstrKensakuJouken      = "1"       '※検索条件は引継値に関わらず、常に"年月日"で表示されるようにする(tef050での帳票表示時と月度の取得方法が異なるため)
    
    '--Session情報等のセット--
    aplngLogonKigyoCd	    = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    aplngTenpoCd	        = cfTryCLng(Trim(Session("wk_BrcCD")), 0)
    apstrCreateDate         = cfSetDatetime()
    apstrDateFrom           = apstrSelDateFrom
    apstrDateTo             = apstrSelDateTo
    
    apstrPdfName            = ""
    apstrMessage            = MSG_ERR001
    
    If apstrLogName = "tef210" Or apstrLogName = "tef211" Then
        'データ取得時アクセスログの出力
        Call csWriteAccessLog("期間シフト入力（帳票）")
    End If

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
    ' 表示用社員CDから内部用社員CDを取得
    '--------------------------------------------------
    If apstrShainCode <> "" Then
        If Not cfGetNaibuShainCD(aplngLogonKigyoCd, apstrShainCode, apstrNaibuShainCD) Then 
        	Response.End
        End if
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
'*  更新履歴    : Rev 14.10.29 新規作成 by森川
'*  　　　　    : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
    Dim xstrWorkCreateDate          'ワーク作成日時
    Dim xSql
    Dim xWhichRpt
    Dim objSvfAccessor
    
    xstrWorkCreateDate = cfSetDatetime()
    
    '操作監視履歴に開始を記録
    If PG_KANSHI = "ON" Then
        Call cfSrchWriteLog(False, xstrWorkCreateDate)
    End If
    
    '--------------------------------------------------------
    ' ワーク作成
    '--------------------------------------------------------
    If Not(afCreateSVFWork(xstrWorkCreateDate)) Then
        
        'エラーメッセージのセット
        If apintErrCd = P_CON_ERR_DATA_NONE Then
            apstrMessage = MSG_INF007
        Else
            apstrMessage = MSG_ERR001
        End If
            
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' ワーク抽出ＳＱＬ構築
    ' 【注意】
    '   ワーク抽出SQLはSVFに渡すため、パラメータクエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
    '--------------------------------------------------------
    xSql = ""
    xSql = afMakePreviewSql()
    
    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    Select Case cfIsExistData_Param(xSql, Nothing, "asMain_Preview(create_preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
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
    objSvfAccessor.pLayoutFileName = "tef050_1.xml"
    objSvfAccessor.pSql = xSql
    objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    
    apstrPdfName = objSvfAccessor.Execute()
    xWhichRpt = CLng(Request.QueryString("cboReport"))
    Call csOutputLogDebug("asMain_Preview(create_preview_ajax.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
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
        If apstrLogName = "tef210" Or apstrLogName = "tef211" Then
            'データ取得成功時アクセスログの出力
            Call csWriteAccessLogSuccess("期間シフト入力（帳票）")
        End If
    End If
    
End Sub


Function afCreateSVFWork(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afCreateSVFWork
'*  機能概要    : ワーク作成
'*  引数        : ByVal vstrWorkCreateDate : ワーク作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.10.29 新規作成 by森川
'************************************************************************
    
    afCreateSVFWork = False
    
    '--コメント入力方法の取得
    If Not afGetCommentType(P_CON_FROM_FILENAME_CREATE_PREVIEW) Then Exit Function
    
    '--SVE_シフト変更申請入力の作成
    If Not afInsertShinseiMeisaiData() Then Exit Function
    
    afCreateSVFWork = True
    
End Function


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.29 新規作成 by森川
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{" & afWrapStr("strMessage") & ":" & afWrapStr(apstrMessage)
    Response.Write "," & afWrapStr("strPdfName") & ":" & afWrapStr(apstrPdfName)
    Response.Write "}"
End Sub

Function afWrapStr(ByVal vStr)
    afWrapStr = """" & vStr & """"
End Function
%>
