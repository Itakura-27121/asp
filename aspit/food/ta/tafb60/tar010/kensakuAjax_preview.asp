<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspとsvfAccessor.aspとformat.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../../tafb60/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="../../tafb60/default_const.asp"-->
<!--#INCLUDE FILE="../../tafb60/default_dim.asp"-->
<!--#INCLUDE FILE="../../../../food/common/svfAccessor.asp"--> <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../../food/common/format.asp"-->      <% 'svfAccessor.asp内で必須 %>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 帳票出力処理時のajax処理
'*  備考        : このサンプルでは２つの帳票を１つのASPにまとめているが、
'*              : 帳票ごとにASPを分割してもよい。
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    
    'タブレットでの帳票表示対応のため、セッションチェックをコメント化
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    'If Not cfValidateSessionConnection() Then
        'Err.Raise 9999, , "Session Timeout"
    'End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap       = New RequestDataMap
    agstrLogName               = apRequestDataMap.GetStr("strLogName")
    apstrPdfType               = apRequestDataMap.GetStr("strPdfType")
    apstrPdfName               = ""
    aplngLogonKigyoCD_tar010   = apRequestDataMap.GetLng("hidLogonKigyoCD_tar010", 0)
    aplngKigyoCD_tar010        = apRequestDataMap.GetLng("hidKigyoCD_tar010", 0)
    aplngTenpoCD_tar010        = apRequestDataMap.GetLng("hidTenpoCD_tar010", 0)
    apstrUriagebi_tar010       = apRequestDataMap.GetStr("hidUriagebi_tar010")
    aplngFcMode_tar010         = apRequestDataMap.GetLng("hidFcMode_tar010", 0)
    apstrWorkCreateDate_tar010 = apRequestDataMap.GetStr("hidWorkCreateDate_tar010")
    apstrWorkCreateDate        = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())

    '画面表示金額
    If apRequestDataMap.GetLng("hidHyojijouken_tar010", 0) = 0 Then
        apstrHyojijouken_tar010 = "純売上(税込)"
    ElseIf apRequestDataMap.GetLng("hidHyojijouken_tar010", 0) = 1 Then
        apstrHyojijouken_tar010 = "純売上(税抜)"
    ElseIf apRequestDataMap.GetLng("hidHyojijouken_tar010", 0) = 2 Then
        apstrHyojijouken_tar010 = "総売上(税込)"
    ElseIf apRequestDataMap.GetLng("hidHyojijouken_tar010", 0) = 3 Then
        apstrHyojijouken_tar010 = "総売上(税抜)"
    End If

    Call csCollectOperationLog("帳票出力 売上速報(日報)")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apstrPdfType＝【" & apstrPdfType & "】")
        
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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    
    '--------------------------------------------------------
    ' ワークテーブル内のデータ事前削除
    '--------------------------------------------------------
    If Not afDeleteWork_MeisaiSearch() Then
        Exit Sub
    End If
        
    '--------------------------------------------------------
    ' 検索結果を全てワークテーブルに登録
    '--------------------------------------------------------
    If aplngTenpoCD_tar010 = 99999 Then
        '合計を登録
        If Not afInsertWork_MeisaiSearch_Goukei() Then
            Exit Sub
        End If    
    Else
        '明細を登録    
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    End If

	'----------------------------------------------
	' 企業情報をUPDATE
	'----------------------------------------------
    If Not afUpdateWork_Kigyo() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' ワーク抽出ＳＱＬ構築
    ' 【注意】
    '   ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
    '--------------------------------------------------------
    xSql = afGetSQL_ForPDF()
    
    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    Set xDBResult = cfIsExistData(xSql, Nothing, "asAjaxMain(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode_tar010 = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    
    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor
    xobjSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
    xobjSvfAccessor.pSql = xSql
    xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

    xobjSvfAccessor.AddItemAssign "売上実績", apstrHyojijouken_tar010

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

Function afGetSQL_ForPDF()
'************************************************************************
'*  関数名      : Function afGetSQL_ForPDF()
'*  機能概要    : ワーク抽出ＳＱＬ構築
'*  引数        : 無し
'*  戻り値      : ワーク抽出ＳＱＬ
'*  備考        : ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
'*              : また、SQLが長すぎるとエラーとなるため"*"を活用すること。
'*              : ※"tar010"は長いが、動作確認した結果セーフ
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SVA_売上日報].*"
    xSql = xSql & ",[WTA_売上速報].[未会計件数]"
    xSql = xSql & ",[WTA_売上速報].[未会計金額]"
    If aplngTenpoCD_tar010 <> 99999 Then
        xSql = xSql & ",[A_速報_日別売上F].[速報ﾃﾞｰﾀ作成日時] AS 速報データ作成日時"
    End If
    xSql = xSql & " FROM [SVA_売上日報] WITH(NOLOCK)"
    If aplngTenpoCD_tar010 <> 99999 Then
        xSql = xSql & " INNER JOIN [A_速報_日別売上F]"
        xSql = xSql & " ON [A_速報_日別売上F].[企業CD] = [SVA_売上日報].[企業CD]"
        xSql = xSql & " AND [A_速報_日別売上F].[店舗CD] = [SVA_売上日報].[店舗CD]"
        xSql = xSql & " AND [A_速報_日別売上F].[売上日] = '" & apstrUriagebi_tar010 & "'"
    End If
    xSql = xSql & " INNER JOIN [WTA_売上速報]"
    xSql = xSql & " ON [WTA_売上速報].[企業CD] = [SVA_売上日報].[企業CD]"
    xSql = xSql & " AND [WTA_売上速報].[店舗CD] = [SVA_売上日報].[店舗CD]"
    xSql = xSql & " AND [WTA_売上速報].[SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [WTA_売上速報].[作成日時] = '" & apstrWorkCreateDate_tar010 & "'"
    xSql = xSql & " AND [WTA_売上速報].[サーバー名] = '" & apstrServerName_tar010 & "'"
    xSql = xSql & " WHERE [SVA_売上日報].[SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [SVA_売上日報].[作成日時] = '" & apstrWorkCreateDate & "'"
    xSql = xSql & " AND [SVA_売上日報].[企業CD] = '" & aplngKigyoCD_tar010 & "'"
    xSql = xSql & " AND [SVA_売上日報].[店舗CD] = '" & aplngTenpoCD_tar010 & "'"
    afGetSQL_ForPDF = xSql
    
End Function

Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode_tar010
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        '"エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<br>詳細は、サーバーのアプリケーションイベントログを確認してください。"
        xMessage = MSG_ERR055
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode_tar010) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strPdfType"       : "<% cwStr(apstrPdfType) %>"
,"strPdfName"       : "<% cwStr(apstrPdfName) %>"
}
<%
End Sub
%>
