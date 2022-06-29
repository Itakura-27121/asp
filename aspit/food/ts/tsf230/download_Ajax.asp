<%@ Language=VBScript %>
<% Option Explicit %>
<!-- download_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<%
'************************************************************************
'*  ファイル名  : download_Ajax.asp
'*  機能概要    : ダウンロードの処理状況を読み込む
'*  備考        :
'*  更新履歴    : 2011/05/12 Ver 001 版数を001とする by 鈴木
'*              : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'************************************************************************
    '■変数宣言
    Dim objBASP
    Dim xstrSessionId
    Dim xstrCreateDate
    Dim xstrServerName
    Dim xProcessingRate
    Dim xMessage_995
    Dim xFileUrl 
    Dim xFileName
   
   '引継値取得
    Set objBASP = Server.CreateObject("BASP21")
    xstrSessionId   = Trim(CStr(Request("hidSessionId")))
    xstrCreateDate  = objBASP.Base64(Trim(CStr(Request("hidCreateDate"))), 5)
    xstrServerName  = Trim(CStr(Request("hidServerName")))
    Set objBASP = Nothing
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If Not cfConnectDatabase Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' 処理率取得
    '--------------------------------------------------
    Call afGetProcessingRate(xstrSessionId, xstrCreateDate, xstrServerName, xProcessingRate, xMessage_995, xFileUrl, xFileName)
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------
    ' HTML作成
    '--------------------------------------------------
    Call asCreateHtml(xProcessingRate, xMessage_995, xFileUrl, xFileName)


Function afGetProcessingRate(ByVal vSessionId, ByVal vCreateDate, ByVal vServerName, ByRef rProcessingRate, ByRef rMessage_995, ByRef rFileUrl, ByRef rFileName)
'************************************************************************
'*  関数名      : Function afGetProcessingRate
'*  機能概要    : 処理率取得処理
'*  引数        : ByVal vSessionId：SESSIONID
'*              : ByVal vCreateDate：作成日時
'*              : ByVal vServerName：サーバー名
'*  戻り値      : ByRef rProcessingRate：処理率
'*              : ByRef rMessage_995：処理率995の場合の出力メッセージ
'*              : ByRef rFileUrl：ダウンロードファイルURL
'*              : ByRef rFileName：ダウンロードファイル名
'*  備考        :
'*  更新履歴    : Rev 22.5.26  新規作成 by 川上
'************************************************************************
    Dim xSql
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    Dim xKoumoku
    
    '--------------------------------------------------
    '表示店舗リスト取得
    '--------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT 処理率"
    xSql = xSql & "     , ﾌｧｲﾙ名"
    xSql = xSql & "     , 保存先ﾊﾟｽ"
    xSql = xSql & "  FROM WT_処理状況2 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = '" & vSessionId & "'"
    xSql = xSql & "   AND 作成日時 = '" & vCreateDate & "'"
    'SQL実行
    Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
        Case SQL_NG
            Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))    
            Response.End()
        Case SQL_DATA_NONE
            'ありえないけど一応
            Call csOutputLogTxt(0, "(download_Ajax.asp):処理状況ワークが削除された【SQL】" & xSql, "Error", Session("PROCID"))  
            Response.End()
    End Select
    
    rProcessingRate = CLng(Trim(CStr(xTempTbl(0, 0))))

    If rProcessingRate = 100 Then
        rFileName = Trim(CStr(xTempTbl(1, 0)))
        rFileUrl  = "/tempcab/" & Split(Trim(CStr(xTempTbl(2, 0))), "\")(2) & "/" & rFileName
    Else
        rFileName = ""
        rFileUrl  = ""
    End If

    rMessage_995 = ""
    If rProcessingRate = 995 Then
        'TODO処理率が995の場合、不足項目を取得
        '◎取引情報で不足している項目を取得
        xSql = ""
        xSql = xSql & "    SELECT 仕入先略称"
        xSql = xSql & "      FROM WS_会計連携DL_全銀フォーマット_取引情報 WITH(NOLOCK)"
        xSql = xSql & "     WHERE 作成日時 = '" & vCreateDate & "'"
        xSql = xSql & "       AND SESSIONID = '" & vSessionId & "'"
        xSql = xSql & "       AND サーバー名 = '" & vServerName & "'"
        xSql = xSql & "       AND データ取得元区分 = 0"
        xSql = xSql & "       AND 被仕向銀行番号 = 0"
        xSql = xSql & "  GROUP BY 仕入先CD,仕入先略称"
        'SQL実行
        Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
            Case SQL_NG
                Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))    
                Response.End()
            Case SQL_SUCCESS
                For xIdx = 0 To xTempCnt -1
                    rMessage_995 = rMessage_995 & "仕入先" & xTempTbl(xIdx,0) & "の取引銀行情報を設定してください。 <br>"
                Next
        End Select

        '◎変換区分で不足している項目を取得(被仕向銀行番号)
        xSql = ""
        xSql = xSql & "    SELECT 仕入先略称"
        xSql = xSql & "         , 営業所名称"
        xSql = xSql & "      FROM WS_会計連携DL_全銀フォーマット_取引情報 WITH(NOLOCK)"
        xSql = xSql & "     WHERE 作成日時 = '" & vCreateDate & "'"
        xSql = xSql & "       AND SESSIONID = '" & vSessionId & "'"
        xSql = xSql & "       AND サーバー名 = '" & vServerName & "'"
        xSql = xSql & "       AND データ取得元区分 = 1"
        xSql = xSql & "       AND 被仕向銀行番号 = 0"
        xSql = xSql & "  GROUP BY 仕入先CD, 仕入先営業所CD, 仕入先略称, 営業所名称"
        'SQL実行
        Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
            Case SQL_NG
                Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))    
                Response.End()
            Case SQL_SUCCESS
                xSql = ""
                xSql = xSql & "    SELECT 表示項目名"
                xSql = xSql & "      FROM MNT_全銀フォーマット必須項目 WITH(NOLOCK)"
                xSql = xSql & "     WHERE 項目名 = '被仕向銀行番号'"
                Select Case cfGetSearchData(xSql, xKoumoku, False)
                    Case SQL_NG
                        Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))    
                        Response.End()
                    Case SQL_SUCCESS
                        For xIdx = 0 To xTempCnt -1
                            rMessage_995 = rMessage_995 & "仕入先" & xTempTbl(xIdx,0) & "営業所" & xTempTbl(xIdx,1) & "の" & xKoumoku & "を設定してください。<br>"
                        Next
                End Select
        End Select    
        '◎変換区分で不足している項目を取得(被仕向支店番号)
        xSql = ""
        xSql = xSql & "    SELECT 仕入先略称"
        xSql = xSql & "         , 営業所名称"
        xSql = xSql & "      FROM WS_会計連携DL_全銀フォーマット_取引情報 WITH(NOLOCK)"
        xSql = xSql & "     WHERE 作成日時 = '" & vCreateDate & "'"
        xSql = xSql & "       AND SESSIONID = '" & vSessionId & "'"
        xSql = xSql & "       AND サーバー名 = '" & vServerName & "'"
        xSql = xSql & "       AND データ取得元区分 = 1"
        xSql = xSql & "       AND 被仕向支店番号 = 0"
        xSql = xSql & "  GROUP BY 仕入先CD, 仕入先営業所CD, 仕入先略称, 営業所名称"
        'SQL実行
        Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
            Case SQL_NG
                Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))    
                Response.End()
            Case SQL_SUCCESS
                xSql = ""
                xSql = xSql & "    SELECT 表示項目名"
                xSql = xSql & "      FROM MNT_全銀フォーマット必須項目 WITH(NOLOCK)"
                xSql = xSql & "     WHERE 項目名 = '被仕向支店番号'"
                Select Case cfGetSearchData(xSql, xKoumoku, False)
                    Case SQL_NG
                        Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))    
                        Response.End()
                    Case SQL_SUCCESS
                        For xIdx = 0 To xTempCnt -1
                            rMessage_995 = rMessage_995 & "仕入先" & xTempTbl(xIdx,0) & "営業所" & xTempTbl(xIdx,1) & "の" & xKoumoku & "を設定してください。<br>"
                        Next
                End Select
        End Select    
        '◎変換区分で不足している項目を取得(口座番号)
        xSql = ""
        xSql = xSql & "    SELECT 仕入先略称"
        xSql = xSql & "         , 営業所名称"
        xSql = xSql & "      FROM WS_会計連携DL_全銀フォーマット_取引情報 WITH(NOLOCK)"
        xSql = xSql & "     WHERE 作成日時 = '" & vCreateDate & "'"
        xSql = xSql & "       AND SESSIONID = '" & vSessionId & "'"
        xSql = xSql & "       AND サーバー名 = '" & vServerName & "'"
        xSql = xSql & "       AND データ取得元区分 = 1"
        xSql = xSql & "       AND 口座番号 = ''"
        xSql = xSql & "  GROUP BY 仕入先CD, 仕入先営業所CD, 仕入先略称, 営業所名称"
        'SQL実行
        Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
            Case SQL_NG
                Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))    
                Response.End()
            Case SQL_SUCCESS
                xSql = ""
                xSql = xSql & "    SELECT 表示項目名"
                xSql = xSql & "      FROM MNT_全銀フォーマット必須項目 WITH(NOLOCK)"
                xSql = xSql & "     WHERE 項目名 = '口座番号'"
                Select Case cfGetSearchData(xSql, xKoumoku, False)
                    Case SQL_NG
                        Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))    
                        Response.End()
                    Case SQL_SUCCESS
                        For xIdx = 0 To xTempCnt -1
                            rMessage_995 = rMessage_995 & "仕入先" & xTempTbl(xIdx,0) & "営業所" & xTempTbl(xIdx,1) & "の" & xKoumoku & "を設定してください。<br>"
                        Next
                End Select
        End Select
        '◎変換区分で不足している項目を取得(受取人名)
        xSql = ""
        xSql = xSql & "    SELECT 仕入先略称"
        xSql = xSql & "         , 営業所名称"
        xSql = xSql & "      FROM WS_会計連携DL_全銀フォーマット_取引情報 WITH(NOLOCK)"
        xSql = xSql & "     WHERE 作成日時 = '" & vCreateDate & "'"
        xSql = xSql & "       AND SESSIONID = '" & vSessionId & "'"
        xSql = xSql & "       AND サーバー名 = '" & vServerName & "'"
        xSql = xSql & "       AND データ取得元区分 = 1"
        xSql = xSql & "       AND 受取人名 = ''"
        xSql = xSql & "  GROUP BY 仕入先CD, 仕入先営業所CD, 仕入先略称, 営業所名称"
        'SQL実行
        Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
            Case SQL_NG
                Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))    
                Response.End()
            Case SQL_SUCCESS
                xSql = ""
                xSql = xSql & "    SELECT 表示項目名"
                xSql = xSql & "      FROM MNT_全銀フォーマット必須項目 WITH(NOLOCK)"
                xSql = xSql & "     WHERE 項目名 = '受取人名'"
                Select Case cfGetSearchData(xSql, xKoumoku, False)
                    Case SQL_NG
                        Call csOutputLogTxt(err.number, "(download_Ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))    
                        Response.End()
                    Case SQL_SUCCESS
                        For xIdx = 0 To xTempCnt -1
                            rMessage_995 = rMessage_995 & "仕入先" & xTempTbl(xIdx,0) & "営業所" & xTempTbl(xIdx,1) & "の" & xKoumoku & "を設定してください。<br>"
                        Next
                End Select
        End Select        
        If rMessage_995 = "" Then
            rProcessingRate = 999
        End If

    End If
    

End Function

Sub asCreateHtml(ByVal vProcessingRate, ByVal vMessage_995, ByVal vFileUrl, ByVal vFileName)
'************************************************************************
'*  関数名      : Function asCreateHtml()
'*  機能概要    : HTMLを作成する
'*  引数        : ByVal vProcessingRate : 処理率
'*  　　        : ByVal vMessage_995 : 処理率995の場合の出力メッセージ
'*  　　        : ByVal vFileUrl  : ダウンロードファイルURL
'*  　　        : ByVal vFileName : ダウンロードファイル名
'*  備考        : 
'*  更新履歴    : Rev 22.5.26  新規作成 by 川上
'************************************************************************

    'HTML作成
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<table class="tbl_radius tbl_border" style="width:100%">
<tr>
    <td class="cell_header" style="width:22%"  nowrap>
        進捗状況
    </td>
    <td class="cell_field"  style="width:*">
<%
    Select Case vProcessingRate
        Case 0      '処理中
%>
        <span id="spanStatusMessage" style="color:blue;"><marquee scrollamount="10">～現在データ出力中～　処理終了までしばらくお待ち下さい</marquee></span>
<%
        Case 995    '項目不足
%>
        <span id="spanStatusMessage" style="color:blue;"><%= vMessage_995 %></span>
<%
        Case 996    '買掛締
%>
        <span id="spanStatusMessage" style="color:blue;">買掛締め済みの期間を指定してください。</span>
<%
        Case 997    '出力件数オーバー
%>
        <span id="spanStatusMessage" style="color:blue;">出力件数が多すぎます。絞込条件を再入力してください</span>
<%
        Case 998    '対象データ無し
%>
        <span id="spanStatusMessage" style="color:blue;">対象データは存在しませんでした</span>
<%
        Case 999    'エラー
%>
        <span id="spanStatusMessage" style="color:red;"><%= MSG_ERR001%></span>
<%
        Case 100    '処理成功
%>
        <span id="spanStatusMessage" style="color:red;">ダウンロードファイルの抽出が完了しました。<br>下のリンクを右クリックして「<% = cfGetSaveCommandName() %>」を選択して下さい。 </span>
    </td>
</tr>
<tr>
    <td class="cell_header" nowrap>
        ダウンロードファイル
    </td>
    <td class="cell_field">
        <a onclick="cfDownloadFile();return false;" href="<%= vFileUrl %>" >
        <%= Trim(CStr(vFileName))%>
        </a>
<%
    End Select
%>
    </td>
</tr>
</table>
<%
End Sub    
%>






