<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->

<%
'************************************************************************
'*  ファイル名  : upload_layer_ajax_upload.asp
'*  機能概要    : アップロード処理
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim apstrFileName       '送信ファイル名
    Dim apobjFSO            'FileSystemObject
    Dim apobjBASP           'BASP
    Dim apBarray            'Request.BinaryReadメソッドで読込んだフォーム全体の内容。
    Dim apstrTempPath

    Dim apstrMessage        '結果メッセージ
    Dim aplngErrCd
    Dim apstrErrMsg
    Dim apstrCreateDate
    Dim apstrLogName
    Dim apstrArrayUpdate()  'アップロード用データ配列(登録・更新用)
    Dim apstrArrayDelete()  'アップロード用データ配列(削除用)
    Dim apintUpdateRowCnt
    Dim apintDeleteRowCnt
    Dim apstrKigyoList()    '自社管理CD設定可能企業リスト用配列
    Dim apintKigyoListCnt
    Dim apblnExistTenpo     '店舗存在フラグ
    Dim apblnExistBumon     '部門存在フラグ

    Set apobjFSO  = Server.CreateObject("Scripting.FileSystemObject")
    Set apobjBASP = Server.CreateObject("BASP21")

    apstrLogName = SESSION("PROCID")

    '--------------------------------------------------------
    '主処理
    '--------------------------------------------------------
    Call asMain

    '--------------------------------------------------------
    '開放処理
    '--------------------------------------------------------
    Set apobjFSO = Nothing
    Set apobjBASP = Nothing

Sub asMain

    err.Clear

    '--------------------------------------------------
    'ファイル読込
    '--------------------------------------------------
    If afBinaryRead() = False Then
        Call asMsgHtml(afDispMsgFormat(apstrMessage))
        Exit Sub
    End If

    '--------------------------------------------------
    'ファイル名取得
    '--------------------------------------------------
    If afGetFileName() = False Then
        Call asMsgHtml(afDispMsgFormat(apstrMessage))
        Exit Sub
    End If

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If Not cfConnectDatabase Then
        Call asMsgHtml(afDispMsgFormat(apstrMessage))
        Exit Sub
    End If

    '--------------------------------------------------
    'ファイルアップロード
    '--------------------------------------------------
    If Not afUploadFile() Then
        Call asMsgHtml(afDispMsgFormat(apstrMessage))
        Call cfCloseDatabase
        Exit Sub
    End If

    '--------------------------------------------------
    '[M_仕入先自社管理コード]の登録・更新
    '--------------------------------------------------
    If Not afExecuteQuery() Then
        Call cfCloseDatabase
        Call asMsgHtml(afDispMsgFormat(apstrMessage))
        Exit Sub
    Else
        Call asMsgHtml("正常に更新されました。")
    End If

    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase

End Sub

Function afBinaryRead
'************************************************************************
'*  関数名    : afBinaryRead
'*  機能概要  : ファイル読込
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時
'*  備考      :
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************

    apBarray = Request.BinaryRead(Request.TotalBytes)

    'エラー検出
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "afBinaryRead(upload_layer_ajax_upload.asp):ファイル読込に失敗:" & err.Description, "Error",apstrLogName)
        Exit Function
    End If

    '正常終了
    afBinaryRead = True

End Function


Function afGetFileName()
'************************************************************************
'*  関数名    : afGetFileName
'*  機能概要  : ファイル名取得
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時
'*  備考      :
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************

    'ファイルパス取得
    apstrFileName   = apobjBASP.FormFileName(apBarray,"nameFilePath")
    apstrCreateDate = apobjBASP.Form(apBarray,"hidCreateDate_upload")

    If apstrFileName <> "" Then
        If InstrRev(apstrFileName, "\") <> 0 Then
            If apstrFileName <> Mid(apstrFileName, InstrRev(apstrFileName, "\")) Then
                apstrFileName = Mid(apstrFileName, InstrRev(apstrFileName, "\") + 1)
            End If
        End If

        'エラー検出
        If err <> 0 Then
            Call csOutputLogTxt(err.number, "afGetFileName(upload_layer_ajax_upload.asp):ファイル名取得に失敗:" & err.Description & "ファイルパス：" & xstrFilePath , "Error",apstrLogName)
            Exit Function
        End If
    End If


    '正常終了
    afGetFileName = True

End Function

Function afUploadFile
'************************************************************************
'*  関数名    : Sub afUploadFile
'*  機能概要  : アップロード処理
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時
'*  備考      :
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xFolderName
    Dim xstrFromPath
    Dim rc
    Dim xFileSize
    Dim xobjFile
    Dim xRowCount
    Dim xstrLine
    Dim xContentList
    Dim i
    Dim xFormatErrCnt

    afUploadFile = False
    
    '保存フォルダ名生成
    xFolderName = Right("00000000" & CStr(session("wk_comcd")),8)
    xFolderName = xFolderName & right("0" & len(session.SessionID),2) & right("00000000000000000000" & session.SessionID,20) & replace(replace(replace(apstrCreateDate,"/",""),":","")," ","")
    xFolderName = "apcsv" & xFolderName

    '****************
    ' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
    '****************
    apstrTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderName

    '保存先フォルダ作成
    If apobjFSO.FolderExists(apstrTempPath) Then
        '既に同名フォルダが存在する場合は事前に削除する
        apobjFSO.DeleteFolder(apstrTempPath)
    End If
    apobjFSO.CreateFolder(apstrTempPath)
    
    'ファイルサイズチェック
    xFileSize = apobjBASP.FormFileSize(apBarray,"nameFilePath")
    If xFileSize = 0 Then
        Call csOutputLogTxt(err.number, "afUploadFile(upload_layer_ajax_upload.asp):ファイルアップロードに失敗:空ファイル", "Error",apstrLogName)
        Exit Function
    End If

    'ファイルをAPサーバーに保存
    rc = apobjBASP.FormSaveAs(apBarray,"nameFilePath", Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderName & "\" & apstrFileName)

    '---------------------------
    'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
    '---------------------------
    If apstrFileName <> "" Then
        '一時ﾌｧｲﾙ指定
        xstrFromPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderName & "\" & apstrFileName
      
    Else
        afUploadFile = False
        Exit Function
    End If
    
    'エラー検出
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "afUploadFile(upload_layer_ajax_upload.asp):ファイルアップロードに失敗:" & err.Description, "Error",apstrLogName)
        aplngErrCd = ERR.NUMBER
        apstrErrMsg = err.description
        Exit Function
    Else
        aplngErrCd = 0
        apstrErrMsg = "正常に送信されました"
    End If

    '------------------------------------
    'ファイル判定＆データ件数取得
    '------------------------------------
    Set xobjFile = apobjFSO.OpenTextFile(xstrFromPath, P_CON_FORREADING)

    xRowCount = 0 '行カウンタ
    xFormatErrCnt = 0
    apintUpdateRowCnt = 0
    apintDeleteRowCnt = 0
    Redim apstrArrayUpdate(0)
    Redim apstrArrayDelete(0)

    '設定可能企業CDリストの取得
    If Not afSelectKigyoCodeList() Then
        Exit Function
    End If

    Do While Not xobjFile.AtEndOfStream
        xstrLine = xobjFile.ReadLine     
        If xRowCount = 0 Then
            '---------------------------
            'ヘッダー行の内容チェック
            '---------------------------
            If xstrLine <> P_CON_HEADER_FORMAT Then
                Call asMessageFormat("", 0, "ヘッダー項目名が間違っています")
                xFormatErrCnt = xFormatErrCnt + 1
            End If
        Else
            '---------------------------
            '明細行の内容チェック
            '---------------------------

            '明細の項目数チェック
            xContentList = Split(xstrLine, ",")
            If UBound(xContentList) < P_CON_IDX_CSVUPLOAD_JISHAKANRICD Then
                Call asMessageFormat("", xRowCount, "CSVファイルの項目数が規定値に達していません")
                xFormatErrCnt = xFormatErrCnt + 1
            ElseIf UBound(xContentList) > P_CON_IDX_CSVUPLOAD_JISHAKANRICD Then
                Call asMessageFormat("", xRowCount, "CSVファイルの項目数が規定値を超えています")
                xFormatErrCnt = xFormatErrCnt + 1
            Else '項目数チェックOK

                '内容チェック
                For i = P_CON_IDX_CSVUPLOAD_SHIIRESAKICD to P_CON_IDX_CSVUPLOAD_JISHAKANRICD

                    Select Case i
                        Case P_CON_IDX_CSVUPLOAD_SHIIRESAKICD
                            If afUploadFileCommonCheck(i, xRowCount, xContentList(i), xFormatErrCnt) Then
                                If CStr(xContentList(i)) <> Cstr(aplngLogonShiiresakiCd) Then
                                    Call asMessageFormat(i, xRowCount, "ログオンユーザの仕入先CDと異なります")
                                    xFormatErrCnt = xFormatErrCnt + 1
                                    Exit For
                                End If
                            Else
                                Exit For
                            End If
                        Case P_CON_IDX_CSVUPLOAD_KIGYOCD
                            If afUploadFileCommonCheck(i, xRowCount, xContentList(i), xFormatErrCnt) Then
                                If Not afCheckExistKigyoCode(xContentList(i), xRowCount) Then
                                    xFormatErrCnt = xFormatErrCnt + 1
                                    Exit For
                                End If
                            Else
                                Exit For
                            End If
                        Case P_CON_IDX_CSVUPLOAD_TENPOCD
                            If afUploadFileCommonCheck(i, xRowCount, xContentList(i), xFormatErrCnt) Then
                                If Not afExistTenpoCode(xContentList(P_CON_IDX_CSVUPLOAD_KIGYOCD), xContentList(P_CON_IDX_CSVUPLOAD_TENPOCD), xContentList(P_CON_IDX_CSVUPLOAD_BUMONCD)) Then
                                    Exit Function
                                End If
                                If Not apblnExistTenpo Then
                                    Call asMessageFormat(i, xRowCount, "店舗CDがマスタに存在しません")
                                    xFormatErrCnt = xFormatErrCnt + 1
                                    Exit For
                                End If
                            Else
                                Exit For
                            End If
                        Case P_CON_IDX_CSVUPLOAD_BUMONCD
                            If afUploadFileCommonCheck(i, xRowCount, xContentList(i), xFormatErrCnt) Then
                                If Not afExistBumonCode(xContentList(P_CON_IDX_CSVUPLOAD_KIGYOCD), xContentList(P_CON_IDX_CSVUPLOAD_TENPOCD), xContentList(P_CON_IDX_CSVUPLOAD_BUMONCD)) Then
                                    Exit Function
                                End If
                                If Not apblnExistBumon Then
                                    Call asMessageFormat(i, xRowCount, "部門CDがマスタに存在しません")
                                    xFormatErrCnt = xFormatErrCnt + 1
                                    Exit For
                                End If
                            Else
                                Exit For
                            End If
                        Case P_CON_IDX_CSVUPLOAD_JISHAKANRICD
                            '空文字の場合は削除処理となるので内容のチェックを行わない
                            If CStr(xContentList(i)) = "" Then                    
                                '要素を配列に格納(削除用)
                                If apintDeleteRowCnt = 0 Then
                                    apstrArrayDelete(0) = CStr(xstrLine)
                                Else
                                    Redim Preserve apstrArrayDelete(apintDeleteRowCnt)
                                    apstrArrayDelete(apintDeleteRowCnt) = CStr(xstrLine)
                                End If
                                apintDeleteRowCnt = apintDeleteRowCnt + 1
                            Else
                                If afUploadFileCommonCheck(i, xRowCount, xContentList(i), xFormatErrCnt) Then
                                    '要素を配列に格納(登録・更新用)
                                    If apintUpdateRowCnt = 0 Then
                                        apstrArrayUpdate(0) = CStr(xstrLine)
                                    Else
                                        Redim Preserve apstrArrayUpdate(apintUpdateRowCnt)
                                        apstrArrayUpdate(apintUpdateRowCnt) = CStr(xstrLine)
                                    End If                        
                                    apintUpdateRowCnt = apintUpdateRowCnt + 1
                                End If
                            End If
                    End Select
                Next
            End If
        End If

        xRowCount = xRowCount + 1 '行数のカウントアップ
    Loop

    If (xRowCount - 1) = 0 THEN
        '明細行が存在しない
        If apstrMessage <> "" Then
            apstrMessage = apstrMessage & "<br>"
        End If
        apstrMessage = apstrMessage & "明細行が存在しません"
        xFormatErrCnt = xFormatErrCnt + 1
    End If

    Set xobjFile = Nothing

    If apobjFSO.GetFile(xstrFromPath).Name <> P_CON_UPLOAD_FILENAME Then
        apobjFSO.GetFile(xstrFromPath).Name = P_CON_UPLOAD_FILENAME
    End If

    'フォーマットエラーあり
    If xFormatErrCnt > 0 Then
        Exit Function
    End If

    '正常終了
    afUploadFile = True
    
End Function

Function afUploadFileCommonCheck(vHeaderKbn, vintRowCount, vstrTarget, rErrCnt)
'************************************************************************
'*  関数名    : function afUploadFileCommonCheck
'*  機能概要  : 共通するエラーチェック処理を行う
'*  引数      : vHeaderKbn    ヘッダー項目名区分
'*            : vintRowCount  現在の明細行数
'*            : vstrTarget    チェック対象
'*            : rErrCnt       エラーカウンタ
'*  戻り値    : true:チェックOK false:チェックNG
'*  備考      :
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xFormatNm
    Dim xIsErrFusuSyosu
    xIsErrFusuSyosu = False

    afUploadFileCommonCheck = False

    If CStr(vstrTarget) = "" Then
        Call asMessageFormat(vHeaderKbn, vintRowCount, "【項目名】は必須項目です")
        rErrCnt = rErrCnt + 1
        Exit Function
    End If

    If Not IsNumeric(vstrTarget) Then
        Call asMessageFormat(vHeaderKbn, vintRowCount, "【項目名】に数値以外が入力されています")
        rErrCnt = rErrCnt + 1
        Exit Function
    End If

    If vHeaderKbn = P_CON_IDX_CSVUPLOAD_TENPOCD Or vHeaderKbn = P_CON_IDX_CSVUPLOAD_BUMONCD Then
        If Len(CStr(vstrTarget)) > 4 Then
            Call asMessageFormat(vHeaderKbn, vintRowCount, "【項目名】は4桁以内です")
            rErrCnt = rErrCnt + 1
            Exit Function
        End If
    Else
        If Len(CStr(vstrTarget)) > 8 Then
            Call asMessageFormat(vHeaderKbn, vintRowCount, "【項目名】は8桁以内です")
            rErrCnt = rErrCnt + 1
            Exit Function
        End If
    End If

    If Len(CStr(vstrTarget)) > 4 Then
        '負数ﾁｪｯｸ時のCLng変換ｵｰﾊﾞｰﾌﾛｰ対策
        xFormatNm = Left(CStr(vstrTarget), 4)
    Else
        xFormatNm = vstrTarget
    End If
    If CLng(xFormatNm) < 0 Then
        Call asMessageFormat(vHeaderKbn, vintRowCount, "【項目名】に負数は入力できません")
        rErrCnt = rErrCnt + 1
        xIsErrFusuSyosu = True
    End If

    If InStr(CStr(vstrTarget), ".") > 0 Then
        Call asMessageFormat(vHeaderKbn, vintRowCount, "【項目名】に小数は入力できません")
        rErrCnt = rErrCnt + 1
        xIsErrFusuSyosu = True
    End If

    If xIsErrFusuSyosu Then
        '負数or小数チェックエラー
        Exit Function
    End If

    afUploadFileCommonCheck = True

End Function

Sub asMessageFormat(vHeaderKbn, vintRowCount, vstrMessage)
'************************************************************************
'*  関数名    : function asMessageFormat
'*  機能概要  : エラーメッセージをフォーマットする
'*  引数      : vHeaderKbn    ヘッダー項目名区分
'*            : vintRowCount     現在の明細行数
'*            : vstrMessage   エラー内容メッセージ
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xHeaderName

    Select Case vHeaderKbn
        Case P_CON_IDX_CSVUPLOAD_SHIIRESAKICD
            xHeaderName = P_CON_HEADER_SHIIRESAKICD
        Case P_CON_IDX_CSVUPLOAD_KIGYOCD
            xHeaderName = P_CON_HEADER_KIGYOCD
        Case P_CON_IDX_CSVUPLOAD_TENPOCD
            xHeaderName = P_CON_HEADER_TENPOCD
        Case P_CON_IDX_CSVUPLOAD_BUMONCD
            xHeaderName = P_CON_HEADER_BUMONCD
        Case P_CON_IDX_CSVUPLOAD_JISHAKANRICD
            xHeaderName = P_CON_HEADER_JISHAKANRICD
        Case Else
            xHeaderName = ""
    End Select 

    If apstrMessage <> "" Then
        apstrMessage = apstrMessage & "<br>"
    End If

    If xHeaderName = "" And vintRowCount = 0 Then
        apstrMessage = apstrMessage & "ヘッダー行 " & Replace(vstrMessage, "【項目名】", xHeaderName)
    Else
        apstrMessage = apstrMessage & (vintRowCount + 1) & "行目 " & Replace(vstrMessage, "【項目名】", xHeaderName)
    End If

End Sub

Function afExecuteQuery()
'************************************************************************
'*  関数名    : function afExecuteQuery
'*  機能概要  : [M_仕入先自社管理コード]登録・更新・削除処理関数の呼び出し
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時 
'*  備考      : 無し
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xstrLine
    Dim xColumnList
    Dim xUpdateRecord(4)

    afExecuteQuery = False

    objConn.BeginTrans 'トランザクション開始

    If apintUpdateRowCnt > 0 Then
        '登録・更新クエリ呼出
        For Each xstrLine In apstrArrayUpdate
            xColumnList = split(xstrLine, ",")
            xUpdateRecord(P_CON_IDX_CSVUPLOAD_SHIIRESAKICD) = CLng(xColumnList(P_CON_IDX_CSVUPLOAD_SHIIRESAKICD))
            xUpdateRecord(P_CON_IDX_CSVUPLOAD_KIGYOCD)      = CLng(xColumnList(P_CON_IDX_CSVUPLOAD_KIGYOCD))
            xUpdateRecord(P_CON_IDX_CSVUPLOAD_TENPOCD)      = CLng(xColumnList(P_CON_IDX_CSVUPLOAD_TENPOCD))
            xUpdateRecord(P_CON_IDX_CSVUPLOAD_BUMONCD)      = CLng(xColumnList(P_CON_IDX_CSVUPLOAD_BUMONCD))
            xUpdateRecord(P_CON_IDX_CSVUPLOAD_JISHAKANRICD) = CLng(xColumnList(P_CON_IDX_CSVUPLOAD_JISHAKANRICD))
            If Not afUpdateJishaKanriCode(xUpdateRecord) Then
                objConn.RollbackTrans 'ロールバック
                Exit Function
            End If
        Next
    End If

    If apintDeleteRowCnt > 0 Then
        '削除クエリ呼出
        If Not afDeleteJishaKanriCode() Then
            objConn.RollbackTrans 'ロールバック
            Exit Function
        End If
    End If

    objConn.CommitTrans 'コミット

    afExecuteQuery = True

End Function

Function afSelectKigyoCodeList()
'************************************************************************
'*  関数名    : Function afSelectKigyoCodeList
'*  機能概要  : 設定可能企業CDの一覧を取得する
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時
'*  備考      : 無し
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afSelectKigyoCodeList = False  
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [企業CD], [自社管理コード使用フラグ] "
    xSql = xSql & "FROM [M_取引設定] WITH (NOLOCK) "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD numeric(8, 0)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintKigyoListCnt, apstrKigyoList, "afSelectKigyoCodeList(upload_layer_ajax_upload.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS

    Case SQL_DATA_NONE
        Erase apstrKigyoList
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    afSelectKigyoCodeList = True

End Function

Function afCheckExistKigyoCode(vFileKigyoCd, vRowCount)
'************************************************************************
'*  関数名    : Function afCheckExistKigyoCode
'*  機能概要  : 設定可能企業一覧とファイル内企業CDを比較する
'*  引数      : vFileKigyoCd ファイル明細行企業CD
'*            : vRowCount ファイル明細行番号
'*  戻り値    : true:設定可能 false:設定不可
'*  備考      : 無し
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xIdx
    Dim xIsExistKigyo
    Dim xRecordNum
    xIsExistKigyo = False

    afCheckExistKigyoCode = False

    If apintKigyoListCnt = 0 Then
        Call asMessageFormat(P_CON_IDX_CSVUPLOAD_KIGYOCD, vRowCount, "取引設定されていない企業です")
        Exit Function
    End If

    For xIdx = 0 To apintKigyoListCnt - 1   
        If CStr(vFileKigyoCd) = CStr(apstrKigyoList(0, xIdx)) Then
            xIsExistKigyo = True
            xRecordNum = xIdx
            Exit For
        End If
    Next

    If Not xIsExistKigyo Then
        Call asMessageFormat(P_CON_IDX_CSVUPLOAD_KIGYOCD, vRowCount, "取引設定されていない企業です")
        Exit Function
    End If

    If Not apstrKigyoList(1 ,xRecordNum) Then      
        Call asMessageFormat(P_CON_IDX_CSVUPLOAD_KIGYOCD, vRowCount, "自社管理コードが使用できない企業です")
        Exit Function
    End If

    afCheckExistKigyoCode = True

End Function

Function afExistTenpoCode(vKigyoCd, vTenpoCd, vBumonCd)
'************************************************************************
'*  関数名    : Function afExistTenpoCode
'*  機能概要  : 設定可能店舗CDであるかをチェックする
'*  引数      : vKigyoCd ファイル行企業CD
'*            : vTenpoCd ファイル行店舗CD
'*            : vBumonCd ファイル行部門CD
'*  戻り値    : True:正常時、False:異常時
'*  備考      : 無し
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afExistTenpoCode = False
    apblnExistTenpo = False

    If CStr(vTenpoCd) = "0" Then
        afExistTenpoCode = True
        apblnExistTenpo = True
        Exit Function
    End If

    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & "FROM [M_取引設定] WITH (NOLOCK) "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "  AND [企業CD] = ? "
    xSql = xSql & "  AND [自社管理コード使用フラグ] = 1 "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD numeric(8, 0)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD   numeric(8, 0)
    xSql = xSql & "  AND EXISTS ( "
    xSql = xSql & "     SELECT * FROM ( "
    xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE2(aplngMstReferType, "0", aplngLogonShiiresakiCd, aplngLogonEigyoshoCd, aplngTenpoKbn, apstrKitenDay, vKigyoCd, "0", xParameterList, "0")
    xSql = xSql & "     ) AS TMP_店舗"
    xSql = xSql & "     WHERE TMP_店舗.[店舗CD] = ? "
    Call xParameterList.AddNumeric(vTenpoCd, 8, 0)                  '店舗CD   numeric(8, 0)
    xSql = xSql & "       AND [M_取引設定].[企業CD] = TMP_店舗.[企業CD] "
    xSql = xSql & "  ) "
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afExistTenpoCode(upload_layer_ajax_upload.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apblnExistTenpo = True
    Case SQL_DATA_NONE
        apblnExistTenpo = False
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    afExistTenpoCode = True

End Function

Function afExistBumonCode(vKigyoCd, vTenpoCd, vBumonCd)
'************************************************************************
'*  関数名    : Function afExistBumonCode
'*  機能概要  : 設定可能部門CDであるかをチェックする
'*  引数      : vKigyoCd ファイル行企業CD
'*            : vTenpoCd ファイル行店舗CD
'*            : vBumonCd ファイル行部門CD
'*  戻り値    : True:正常時、False:異常時
'*  備考      : 無し
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afExistBumonCode = False
    apblnExistBumon = False

    If CStr(vBumonCd) = "0" Then
        afExistBumonCode = True
        apblnExistBumon = True
        Exit Function
    End If

    If CStr(vTenpoCd) = "0" And CStr(vBumonCd) <> "0" Then
        afExistBumonCode = True
        Exit Function
    End If

    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * "
    xSql = xSql & "FROM [M_取引設定] WITH (NOLOCK) "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "  AND [企業CD] = ? "
    xSql = xSql & "  AND [自社管理コード使用フラグ] = 1 "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD numeric(8, 0)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD   numeric(8, 0)
    xSql = xSql & "  AND EXISTS ( "
    xSql = xSql & "     SELECT * FROM ( "
    xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE2(aplngMstReferType, "0", aplngLogonShiiresakiCd, aplngLogonEigyoshoCd, aplngTenpoKbn, apstrKitenDay, vKigyoCd, "0", xParameterList, "0")
    xSql = xSql & "     ) AS TMP_店舗"
    xSql = xSql & "     WHERE TMP_店舗.[店舗CD] = ? "
    Call xParameterList.AddNumeric(vTenpoCd, 8, 0)                  '店舗CD   numeric(8, 0)
    xSql = xSql & "     AND [M_取引設定].[企業CD] = TMP_店舗.[企業CD] "
    xSql = xSql & "     AND EXISTS ( "
    xSql = xSql & "         SELECT * "
    xSql = xSql & "         FROM [M_部門] WITH (NOLOCK) "
    xSql = xSql & "         WHERE [M_部門].[部門CD] = ? "
    Call xParameterList.AddNumeric(vBumonCd, 4, 0)                  '部門CD   numeric(4, 0)
    xSql = xSql & "           AND TMP_店舗.[企業CD] = [M_部門].[企業CD] "
    xSql = xSql & "           AND TMP_店舗.[店舗CD] = [M_部門].[店舗CD] "
    xSql = xSql & "     ) "
    xSql = xSql & "  ) "
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afExistBumonCode(upload_layer_ajax_upload.asp)", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apblnExistBumon = True
    Case SQL_DATA_NONE
        apblnExistBumon = False
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    afExistBumonCode = True

End Function

Function afUpdateJishaKanriCode(vRecord)
'************************************************************************
'*  関数名    : function afUpdateJishaKanriCode
'*  機能概要  : [M_仕入先自社管理コード]登録・更新処理
'*  引数      : vRecord アップロード用レコード
'*  戻り値    : True:正常時、False:異常時 
'*  備考      : 明細行ごとに呼出実行する
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCnt
    Dim xResultCode

    afUpdateJishaKanriCode = False
    
    'SQL文生成
    Set xParameterList = New ParameterList    
    xSql = ""
    xSql = xSql & "MERGE "
    xSql = xSql & "INTO [M_仕入先自社管理コード] AS [MAIN] "
    xSql = xSql & "    USING ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            ? AS [仕入先CD] "
    xSql = xSql & "            , ? AS [企業CD] "
    xSql = xSql & "            , ? AS [店舗CD] "
    xSql = xSql & "            , ? AS [部門CD] "
    xSql = xSql & "            , ? AS [自社管理CD] "
    xSql = xSql & "            , ? AS [ﾕｰｻﾞID] "
    xSql = xSql & "            , format(getdate(), 'yyyy/MM/dd HH:mm:ss') AS [更新日付] "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)                    '仕入先CD numeric(8, 0)
    Call xParameterList.AddNumeric(vRecord(P_CON_IDX_CSVUPLOAD_KIGYOCD), 8, 0)      '企業CD numeric(8, 0)
    Call xParameterList.AddNumeric(vRecord(P_CON_IDX_CSVUPLOAD_TENPOCD), 8, 0)      '店舗CD numeric(8, 0)
    Call xParameterList.AddNumeric(vRecord(P_CON_IDX_CSVUPLOAD_BUMONCD), 4, 0)      '部門CD numeric(4, 0)
    Call xParameterList.AddNumeric(vRecord(P_CON_IDX_CSVUPLOAD_JISHAKANRICD), 8, 0) '自社管理CD numeric(8, 0)
    Call xParameterList.AddVarchar(Session("LogonID"), 8)  'ﾕｰｻﾞID varchar(8)
    xSql = xSql & "    ) AS [SUB] "
    xSql = xSql & "        ON ( "
    xSql = xSql & "            [SUB].[仕入先CD] = [MAIN].[仕入先CD] "
    xSql = xSql & "            AND [SUB].[企業CD] = [MAIN].[企業CD] "
    xSql = xSql & "            AND [SUB].[店舗CD] = [MAIN].[店舗CD] "
    xSql = xSql & "            AND [SUB].[部門CD] = [MAIN].[部門CD] "
    xSql = xSql & "        ) WHEN MATCHED THEN UPDATE "
    xSql = xSql & "SET "
    xSql = xSql & "    [自社管理CD] = [SUB].[自社管理CD] "
    xSql = xSql & "    , [ﾕｰｻﾞID] = [SUB].[ﾕｰｻﾞID] "
    xSql = xSql & "    , [更新日付] = [SUB].[更新日付] WHEN NOT MATCHED THEN "
    xSql = xSql & "INSERT ( "
    xSql = xSql & "    [仕入先CD] "
    xSql = xSql & "    , [企業CD] "
    xSql = xSql & "    , [店舗CD] "
    xSql = xSql & "    , [部門CD] "
    xSql = xSql & "    , [自社管理CD] "
    xSql = xSql & "    , [ﾕｰｻﾞID] "
    xSql = xSql & "    , [更新日付] "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ( "
    xSql = xSql & "    [SUB].[仕入先CD] "
    xSql = xSql & "    , [SUB].[企業CD] "
    xSql = xSql & "    , [SUB].[店舗CD] "
    xSql = xSql & "    , [SUB].[部門CD] "
    xSql = xSql & "    , [SUB].[自社管理CD] "
    xSql = xSql & "    , [SUB].[ﾕｰｻﾞID] "
    xSql = xSql & "    , [SUB].[更新日付] "
    xSql = xSql & "); "

    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateJishaKanriCode(upload_layer_ajax_upload.asp):insert", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    '正常終了
    afUpdateJishaKanriCode = True
    
End Function

Function afDeleteJishaKanriCode()
'************************************************************************
'*  関数名    : function afDeleteJishaKanriCode
'*  機能概要  : [M_仕入先自社管理コード]削除処理
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時 
'*  備考      : 削除は一括実行
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCnt
    Dim xResultCode
    Dim i
    Dim xColumnList

    afDeleteJishaKanriCode = False
    
    'SQL文生成
    Set xParameterList = New ParameterList    
    xSql = ""
    xSql = xSql & "DELETE FROM [M_仕入先自社管理コード] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0) '仕入先CD numeric(8, 0)
    xSql = xSql & "    AND ( "
    For i = 0 to apintDeleteRowCnt - 1
        xColumnList = split(apstrArrayDelete(i), ",")
        If i > 0 Then
            xSql = xSql & "OR "
        End If
        xSql = xSql & "([企業CD] = ? AND [店舗CD] = ? AND [部門CD] = ? ) "
        Call xParameterList.AddNumeric(xColumnList(P_CON_IDX_CSVUPLOAD_KIGYOCD), 8, 0)  '企業CD numeric(8, 0)
        Call xParameterList.AddNumeric(xColumnList(P_CON_IDX_CSVUPLOAD_TENPOCD), 8, 0)  '店舗CD numeric(8, 0)
        Call xParameterList.AddNumeric(xColumnList(P_CON_IDX_CSVUPLOAD_BUMONCD), 4, 0)  '部門CD numeric(4, 0)
    Next
    xSql = xSql & ") "

    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDeleteJishaKanriCode(upload_layer_ajax_upload.asp):insert", apstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apstrMessage = MSG_ERR001
        Else
            apstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    '正常終了
    afDeleteJishaKanriCode = True
    
End Function

Function afDispMsgFormat(vMessage)
'************************************************************************
'*  関数名    : Sub afDispMsgFormat() 
'*  機能概要  : 表示用メッセージの調整
'*  引数      : vMessage apstrMessage
'*  戻り値    : 表示用メッセージ
'*  備考      :
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    DIm xText

    xText = "アップロードに失敗しました。"
    If vMessage <> "" Then
        xText = xText & "<br><br>"
    End If
    xText = xText & vMessage

    afDispMsgFormat = xText

End Function

Sub asMsgHtml(vstrMsg)
'************************************************************************
'*  関数名    : Sub asMsgHtml() 
'*  機能概要  : エラーメッセージ表示
'*  引数      : 無し
'*  備考      :
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************    
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'CSS読み込み
Call csIncludeCommonCssHtmlHeader()
'Javascript読込
%>
<title>自社管理コードアップロード</title>
</head>
<body>

<table style="width:100%;height:70%;">
<tr>
    <td class="forMessage cell_center">
        <%=vstrMsg%>
    </td>
</tr>
</table>

</body>
</html>
<%
End Sub
%>
