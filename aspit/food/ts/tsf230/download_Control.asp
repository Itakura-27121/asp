<!-- download_Control.asp -->
<%
    Response.Charset = "Shift_JIS"
    
'===============================================
'====                                        ====
'====        ダウンロード条件入力用変数        ====
'====                                        ====
'===============================================
    '■変数宣言
    
    'DLパターン配列
    '   列0 : ﾊﾟﾀｰﾝCD
    '   列1 : ﾊﾟﾀｰﾝ名称
    '   列2 : DLﾌｧｲﾙ名
    Dim aparrJyoken_DLPatternTbl()
    Dim apintJyoken_DLPatternCnt
    Dim aparrNotDL_ShiiresakiList()
    Dim apintNotDL_ShiiresakiListCnt
    Dim apintAllShiiresakiListCnt

'===============================================
'====                                        ====
'====        ダウンロード実行処理用変数        ====
'====                                        ====
'===============================================
    '■変数宣言
    Dim agstrDownload_SessionId
    Dim agstrDownload_CreateDate
    Dim agstrDownload_ServerName
    Dim agstrDownload_TargetDateFrom
    Dim agstrDownload_TargetDateTo
%>

<%
'===============================================
'====                                        ====
'====        ダウンロード条件入力用関数        ====
'====                                        ====
'===============================================

Function afGetDlPatternList()
'************************************************************************
'*  関数名　　: Function afGetDlPatternList() 
'*  機能概要　: ダウンロードパターンのリストを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 11.11.4  新規作成 by 高木
'*            : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*            : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*            : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'************************************************************************
    Dim xSql
    Dim xTempCnt
    
    afGetDlPatternList = False
    

    'ダウンロードパターンを取得
    xSql = ""
    xSql = xSql & "SELECT M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
    xSql = xSql & "     , M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
    xSql = xSql & "     , M_会計連携DLﾊﾟﾀｰﾝ.DLﾌｧｲﾙ名"
    xSql = xSql & "     , M_会計連携DLﾊﾟﾀｰﾝ.区分"
    xSql = xSql & "     , M_会計連携DLﾊﾟﾀｰﾝ.企業CD"
    xSql = xSql & "     , M_会計連携DLﾊﾟﾀｰﾝ.圧縮形式"
    xSql = xSql & "     , M_会計連携DLﾊﾟﾀｰﾝ.対象期間制御区分"
    xSql = xSql & "  FROM M_会計連携DLﾊﾟﾀｰﾝ"
    xSql = xSql & " WHERE M_会計連携DLﾊﾟﾀｰﾝ.企業CD IN (0, " & Session("wk_ComCd") & ")"
    If Right(Session("PROCID"), 1) = "1" Then
    '--- ｼﾞｰﾛｸﾞｵﾝ時
        xSql = xSql & "   AND M_会計連携DLﾊﾟﾀｰﾝ.区分 IN (" & P_CON_DL_PATTERN_KBN_SEE & ")"
    Else
    '--- 通常本部ﾛｸﾞｵﾝ時
        xSql = xSql & "   AND M_会計連携DLﾊﾟﾀｰﾝ.区分 IN (" & P_CON_DL_PATTERN_KBN_HONBU & "," & P_CON_DL_PATTERN_KBN_JOKEN_ONLY & ")"
    End If

    xSql = xSql & " AND M_会計連携DLﾊﾟﾀｰﾝ.店舗CD IN (0, " & Session("wk_BrcCd") & ")"
    xSql = xSql & " AND M_会計連携DLﾊﾟﾀｰﾝ.特定ﾕｰｻﾞID IN ('', '" & Session("LogonID") & "')"
    xSql = xSql & " AND M_会計連携DLﾊﾟﾀｰﾝ.機能区分 IN (9, " & Right(Session("PROCID"),1) & ")"

    xSql = xSql & " ORDER BY"
    xSql = xSql & " M_会計連携DLﾊﾟﾀｰﾝ.企業CD DESC"
    xSql = xSql & ",M_会計連携DLﾊﾟﾀｰﾝ.会計ｿﾌﾄCD"
    xSql = xSql & ",M_会計連携DLﾊﾟﾀｰﾝ.表示順"
    xSql = xSql & ",M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
    xSql = xSql & ",M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
    'SQL実行
    Select Case cfMkArraySearchData(xSql, apintJyoken_DLPatternCnt, aparrJyoken_DLPatternTbl, False)
        Case SQL_NG
            Call csOutputLogTxt(err.number, "afGetDlPatternList(download_Control.asp):" & err.description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
            apstrMessage = MSG_ERR001
            Exit Function
    End Select

    'パターンの存在チェック
    If apintJyoken_DLPatternCnt = 0 Then
        apstrMessage = Replace(MSG_INF005, "{0}", "会計連携パターン")
        Exit Function
    End If
    
    '正常終了
    afGetDlPatternList = True
    
End Function
%>

<%
'===============================================
'====                                        ====
'====        ダウンロード実行処理用関数        ====
'====                                        ====
'===============================================

Function afInsertDLJyokenToWorkTable()
'************************************************************************
'*  関数名　　: Function afInsertDLJyokenToWorkTable() 
'*  機能概要　: 検索条件をワークテーブルに登録する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*    更新履歴  : Rev 11.11.8  新規作成 by 高木
'*              : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
    Dim xSql
    Dim xTempCnt
    Dim xTempTbl()
    Dim xintShimeDay        '締日
    Dim xintGatsudoFlag        '月度フラグ
    Dim xintShimeDayPA        '締日(PA)
    Dim xintGatsudoFlagPA    '月度フラグ(PA)
    Dim xstrStartDatePA        '範囲開始日(PA)
    Dim xstrEndDatePA        '範囲終了日(PA)
    Dim xIdx
    Dim xFcKigyoTbl

On Error Resume Next
    
    afInsertDLJyokenToWorkTable = False
    
    'ワーク登録キーを取得
    agstrDownload_SessionId = Session.SessionID
    agstrDownload_CreateDate = cfSetDatetime()
    agstrDownload_ServerName = cfGetServerName()

    '-----------------------------------------------
    ' WS_会計連携DL対象仕入先にデータ登録
    '-----------------------------------------------
    '////////////// DELETE //////////////
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WS_会計連携DL対象仕入先"
    xSql = xSql & " WHERE SESSIONID = '" & agstrDownload_SessionId & "'"
    xSql = xSql & "   AND 作成日時  = '" & agstrDownload_CreateDate & "'"
    xSql = xSql & "   AND サーバー名 = '" & agstrDownload_ServerName & "'"
    'SQL実行
    objconn.execute xSql
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "afInsertDLJyokenToWorkTable(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        apstrMessage = MSG_ERR001
        Exit Function
    End If
    If apintShiiresakiDispFlg = 1 Or apSelShiireList <> "0" Then
        '////////////// INSERT //////////////
        xSql = ""
        xSql = xSql & "INSERT INTO WS_会計連携DL対象仕入先"
        xSql = xSql & "     ( SESSIONID"
        xSql = xSql & "     , 作成日時"
        xSql = xSql & "     , サーバー名"
        xSql = xSql & "     , 選択仕入先CD"
        xSql = xSql & "     ) "
        xSql = xSql & "SELECT '" & agstrDownload_SessionId & "'"
        xSql = xSql & "     , '" & agstrDownload_CreateDate & "'"
        xSql = xSql & "     , '" & agstrDownload_ServerName & "'"
        xSql = xSql & "     , M_企業仕入先.仕入先CD"
        xSql = xSql & "  FROM M_企業仕入先"
        If Right(Session("PROCID"), 1) = "1" Then
        '--- ｼﾞｰﾛｸﾞｵﾝ時
            xSql = xSql & " WHERE 仕入先CD IN (" & apSelShiireList & ")"
            xSql = xSql & " GROUP BY M_企業仕入先.仕入先CD"
        Else
        '--- 通常本部ﾛｸﾞｵﾝ時
            xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCd")
            xSql = xSql & "   AND 仕入先CD IN (" & apSelShiireList & ")"
        End If
    
        'SQL実行
        objconn.execute xSql
        If err <> 0 Then
            Call csOutputLogTxt(err.number, "afInsertDLJyokenToWorkTable(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
            apstrMessage = MSG_ERR001
            Exit Function
        End If
    End If
    
    '-----------------------------------------------
    ' WS_会計連携DL対象FC企業にデータ登録
    '-----------------------------------------------
    '////////////// DELETE //////////////
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WS_会計連携DL対象FC企業"
    xSql = xSql & " WHERE SESSIONID = '" & agstrDownload_SessionId & "'"
    xSql = xSql & "   AND 作成日時  = '" & agstrDownload_CreateDate & "'"
    xSql = xSql & "   AND サーバー名 = '" & agstrDownload_ServerName & "'"
    'SQL実行
    objconn.execute xSql
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "afInsertDLJyokenToWorkTable(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        apstrMessage = MSG_ERR001
        Exit Function
    End If
    If apintFcOwnerDispFlg = 1 And apSelFCList <> "0" Then
        xFcKigyoTbl = Split(apSelFCList,",")
        For xIdx = 0 To UBound(xFcKigyoTbl,1)
            '////////////// INSERT //////////////
            xSql = ""
            xSql = xSql & "INSERT INTO WS_会計連携DL対象FC企業"
            xSql = xSql & " ( SESSIONID"
            xSql = xSql & " , 作成日時"
            xSql = xSql & " , サーバー名"
            xSql = xSql & " , 選択企業CD"
            xSql = xSql & " ) VALUES ("
            xSql = xSql & " '" & agstrDownload_SessionId & "'"
            xSql = xSql & ",'" & agstrDownload_CreateDate & "'"
            xSql = xSql & ",'" & agstrDownload_ServerName & "'"    
            xSql = xSql & ", " & Right(xFcKigyoTbl(xIdx),8)
            xSql = xSql & " )"
            'SQL実行
            objconn.execute xSql
    
            If err <> 0 Then
                Call csOutputLogTxt(err.number, "afInsertDLJyokenToWorkTable(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
                apstrMessage = MSG_ERR001
                Exit Function
            End If
        Next
    End If

    '-----------------------------------------------
    ' WS_会計連携DL対象店舗にデータ登録
    '-----------------------------------------------
    '////////////// 削除 //////////////
    xSql = ""
    xSql = xSql & " DELETE "        
    xSql = xSql & " FROM "
    xSql = xSql & " WS_会計連携DL対象店舗"
    xSql = xSql & " WHERE SESSIONID = '" & agstrDownload_SessionId & "'"
    xSql = xSql & "   AND 作成日時  = '" & agstrDownload_CreateDate & "'"
    xSql = xSql & "   AND サーバー名 = '" & agstrDownload_ServerName & "'"
    'SQL実行
    objconn.execute xSql
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "afInsertDLJyokenToWorkTable(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        apstrMessage = MSG_ERR001
        Exit Function
    End If
    If apSelTenpoList <> 0 Then 
        '////////////// 登録 //////////////
        xSql = ""
        xSql = xSql & " INSERT INTO WS_会計連携DL対象店舗 ("
        xSql = xSql & " SESSIONID"
        xSql = xSql & ",作成日時"
        xSql = xSql & ",サーバー名"
        xSql = xSql & ",選択企業CD"
        xSql = xSql & ",選択店舗CD"
        xSql = xSql & " )"
        xSql = xSql & " SELECT"
        xSql = xSql & " '" & agstrDownload_SessionId & "'"
        xSql = xSql & ",'" & agstrDownload_CreateDate & "'"
        xSql = xSql & ",'" & agstrDownload_ServerName & "'"
        xSql = xSql & ", WK_店舗.企業CD"
        xSql = xSql & ", WK_店舗.店舗CD"
        xSql = xSql & " FROM M_店舗"
        xSql = xSql & "    INNER JOIN"
        xSql = xSql & "    ("
        xSql = xSql & cfGetSelectedTenpoSubQuery(Cint(Right(Session("PROCID"),1)), Session("wk_ComCd"), Session("LogonID"), 9, apstrDefault_KitenDay, "0", apSelTenpoList)
        xSql = xSql & "    ) AS WK_店舗"
        xSql = xSql & "    ON WK_店舗.企業CD = M_店舗.企業CD"
        xSql = xSql & "    AND WK_店舗.店舗CD = M_店舗.店舗CD"

        'SQL実行
        objconn.execute xSql
    
        If err <> 0 Then
            Call csOutputLogTxt(err.number, "afInsertDLJyokenToWorkTable(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
            apstrMessage = MSG_ERR001
            Exit Function
        End If
    End If

    '-----------------------------------------------
    ' WS_会計連携DL抽出条件にデータ登録
    '-----------------------------------------------
    '////////////// 削除 //////////////
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WS_会計連携DL抽出条件"
    xSql = xSql & " WHERE SESSIONID = '" & agstrDownload_SessionId & "'"
    xSql = xSql & "   AND 作成日時  = '" & agstrDownload_CreateDate & "'"
    xSql = xSql & "   AND サーバー名 = '" & agstrDownload_ServerName & "'"
    'SQL実行
    objconn.execute xSql
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "afInsertDLJyokenToWorkTable(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        apstrMessage = MSG_ERR001
        Exit Function
    End If
    '////////////// 登録 //////////////
    xSql = ""
    xSql = xSql & "INSERT INTO WS_会計連携DL抽出条件"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , サーバー名"
    xSql = xSql & "     , 対象企業CD"
    xSql = xSql & "     , 対象店舗CD"
    xSql = xSql & "     , 対象期間From"
    xSql = xSql & "     , 対象期間To"
    xSql = xSql & "     , DLﾊﾟﾀｰﾝ企業CD"
    xSql = xSql & "     , DLﾊﾟﾀｰﾝCD"
    xSql = xSql & "     , DLﾌｧｲﾙ名"
    xSql = xSql & "     , 圧縮形式"
    xSql = xSql & "     , 経費区分"
    xSql = xSql & "     , 対象仕入先選択区分"
    xSql = xSql & "     , 対象FC企業選択区分"
    xSql = xSql & "     , 対象店舗選択区分"
    xSql = xSql & "     , 事業者区分"
    xSql = xSql & "     , 事業者登録番号有"
    xSql = xSql & "     , 事業者登録番号無"
    xSql = xSql & "     , 請求書システム承認済データ抽出"
    xSql = xSql & "     , 機能区分"
    xSql = xSql & "     ) "
    xSql = xSql & "VALUES "
    xSql = xSql & "     ( '" & agstrDownload_SessionId & "'"
    xSql = xSql & "     , '" & agstrDownload_CreateDate & "'"
    xSql = xSql & "     , '" & agstrDownload_ServerName & "'"
    xSql = xSql & "     , " & Session("wk_ComCd")
    xSql = xSql & "     , " & Session("wk_BrcCd")
    '▽ 対象期間From、対象期間To
    If Trim(CStr(Request("rdoSearchJyoken"))) = "1" Then                    
        Dim xSelStartYMD
        Dim xSelEndYMD
        Dim xTemp
        If Trim(CStr(Request("rdoTargetKikan"))) = "1" Then
            '対象期間を取得
            xSelStartYMD = Trim(CStr(Request("selStartY"))) & "/" & Trim(CStr(Request("selStartM"))) & "/01"
            Call csGetGetudoDate(xSelStartYMD, apstrDefault_ShimeDay  , apintDefault_GatsudoFlg  , agstrDownload_TargetDateFrom, agstrDownload_TargetDateTo)
        Else
            xSelStartYMD = Trim(CStr(Request("selStartY"))) & "/" & Trim(CStr(Request("selStartM"))) & "/01"
            xSelEndYMD   = Trim(CStr(Request("selEndY")))   & "/" & Trim(CStr(Request("selEndM")))   & "/01"
            Call csGetGetudoDate(xSelStartYMD, apstrDefault_ShimeDay  , apintDefault_GatsudoFlg  , agstrDownload_TargetDateFrom, xTemp)
            Call csGetGetudoDate(xSelEndYMD  , apstrDefault_ShimeDay  , apintDefault_GatsudoFlg  , xTemp, agstrDownload_TargetDateTo)
        End If
    Else
        If Trim(CStr(Request("rdoTargetKikan"))) = "1" Then
            '単日指定の場合
            agstrDownload_TargetDateFrom = Trim(CStr(Request("selStartY"))) & "/" & Trim(CStr(Request("selStartM"))) & "/" & Trim(CStr(Request("selStartD")))
            agstrDownload_TargetDateTo   = Trim(CStr(Request("selStartY"))) & "/" & Trim(CStr(Request("selStartM"))) & "/" & Trim(CStr(Request("selStartD")))
        Else
            '日範囲指定の場合
            agstrDownload_TargetDateFrom = Trim(CStr(Request("selStartY"))) & "/" & Trim(CStr(Request("selStartM"))) & "/" & Trim(CStr(Request("selStartD")))
            agstrDownload_TargetDateTo   = Trim(CStr(Request("selEndY")))   & "/" & Trim(CStr(Request("selEndM")))   & "/" & Trim(CStr(Request("selEndD")))
        End If
    End If
    xSql = xSql & "     , '" & agstrDownload_TargetDateFrom & "'"
    xSql = xSql & "     , '" & agstrDownload_TargetDateTo & "'"
    '▽ DLﾊﾟﾀｰﾝ企業CD
    xSql = xSql & "     ,  " & CDbl(Left(Trim(CStr(Request("selDLPattern"))), 8))
    '▽ DLﾊﾟﾀｰﾝCD
    xSql = xSql & "     , " & Cint(Right(Trim(CStr(Request("selDLPattern"))), 4))
    '▽ DLﾊﾟﾀｰﾝ名
    If Trim(CStr(Request("txtDlFileName"))) <> "" Then
        xSql = xSql & "     , '" & Trim(CStr(Request("txtDlFileName"))) & "'"
    Else
        xSql = xSql & "     , '" & Trim(CStr(Request("hidDlFileName_" & Trim(CStr(Request("selDLPattern")))))) & "'"
    End If
    '▽ 圧縮形式
    xSql = xSql & "     , " & Trim(CStr(Request("rdoArchiveType")))
    '▽ 経費区分
    If apintKeihiKbnDispFlg = 1 Then
        xSql = xSql & "     , " & cfNullToDefault(Trim(CStr(Request("rdoKeihiKbn"))),"9")
    Else
        xSql = xSql & "     ,9"
    End If
    '▽ 対象仕入先選択区分
    xSql = xSql & "     , " & cfNullToZero(Trim(CStr(Request("chkSelectShiiresaki_Reverse"))))
    '▽ 対象FC企業選択区分
    xSql = xSql & "     , " & cfNullToZero(Trim(CStr(Request("chkSelectFCOwner_Reverse"))))
    '▽ 対象店舗選択区分
    xSql = xSql & "     , " & cfNullToZero(Trim(CStr(Request("chkSelectTenpo_Reverse"))))
    '▽ 事業者区分
    If apintShiiresakiDispFlg = 1 Then
      If Trim(CStr(Request("chkZigyosyaKbnMisettei"))) = "0" AND Trim(CStr(Request("chkZigyosyaKbnKazei"))) = "1" AND Trim(CStr(Request("chkZigyosyaKbnMenzei"))) = "2" Then
        xSql = xSql & "     , '0,1,2'"
      ElseIf Trim(CStr(Request("chkZigyosyaKbnMisettei"))) = "0" AND Trim(CStr(Request("chkZigyosyaKbnKazei"))) = "1" Then
        xSql = xSql & "     , '0,1'"
      ElseIf Trim(CStr(Request("chkZigyosyaKbnMisettei"))) = "0" AND Trim(CStr(Request("chkZigyosyaKbnMenzei"))) = "2" Then
        xSql = xSql & "     , '0,2'"
      ElseIf Trim(CStr(Request("chkZigyosyaKbnKazei"))) = "1" AND Trim(CStr(Request("chkZigyosyaKbnMenzei"))) = "2" Then
        xSql = xSql & "     , '1,2'"
      ElseIf Trim(CStr(Request("chkZigyosyaKbnMisettei"))) = "0" Then
       xSql = xSql & "     , '0'"
      ElseIf Trim(CStr(Request("chkZigyosyaKbnKazei"))) = "1" Then
       xSql = xSql & "     , '1'"
      ElseIf Trim(CStr(Request("chkZigyosyaKbnMenzei"))) = "2" Then
       xSql = xSql & "     , '2'"
      End If
    Else
        xSql = xSql & "     , '0,1,2'"
    End If
    '▽ 事業者登録番号（登録有り）
    If apintShiiresakiDispFlg = 1 Then
        xSql = xSql & "     , " & cfNullToZero(Trim(CStr(Request("chkZigyosyaTorokuNbAri"))))
    Else
        xSql = xSql & "     , 1"
    End If
    '▽ 事業者登録番号（登録無し）
    If apintShiiresakiDispFlg = 1 Then
        xSql = xSql & "     , " & cfNullToZero(Trim(CStr(Request("chkZigyosyaTorokuNbNashi"))))
    Else
        xSql = xSql & "     , 1"
    End If
    '▽ 請求書システム承認データ抽出
    xSql = xSql & "     , " & cfNullToZero(Trim(CStr(Request("chkSeikyusyoTyusyutsu"))))
    '▽ 機能区分
    xSql = xSql & "     , " & Right(Session("PROCID"), 1)
    xSql = xSql & "     ) "
    'SQL実行
    objconn.execute xSql
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "afInsertDLJyokenToWorkTable(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        apstrMessage = MSG_ERR001
        Exit Function
    End If
    
    '正常終了
    afInsertDLJyokenToWorkTable = True
    
End Function
%>


<%
Function afExecuteBatch()
'************************************************************************
'*  関数名　　: Function afExecuteBatch() 
'*  版数　　　: 001
'*  機能概要　: バッチ処理を実行する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/05/11 Ver 001 版数を001とする by 鈴木
'*            : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
    Dim xSql
    Dim xWshShell
    Dim xExe
    

    
    afExecuteBatch = False
    

    '--------------------------------------------------
    ' 処理状況ワークを作成
    '--------------------------------------------------
    xSql = ""
    xSql = xSql & "INSERT INTO WT_処理状況2"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 処理率"
    xSql = xSql & "     , ﾌｧｲﾙ名"
    xSql = xSql & "     , 保存先ﾊﾟｽ"
    xSql = xSql & "     ) "
    xSql = xSql & "VALUES "
    xSql = xSql & "     ( '" & agstrDownload_SessionId & "'"
    xSql = xSql & "     , '" & agstrDownload_CreateDate & "'"
    xSql = xSql & "     , 0"
    xSql = xSql & "     , NULL"
    xSql = xSql & "     , NULL"
    xSql = xSql & "     ) "
    'SQL実行
    objconn.execute xSql
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "afExecuteBatch(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        apstrMessage = MSG_ERR001
        Exit Function
    End If

    '--------------------------------------------------
    ' バッチ処理EXEを実行
    '--------------------------------------------------
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "BATCH\TSP240\TSP240.exe"
    xExe = xExe & " """ & "1" & """"    
    xExe = xExe & " """ & Right("00000000000000000000" & agstrDownload_SessionId,20) & agstrDownload_CreateDate & agstrDownload_ServerName & """"
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csOutputLogTxt(err.number, "afExecuteBatch(download_Control.asp):" & err.Description, "Error", Session("PROCID"))
        apstrMessage = MSG_ERR001
        Exit Function
    End If



    '正常終了
    afExecuteBatch = True
    
End Function
%>

<%
Sub asGetSelectCode(ByRef rCode)
'************************************************************************
'*  関数名          : Function afIsExistKaikeiRenkeiDLPattern
'*  機能概要        : リスト選択した対象コードの取得
'*  引数            : rCode：選択対象のコード
'*  戻り値          : なし
'*  備考            :
'*  更新履歴        : Rev 11.11.8  新規作成 by 高木
'************************************************************************
Dim xArray
Dim xCode
Dim xIdx
    
    xArray = Split(rCode,",")
    xCode = ""
    
    for xIdx = 0 to ubound(xArray)
        if xIdx > 0 then xCode = xCode & "," end if
        
        xCode = xCode & clng(right(xArray(xIdx),8))
        
        if xCode = "0" then exit for end if         '--- 選択CDが0の場合は処理終了（選択なし）
    next
    
    rCode = xCode

End Sub
%>

<%
Sub asGetSelShiireCodeInitValue(ByRef rCode)
'************************************************************************
'*  関数名          : Function asGetSelShiireCodeInitValue
'*  機能概要        : リスト選択した対象コードの取得(0埋めのまま）
'*  引数            : rCode：選択対象のコード
'*  戻り値          : なし
'*  備考            :
'*  更新履歴        : Rev 11.11.8  新規作成 by 高木
'************************************************************************
Dim xArray
Dim xCode
Dim xIdx
    
    xArray = Split(rCode,",")
    xCode = ""
    
    for xIdx = 0 to ubound(xArray)
        if xIdx > 0 then xCode = xCode & "," end if
        
        xCode = xCode & Trim(right(xArray(xIdx),8))
        
        if xCode = "0" then exit for end if         '--- 選択CDが0の場合は処理終了（選択なし）
    next
    
    rCode = xCode

End Sub
%>

<%
Sub asGetSelFCCodeInitValue(ByRef rCode, ByVal rFCKbn)
'************************************************************************
'*  関数名          : Function asGetSelFCCodeInitValue
'*  機能概要        : リスト選択した対象コードの取得(0埋めのまま）
'*  引数            : rCode ：選択対象のコード
'*                  : rFCKbn：選択FCｺｰﾄﾞの区分（0:ｻﾞｰ、1:ｼﾞｰ）
'*  戻り値          : なし
'*  備考            :
'*  更新履歴        : Rev 11.11.8  新規作成 by 高木
'************************************************************************
Dim xArray
Dim xCode
Dim xIdx
    
    xArray = Split(rCode,",")
    xCode = ""
    
    for xIdx = 0 to ubound(xArray)
        if xIdx > 0 then xCode = xCode & "," end if
        
        If rFCKbn = 0 Then
        '--- FCｼﾞｰﾘｽﾄｺｰﾄﾞ
            xCode = xCode & (Right("00000000" & Session("wk_ComCd"), 8) & Trim(right(xArray(xIdx),8)))
        Else
        '--- FCｻﾞｰﾘｽﾄｺｰﾄﾞ
            xCode = xCode & Trim(right(xArray(xIdx),8))
        End If
        
        if xCode = "0" then exit for end if         '--- 選択CDが0の場合は処理終了（選択なし）
    next
    
    rCode = xCode

End Sub
%>

<%
Function afGetSelShiireCode(ByRef rSelShiireList)
'************************************************************************
'*  関数名      : Function afGetSelShiireCode()
'*  機能概要    : 仕入先全ﾘｽﾄのｺｰﾄﾞ取得
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 11.11.8 新規作成 By 高木
'************************************************************************
Dim xSql
Dim xTempTbl()
Dim xTempCnt
Dim xIdx
Dim xListCode
    
    afGetSelShiireCode = False
    
    xSql = ""
    xSql = xSql & "SELECT M_企業仕入先.仕入先CD"
    xSql = xSql & "  FROM M_企業仕入先"
    xSql = xSql & " INNER JOIN"
    'xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 0, apstrDefault_KitenDay, 0, 0)
    xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 9, apstrDefault_KitenDay, 0, 0)
    xSql = xSql & "       ) WK_企業"
    xSql = xSql & "    ON M_企業仕入先.企業CD = WK_企業.企業CD"
    xSql = xSql & " GROUP BY M_企業仕入先.仕入先CD"
    xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"

    'SQL実行
    Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
    Case SQL_NG, SQL_DATA_NONE
        Call csOutputLogTxt(err.number, "afGetSelShiireCode(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        Exit Function
    Case SQL_SUCCESS
        xListCode = ""
        For xIdx = 0 To xTempCnt -1
            if xIdx > 0 then xListCode = xListCode & "," end if
            xListCode = xListCode & xTempTbl(0, xIdx)
        Next    
        rSelShiireList = xListCode

        afGetSelShiireCode = True
    End Select
    
End Function
%>

<%
Function afGetSelFCOwnerCode(ByRef rSelFCList)
'************************************************************************
'*  関数名      : Function afGetSelFCOwnerCode()
'*  機能概要    : FCｵｰﾅｰ全ﾘｽﾄのｺｰﾄﾞ取得
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 11.11.8 新規作成 By 高木
'************************************************************************
Dim xSql
Dim xTempTbl()
Dim xTempCnt
Dim xIdx
Dim xListCode
    
    afGetSelFCOwnerCode = False
    
    xSql = ""
    xSql = xSql & "SELECT WK_FC.FCｵｰﾅｰ企業CD"
    xSql = xSql & "  FROM ("
    xSql = xSql & "        SELECT * FROM M_店舗 WHERE 企業CD = " & Session("wk_ComCd") & " AND FCｵｰﾅｰ企業CD > 0"
    xSql = xSql & "       ) WK_FC"
    xSql = xSql & " INNER JOIN"
    'xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 0, apstrDefault_KitenDay, 0, 0)
    xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 9, apstrDefault_KitenDay, 0, 0)
    xSql = xSql & "       ) WK_企業"
    xSql = xSql & "    ON WK_FC.企業CD = WK_企業.企業CD"
    xSql = xSql & "   AND WK_FC.店舗CD = WK_企業.店舗CD"
    xSql = xSql & " GROUP BY WK_FC.FCｵｰﾅｰ企業CD"
    xSql = xSql & " ORDER BY WK_FC.FCｵｰﾅｰ企業CD"

    'SQL実行
    Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
    Case SQL_NG
        Call csOutputLogTxt(err.number, "afGetSelFCOwnerCode(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        Exit Function
    Case SQL_DATA_NONE
        rSelFCList = "0"
    Case SQL_SUCCESS
        xListCode = ""
        For xIdx = 0 To xTempCnt -1
            if xIdx > 0 then xListCode = xListCode & "," end if
            xListCode = xListCode & xTempTbl(0, xIdx)
        Next    
        rSelFCList = xListCode
            
    End Select
    
    afGetSelFCOwnerCode = True

End Function
%>

<%
Function afGetSelFCSorCode(ByRef rSelFCList)
'************************************************************************
'*  関数名      : Function afGetSelFCSorCode()
'*  機能概要    : FCｻﾞｰ全ﾘｽﾄのｺｰﾄﾞ取得
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 11.11.10 新規作成 By 高木
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
Dim xSql
Dim xTempTbl()
Dim xTempCnt
Dim xIdx
Dim xListCode
    
    afGetSelFCSorCode = False
    
    xSql = ""
    xSql = xSql & "SELECT WK_FC.企業CD"
    xSql = xSql & "  FROM ("
    xSql = xSql & "        SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD = " & Session("wk_ComCd")
    xSql = xSql & "       ) WK_FC"
    xSql = xSql & " INNER JOIN"
    'xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 0, apstrDefault_KitenDay, 0, 0)
    xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 9, apstrDefault_KitenDay, 0, 0)
    xSql = xSql & "       ) WK_企業"
    xSql = xSql & "    ON WK_FC.企業CD = WK_企業.企業CD"
    xSql = xSql & " GROUP BY WK_FC.企業CD"
    xSql = xSql & " ORDER BY WK_FC.企業CD"

    'SQL実行
    Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
    Case SQL_NG
        Call csOutputLogTxt(err.number, "afGetSelFCSorCode(download_Control.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
        Exit Function
    Case SQL_DATA_NONE
        rSelFCList = "0"
    Case SQL_SUCCESS
        xListCode = ""
        For xIdx = 0 To xTempCnt -1
            if xIdx > 0 then xListCode = xListCode & "," end if
            xListCode = xListCode & xTempTbl(0, xIdx)
        Next    
        rSelFCList = xListCode
            
    End Select

    afGetSelFCSorCode = True
    
End Function
%>

<%

'表示文字列取得 ⇒⇒⇒ 対象期間
Function afGetDispInfo_TargetKikan()

    afGetDispInfo_TargetKikan = ""

    If Trim(CStr(Request("rdoSearchJyoken"))) = "1" Then
        If Trim(CStr(Request("rdoTargetKikan"))) = "1" Then
            '単月指定の場合
            afGetDispInfo_TargetKikan = Trim(CStr(Request("selStartY"))) & "年" & Trim(CStr(Request("selStartM"))) & "月度"
        Else
            '月範囲指定の場合
            afGetDispInfo_TargetKikan = Trim(CStr(Request("selStartY"))) & "年" & Trim(CStr(Request("selStartM"))) & "月 ～ " & Trim(CStr(Request("selEndY"))) & "年" & Trim(CStr(Request("selEndM"))) & "月"
        End If
    Else
        If Trim(CStr(Request("rdoTargetKikan"))) = "1" Then
            '単日指定の場合
            afGetDispInfo_TargetKikan = Trim(CStr(Request("selStartY"))) & "/" & Trim(CStr(Request("selStartM"))) & "/" & Trim(CStr(Request("selStartD")))
        Else
            '日範囲指定の場合
            afGetDispInfo_TargetKikan = Trim(CStr(Request("selStartY"))) & "/" & Trim(CStr(Request("selStartM"))) & "/" & Trim(CStr(Request("selStartD"))) & " ～ " & Trim(CStr(Request("selEndY"))) & "/" & Trim(CStr(Request("selEndM"))) & "/" & Trim(CStr(Request("selEndD")))
        End If
    End If

End Function

'表示文字列取得 ⇒⇒⇒ 仕入先
Function afGetDispInfo_Shiire()
Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xStrReverse
    
    afGetDispInfo_Shiire = ""
    
    If apSelShiireList_SV = "0" Then
        afGetDispInfo_Shiire = "全ての仕入先"
    Else
        xSql = ""
        xSql = xSql & "SELECT M_企業仕入先.仕入先略称"
        xSql = xSql & "     , M_企業仕入先.仕入先CD"
        xSql = xSql & "  FROM M_企業仕入先"
        xSql = xSql & " INNER JOIN"
        'xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 0, apstrDefault_KitenDay, 0, 0)
        xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 9, apstrDefault_KitenDay, 0, 0)
        xSql = xSql & "       ) WK_企業"
        xSql = xSql & "    ON M_企業仕入先.企業CD = WK_企業.企業CD"
        xSql = xSql & " WHERE M_企業仕入先.仕入先CD IN (" & apSelShiireList_SV & ")"
        xSql = xSql & " GROUP BY M_企業仕入先.仕入先略称"
        xSql = xSql & "        , M_企業仕入先.仕入先CD"
        xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"

        'SQL実行
        Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
        Case SQL_SUCCESS
            If Request("chkSelectShiiresaki_Reverse") = "1" Then
                xStrReverse = "　以外"
            End If
            If xTempCnt = 1 Then
                afGetDispInfo_Shiire = Trim(CStr(xTempTbl(0, 0))) & xStrReverse
            Else
                afGetDispInfo_Shiire = Trim(CStr(xTempTbl(0, 0))) & "　他 " & (xTempCnt -1) & "仕入先" & xStrReverse
            End If
        End Select
    End If

End Function

'表示文字列取得 ⇒⇒⇒ 企業
Function afGetDispInfo_FCKigyo()
Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xStrReverse
    
    afGetDispInfo_FCKigyo = ""
    
    If apSelFCList_SV = "0" Then
        afGetDispInfo_FCKigyo = "全ての企業"
    Else
        xSql = ""
        xSql = xSql & "SELECT 企業略称"
        xSql = xSql & "  FROM M_企業"
        xSql = xSql & " WHERE 企業CD IN (" & apSelFCList_SV & ")"

        'SQL実行
        Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
        Case SQL_SUCCESS
            If Request("chkSelectFCOwner_Reverse") = "1" Then
                xStrReverse = "　以外"
            End If              
            If xTempCnt = 1 Then
                afGetDispInfo_FCKigyo = Trim(CStr(xTempTbl(0, 0))) & xStrReverse
            Else
                afGetDispInfo_FCKigyo = Trim(CStr(xTempTbl(0, 0))) & "　他 " & (xTempCnt -1) & "企業" & xStrReverse
            End If
        End Select
    End If

End Function

'表示文字列取得 ⇒⇒⇒ DLパターン
Function afGetDispInfo_DlPattern()

Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xstrDLPatternKigyoCd
Dim xstrDLPatternCode

    xstrDLPatternCode = ""
    xstrDLPatternKigyoCd = CDbl(Left(Trim(CStr(Request("selDLPattern"))), 8))
    xstrDLPatternCode    = CInt(Right(Trim(CStr(Request("selDLPattern"))), 4))

    xSql = ""
    xSql = xSql & "SELECT ﾊﾟﾀｰﾝ名称"
    xSql = xSql & "  FROM M_会計連携DLﾊﾟﾀｰﾝ"
''  xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCd")
    xSql = xSql & " WHERE 企業CD = " & xstrDLPatternKigyoCd
    xSql = xSql & "   AND ﾊﾟﾀｰﾝCD= " & xstrDLPatternCode
    'SQL実行
    Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
        Case SQL_SUCCESS
            afGetDispInfo_DlPattern = "(" & xstrDLPatternCode & ")" & Trim(CStr(xTempTbl(0, 0)))
    End Select

End Function

'表示文字列取得 ⇒⇒⇒ DLファイル名
Function afGetDispInfo_DlFileName()

    If Trim(CStr(Request("txtDlFileName"))) <> "" Then                      'DLﾊﾟﾀｰﾝ名
        afGetDispInfo_DlFileName = Trim(CStr(Request("txtDlFileName")))
    Else
        afGetDispInfo_DlFileName = Trim(CStr(Request("hidDlFileName_" & Trim(CStr(Request("selDLPattern"))))))
    End If

End Function

'表示文字列取得 ⇒⇒⇒ 圧縮形式
Function afGetDispInfo_ArchiveType()

    afGetDispInfo_ArchiveType = ""

    Select Case Trim(CStr(Request("rdoArchiveType")))
        Case "1"
            afGetDispInfo_ArchiveType = "圧縮（CAB形式）"
        Case "2"
            afGetDispInfo_ArchiveType = "圧縮（ZIP形式）"
        Case "3"
            afGetDispInfo_ArchiveType = "非圧縮（指定出力形式）"
    End Select

End Function

'表示文字列取得 ⇒⇒⇒ 経費区分
Function afGetDispInfo_KeihiKbn()

    afGetDispInfo_KeihiKbn = ""

    Select Case Trim(CStr(Request("rdoKeihiKbn")))
        Case "0"
            afGetDispInfo_KeihiKbn = "仕入科目のみ"
        Case "1"
            afGetDispInfo_KeihiKbn = "経費科目のみ"
        Case "9"
            afGetDispInfo_KeihiKbn = "全て"
    End Select

End Function

'表示文字列取得 ⇒⇒⇒ 店舗
Function afGetDispInfo_Tenpo()

    Dim xSql
    Dim xTempCnt
    Dim xTempTbl()
    Dim xStrReverse

    afGetDispInfo_Tenpo = ""
    
    If apSelTenpoList = "0" Then
        afGetDispInfo_Tenpo = "全ての店舗"
    Else
        xSql = ""
        xSql = xSql & "SELECT 店舗名称"
        xSql = xSql & " FROM M_店舗"
        xSql = xSql & " INNER JOIN"
        xSql = xSql & " ("
        xSql = xSql & cfGetSelectedTenpoSubQuery(Cint(Right(Session("PROCID"),1)), Session("wk_ComCd"), Session("LogonID"), 9, apstrDefault_KitenDay, "0", apSelTenpoList)
        xSql = xSql & " ) AS WK_店舗"
        xSql = xSql & " ON WK_店舗.企業CD = M_店舗.企業CD"
        xSql = xSql & " AND WK_店舗.店舗CD = M_店舗.店舗CD"

        'SQL実行
        Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
        Case SQL_SUCCESS
            If Request("chkSelectTenpo_Reverse") = "1" Then
                xStrReverse = "　以外"
            End If                
            If xTempCnt = 1 Then
                afGetDispInfo_Tenpo = Trim(CStr(xTempTbl(0, 0))) & xStrReverse
            Else
                afGetDispInfo_Tenpo = Trim(CStr(xTempTbl(0, 0))) & "　他 " & (xTempCnt -1) & "店舗" & xStrReverse
            End If
        End Select
    End If

End Function

'表示文字列取得 ⇒⇒⇒ 事業者区分
Function afGetDispInfo_ZigyosyaKbn()

    afGetDispInfo_ZigyosyaKbn = ""

    If Trim(CStr(Request("chkZigyosyaKbnMisettei"))) = "0" AND Trim(CStr(Request("chkZigyosyaKbnKazei"))) = "1" AND Trim(CStr(Request("chkZigyosyaKbnMenzei"))) = "2" Then
        afGetDispInfo_ZigyosyaKbn = "未設定、課税事業者、免税事業者"
    ElseIf Trim(CStr(Request("chkZigyosyaKbnMisettei"))) = "0" AND Trim(CStr(Request("chkZigyosyaKbnKazei"))) = "1" Then
        afGetDispInfo_ZigyosyaKbn = "未設定、課税事業者"
    ElseIf Trim(CStr(Request("chkZigyosyaKbnMisettei"))) = "0" AND Trim(CStr(Request("chkZigyosyaKbnMenzei"))) = "2" Then
        afGetDispInfo_ZigyosyaKbn = "未設定、免税事業者"
    ElseIf Trim(CStr(Request("chkZigyosyaKbnKazei"))) = "1" AND Trim(CStr(Request("chkZigyosyaKbnMenzei"))) = "2" Then
        afGetDispInfo_ZigyosyaKbn = "課税事業者、免税事業者"
    ElseIf Trim(CStr(Request("chkZigyosyaKbnMisettei"))) = "0" Then
       afGetDispInfo_ZigyosyaKbn = "未設定"
    ElseIf Trim(CStr(Request("chkZigyosyaKbnKazei"))) = "1" Then
       afGetDispInfo_ZigyosyaKbn = "課税事業者"
    ElseIf Trim(CStr(Request("chkZigyosyaKbnMenzei"))) = "2" Then
       afGetDispInfo_ZigyosyaKbn = "免税事業者"
    End If

End Function

'表示文字列取得 ⇒⇒⇒ 事業者登録番号
Function afGetDispInfo_ZigyosyaTorokuNb()

    afGetDispInfo_ZigyosyaTorokuNb = ""

    Select Case Trim(CStr(Request("chkZigyosyaTorokuNbAri")))
        Case "0"
            afGetDispInfo_ZigyosyaTorokuNb = ""
        Case "1"
            afGetDispInfo_ZigyosyaTorokuNb = "登録有り"
    End Select

    Select Case Trim(CStr(Request("chkZigyosyaTorokuNbNashi")))
        Case "0"
            afGetDispInfo_ZigyosyaTorokuNb = ""
        Case "1"
            afGetDispInfo_ZigyosyaTorokuNb = "登録無し"
             If Trim(CStr(Request("chkZigyosyaTorokuNbAri"))) = "1" Then
               afGetDispInfo_ZigyosyaTorokuNb = "登録有り、登録無し"
             End If
    End Select

End Function

'表示文字列取得 ⇒⇒⇒ 請求書システム承認済データ抽出
Function afGetDispInfo_SeikyusyoTyusyutsu()

    afGetDispInfo_SeikyusyoTyusyutsu = ""

    Select Case Trim(CStr(Request("chkSeikyusyoTyusyutsu")))
        Case "1"
            afGetDispInfo_SeikyusyoTyusyutsu = "請求書システム承認済データのみを抽出する"
        Case ELSE
            afGetDispInfo_SeikyusyoTyusyutsu = "選択なし"
    End Select

End Function

Function afExistsPatternInfo(ByRef rPatternFlg)
'************************************************************************
'*  関数名          : Function afExistsPatternInfo
'*  機能概要        : パターン情報存在チェック
'*  引数            : 無し
'*  戻り値          : True:正常時、False:異常時
'*  備考            :
'*                  : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************    
    Dim xParameterList
    Dim xPatternCd
    Dim xKigyoCd
    afExistsPatternInfo = False
    
    xPatternCd = CInt(Right(Request("selDLPattern"),4))
    xKigyoCd = CLng(Left(Request("selDLPattern"),8))
    If xKigyoCd = 0 Then
        rPatternFlg = 0
        afExistsPatternInfo = True
        Exit Function    
    End If
    Set xParameterList = New ParameterList
    xStr = " SELECT"
    xStr = xStr & " COUNT(*)"
    xStr = xStr & " FROM [M_会計連携DLﾊﾟﾀｰﾝ]"
    xStr = xStr & " WHERE"
    xStr = xStr & "     [ﾊﾟﾀｰﾝCD] = ?"
    xStr = xStr & " AND [企業CD] = ?"
    xStr = xStr & " AND [ﾕｰｻﾞID] = ?"
    Call xParameterList.AddNumeric(xPatternCd,5,0)      'ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(xKigyoCd,8,0) '企業CD
    Call xParameterList.AddVarchar(Session("LogonId"),8)    'ﾕｰｻﾞID
    
    Select Case cfGetSearchData_Param(xStr, xParameterList, rPatternFlg, "afExistsPatternInfo(download_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase rListTbl
        rPatternFlg = 0
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
    afExistsPatternInfo = True    
End Function

Function afGetModuleUserKigyo()
'************************************************************************
'*  関数名      : Function afGetModuleUserKigyo
'*  機能概要    : M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ、M_ﾒﾆｭｰ管理、M_ユーザより必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xLogonKigyoCd
    'パラメータ取得
    xLogonKigyoCd		= Session("wk_ComCd")
    
    afGetModuleUserKigyo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT COUNT(*) FROM [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ] WITH(NOLOCK) " 
    xSql = xSql & "   LEFT JOIN [M_ﾒﾆｭｰ管理] WITH(NOLOCK) "
    xSql = xSql & "     ON [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ].[ﾒﾆｭｰ番号] = [M_ﾒﾆｭｰ管理].[ﾒﾆｭｰ番号] "
    xSql = xSql & "   LEFT JOIN [M_ユーザ] WITH(NOLOCK) "
    xSql = xSql & "     ON [M_ﾒﾆｭｰ管理].[企業CD] = [M_ユーザ].[企業CD] "
    xSql = xSql & "     AND [M_ﾒﾆｭｰ管理].[ﾕｰｻﾞID] = [M_ユーザ].[ﾕｰｻﾞID] "           
    xSql = xSql & "   WHERE [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ].[ｼｽﾃﾑID] = " & P_CON_SEIKYUSYSTEMMODULE 
    xSql = xSql & "     AND [M_ﾒﾆｭｰ管理].[企業CD] = ? "
    xSql = xSql & "     AND [M_ユーザ].[利用者区分] IN (3,4) "
    Call xParameterList.AddNumeric(xLogonKigyoCd,8,0)   '企業CD
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apModuleUserKigyo_Setting, "afGetModuleUserKigyo(download_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
		Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetModuleUserKigyo = True
    
End Function

%>

<%
Function afGetShoninRoute()
'************************************************************************
'*  関数名      : Function afGetShoninRoute
'*  機能概要    : M_承認ﾙｰﾄ データ存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetShoninRoute = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT COUNT(*) FROM " & LINK_SERVER_SEIKYU & "[M_承認ﾙｰﾄ] WITH(NOLOCK)"             
    xSql = xSql & " WHERE [M_承認ﾙｰﾄ].[階層1CD] = ? "
    xSql = xSql & "   AND [M_承認ﾙｰﾄ].[利用者区分] = 3 "
    Call xParameterList.AddNumeric(Session("wk_ComCd"),8,0)   '企業CD  
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apSyoninRoute_Setting, "afGetShoninRoute(download_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetShoninRoute = True
    
End Function    
%>

<%
Function afNotDownloadableShiiresakiList()
'************************************************************************
'*  関数名      : Function afNotDownloadableShiiresakiList
'*  機能概要    : ダウンロード不可仕入先リスト取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 25.3.5  V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376）by 戸田
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim i

    afNotDownloadableShiiresakiList = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT FORMAT([M_企業仕入先].仕入先CD,'00000000') FROM "
    xSql = xSql & " [M_企業仕入先] WITH(NOLOCK)" 
    xSql = xSql & " WHERE EXISTS " 
    xSql = xSql & " ( "
    xSql = xSql & " SELECT 1 "
    xSql = xSql & " FROM [M_店舗仕入先選択] WITH (NOLOCK) "         
    xSql = xSql & " WHERE [M_企業仕入先].企業CD = [M_店舗仕入先選択].企業CD AND [M_企業仕入先].仕入先CD = [M_店舗仕入先選択].仕入先CD"
    xSql = xSql & " ) "         
    xSql = xSql & " AND  [M_企業仕入先].企業CD = ? "
    xSql = xSql & "   AND ( "
    xSql = xSql & "   ([M_企業仕入先].消費税計算区分= 0 AND [M_企業仕入先].請求システム出力区分 IN ('D', 'G', 'J'))"
    xSql = xSql & "   OR  ([M_企業仕入先].消費税計算区分= 4 AND ([M_企業仕入先].請求システム出力区分 IN ('J', 'K', 'L'))))"
    xSql = xSql & " GROUP BY [M_企業仕入先].仕入先CD"
     
    Call xParameterList.AddNumeric(Session("wk_ComCd"),8,0)   '企業CD    
    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList,apintNotDL_ShiiresakiListCnt, aparrNotDL_ShiiresakiList, "afCheckDownloadableShiiresaki(download_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)

    Case SQL_SUCCESS  
        afNotDownloadableShiiresakiList= True
    Case SQL_DATA_NONE
        afNotDownloadableShiiresakiList = True
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
End Function    
%>

<%
Function afAllShiiresakiList()
'************************************************************************
'*  関数名      : Function afAllShiiresakiList
'*  機能概要    : ログイン企業の仕入先リスト取得(M_店舗仕入先選択にデータがあるもののみ)
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 25.3.5  V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376）by 戸田
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim i
    Dim apintAllShiiresakiList()

    afAllShiiresakiList = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
     xSql = xSql & " SELECT FORMAT([M_企業仕入先].仕入先CD,'00000000') FROM "
    xSql = xSql & " [M_企業仕入先] WITH(NOLOCK)" 
    xSql = xSql & " WHERE EXISTS " 
    xSql = xSql & " ( "
    xSql = xSql & " SELECT 1 "
    xSql = xSql & " FROM [M_店舗仕入先選択] WITH (NOLOCK) "         
    xSql = xSql & " WHERE [M_企業仕入先].企業CD = [M_店舗仕入先選択].企業CD AND [M_企業仕入先].仕入先CD = [M_店舗仕入先選択].仕入先CD"
    xSql = xSql & " ) "         
    xSql = xSql & " AND  [M_企業仕入先].企業CD = ? "
    xSql = xSql & " GROUP BY [M_企業仕入先].仕入先CD"
     
    Call xParameterList.AddNumeric(Session("wk_ComCd"),8,0)   '企業CD    
    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList,apintAllShiiresakiListCnt, apintAllShiiresakiList, "afAllShiiresakiList(download_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)

    Case SQL_SUCCESS  
        afAllShiiresakiList = True
    Case SQL_DATA_NONE
        afAllShiiresakiList = True
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
End Function    
%>