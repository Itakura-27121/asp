<%@ Language=VBScript %>
<% Option Explicit %>
<% Response.Buffer = True %>

<!-- #include file="include/db.inc" -->
<!-- #include file="include/adovbs.inc" -->
<!-- #include file="include/errors.inc" -->

<% 
    Dim objCn               ' ADODB Connectionオブジェクト
    Dim objRs               ' ADODB Recordsetオブジェクト
    Dim objRs2              ' ADODB Recordsetオブジェクト
    Dim strSQL              ' SQL文設定エリア
    Dim strSQL2             ' SQL文設定エリア
    Dim strError            ' エラー文字列

    Dim strTitle            ' タイトル
    Dim lngIdx              ' ループインデックス
    Dim intFLG              ' 表示可否フラグ

    '=== 詳細データ退避場所 ===

    ' ASPITからのお知らせ
    Dim strOSI_TokoNO()     ' 投稿番号
    Dim strOSI_STDate()     ' 掲載開始日付
    Dim strOSI_Title()      ' タイトル
    Dim strOSI_Sub()        ' サブタイトル
    Dim lngOSI_GetCnt       ' 取得件数
    ' 掲示板用
    Dim strKEI1_TokoNO()    ' 投稿番号
    Dim intKEI1_Shurui()    ' 掲示板種類
    Dim lngKEI1_KigyoCD()   ' 企業CD
    Dim lngKEI1_TenpoCD()   ' 店舗CD
    Dim strKEI1_Tokosya()   ' 投稿者
    Dim strKEI1_STDate()    ' 投稿日
    Dim strKEI1_Title()     ' タイトル
    Dim strKEI1_Naiyo()     ' 内容
    Dim strKEI1_Address()   ' メールアドレス
    Dim strKEI1_Anser()     ' 回答数
    Dim lngKEI1_GetCnt      ' 取得件数

    Dim strKEI2_TokoNO()    ' 投稿番号
    Dim intKEI2_Shurui()    ' 掲示板種類
    Dim lngKEI2_KigyoCD()   ' 企業CD
    Dim lngKEI2_TenpoCD()   ' 店舗CD
    Dim strKEI2_Tokosya()   ' 投稿者
    Dim strKEI2_STDate()    ' 投稿日
    Dim strKEI2_Title()     ' タイトル
    Dim strKEI2_Naiyo()     ' 内容
    Dim strKEI2_Address()   ' メールアドレス
    Dim strKEI2_Anser()     ' 回答数
    Dim lngKEI2_GetCnt      ' 取得件数

    Dim strKEI3_TokoNO()    ' 投稿番号
    Dim intKEI3_Shurui()    ' 掲示板種類
    Dim lngKEI3_KigyoCD()   ' 企業CD
    Dim lngKEI3_TenpoCD()   ' 店舗CD
    Dim strKEI3_Tokosya()   ' 投稿者
    Dim strKEI3_STDate()    ' 投稿日
    Dim strKEI3_Title()     ' タイトル
    Dim strKEI3_Naiyo()     ' 内容
    Dim strKEI3_Address()   ' メールアドレス
    Dim strKEI3_Anser()     ' 回答数
    Dim lngKEI3_GetCnt      ' 取得件数

    ' 2001/09/14 機能追加
    Dim strMenu()
    Dim strMenuline()
    Dim lngMenuIdx1
    Dim lngMenuIdx2
    Dim lngMenuIdx3
    Dim lngMenuIdx4
    Dim strNOF

    '==========================

    Select Case Session("ComType")
        Case "1"
            ' ASPIT管理者
            strTitle = "ASPIT管理者"
        Case "3"
            ' 外食企業本部
            strTitle = "ようこそ " & Session("ComName") & " さん"
        Case "4"
            ' 外食企業店舗
            strTitle = "ようこそ " & Session("ComName") & "　" & Session("BrcName") & " さん"
        Case "2"
            ' 取引先
            strTitle = "ようこそ " & Session("ComName") & " さん"
        Case "6"	'Rev 9.5.15
            ' メーカー
            strTitle = "ようこそ " & Session("ComName") & " さん"
    End Select

    ' データベース接続
    If Not OpenConnection(objCn, strError) Then
        Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
        Response.End
    End If

    ' 処理判定
    Select Case Session("ComType")
        '=== ASPIT管理者 ===
        Case 1
            lngOSI_GetCnt = 0
            lngKEI1_GetCnt = 0
            lngKEI2_GetCnt = 0
            lngKEI3_GetCnt = 0

            ' ASPITからのお知らせ
            strSQL = "select top 3 投稿番号,掲載開始日,ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ from M_お知らせ with(nolock) order by 掲載開始日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    lngOSI_GetCnt = lngOSI_GetCnt + 1
                    ReDim Preserve strOSI_TokoNO(lngOSI_GetCnt)
                    ReDim Preserve strOSI_STDate(lngOSI_GetCnt)
                    ReDim Preserve strOSI_Title(lngOSI_GetCnt)
                    ReDim Preserve strOSI_Sub(lngOSI_GetCnt)

                    strOSI_TokoNO(lngOSI_GetCnt) = objRs.Fields("投稿番号").value
                    strOSI_STDate(lngOSI_GetCnt) = Year(objRs.Fields("掲載開始日").value) & "/" & Month(objRs.Fields("掲載開始日").value) & "/" & Day(objRs.Fields("掲載開始日").value)
                    strOSI_Title(lngOSI_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value) > 75 Then
                        strOSI_Sub(lngOSI_GetCnt) = Left(objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value,75)
                    Else
                        strOSI_Sub(lngOSI_GetCnt) = objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value
                    End If
                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
            ' 取引先様への問い合わせ
            strSQL = "select top 5 投稿番号,掲示板種類,企業CD,店舗CD,投稿者名称,投稿日,ﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ from M_掲示板新規 with(nolock) " & _
                     "where 掲示板種類 = 0 order by 投稿日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    lngKEI1_GetCnt = lngKEI1_GetCnt + 1
                    ReDim Preserve strKEI1_TokoNO(lngKEI1_GetCnt)
                    ReDim Preserve intKEI1_Shurui(lngKEI1_GetCnt)
                    ReDim Preserve lngKEI1_KigyoCD(lngKEI1_GetCnt)
                    ReDim Preserve lngKEI1_TenpoCD(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Tokosya(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_STDate(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Title(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Naiyo(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Address(lngKEI1_GetCnt)

                    strKEI1_TokoNO(lngKEI1_GetCnt) = objRs.Fields("投稿番号").value
                    intKEI1_Shurui(lngKEI1_GetCnt) = objRs.Fields("掲示板種類").value
                    lngKEI1_KigyoCD(lngKEI1_GetCnt) = objRs.Fields("企業CD").value
                    lngKEI1_TenpoCD(lngKEI1_GetCnt) = objRs.Fields("店舗CD").value
                    strKEI1_Tokosya(lngKEI1_GetCnt) = objRs.Fields("投稿者名称").value
                    strKEI1_STDate(lngKEI1_GetCnt) = Year(objRs.Fields("投稿日").value) & "/" & Month(objRs.Fields("投稿日").value) & "/" & Day(objRs.Fields("投稿日").value)
                    strKEI1_Title(lngKEI1_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("内容").value) > 75 Then
                        strKEI1_Naiyo(lngKEI1_GetCnt) = Left(objRs.Fields("内容").value,75)
                    Else
                        strKEI1_Naiyo(lngKEI1_GetCnt) = objRs.Fields("内容").value
                    End If
                    strKEI1_Address(lngKEI1_GetCnt) = objRs.Fields("ﾒｰﾙｱﾄﾞﾚｽ").value
                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
            ' 外食企業様へのお知らせ
            strSQL = "select top 5 投稿番号,掲示板種類,企業CD,店舗CD,投稿者名称,投稿日,ﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ from M_掲示板新規 with(nolock) " & _
                     "where 掲示板種類 = 2 order by 投稿日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    lngKEI2_GetCnt = lngKEI2_GetCnt + 1
                    ReDim Preserve strKEI2_TokoNO(lngKEI2_GetCnt)
                    ReDim Preserve intKEI2_Shurui(lngKEI2_GetCnt)
                    ReDim Preserve lngKEI2_KigyoCD(lngKEI2_GetCnt)
                    ReDim Preserve lngKEI2_TenpoCD(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_Tokosya(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_STDate(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_Title(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_Naiyo(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_Address(lngKEI2_GetCnt)

                    strKEI2_TokoNO(lngKEI2_GetCnt) = objRs.Fields("投稿番号").value
                    intKEI2_Shurui(lngKEI2_GetCnt) = objRs.Fields("掲示板種類").value
                    lngKEI2_KigyoCD(lngKEI2_GetCnt) = objRs.Fields("企業CD").value
                    lngKEI2_TenpoCD(lngKEI2_GetCnt) = objRs.Fields("店舗CD").value
                    strKEI2_Tokosya(lngKEI2_GetCnt) = objRs.Fields("投稿者名称").value
                    strKEI2_STDate(lngKEI2_GetCnt) = Year(objRs.Fields("投稿日").value) & "/" & Month(objRs.Fields("投稿日").value) & "/" & Day(objRs.Fields("投稿日").value)
                    strKEI2_Title(lngKEI2_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("内容").value) > 75 Then
                        strKEI2_Naiyo(lngKEI2_GetCnt) = Left(objRs.Fields("内容").value,75)
                    Else
                        strKEI2_Naiyo(lngKEI2_GetCnt) = objRs.Fields("内容").value
                    End If
                    strKEI2_Address(lngKEI2_GetCnt) = objRs.Fields("ﾒｰﾙｱﾄﾞﾚｽ").value
                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
            ' 本部からのお知らせ
            strSQL = "select top 5 投稿番号,掲示板種類,企業CD,店舗CD,投稿者名称,投稿日,ﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ from M_掲示板新規 with(nolock) " & _
                     "where 掲示板種類 = 1 order by 投稿日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                lngKEI3_GetCnt = 0
                Do Until objRs.EOF
                    lngKEI3_GetCnt = lngKEI3_GetCnt + 1
                    ReDim Preserve strKEI3_TokoNO(lngKEI3_GetCnt)
                    ReDim Preserve intKEI3_Shurui(lngKEI3_GetCnt)
                    ReDim Preserve lngKEI3_KigyoCD(lngKEI3_GetCnt)
                    ReDim Preserve lngKEI3_TenpoCD(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_Tokosya(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_STDate(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_Title(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_Naiyo(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_Address(lngKEI3_GetCnt)

                    strKEI3_TokoNO(lngKEI3_GetCnt) = objRs.Fields("投稿番号").value
                    intKEI3_Shurui(lngKEI3_GetCnt) = objRs.Fields("掲示板種類").value
                    lngKEI3_KigyoCD(lngKEI3_GetCnt) = objRs.Fields("企業CD").value
                    lngKEI3_TenpoCD(lngKEI3_GetCnt) = objRs.Fields("店舗CD").value
                    strKEI3_Tokosya(lngKEI3_GetCnt) = objRs.Fields("投稿者名称").value
                    strKEI3_STDate(lngKEI3_GetCnt) = Year(objRs.Fields("投稿日").value) & "/" & Month(objRs.Fields("投稿日").value) & "/" & Day(objRs.Fields("投稿日").value)
                    strKEI3_Title(lngKEI3_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("内容").value) > 75 Then
                        strKEI3_Naiyo(lngKEI3_GetCnt) = Left(objRs.Fields("内容").value,75)
                    Else
                        strKEI3_Naiyo(lngKEI3_GetCnt) = objRs.Fields("内容").value
                    End If
                    strKEI3_Address(lngKEI3_GetCnt) = objRs.Fields("ﾒｰﾙｱﾄﾞﾚｽ").value
                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
        '=== 外食企業本部 ===
        Case 3
            lngOSI_GetCnt = 0
            lngKEI1_GetCnt = 0
            lngKEI2_GetCnt = 0
            lngKEI3_GetCnt = 0

            lngOSI_GetCnt = 0
            ' ASPITからのお知らせ
            strSQL = "select top 3 投稿番号,掲載開始日,ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ from M_お知らせ with(nolock) " & _
                     "where 掲載開始日 <= '" & Date & "' and 掲載終了日 >= '" & Date & "' and 対象区分 <> 1 order by 掲載開始日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    lngOSI_GetCnt = lngOSI_GetCnt + 1
                    ReDim Preserve strOSI_TokoNO(lngOSI_GetCnt)
                    ReDim Preserve strOSI_STDate(lngOSI_GetCnt)
                    ReDim Preserve strOSI_Title(lngOSI_GetCnt)
                    ReDim Preserve strOSI_Sub(lngOSI_GetCnt)

                    strOSI_TokoNO(lngOSI_GetCnt) = objRs.Fields("投稿番号").value
                    strOSI_STDate(lngOSI_GetCnt) = Year(objRs.Fields("掲載開始日").value) & "/" & Month(objRs.Fields("掲載開始日").value) & "/" & Day(objRs.Fields("掲載開始日").value)
                    strOSI_Title(lngOSI_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value) > 75 Then
                        strOSI_Sub(lngOSI_GetCnt) = Left(objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value,75)
                    Else
                        strOSI_Sub(lngOSI_GetCnt) = objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value
                    End If
                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
            ' 取引先様への問い合わせ
            strSQL = "select top 5 投稿番号,掲示板種類,企業CD,店舗CD,投稿者名称,投稿日,ﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ from M_掲示板新規 with(nolock) " & _
                     "where 企業CD = " & Session("ComCD") & " and 掲示板種類 = 0 order by 投稿日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    lngKEI1_GetCnt = lngKEI1_GetCnt + 1
                    ReDim Preserve strKEI1_TokoNO(lngKEI1_GetCnt)
                    ReDim Preserve intKEI1_Shurui(lngKEI1_GetCnt)
                    ReDim Preserve lngKEI1_KigyoCD(lngKEI1_GetCnt)
                    ReDim Preserve lngKEI1_TenpoCD(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Tokosya(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_STDate(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Title(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Naiyo(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Address(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Anser(lngKEI1_GetCnt)

                    strKEI1_TokoNO(lngKEI1_GetCnt) = objRs.Fields("投稿番号").value
                    intKEI1_Shurui(lngKEI1_GetCnt) = objRs.Fields("掲示板種類").value
                    lngKEI1_KigyoCD(lngKEI1_GetCnt) = objRs.Fields("企業CD").value
                    lngKEI1_TenpoCD(lngKEI1_GetCnt) = objRs.Fields("店舗CD").value
                    strKEI1_Tokosya(lngKEI1_GetCnt) = objRs.Fields("投稿者名称").value
                    strKEI1_STDate(lngKEI1_GetCnt) = Year(objRs.Fields("投稿日").value) & "/" & Month(objRs.Fields("投稿日").value) & "/" & Day(objRs.Fields("投稿日").value)
                    strKEI1_Title(lngKEI1_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("内容").value) > 75 Then
                        strKEI1_Naiyo(lngKEI1_GetCnt) = Left(objRs.Fields("内容").value,75)
                    Else
                        strKEI1_Naiyo(lngKEI1_GetCnt) = objRs.Fields("内容").value
                    End If
                    strKEI1_Address(lngKEI1_GetCnt) = objRs.Fields("ﾒｰﾙｱﾄﾞﾚｽ").value

                    ' 回答数算出
                    strSQL2 = "select count(連番) as cnt from M_掲示板回答 with(nolock) where 投稿番号 = '" & strKEI1_TokoNO(lngKEI1_GetCnt) & "'"
                    If Not CreateRecordset(objCn, objRs2, strSQL2, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                        Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                        Response.End
                    End If
                    If objRs2.Fields("cnt").value = 0 Then
                        strKEI1_Anser(lngKEI1_GetCnt) = "&nbsp;"
                    Else
                        strKEI1_Anser(lngKEI1_GetCnt) = "(" & objRs2.Fields("cnt").value & ")"
                    End If
                    Call CloseRecordset(objRs2)

                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
            ' 取引先様からのお知らせ
            strSQL = "select top 5 投稿番号,掲示板種類,対象企業CD,企業CD,店舗CD,投稿者名称,投稿日,ﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ from M_掲示板新規 with(nolock) " & _
                     "where (対象企業CD = " & Session("ComCD") & " or 対象企業CD is null) and 掲示板種類 = 2 order by 投稿日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    intFLG = 0
                    If IsNull(objRs.Fields("対象企業CD").value) Then
                        strSQL2 = "select 仕入先CD from M_企業選択 where 企業CD = " & Session("ComCD")
                        If Not CreateRecordset(objCn, objRs2, strSQL2, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                            Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                            Response.End
                        End If
                        If Not objRs2.EOF Then
                            Do until objRs2.EOF Or intFLG = 1
                                If CLng(objRs2.Fields("仕入先CD").value) = CLng(objRs.Fields("企業CD").value) Then
                                    intFLG = 1
                                Else
                                    intFLG = 2
                                End If
                                objRs2.MoveNext
                            Loop
                        Else
                            intFLG = 2
                        End If
                        Call CloseRecordset(objRs2)
                    End If

                    If intFLG = 0 Or intFLG = 1 Then
                        lngKEI2_GetCnt = lngKEI2_GetCnt + 1
                        ReDim Preserve strKEI2_TokoNO(lngKEI2_GetCnt)
                        ReDim Preserve intKEI2_Shurui(lngKEI2_GetCnt)
                        ReDim Preserve lngKEI2_KigyoCD(lngKEI2_GetCnt)
                        ReDim Preserve lngKEI2_TenpoCD(lngKEI2_GetCnt)
                        ReDim Preserve strKEI2_Tokosya(lngKEI2_GetCnt)
                        ReDim Preserve strKEI2_STDate(lngKEI2_GetCnt)
                        ReDim Preserve strKEI2_Title(lngKEI2_GetCnt)
                        ReDim Preserve strKEI2_Naiyo(lngKEI2_GetCnt)
                        ReDim Preserve strKEI2_Address(lngKEI2_GetCnt)

                        strKEI2_TokoNO(lngKEI2_GetCnt) = objRs.Fields("投稿番号").value
                        intKEI2_Shurui(lngKEI2_GetCnt) = objRs.Fields("掲示板種類").value
                        lngKEI2_KigyoCD(lngKEI2_GetCnt) = objRs.Fields("企業CD").value
                        lngKEI2_TenpoCD(lngKEI2_GetCnt) = objRs.Fields("店舗CD").value
                        strKEI2_Tokosya(lngKEI2_GetCnt) = objRs.Fields("投稿者名称").value
                        strKEI2_STDate(lngKEI2_GetCnt) = Year(objRs.Fields("投稿日").value) & "/" & Month(objRs.Fields("投稿日").value) & "/" & Day(objRs.Fields("投稿日").value)
                        strKEI2_Title(lngKEI2_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                        If Len(objRs.Fields("内容").value) > 75 Then
                            strKEI2_Naiyo(lngKEI2_GetCnt) = Left(objRs.Fields("内容").value,75)
                        Else
                            strKEI2_Naiyo(lngKEI2_GetCnt) = objRs.Fields("内容").value
                        End If
                        strKEI2_Address(lngKEI2_GetCnt) = objRs.Fields("ﾒｰﾙｱﾄﾞﾚｽ").value
                    End If
                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
            ' 本部からのお知らせ
            strSQL = "select top 5 投稿番号,掲示板種類,企業CD,店舗CD,投稿者名称,投稿日,ﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ from M_掲示板新規 with(nolock) " & _
                     "where 企業CD = " & Session("ComCD") & " and 掲示板種類 = 1 order by 投稿日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                lngKEI3_GetCnt = 0
                Do Until objRs.EOF
                    lngKEI3_GetCnt = lngKEI3_GetCnt + 1
                    ReDim Preserve strKEI3_TokoNO(lngKEI3_GetCnt)
                    ReDim Preserve intKEI3_Shurui(lngKEI3_GetCnt)
                    ReDim Preserve lngKEI3_KigyoCD(lngKEI3_GetCnt)
                    ReDim Preserve lngKEI3_TenpoCD(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_Tokosya(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_STDate(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_Title(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_Naiyo(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_Address(lngKEI3_GetCnt)
                    ReDim Preserve strKEI3_Anser(lngKEI3_GetCnt)

                    strKEI3_TokoNO(lngKEI3_GetCnt) = objRs.Fields("投稿番号").value
                    intKEI3_Shurui(lngKEI3_GetCnt) = objRs.Fields("掲示板種類").value
                    lngKEI3_KigyoCD(lngKEI3_GetCnt) = objRs.Fields("企業CD").value
                    lngKEI3_TenpoCD(lngKEI3_GetCnt) = objRs.Fields("店舗CD").value
                    strKEI3_Tokosya(lngKEI3_GetCnt) = objRs.Fields("投稿者名称").value
                    strKEI3_STDate(lngKEI3_GetCnt) = Year(objRs.Fields("投稿日").value) & "/" & Month(objRs.Fields("投稿日").value) & "/" & Day(objRs.Fields("投稿日").value)
                    strKEI3_Title(lngKEI3_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("内容").value) > 75 Then
                        strKEI3_Naiyo(lngKEI3_GetCnt) = Left(objRs.Fields("内容").value,75)
                    Else
                        strKEI3_Naiyo(lngKEI3_GetCnt) = objRs.Fields("内容").value
                    End If
                    strKEI3_Address(lngKEI3_GetCnt) = objRs.Fields("ﾒｰﾙｱﾄﾞﾚｽ").value

                    ' 回答数算出
                    strSQL2 = "select count(連番) as cnt from M_掲示板回答 with(nolock) where 投稿番号 = '" & strKEI3_TokoNO(lngKEI3_GetCnt) & "'"
                    If Not CreateRecordset(objCn, objRs2, strSQL2, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                        Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                        Response.End
                    End If
                    If objRs2.Fields("cnt").value = 0 Then
                        strKEI3_Anser(lngKEI3_GetCnt) = "&nbsp;"
                    Else
                        strKEI3_Anser(lngKEI3_GetCnt) = "(" & objRs2.Fields("cnt").value & ")"
                    End If
                    Call CloseRecordset(objRs2)

                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)

        '=== 外食企業店舗 ===
        Case 4
            lngOSI_GetCnt = 0
            lngKEI1_GetCnt = 0

            ' ASPITからのお知らせ
            strSQL = "select top 3 投稿番号,掲載開始日,ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ from M_お知らせ with(nolock) " & _
                     "where 掲載開始日 <= '" & Date & "' and 掲載終了日 >= '" & Date & "' and (対象区分 = 0 or 対象区分 = 3) order by 掲載開始日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    lngOSI_GetCnt = lngOSI_GetCnt + 1
                    ReDim Preserve strOSI_TokoNO(lngOSI_GetCnt)
                    ReDim Preserve strOSI_STDate(lngOSI_GetCnt)
                    ReDim Preserve strOSI_Title(lngOSI_GetCnt)
                    ReDim Preserve strOSI_Sub(lngOSI_GetCnt)

                    strOSI_TokoNO(lngOSI_GetCnt) = objRs.Fields("投稿番号").value
                    strOSI_STDate(lngOSI_GetCnt) = Year(objRs.Fields("掲載開始日").value) & "/" & Month(objRs.Fields("掲載開始日").value) & "/" & Day(objRs.Fields("掲載開始日").value)
                    strOSI_Title(lngOSI_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value) > 75 Then
                        strOSI_Sub(lngOSI_GetCnt) = Left(objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value,75)
                    Else
                        strOSI_Sub(lngOSI_GetCnt) = objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value
                    End If
                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
            ' 本部からのお知らせ
            strSQL = "select top 5 投稿番号,掲示板種類,企業CD,店舗CD,投稿者名称,投稿日,ﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ from M_掲示板新規 with(nolock) " & _
                     "where 企業CD = " & Session("ComCD") & " and 掲示板種類 = 1 order by 投稿日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                lngKEI1_GetCnt = 0
                Do Until objRs.EOF
                    lngKEI1_GetCnt = lngKEI1_GetCnt + 1
                    ReDim Preserve strKEI1_TokoNO(lngKEI1_GetCnt)
                    ReDim Preserve intKEI1_Shurui(lngKEI1_GetCnt)
                    ReDim Preserve lngKEI1_KigyoCD(lngKEI1_GetCnt)
                    ReDim Preserve lngKEI1_TenpoCD(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Tokosya(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_STDate(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Title(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Naiyo(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Address(lngKEI1_GetCnt)
                    ReDim Preserve strKEI1_Anser(lngKEI1_GetCnt)

                    strKEI1_TokoNO(lngKEI1_GetCnt) = objRs.Fields("投稿番号").value
                    intKEI1_Shurui(lngKEI1_GetCnt) = objRs.Fields("掲示板種類").value
                    lngKEI1_KigyoCD(lngKEI1_GetCnt) = objRs.Fields("企業CD").value
                    lngKEI1_TenpoCD(lngKEI1_GetCnt) = objRs.Fields("店舗CD").value
                    strKEI1_Tokosya(lngKEI1_GetCnt) = objRs.Fields("投稿者名称").value
                    strKEI1_STDate(lngKEI1_GetCnt) = Year(objRs.Fields("投稿日").value) & "/" & Month(objRs.Fields("投稿日").value) & "/" & Day(objRs.Fields("投稿日").value)
                    strKEI1_Title(lngKEI1_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("内容").value) > 75 Then
                        strKEI1_Naiyo(lngKEI1_GetCnt) = Left(objRs.Fields("内容").value,75)
                    Else
                        strKEI1_Naiyo(lngKEI1_GetCnt) = objRs.Fields("内容").value
                    End If
                    strKEI1_Address(lngKEI1_GetCnt) = objRs.Fields("ﾒｰﾙｱﾄﾞﾚｽ").value

                    ' 回答数算出
                    strSQL2 = "select count(連番) as cnt from M_掲示板回答 with(nolock) where 投稿番号 = '" & strKEI1_TokoNO(lngKEI1_GetCnt) & "'"
                    If Not CreateRecordset(objCn, objRs2, strSQL2, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                        Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                        Response.End
                    End If
                    If objRs2.Fields("cnt").value = 0 Then
                        strKEI1_Anser(lngKEI1_GetCnt) = "&nbsp;"
                    Else
                        strKEI1_Anser(lngKEI1_GetCnt) = "(" & objRs2.Fields("cnt").value & ")"
                    End If
                    Call CloseRecordset(objRs2)

                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
        '=== 取引先 ===
        Case 2
            lngOSI_GetCnt = 0
            lngKEI1_GetCnt = 0
            lngKEI2_GetCnt = 0

            ' ASPITからのお知らせ
            strSQL = "select top 3 投稿番号,掲載開始日,ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ from M_お知らせ with(nolock) " & _
                     "where 掲載開始日 <= '" & Date & "' and 掲載終了日 >= '" & Date & "' and (対象区分 = 0 or 対象区分 = 1) order by 掲載開始日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    lngOSI_GetCnt = lngOSI_GetCnt + 1
                    ReDim Preserve strOSI_TokoNO(lngOSI_GetCnt)
                    ReDim Preserve strOSI_STDate(lngOSI_GetCnt)
                    ReDim Preserve strOSI_Title(lngOSI_GetCnt)
                    ReDim Preserve strOSI_Sub(lngOSI_GetCnt)

                    strOSI_TokoNO(lngOSI_GetCnt) = objRs.Fields("投稿番号").value
                    strOSI_STDate(lngOSI_GetCnt) = Year(objRs.Fields("掲載開始日").value) & "/" & Month(objRs.Fields("掲載開始日").value) & "/" & Day(objRs.Fields("掲載開始日").value)
                    strOSI_Title(lngOSI_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value) > 75 Then
                        strOSI_Sub(lngOSI_GetCnt) = Left(objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value,75)
                    Else
                        strOSI_Sub(lngOSI_GetCnt) = objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value
                    End If
                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
            ' 外食企業様からの問い合わせ
            strSQL = "select top 5 投稿番号,掲示板種類,対象企業CD,企業CD,店舗CD,投稿者名称,投稿日,ﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ from M_掲示板新規 with(nolock) " & _
                     "where (対象企業CD = " & Session("ComCD") & " or 対象企業CD is null) and 掲示板種類 = 0 order by 投稿日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    intFLG = 0
                    If IsNull(objRs.Fields("対象企業CD").value) Then
                        strSQL2 = "select 企業CD from M_企業選択 where 仕入先CD = " & Session("ComCD")
                        If Not CreateRecordset(objCn, objRs2, strSQL2, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                            Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                            Response.End
                        End If
                        If Not objRs2.EOF Then
                            Do until objRs2.EOF Or intFLG = 1
                                If CLng(objRs2.Fields("企業CD").value) = CLng(objRs.Fields("企業CD")) Then
                                    intFLG = 1
                                Else
                                    intFLG = 2
                                End If
                                objRs2.MoveNext
                            Loop
                        Else
                            intFLG = 2
                        End If
                        Call CloseRecordset(objRs2)
                    End If

                    If intFLG = 0 Or intFLG = 1 Then
                        lngKEI1_GetCnt = lngKEI1_GetCnt + 1
                        ReDim Preserve strKEI1_TokoNO(lngKEI1_GetCnt)
                        ReDim Preserve intKEI1_Shurui(lngKEI1_GetCnt)
                        ReDim Preserve lngKEI1_KigyoCD(lngKEI1_GetCnt)
                        ReDim Preserve lngKEI1_TenpoCD(lngKEI1_GetCnt)
                        ReDim Preserve strKEI1_Tokosya(lngKEI1_GetCnt)
                        ReDim Preserve strKEI1_STDate(lngKEI1_GetCnt)
                        ReDim Preserve strKEI1_Title(lngKEI1_GetCnt)
                        ReDim Preserve strKEI1_Naiyo(lngKEI1_GetCnt)
                        ReDim Preserve strKEI1_Address(lngKEI1_GetCnt)

                        strKEI1_TokoNO(lngKEI1_GetCnt) = objRs.Fields("投稿番号").value
                        intKEI1_Shurui(lngKEI1_GetCnt) = objRs.Fields("掲示板種類").value
                        lngKEI1_KigyoCD(lngKEI1_GetCnt) = objRs.Fields("企業CD").value
                        lngKEI1_TenpoCD(lngKEI1_GetCnt) = objRs.Fields("店舗CD").value
                        strKEI1_Tokosya(lngKEI1_GetCnt) = objRs.Fields("投稿者名称").value
                        strKEI1_STDate(lngKEI1_GetCnt) = Year(objRs.Fields("投稿日").value) & "/" & Month(objRs.Fields("投稿日").value) & "/" & Day(objRs.Fields("投稿日").value)
                        strKEI1_Title(lngKEI1_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                        If Len(objRs.Fields("内容").value) > 75 Then
                            strKEI1_Naiyo(lngKEI1_GetCnt) = Left(objRs.Fields("内容").value,75)
                        Else
                            strKEI1_Naiyo(lngKEI1_GetCnt) = objRs.Fields("内容").value
                        End If
                        strKEI1_Address(lngKEI1_GetCnt) = objRs.Fields("ﾒｰﾙｱﾄﾞﾚｽ").value
                    End If
                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
            ' 外食企業様へのお知らせ
            strSQL = "select top 5 投稿番号,掲示板種類,企業CD,店舗CD,投稿者名称,投稿日,ﾀｲﾄﾙ,内容,ﾒｰﾙｱﾄﾞﾚｽ from M_掲示板新規 with(nolock) " & _
                     "where 企業CD = " & Session("ComCD") & " and 掲示板種類 = 2 order by 投稿日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    lngKEI2_GetCnt = lngKEI2_GetCnt + 1
                    ReDim Preserve strKEI2_TokoNO(lngKEI2_GetCnt)
                    ReDim Preserve intKEI2_Shurui(lngKEI2_GetCnt)
                    ReDim Preserve lngKEI2_KigyoCD(lngKEI2_GetCnt)
                    ReDim Preserve lngKEI2_TenpoCD(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_Tokosya(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_STDate(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_Title(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_Naiyo(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_Address(lngKEI2_GetCnt)
                    ReDim Preserve strKEI2_Anser(lngKEI2_GetCnt)

                    strKEI2_TokoNO(lngKEI2_GetCnt) = objRs.Fields("投稿番号").value
                    intKEI2_Shurui(lngKEI2_GetCnt) = objRs.Fields("掲示板種類").value
                    lngKEI2_KigyoCD(lngKEI2_GetCnt) = objRs.Fields("企業CD").value
                    lngKEI2_TenpoCD(lngKEI2_GetCnt) = objRs.Fields("店舗CD").value
                    strKEI2_Tokosya(lngKEI2_GetCnt) = objRs.Fields("投稿者名称").value
                    strKEI2_STDate(lngKEI2_GetCnt) = Year(objRs.Fields("投稿日").value) & "/" & Month(objRs.Fields("投稿日").value) & "/" & Day(objRs.Fields("投稿日").value)
                    strKEI2_Title(lngKEI2_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("内容").value) > 75 Then
                        strKEI2_Naiyo(lngKEI2_GetCnt) = Left(objRs.Fields("内容").value,75)
                    Else
                        strKEI2_Naiyo(lngKEI2_GetCnt) = objRs.Fields("内容").value
                    End If
                    strKEI2_Address(lngKEI2_GetCnt) = objRs.Fields("ﾒｰﾙｱﾄﾞﾚｽ").value

                    ' 回答数算出
                    strSQL2 = "select count(連番) as cnt from M_掲示板回答 with(nolock) where 投稿番号 = '" & strKEI2_TokoNO(lngKEI2_GetCnt) & "'"
                    If Not CreateRecordset(objCn, objRs2, strSQL2, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                        Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                        Response.End
                    End If
                    If objRs2.Fields("cnt").value = 0 Then
                        strKEI2_Anser(lngKEI2_GetCnt) = "&nbsp;"
                    Else
                        strKEI2_Anser(lngKEI2_GetCnt) = "(" & objRs2.Fields("cnt").value & ")"
                    End If
                    Call CloseRecordset(objRs2)

                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)
        'Rev 9.5.15
        '=== メーカー ===
        Case 6
            lngOSI_GetCnt = 0
            lngKEI1_GetCnt = 0

            ' ASPITからのお知らせ
            strSQL = "select top 3 投稿番号,掲載開始日,ﾀｲﾄﾙ,ｻﾌﾞﾀｲﾄﾙ from M_お知らせ with(nolock) " & _
                     "where 掲載開始日 <= '" & Date & "' and 掲載終了日 >= '" & Date & "' and (対象区分 = 0 or 対象区分 = 3) order by 掲載開始日 desc,更新日付 desc"
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                Do Until objRs.EOF
                    lngOSI_GetCnt = lngOSI_GetCnt + 1
                    ReDim Preserve strOSI_TokoNO(lngOSI_GetCnt)
                    ReDim Preserve strOSI_STDate(lngOSI_GetCnt)
                    ReDim Preserve strOSI_Title(lngOSI_GetCnt)
                    ReDim Preserve strOSI_Sub(lngOSI_GetCnt)

                    strOSI_TokoNO(lngOSI_GetCnt) = objRs.Fields("投稿番号").value
                    strOSI_STDate(lngOSI_GetCnt) = Year(objRs.Fields("掲載開始日").value) & "/" & Month(objRs.Fields("掲載開始日").value) & "/" & Day(objRs.Fields("掲載開始日").value)
                    strOSI_Title(lngOSI_GetCnt) = objRs.Fields("ﾀｲﾄﾙ").value
                    If Len(objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value) > 75 Then
                        strOSI_Sub(lngOSI_GetCnt) = Left(objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value,75)
                    Else
                        strOSI_Sub(lngOSI_GetCnt) = objRs.Fields("ｻﾌﾞﾀｲﾄﾙ").value
                    End If
                    objRs.MoveNext
                Loop
            End If
            Call CloseRecordset(objRs)

    End Select

    ' 2001/09/14 機能追加
    strSQL = "select M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 from M_ﾒﾆｭｰ管理"
    strSQL = strSQL & " inner join M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ on M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号=M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号"
    strSQL = strSQL & " where M_ﾒﾆｭｰ管理.企業CD = " & Session("ComCD") & " and M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
    strSQL = strSQL & " order by M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順,M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号"
    If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
        Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
        Response.End
    End If
    If Not objRs.EOF Then
        lngMenuIdx1 = 0
        Do Until objRs.EOF
            lngMenuIdx1 = lngMenuIdx1 + 1
            ReDim Preserve strMenu(lngMenuIdx1)
            strMenu(lngMenuIdx1) = objRs.Fields("ﾒﾆｭｰ番号").value
            objRs.MoveNext
        Loop
        strNOF = "OK"
    Else
        strNOF = "NOF"
    End If
    Call CloseRecordset(objRs)

    If strNOF = "OK" Then
        lngMenuIdx3 = 0
        lngMenuIdx4 = 1
        ReDim Preserve strMenuLine(lngMenuIdx4)
        For lngMenuIdx2 = 1 to lngMenuIdx1
            strSQL = "select ﾒﾆｭｰ名,ﾒﾆｭｰ情報1 from M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ where ﾒﾆｭｰ番号 = " & strMenu(lngMenuIdx2)
            If Not CreateRecordset(objCn, objRs, strSQL, adOpenForwardOnly, adLockReadOnly, adCmdText, strError) Then
                Call DisplayError( strError, ERROR_FATAL, OPT_RETURN_PRE Or OPT_RETURN_TOP, True )
                Response.End
            End If
            If Not objRs.EOF Then
                lngMenuIdx3 = lngMenuIdx3 + 1
                If lngMenuIdx3 = 5 Then
                    lngMenuIdx3 = 1
                    lngMenuIdx4 = lngMenuIdx4 + 1
                    ReDim Preserve strMenuLine(lngMenuIdx4)
                End If
'' chg-sta 2008/11/17
				If CLng(strMenu(lngMenuIdx2)) >= 9000 Then
					strMenuLine(lngMenuIdx4) = strMenuLine(lngMenuIdx4)
					strMenuLine(lngMenuIdx4) = strMenuLine(lngMenuIdx4) & "<td align=""left"">"
					strMenuLine(lngMenuIdx4) = strMenuLine(lngMenuIdx4) & "<a class=""a2"" href="""""""
					strMenuLine(lngMenuIdx4) = strMenuLine(lngMenuIdx4) & " onclick=""window.open('" & objRS.Fields("ﾒﾆｭｰ情報1").value & "', '_blank');"">"
					strMenuLine(lngMenuIdx4) = strMenuLine(lngMenuIdx4) & objRs.Fields("ﾒﾆｭｰ名").value & "</a></td>"
				Else
					strMenuLine(lngMenuIdx4) = strMenuLine(lngMenuIdx4)
					strMenuLine(lngMenuIdx4) = strMenuLine(lngMenuIdx4) & "<td align=""left"">"
					strMenuLine(lngMenuIdx4) = strMenuLine(lngMenuIdx4) & "<a class=""a2"" href=""" & objRs.Fields("ﾒﾆｭｰ情報1").value & """>"
					strMenuLine(lngMenuIdx4) = strMenuLine(lngMenuIdx4) & objRs.Fields("ﾒﾆｭｰ名").value & "</a></td>"
				End If
''                strMenuLine(lngMenuIdx4) = strMenuLine(lngMenuIdx4) & _
''                                           "<td align=""left""><a class=""a2"" href=""" & objRs.Fields("ﾒﾆｭｰ情報1").value & """>" & objRs.Fields("ﾒﾆｭｰ名").value & "</a></td>"
'' chg-end 2008/11/17
            Else
                Call DisplayError( "メニューデータが不正です。", ERROR_FATAL, OPT_RETURN_PRE, True )
                Response.End
            End If
            Call CloseRecordset(objRs)
        Next
    End If

    ' データベース切断
    Call CloseConnection(objCn)

%>
<html>
<head>
<style type="text/css">
<!--
td,th {font-size:9pt} 
a.a1:link {color:FF3000} a.a1:visited {color:9C3063}
a.a2:link {color:006666} a.a2:visited {color:993399}
a.a3:link {color:0000CC} a.a3:visited {color:666666}
-->
</style>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<!--<META NAME="GENERATOR" Content="UNISYS Bizaction 2.0">-->
<title>ナゲット</title>
<base target="_top">
</head>
<body>
<center>
<font color=0000FF>
<b>
<%
    If strTitle = "" Or IsNull("strTitle") Then
        Response.Write "ようこそ GUEST さん"
    Else
        Response.Write strTitle
    End If
%>
</b>
</font>
</center>
<br>
<!-- 表示設定 -->
<% If Session("ComType") = "1" Then %>
<!-- 食材アプリケーション -->
<a name="1"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<tr>
<td colspan="6" height="20" bgcolor=#FFCC00><font color=#FF3000>■アプリケーションメニュー</font></td>
</tr>
<%
    If strNOF = "OK" Then
        For lngMenuIdx1 = 1 to lngMenuIdx4
            Response.Write "<tr><td></td>" & vbCrLf
            Response.Write strMenuLine(lngMenuIdx1) & vbCrLf
            Response.Write "<td></td></tr>" & vbCrLf
        Next
    Else
            Response.Write "<tr><td></td><td>　</td><td></td></tr>" & vbCrLf
    End If
%>
</table>
<!-- ASPITからのお知らせ -->
<a name="2"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=1">■ASPITからのお知らせ</a></td>
</tr>
<%
    '=== ASPITからのお知らせ ===
    If lngOSI_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngOSI_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strOSI_STDate(lngIdx) & "</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=21&no=" & strOSI_TokoNO(lngIdx) & "&job=1"">" & strOSI_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strOSI_Sub(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 取引先様への問い合わせ -->
<a name="3"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=2">■取引先様への問合わせ</a></td>
</tr>
<%
    '=== 取引先様からの問い合わせ ===
    If lngKEI1_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI1_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI1_STDate(lngIdx) & "<br><a class=""a2"" href=""mailto:" & strKEI1_Address(lngIdx) & """>" & strKEI1_Tokosya(lngIdx) & "</a>より</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI1_TokoNO(lngIdx) & "&job=1"">" & strKEI1_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI1_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 外食企業様へのお知らせ -->
<a name="4"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=3">■外食企業様へのお知らせ</a></td>
</tr>
<%
    '=== 外食企業様へのお知らせ ===
    If lngKEI2_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</b></td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI2_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI2_STDate(lngIdx) & "<br><a class=""a2"" href=""mailto:" & strKEI2_Address(lngIdx) & """>" & strKEI2_Tokosya(lngIdx) & "</a>より</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI2_TokoNO(lngIdx) & "&job=2"">" & strKEI2_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI2_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 社内情報交換 -->
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="55%"></td>
</tr>
<tr>
<td colspan="5" height="20" bgcolor=#FFCC00><font color=FF3000>■社内情報交換（イントラネット）</font></td>
</tr>
<!-- 本部からのお知らせ -->
<tr>
<td></td>
<td colspan="4" height="20" bgcolor=D5F1FF><a name="5"></a><a class="a3" href="nugget_sub.asp?flg=4">■本部からのお知らせ</a></td>
</tr>
<%
    '=== 本部からのお知らせ ===
    If lngKEI3_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""5"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI3_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI3_STDate(lngIdx) & "<br><a class=""a2"" href=""mailto:" & strKEI3_Address(lngIdx) & """>" & strKEI3_Tokosya(lngIdx) & "</a>より</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI3_TokoNO(lngIdx) & "&job=3"">" & strKEI3_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI3_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
<!-- 電子会議室 -->
<tr>
<td></td>
<td colspan="6" height="20" bgcolor=D5F1FF><a name="6"></a><a class="a3" href="nugget_sub.asp?flg=5">■電子会議室</a></td>
</tr>
<% ElseIf Session("ComType") = "3" Then %>
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<!-- 仕入管理メニュー -->
<a name="1"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<tr>
<td colspan="6" height="20" bgcolor=#FFCC00><font color=#FF3000>■アプリケーションメニュー</font></td>
</tr>
<%
    If strNOF = "OK" Then
        For lngMenuIdx1 = 1 to lngMenuIdx4
            Response.Write "<tr><td></td>" & vbCrLf
            Response.Write strMenuLine(lngMenuIdx1) & vbCrLf
            Response.Write "<td></td></tr>" & vbCrLf
        Next
    Else
            Response.Write "<tr><td></td><td>　</td><td></td></tr>" & vbCrLf
    End If
%>
</table>
<!-- ASPITからのお知らせ -->
<a name="2"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=1">■ASPITからのお知らせ</a></td>
</tr>
<%
    '=== ASPITからのお知らせ ===
    If lngOSI_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngOSI_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strOSI_STDate(lngIdx) & "</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=21&no=" & strOSI_TokoNO(lngIdx) & "&job=2"">" & strOSI_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strOSI_Sub(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 取引先様への問い合わせ -->
<a name="3"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=2">■取引先様への問合わせ</a></td>
</tr>
<%
    '=== 取引先様からの問い合わせ ===
    If lngKEI1_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI1_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI1_STDate(lngIdx) & "　<font color=#ff0000>" & strKEI1_Anser(lngIdx) & "</font></td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI1_TokoNO(lngIdx) & "&job=1"">" & strKEI1_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI1_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 取引先様からのお知らせ -->
<a name="4"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=3">■取引先様からのお知らせ</a></td>
</tr>
<%
    '=== 取引先様からのお知らせ ===
    If lngKEI2_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI2_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI2_STDate(lngIdx) & "<br><a class=""a2"" href=""mailto:" & strKEI2_Address(lngIdx) & """>" & strKEI2_Tokosya(lngIdx) & "</a>より</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI2_TokoNO(lngIdx) & "&job=2"">" & strKEI2_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI2_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 社内情報交換 -->
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="55%"></td>
</tr>
<tr>
<td colspan="5" height="20" bgcolor=#FFCC00><font color=FF3000>■社内情報交換（イントラネット）</font></td>
</tr>
<!-- 本部からのお知らせ -->
<tr>
<td></td>
<td colspan="4" height="20" bgcolor=D5F1FF><a name="5"></a><a class="a3" href="nugget_sub.asp?flg=4">■本部からのお知らせ</a></td>
</tr>
<%
    '=== 本部からのお知らせ ===
    If lngKEI3_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""5"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI3_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI3_STDate(lngIdx) & "　<font color=#ff0000>" & strKEI3_Anser(lngIdx) & "</font></td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI3_TokoNO(lngIdx) & "&job=3"">" & strKEI3_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI3_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
<!-- 電子会議室 -->
<tr>
<td></td>
<td colspan="6" height="20" bgcolor=D5F1FF><a name="6"></a><a class="a3" href="nugget_sub.asp?flg=5">■電子会議室</a></td>
</tr>
<% ElseIf Session("ComType") = "4" Then %>
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<!-- 仕入管理メニュー -->
<a name="1"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<tr>
<td colspan="6" height="20" bgcolor=#FFCC00><font color=#FF3000>■アプリケーションメニュー</font></td>
</tr>
<%
    If strNOF = "OK" Then
        For lngMenuIdx1 = 1 to lngMenuIdx4
            Response.Write "<tr><td></td>" & vbCrLf
            Response.Write strMenuLine(lngMenuIdx1) & vbCrLf
            Response.Write "<td></td></tr>" & vbCrLf
        Next
    Else
            Response.Write "<tr><td></td><td>　</td><td></td></tr>" & vbCrLf
    End If
%>
</table>
<!-- ASPITからのお知らせ -->
<a name="2"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=1">■ASPITからのお知らせ</a></td>
</tr>
<%
    '=== ASPITからのお知らせ ===
    If lngOSI_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngOSI_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strOSI_STDate(lngIdx) & "</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=21&no=" & strOSI_TokoNO(lngIdx) & "&job=2"">" & strOSI_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strOSI_Sub(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 社内情報交換 -->
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="55%"></td>
</tr>
<tr>
<td colspan="5" height="20" bgcolor=#FFCC00><font color=FF3000>■社内情報交換（イントラネット）</font></td>
</tr>
<!-- 本部からのお知らせ -->
<tr>
<td></td>
<td colspan="4" height="20" bgcolor=D5F1FF><a name="3"></a><a class="a3" href="nugget_sub.asp?flg=2">■本部からのお知らせ</a></td>
</tr>
<%
    '=== 本部からのお知らせ ===
    If lngKEI1_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""5"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI1_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI1_STDate(lngIdx) & "　<font color=#ff0000>" & strKEI1_Anser(lngIdx) & "</font></td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI1_TokoNO(lngIdx) & "&job=1"">" & strKEI1_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI1_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
<!-- 電子会議室 -->
<tr>
<td></td>
<td colspan="6" height="20" bgcolor=D5F1FF><a name="4"></a><a class="a3" href="nugget_sub.asp?flg=3">■電子会議室</a></td>
</tr>
<% ElseIf Session("ComType") = "2" Then %>
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<!-- 売上管理メニュー -->
<a name="1"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<tr>
<td colspan="6" height="20" bgcolor=#FFCC00><font color=#FF3000>■アプリケーションメニュー</font></td>
</tr>
<%
    If strNOF = "OK" Then
        For lngMenuIdx1 = 1 to lngMenuIdx4
            Response.Write "<tr><td></td>" & vbCrLf
            Response.Write strMenuLine(lngMenuIdx1) & vbCrLf
            Response.Write "<td></td></tr>" & vbCrLf
        Next
    Else
            Response.Write "<tr><td></td><td>　</td><td></td></tr>" & vbCrLf
    End If
%>
</table>
<!-- ASPITからのお知らせ -->
<a name="2"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=1">■ASPITからのお知らせ</a></td>
</tr>
<%
    '=== ASPITからのお知らせ ===
    If lngOSI_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngOSI_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strOSI_STDate(lngIdx) & "</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=21&no=" & strOSI_TokoNO(lngIdx) & "&job=2"">" & strOSI_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strOSI_Sub(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 外食企業様からの問い合わせ -->
<a name="3"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=2">■外食企業様からの問合わせ</a></td>
</tr>
<%
    '=== 外食企業様からの問い合わせ ===
    If lngKEI1_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI1_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI1_STDate(lngIdx) & "<br><a class=""a2"" href=""mailto:" & strKEI1_Address(lngIdx) & """>" & strKEI1_Tokosya(lngIdx) & "</a>より</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI1_TokoNO(lngIdx) & "&job=1"">" & strKEI1_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI1_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 外食企業様へのお知らせ -->
<a name="4"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=3">■外食企業様へのお知らせ</a></td>
</tr>
<%
    '=== 外食企業様へのお知らせ ===
    If lngKEI2_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI2_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI2_STDate(lngIdx) & "　<font color=#ff0000>" & strKEI2_Anser(lngIdx) & "</font></td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI2_TokoNO(lngIdx) & "&job=2"">" & strKEI2_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI2_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
<% ElseIf Session("ComType") = "3" Then %>
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<!-- 仕入管理メニュー -->
<a name="1"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<tr>
<td colspan="6" height="20" bgcolor=#FFCC00><font color=#FF3000>■アプリケーションメニュー</font></td>
</tr>
<%
    If strNOF = "OK" Then
        For lngMenuIdx1 = 1 to lngMenuIdx4
            Response.Write "<tr><td></td>" & vbCrLf
            Response.Write strMenuLine(lngMenuIdx1) & vbCrLf
            Response.Write "<td></td></tr>" & vbCrLf
        Next
    Else
            Response.Write "<tr><td></td><td>　</td><td></td></tr>" & vbCrLf
    End If
%>
</table>
<!-- ASPITからのお知らせ -->
<a name="2"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=1">■ASPITからのお知らせ</a></td>
</tr>
<%
    '=== ASPITからのお知らせ ===
    If lngOSI_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngOSI_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strOSI_STDate(lngIdx) & "</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=21&no=" & strOSI_TokoNO(lngIdx) & "&job=2"">" & strOSI_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strOSI_Sub(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 取引先様への問い合わせ -->
<a name="3"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=2">■取引先様への問合わせ</a></td>
</tr>
<%
    '=== 取引先様からの問い合わせ ===
    If lngKEI1_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI1_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI1_STDate(lngIdx) & "　<font color=#ff0000>" & strKEI1_Anser(lngIdx) & "</font></td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI1_TokoNO(lngIdx) & "&job=1"">" & strKEI1_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI1_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 取引先様からのお知らせ -->
<a name="4"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=3">■取引先様からのお知らせ</a></td>
</tr>
<%
    '=== 取引先様からのお知らせ ===
    If lngKEI2_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI2_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI2_STDate(lngIdx) & "<br><a class=""a2"" href=""mailto:" & strKEI2_Address(lngIdx) & """>" & strKEI2_Tokosya(lngIdx) & "</a>より</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI2_TokoNO(lngIdx) & "&job=2"">" & strKEI2_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI2_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
<!-- 社内情報交換 -->
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="55%"></td>
</tr>
<tr>
<td colspan="5" height="20" bgcolor=#FFCC00><font color=FF3000>■社内情報交換（イントラネット）</font></td>
</tr>
<!-- 本部からのお知らせ -->
<tr>
<td></td>
<td colspan="4" height="20" bgcolor=D5F1FF><a name="5"></a><a class="a3" href="nugget_sub.asp?flg=4">■本部からのお知らせ</a></td>
</tr>
<%
    '=== 本部からのお知らせ ===
    If lngKEI3_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""5"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngKEI3_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strKEI3_STDate(lngIdx) & "　<font color=#ff0000>" & strKEI3_Anser(lngIdx) & "</font></td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=22&no=" & strKEI3_TokoNO(lngIdx) & "&job=3"">" & strKEI3_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strKEI3_Naiyo(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
<!-- 電子会議室 -->
<tr>
<td></td>
<td colspan="6" height="20" bgcolor=D5F1FF><a name="6"></a><a class="a3" href="nugget_sub.asp?flg=5">■電子会議室</a></td>
</tr>
<!-- メーカー対応 Rev 9.5.15 -->
<% ElseIf Session("ComType") = "6" Then %>
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<!-- メーカーメニュー -->
<a name="1"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="20%"></td><td width="15%"></td>
</tr>
<tr>
<td colspan="6" height="20" bgcolor=#FFCC00><font color=#FF3000>■アプリケーションメニュー</font></td>
</tr>
<%
    If strNOF = "OK" Then
        For lngMenuIdx1 = 1 to lngMenuIdx4
            Response.Write "<tr><td></td>" & vbCrLf
            Response.Write strMenuLine(lngMenuIdx1) & vbCrLf
            Response.Write "<td></td></tr>" & vbCrLf
        Next
    Else
            Response.Write "<tr><td></td><td>　</td><td></td></tr>" & vbCrLf
    End If
%>
</table>
<!-- ASPITからのお知らせ -->
<a name="2"></a>
<table border="0" cellpadding="2" cellspacing="0" width="100%">
<tr>
<td width="5%"></td><td width="15%"></td><td width="25%"></td><td width="60%"></td>
</tr>
<tr>
<td colspan="4" height="20" bgcolor=#FFCC00><a class="a1" href="nugget_sub.asp?flg=1">■ASPITからのお知らせ</a></td>
<%
    '=== ASPITからのお知らせ ===
    If lngOSI_GetCnt = 0 Then
        Response.Write "<tr>" & vbCrLf
        Response.Write "<td colspan=""4"" align=""center"">　</td>" & vbCrLf
        Response.Write "</tr>" & vbCrLf
    Else
        For lngIdx = 1 to lngOSI_GetCnt
            Response.Write "<tr>" & vbCrLf
            Response.Write "<td></td>" & vbCrLf
            Response.Write "<td>" & strOSI_STDate(lngIdx) & "</td>" & vbCrLf
            Response.Write "<td><a class=""a2"" href=""nugget_sub.asp?flg=21&no=" & strOSI_TokoNO(lngIdx) & "&job=2"">" & strOSI_Title(lngIdx) & "</a></td>" & vbCrLf
            Response.Write "<td>" & strOSI_Sub(lngIdx) & "</td>" & vbCrLf
            Response.Write "</tr>" & vbCrLf
        Next
    End If
%>
</table>
</tr>
<% End If %>
</table>
</body>
</html>


