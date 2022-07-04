<!-- SenpouHutanTesuryoSettei_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名      : SenpouHutanTesuryoSettei_Control.asp
'*  機能概要        : 会計連携ダウンロード：先方負担手数料設定のコントロール
'*  備考            : 
'*  更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************


Function afGetSenpouHutanTesuryoSetteiData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名          : Function afGetSenpouHutanTesuryoSetteiData
'*  機能概要        : 先方負担手数料設定データの取得処理
'*  引数            : ByRef rListTbl：ユーザリストデータ(OUT)
'*                  : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値          : True:正常時、False:異常時
'*  備考            :
'*  更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
Dim xIdx1
Dim xIdx2
    
    afGetSenpouHutanTesuryoSetteiData = False
    
    'SQL文
    xStr = "SELECT"
    xStr = xStr & " [基準振込額FROM]"    '0
    xStr = xStr & ",[最低支払金額]"      '1
    xStr = xStr & ",[電信同店]"          '2
    xStr = xStr & ",[電信同行]"          '3
    xStr = xStr & ",[電信他行]"          '4
    xStr = xStr & ",[文書同店]"          '5
    xStr = xStr & ",[文書同行]"          '6
    xStr = xStr & ",[文書他行]"          '7
    xStr = xStr & " FROM [M_先方負担手数料] WITH(NOLOCK)"
    xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
    xStr = xStr & " ORDER BY [基準振込額FROM]"
    Call asOutputDebugModeSqlLogTxt("afGetSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)", xStr)
    
    Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
    Case SQL_NG
        apstrMessage = MSG_ERR001
        apstrDetail = "afGetSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp):" & err.Description & "【SQL】" & xStr
        Call asErrorLogTxt(apstrDetail)
        Exit Function
    Case SQL_DATA_NONE
        //初期値をセット
        ReDim preserve rListTbl(7,1)
        rListTbl(0,0) = 1
        rListTbl(0,1) = ""
        For xIdx1 = 0 To 1
            For xIdx2 = 1 To 7
                rListTbl(xIdx2,xIdx1) = 0
            Next
        Next
        rListCnt = 1
    Case Else
        'SQL_SUCCESS
        rListCnt = rListCnt -1
    End Select
    
    afGetSenpouHutanTesuryoSetteiData = True
    
End Function


Function afUpdateSenpouHutanTesuryoSetteiData()
'************************************************************************
'*  関数名          : Function afUpdateSenpouHutanTesuryoSetteiData
'*  機能概要        : 先方負担手数料設定データの更新処理
'*  引数            : 無し
'*  戻り値          : True:正常時、False:異常時
'*  備考            :
'*  更新履歴        : Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
Dim xKijunHurikomiKingakuFrom 
Dim xKijunHurikomiKingakuTo 
Dim xSaiteiShiharaiKingaku 
Dim xDenshinDouten 
Dim xDenshinDoukou 
Dim xDenshinTakou 
Dim xBunsyoDouten 
Dim xBunsyoDoukou 
Dim xBunsyoTakou 
Dim xRecCnt
Dim xIdx
Dim xParameterList
Dim xStr
Dim xDBResult

    afUpdateSenpouHutanTesuryoSetteiData = False
    
'エラー時も次のステップへ進む
On Error Resume Next

    'SQL文
    xStr = "DELETE FROM [M_先方負担手数料]"
    xStr = xStr & " WHERE [企業CD]=" & Session("WK_ComCd")
    Call asOutputDebugModeSqlLogTxt("afUpdateSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)", xStr)
        
    'DELETE実行
    objConn.execute xStr, xRecCnt
        
    If err<>0 Then
        'DBエラー発生時
        Call csInsLog(1, xStr, 0, err.number, err.Description, False)
        apstrMessage = MSG_ERR001
        apstrDetail = "afUpdateSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp):" & err.Description & "【SQL】" & xStr
        Call asErrorLogTxt(apstrDetail)
        Exit Function
    Else
        Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    End If
    
    For xIdx = 0 To CLng(Request("hidSelectCount"))
        xKijunHurikomiKingakuFrom = Replace(Request("txtKijunHurikomiKingaku_" & xIdx),",","")
        If xKijunHurikomiKingakuFrom = "" Then
           Exit For
        End If
        If Request("txtKijunHurikomiKingaku_" & xIdx +1) = "" Then
           xKijunHurikomiKingakuTo = "9999999999"
        ELSE
            xKijunHurikomiKingakuTo = Replace(Request("txtKijunHurikomiKingaku_" & xIdx +1)-1,",","")
        End If
        xSaiteiShiharaiKingaku = Replace(Request("txtSaiteiShiharaiKingaku"),",","")
        xDenshinDouten = Replace(Request("txtDenshinDouten_" & xIdx),",","")
        xDenshinDoukou = Replace(Request("txtDenshinDoukou_" & xIdx),",","")
        xDenshinTakou = Replace(Request("txtDenshinTakou_" & xIdx),",","")
        xBunsyoDouten = Replace(Request("txtBunsyoDouten_" & xIdx),",","")
        xBunsyoDoukou = Replace(Request("txtBunsyoDoukou_" & xIdx),",","")
        xBunsyoTakou = Replace(Request("txtBunsyoTakou_" & xIdx),",","")
        
        Set xParameterList = New ParameterList
        
        'SQL文
        xStr = "INSERT INTO [M_先方負担手数料]"
        xStr = xStr & "([企業CD]"
        xStr = xStr & ",[基準振込額FROM]"
        xStr = xStr & ",[基準振込額TO]"
        xStr = xStr & ",[最低支払金額]"
        xStr = xStr & ",[電信同店]"
        xStr = xStr & ",[電信同行]"
        xStr = xStr & ",[電信他行]"
        xStr = xStr & ",[文書同店]"
        xStr = xStr & ",[文書同行]"
        xStr = xStr & ",[文書他行]"
        xStr = xStr & ",[ﾕｰｻﾞID]"
        xStr = xStr & ",[更新日付])"
        xStr = xStr & " VALUES "

        xStr = xStr & "( ? "
        Call xParameterList.AddNumeric(Session("WK_ComCd"), 8, 0)
                    
        xStr = xStr & ", ? "
        Call xParameterList.AddNumeric(xKijunHurikomiKingakuFrom, 10, 0)

        xStr = xStr & ", ? "
        Call xParameterList.AddNumeric(xKijunHurikomiKingakuTo, 10, 0)
                    
        xStr = xStr & ", ? "
        Call xParameterList.AddNumeric(xSaiteiShiharaiKingaku, 10, 0)
                                
        xStr = xStr & ", ? "
        Call xParameterList.AddNumeric(xDenshinDouten, 10, 0)
                                
        xStr = xStr & ", ? "
        Call xParameterList.AddNumeric(xDenshinDoukou, 10, 0)
                                
        xStr = xStr & ", ? "
        Call xParameterList.AddNumeric(xDenshinTakou, 10, 0)
                                
        xStr = xStr & ", ? "
        Call xParameterList.AddNumeric(xBunsyoDouten, 10, 0)
                                
        xStr = xStr & ", ? "
        Call xParameterList.AddNumeric(xBunsyoDoukou, 10, 0)
                                
        xStr = xStr & ", ? "
        Call xParameterList.AddNumeric(xBunsyoTakou, 10, 0)
                                
        xStr = xStr & ", ? "
        Call xParameterList.AddVarchar(SESSION("LogonID"), 8)
                    
        xStr = xStr & ", ? ) "
        Call xParameterList.AddVarchar(cfSetDateTime(), 19) 
        
        
        Call asOutputDebugModeSqlLogTxt("afUpdateSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)", xStr)
        
        'INSERT実行
        Set xDBResult = cfExecuteSql(xStr, xParameterList, "afUpdateSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
        Case Else
            'SQL_NG
            Call csInsLog(1, xStr, 0, err.number, err.Description, False)
            apstrMessage = MSG_ERR001
            apstrDetail = "afUpdateSenpouHutanTesuryoSetteiData(SenpouHutanTesuryoSettei_Control.asp):" & err.Description & "【SQL】" & xStr
            Call asErrorLogTxt(apstrDetail)
            Set xParameterList = Nothing
            Exit Function
        End Select

        Set xParameterList = Nothing 
        
    Next
    
    afUpdateSenpouHutanTesuryoSetteiData = True
    
End Function
%>
