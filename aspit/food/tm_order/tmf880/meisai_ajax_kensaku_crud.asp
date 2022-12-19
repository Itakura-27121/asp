<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.12.19 meisai_ajax_kensaku_crud.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf880/const.asp"-->
<!--#INCLUDE FILE="../tmf880/default_html.asp"-->

<!--#INCLUDE FILE="../tmf880/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_kensaku_crud.asp
'*  機能概要    : データ更新のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'*  　　　　    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
	'■変数宣言
	Dim xintList				'選択データの値（企業CD）
	Dim xstrListName			'選択データのテキスト（企業名称）
	Dim xstrTest				'テスト入力文字列
	Dim xintKensaku				'検索処理結果
    Dim isExistTime             '締時間のチェックの結果
	
	''xDataMap 
	Dim xReqEigyoshoCD ''request("xEigyoshoCD")
	Dim xReqKigyoCD ''request("xKigyoCD")
	Dim xReqTenpoCD ''request("xTenpoCD")
    Dim xReqHaisoCD ''request("xHaisoCD")
    Dim xReqJuchuDate   ''request("xJuchuDate")
    Dim xReqShimetime   ''request("xShimeTime")
    
    Dim xReqQKubun      ''request("xQKubun")    ''12:締時間解除時追加
    Dim xReqNohinBi     ''request("xNohinBi")
    
    Dim xReqDataSendFlag''request("xDataSendFlag")
    Dim xReqFromHaisoFlag ''request("xFromHaisoFlag")
    
    Dim xReqDateNum     ''request("xDateNum")
    
    Dim xstrNohinBi ''日付型納品日(Date)
    
    Dim xRecData        ''request("xData")

    Dim xReqRefEigyoshoCD ''request("xRefEigyoshoCD")
    Dim xReqRefKigyoCD ''request("xRefKigyoCD")
    Dim xReqRefTenpoCD ''request("xRefTenpoCD")
    Dim xReqNohinbiYoubi ''request("xRefTenpoCD")
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	Dim apYear	'年
    Dim apMonth	'月
    Dim apDay	'日
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName = cfRequestToCStr("strLogName")
	
	xReqEigyoshoCD  = Split(cfRequestToCStr("xEigyoshoCD"),",")
	xReqKigyoCD     = Split(cfRequestToCStr("xKigyoCD"),",")
	xReqTenpoCD     = Split(cfRequestToCStr("xTenpoCD"),",")
    xReqHaisoCD     = cfRequestToCStr("xHaisoCD")
    
    xReqJuchuDate   = Split(cfRequestToCStr("xJuchuDate"),",")
    xReqShimetime   = Split(cfRequestToCStr("xShimetime"),",")
    xReqQKubun      = Split(cfRequestToCStr("xQKubun"),",")
    
    xReqDataSendFlag= Split(cfRequestToCStr("xDataSendFlag"),",")
    xReqFromHaisoFlag =Split(cfRequestToCStr("xFromHaisoFlag"),",")
    
    xReqDateNum     =Split(cfRequestToCStr("xDateNum"),",")
    
    xReqNohinBi     = cfRequestToCStr("xNohinBi")
 
    xReqRefEigyoshoCD = Split(cfRequestToCStr("xRefEigyoshoCD"),",")
    xReqRefKigyoCD = Split(cfRequestToCStr("xRefKigyoCD"),",")
    xReqRefTenpoCD = Split(cfRequestToCStr("xRefTenpoCD"),",")
    xReqNohinbiYoubi = cfRequestToCStr("xNohinbiYoubi")
    
    apstrSysDateTime = cfSetDatetime()
    apstrSysDate     = Format(apstrSysDateTime, "YYYY/MM/DD")
    
    apintResult = "" ''初期値(SUCCESS---case else)

    isExistTime = "0"
    
	Set objBASP = Nothing
	
On Error GoTo 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 更新処理
	'--------------------------------------------------------

    If Not cfRequestToCStr("xRefEigyoshoCD") = "" Then

        isExistTime = afExistShimeTime()

    End If

    If isExistTime = "0" Then
	    
        If afUpdateKensakuData = False Then
	    
        End If

    End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()

    If isExistTime = "1" Then
        Response.Write(isExistTime)
    End If

    If isExistTime = "0" Then
    
	    Select Case apintResult
	
	    Case P_CON_MEISAI_KENSAKU_ERROR
	        'エラー発生
		Call asCreateHtml_CreateMessageHtml("処理がタイムアウトになりました。時間をおいて再度実行してください。")
	    Case Else
		    '処理完了
	    Call asCreateHtml_CreateMessageHtml("更新が終了しました")
	    End Select

    End If


'************************************************************************
'*	関数名      : afUpdateKensakuData
'*	機能概要    : 更新処理
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************

Function afUpdateKensakuData()

    Dim xSql
    Dim xParameterList
    Dim xRecCnt
    Dim xIdx
    Dim yIdx

    afUpdateKensakuData = False    '初期値でFalse
    
    objConn.BeginTrans	            'トランザクション開始
    
    For xIdx=0 To UBound(xReqEigyoshoCD, 1)
        
        ''納品日(Date型)を初期化
        xstrNohinBi     = DateAdd("d", 0, xReqNohinBi)  ''Date型へ変換
        
        ''####################################################################
        '' DELETE処理
        ''####################################################################
	
	    ''休日日数分ループ(追加配送は常に1回だけ)
        For yIdx = 1 To xReqDateNum(xIdx)
        
            ''締時間以外のとき
           if Clng(xReqQKubun(xIdx)) <> 9 then
        
	            Set xParameterList = New ParameterList
            	
	            xSql = ""
	            xSql = xSql & " DELETE FROM M_仕入先ｶﾚﾝﾀﾞ"
                xSql = xSql & " WHERE 仕入先CD = ?"
                xSql = xSql & " AND 企業CD = ? "
                xSql = xSql & " AND 配送パターンCD = ? "
                xSql = xSql & " AND 日付 = ? "
                xSql = xSql & " AND 営業所CD = ? "
                xSql = xSql & " AND 店舗CD = ? "

                '仕入先CD
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
                '企業CD
                Call xParameterList.AddNumeric(Clng(xReqKigyoCD(xIdx)), 8, 0)
                '配送ﾊﾟﾀｰﾝCD
                Call xParameterList.AddNumeric(Clng(xReqHaisoCD), 8, 0)
                '日付
	            Call xParameterList.AddVarchar(Cstr(xstrNohinBi), 10)
                '営業所CD
                if Clng(xReqTenpoCD(xIdx)) <> 0 then
                    Call xParameterList.AddNumeric(0, 8, 0) ''店舗CDがある際には営業所CD=0
                else
                    Call xParameterList.AddNumeric(Clng(xReqEigyoshoCD(xIdx)), 8, 0)
                end if
                '店舗CD
                Call xParameterList.AddNumeric(Clng(xReqTenpoCD(xIdx)), 8, 0)    
                
                'DELETE実行
                If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afUpdateKensakuData(meisai_ajax_kensaku_crud.asp)", apstrLogName, apblnConst_DebugMode) Then
    	            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
                    Set xParameterList = Nothing
                    objConn.RollbackTrans           'ロールバック
                    apintResult = P_CON_MEISAI_KENSAKU_ERROR
                    Exit Function
                Else
	                call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
                End If
                
                Set xParameterList = Nothing
            
            End if
            
            ''1日後
            xstrNohinBi = DateAdd("d", 1, xstrNohinBi)
        
        Next
        
        '締時間更新 Or 更新時に追加配送(締時間有) Or 締時間画面での削除(12)
        if Clng(xReqQKubun(xIdx)) = 9 Or Clng(xReqQKubun(xIdx)) = 12 Or ( Clng(xReqQKubun(xIdx)) = 1 And xReqShimetime(xIdx) <> "99:99") then
        
            Set xParameterList = New ParameterList
        	
	        xSql = ""
	        xSql = xSql & " DELETE FROM M_発注締時間"
            xSql = xSql & " WHERE 仕入先CD = ?"
            xSql = xSql & " AND 企業CD = ? "
            xSql = xSql & " AND 配送パターンCD = ? "
            xSql = xSql & " AND 発注日 = ? "
            xSql = xSql & " AND 営業所CD = ? "
            xSql = xSql & " AND 店舗CD = ? "
            xSql = xSql & " AND 発注曜日 = 0 "
            '仕入先CD
            Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
            '企業CD
            Call xParameterList.AddNumeric(Clng(xReqKigyoCD(xIdx)), 8, 0)
            '配送ﾊﾟﾀｰﾝCD
            Call xParameterList.AddNumeric(Clng(xReqHaisoCD), 8, 0)
            
            '発注日
            if Clng(xReqQKubun(xIdx)) = 1 then
                    
                if cstr(xReqJuchuDate(xIdx)) = "9999/99/99" then
                    Call xParameterList.AddVarchar("", 10)
                else
                    Call xParameterList.AddVarchar(xReqJuchuDate(xIdx), 10)
                end if
            ''締時間表示では発注日はxReqNohinBiに格納されている
            elseif Clng(xReqQKubun(xIdx)) = 9 Or Clng(xReqQKubun(xIdx)) = 12 then
    	            Call xParameterList.AddVarchar(xReqNohinBi, 10)
    	    end if
    	    
            '営業所CD
            if Clng(xReqTenpoCD(xIdx)) <> 0 then
                Call xParameterList.AddNumeric(0, 8, 0) ''店舗CDがある際には営業所CD=0
            else
                Call xParameterList.AddNumeric(Clng(xReqEigyoshoCD(xIdx)), 8, 0)
            end if

            '店舗CD
            Call xParameterList.AddNumeric(Clng(xReqTenpoCD(xIdx)), 8, 0) 
            
            'DELETE実行
            If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afUpdateKensakuData(meisai_ajax_kensaku_crud.asp)", apstrLogName, apblnConst_DebugMode) Then
    	        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
                Set xParameterList = Nothing
                objConn.RollbackTrans           'ロールバック
                apintResult = P_CON_MEISAI_KENSAKU_ERROR
                Exit Function
            Else
	            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
            End If
            
            Set xParameterList = Nothing
            
        end if
        
        
    
    Next
    
    
    For xIdx=0 To UBound(xReqEigyoshoCD, 1): Do
    
        ''納品日(Date型)を初期化
        xstrNohinBi     = DateAdd("d", 0, xReqNohinBi)  ''Date型へ変換
        
        ''####################################################################
        '' INSERT処理
        ''####################################################################
        
        'Flagが2のときINSERTしない
        
        ''締時間のとき
        If Clng(xReqDataSendFlag(xIdx)) = 2 And Clng(xReqQKubun(xIdx)) = 9 Then Exit Do
        
        ''休日のとき
        If Clng(xReqDataSendFlag(xIdx)) = 2 And Clng(xReqQKubun(xIdx)) = 0 Then Exit Do
        
        ''休日区分
        if Clng(xReqQKubun(xIdx)) <> 5 then
        
            '締時間
            if Clng(xReqQKubun(xIdx)) <> 0 And xReqShimetime(xIdx) <> "99:99" then
        
                Set xParameterList = New ParameterList
	            xSql = ""
	            xSql = xSql & " INSERT INTO M_発注締時間( "
	            xSql = xSql & " 仕入先CD,営業所CD,店舗CD,発注曜日,"
	            xSql = xSql & " 発注締時間,企業CD,配送ﾊﾟﾀｰﾝCD,発注日,"
	            xSql = xSql & " 当日納品区分,ﾕｰｻﾞID,更新日付"
	            xSql = xSql & " ) VALUES ( "
	            xSql = xSql & " ?,"
	            '仕入先CD
                Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
	            xSql = xSql & " ?,"
	            '営業所CD
	            if Clng(xReqTenpoCD(xIdx)) <> 0 then
                    Call xParameterList.AddNumeric(0, 8, 0) ''店舗CDがある際には営業所CD=0
                else
                    Call xParameterList.AddNumeric(Clng(xReqEigyoshoCD(xIdx)), 8, 0)
                end if
	            xSql = xSql & " ?,"
	            '店舗CD
                Call xParameterList.AddNumeric(Clng(xReqTenpoCD(xIdx)), 8, 0)    
	            xSql = xSql & " 0,"'発注曜日
    	        
	            xSql = xSql & " ?,"
	            '発注締時間
	            Call xParameterList.AddVarchar(xReqShimetime(xIdx), 5)  
	            xSql = xSql & " ?,"
	            '企業CD
                Call xParameterList.AddNumeric(Clng(xReqKigyoCD(xIdx)), 8, 0)
	            xSql = xSql & " ?,"
	            '配送ﾊﾟﾀｰﾝCD
                Call xParameterList.AddNumeric(Clng(xReqHaisoCD), 8, 0)
	            xSql = xSql & " ?,"
	            
	            
	            '発注日
                if Clng(xReqQKubun(xIdx)) = 1 then
                        
                    if cstr(xReqJuchuDate(xIdx)) = "9999/99/99" then
                        Call xParameterList.AddVarchar("", 10)
                    else
                        Call xParameterList.AddVarchar(xReqJuchuDate(xIdx), 10)
                    end if
                ''締時間表示では発注日はxReqNohinBiに格納されている
                elseif Clng(xReqQKubun(xIdx)) = 9 then
    	                Call xParameterList.AddVarchar(xReqNohinBi, 10)
    	        end if
	           
	            xSql = xSql & " 0,"'当日納品区分

	            xSql = xSql & " ?,"
	            'ﾕｰｻﾞID
	            Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
	            xSql = xSql & " ?) "
	            '更新日時
	            Call xParameterList.AddVarchar(apstrSysDateTime, 19)	            '更新日付…Varchar(19)
        	    
                'INSERT実行
                If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afUpdateKensakuData(meisai_ajax_kensaku_crud.asp)", apstrLogName, apblnConst_DebugMode) Then
    	            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
                    Set xParameterList = Nothing
                    objConn.RollbackTrans           'ロールバック
                    apintResult = P_CON_MEISAI_KENSAKU_ERROR
                    Exit Function
                Else
	                call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
                End If
                
                Set xParameterList = Nothing
                
            end if  '締時間--END
            
            ''Flag=2のとき
            If Clng(xReqDataSendFlag(xIdx)) = 2 Then Exit Do
        
            '休日・追加配送
            if Clng(xReqQKubun(xIdx)) = 0 Or Clng(xReqQKubun(xIdx)) = 1 then
                
                ''休日日数分ループ(追加配送は常に1回だけ)
                For yIdx = 1 To xReqDateNum(xIdx)
            
    	            Set xParameterList = New ParameterList
	                xSql = ""
	                xSql = xSql & " INSERT INTO M_仕入先ｶﾚﾝﾀﾞ( "
	                xSql = xSql & " 仕入先CD,営業所CD,店舗CD,日付,"
	                xSql = xSql & " 休日区分,企業CD,配送ﾊﾟﾀｰﾝCD,発注日,"
	                xSql = xSql & " 納品日,ﾕｰｻﾞID,更新日付"
	                xSql = xSql & " ) VALUES ( "
	                xSql = xSql & " ?,"
	                '仕入先CD
                    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
	                xSql = xSql & " ?,"
	                '営業所CD
	                if Clng(xReqTenpoCD(xIdx)) <> 0 then
                        Call xParameterList.AddNumeric(0, 8, 0) ''店舗CDがある際には営業所CD=0
                    else
                        Call xParameterList.AddNumeric(Clng(xReqEigyoshoCD(xIdx)), 8, 0)
                    end if
	                xSql = xSql & " ?,"
	                '店舗CD
                    Call xParameterList.AddNumeric(Clng(xReqTenpoCD(xIdx)), 8, 0)    
	                xSql = xSql & " ?,"
	                '日付
	                Call xParameterList.AddVarchar(Cstr(xstrNohinBi), 10)
	                xSql = xSql & " ?,"
	                '休日区分
	                Call xParameterList.AddNumeric(Clng(xReqQKubun(xIdx)), 1, 0)    
	                xSql = xSql & " ?,"
	                '企業CD
                    Call xParameterList.AddNumeric(Clng(xReqKigyoCD(xIdx)), 8, 0)
	                xSql = xSql & " ?,"
	                '配送ﾊﾟﾀｰﾝCD
                    Call xParameterList.AddNumeric(Clng(xReqHaisoCD), 8, 0)
	                xSql = xSql & " ?,"
	                '発注日
	                if xReqJuchuDate(xIdx) = "9999/99/99" then
                        Call xParameterList.AddVarchar("", 10)
                    else
                        Call xParameterList.AddVarchar(xReqJuchuDate(xIdx), 10)
                    end if
	                xSql = xSql & " ?,"
	                '納品日
	                if Clng(xReqQKubun(xIdx)) = 1 then
	                    Call xParameterList.AddVarchar(Cstr(xstrNohinBi), 10)
	                else
	                    Call xParameterList.AddVarchar("", 10)
	                end if
	                xSql = xSql & " ?,"
	                'ﾕｰｻﾞID
	                Call xParameterList.AddVarchar(apstrLogonUserId, 8)	            'ユーザID…Varchar(8)
	                xSql = xSql & " ?) "
	                '更新日時
	                Call xParameterList.AddVarchar(apstrSysDateTime, 19)	            '更新日付…Varchar(19)
            	    

                    'INSERT実行
                    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afUpdateKensakuData(meisai_ajax_kensaku_crud.asp)", apstrLogName, apblnConst_DebugMode) Then
    	                call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
                        Set xParameterList = Nothing
                        objConn.RollbackTrans           'ロールバック
                        apintResult = P_CON_MEISAI_KENSAKU_ERROR
                        Exit Function
                    Else
	                    call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
                    End If
                    
                    Set xParameterList = Nothing
                    
                    ''1日後
                    xstrNohinBi = DateAdd("d", 1, xstrNohinBi)
                
                Next
            
            end if  '休日・追加配送--END
        
        
            
            
        end if  '休日区分--END
        
    Loop Until 1: Next
    
    objConn.CommitTrans             'コミット
    
    afUpdateKensakuData = True

End Function


'************************************************************************
'*  関数名      : afExistShimeTimeCheck
'*  機能概要    : 締時間基本設定が24:00～28:00のデータ存在チェック処理
'*	引数        : 無し
'*	備考        : 1:存在する、0:存在しない
'*  更新履歴    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 新規作成 by 村山
'************************************************************************

Function afExistShimeTime()

    Dim i

    Dim isExistData
    isExistData = 0

    For i = 0 To UBound(xReqRefEigyoshoCD)
        isExistData = asExistShimeTimeCheck(xReqRefEigyoshoCD(i), xReqRefKigyoCD(i), xReqRefTenpoCD(i), xReqNohinbiYoubi)

        If isExistData = "1" Then
            Exit For
        End If
    Next

    afExistShimeTime = isExistData

End Function

'************************************************************************
'*  関数名      : asExistShimeTimeCheck
'*  機能概要    : 締時間基本設定が24:00～28:00のデータ存在チェック処理のSQL実行部分
'*  引数        : ByVal vReqRefEigyoshoCD     : 画面の締時間のセレクトが空白となっている場合の営業所CD
'*              : ByVal vReqRefKigyoCD        : 画面の締時間のセレクトが空白となっている場合の企業CD
'*              : ByVal vReqRefTenpoCD        : 画面の締時間のセレクトが空白となっている場合の店舗CD
'*              : ByVal vReqNohinbiYoubi　　　: 納品日の曜日
'*	備考        : 1:存在する、0:存在しない
'*  更新履歴    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 新規作成 by 村山
'************************************************************************

Function asExistShimeTimeCheck(vReqRefEigyoshoCD, vReqRefKigyoCD, vReqRefTenpoCD, vReqNohinbiYoubi)

    Dim xSql
    Dim xParameterList
    Dim xResultCode

    Set xParameterList = New ParameterList

    asExistShimeTimeCheck = 0

    xSql = ""

    xSql = xSql & " SELECT "
    xSql = xSql & "     [締時間] "
    xSql = xSql & " FROM "
    xSql = xSql & "     ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             CASE "
    xSql = xSql & "                 WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "                     THEN [店舗設定].[締時間] "
    xSql = xSql & "                 ELSE CASE "
    xSql = xSql & "                     WHEN [営業所設定].[企業CD] IS NOT NULL "
    xSql = xSql & "                         THEN [営業所設定].[締時間] "
    xSql = xSql & "                     ELSE [企業設定].[締時間] "
    xSql = xSql & "                     END "
    xSql = xSql & "                 END AS [締時間] "
    xSql = xSql & "         FROM "
    xSql = xSql & "             [M_仕入先] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     MAX(CASE WHEN [発注曜日] = "
    xSql = xSql &                       vReqNohinbiYoubi
    xSql = xSql & "                     THEN [発注締時間] END) AS 締時間 "
    xSql = xSql & "                     , [仕入先CD] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "                     AND [企業CD] = ? "
    Call xParameterList.AddNumeric(vReqRefKigyoCD, 8, 0)	        '企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [営業所CD] = 0 "
    xSql = xSql & "                     AND [店舗CD] = 0 "
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "                     AND [発注日] = '9999/99/99' "
    xSql = xSql & "                     AND [当日納品区分] = 0 "
    xSql = xSql & "                 GROUP BY "
    xSql = xSql & "                     [仕入先CD] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "             ) AS [企業設定] "
    xSql = xSql & "                 ON [M_仕入先].[仕入先CD] = [企業設定].[仕入先CD] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     MAX(CASE WHEN [発注曜日] = "
    xSql = xSql &                       vReqNohinbiYoubi
    xSql = xSql & "                     THEN [発注締時間] END) AS 締時間 "
    xSql = xSql & "                     , [M_発注締時間].[仕入先CD] "
    xSql = xSql & "                     , [M_発注締時間].[企業CD] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "                     INNER JOIN [M_仕入先営業所設定] "
    xSql = xSql & "                         ON [M_仕入先営業所設定].[企業CD] = [M_発注締時間].[企業CD] "
    xSql = xSql & "                         AND [M_仕入先営業所設定].[仕入先CD] = [M_発注締時間].[仕入先CD] "
    xSql = xSql & "                         AND [M_仕入先営業所設定].[営業所CD] = [M_発注締時間].[営業所CD] "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [M_発注締時間].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "                     AND [M_発注締時間].[企業CD] = ? "
    Call xParameterList.AddNumeric(vReqRefKigyoCD, 8, 0)	        '企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [M_仕入先営業所設定].[店舗CD] = ? "
    Call xParameterList.AddNumeric(vReqRefTenpoCD, 8, 0)	        '店舗CD:Numeric(8, 0)
    xSql = xSql & "                     AND [M_発注締時間].[営業所CD] <> 0 "
    xSql = xSql & "                     AND [M_発注締時間].[店舗CD] = 0 "
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "                     AND [発注日] = '9999/99/99' "
    xSql = xSql & "                     AND [当日納品区分] = 0 "
    xSql = xSql & "                 GROUP BY "
    xSql = xSql & "                     [M_発注締時間].[仕入先CD] "
    xSql = xSql & "                     , [M_仕入先営業所設定].[仕入先CD] "
    xSql = xSql & "                     , [M_発注締時間].[企業CD] "
    xSql = xSql & "             ) AS [営業所設定] "
    xSql = xSql & "                 ON [M_仕入先].[仕入先CD] = [営業所設定].[仕入先CD] "
    xSql = xSql & "             LEFT JOIN ( "
    xSql = xSql & "                 SELECT "
    xSql = xSql & "                     MAX(CASE WHEN [発注曜日] = "
    xSql = xSql &                       vReqNohinbiYoubi
    xSql = xSql & "                     THEN [発注締時間] END) AS 締時間 "
    xSql = xSql & "                     , [仕入先CD] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "                 FROM "
    xSql = xSql & "                     [M_発注締時間] WITH (NOLOCK) "
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "                     AND [企業CD] = ? "
    Call xParameterList.AddNumeric(vReqRefKigyoCD, 8, 0)	        '企業CD:Numeric(8, 0)
    xSql = xSql & "                     AND [営業所CD] = 0 "
    xSql = xSql & "                     AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(vReqRefTenpoCD, 8, 0)	        '店舗CD:Numeric(8, 0)
    xSql = xSql & "                     AND [配送ﾊﾟﾀｰﾝCD] = 0 "
    xSql = xSql & "                     AND [発注日] = '9999/99/99' "
    xSql = xSql & "                     AND [当日納品区分] = 0 "
    xSql = xSql & "                 GROUP BY "
    xSql = xSql & "                     [仕入先CD] "
    xSql = xSql & "                     , [企業CD] "
    xSql = xSql & "             ) AS [店舗設定] "
    xSql = xSql & "                 ON [M_仕入先].[仕入先CD] = [店舗設定].[仕入先CD] "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             [M_仕入先].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "     ) AS 締時間設定 "
    xSql = xSql & " WHERE "
    xSql = xSql & "     [締時間] BETWEEN '00:00' AND '04:00' "

    xResultCode = cfIsExistData_CPT(xSql,xParameterList,"afExistShimeTimeCheck(meisai_ajax_kensaku_crud.asp)",apstrLogName,apblnConst_DebugMode)

    Select Case xResultCode
    Case SQL_SUCCESS
        asExistShimeTimeCheck = 1
    Case SQL_DATA_NONE
        asExistShimeTimeCheck = 0
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing 
    
End Function
%>
