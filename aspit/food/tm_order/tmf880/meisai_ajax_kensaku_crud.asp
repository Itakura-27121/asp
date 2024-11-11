<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 13.12.18 meisai_ajax_kensaku_crud.asp -->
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
'*              : Rev 23.5.11 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'*              : Rev 24.8.28 V2A9-1113 配送・締時間設定(臨時）更新時のエラー対応 (help-12231) by 川村
'************************************************************************
	'■変数宣言
	Dim xintList				'選択データの値（企業CD）
	Dim xstrListName			'選択データのテキスト（企業名称）
	Dim xstrTest				'テスト入力文字列
	Dim xintKensaku				'検索処理結果
	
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
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	Dim apYear	'年
    Dim apMonth	'月
    Dim apDay	'日
 
    Dim apListTblCnt                    'ワークテーブルの該当レコード数
    Dim apListTblHaisoShimejikan()      'ワークテーブルのデータ格納用配列
    Dim xstrErrorTenpoName              'アラート作成用店舗名称
    Dim xNohinbiAdd1Day                 'アラート作成用納品日

    apListTblCnt = 0
    xstrErrorTenpoName = ""
	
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
    
    apstrSysDateTime = cfSetDatetime()
    apstrSysDate     = Format(apstrSysDateTime, "YYYY/MM/DD")
    
    apintResult = "" ''初期値(SUCCESS---case else)
    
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
	If afUpdateKensakuData = False Then

	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
    
	Select Case apintResult
	
	Case P_CON_MEISAI_KENSAKU_ERROR
	    'エラー発生
		Call asCreateHtml_CreateMessageHtml("処理がタイムアウトになりました。時間をおいて再度実行してください。")
    Case P_CON_LAYER_NG_DATA_ROLLBACK
        'アラート用のデータ作成
        Call asCreateHtml_CreateAlertMessageHtml(xstrErrorTenpoName, xNohinbiAdd1Day)
	Case Else
		'処理完了
	    Call asCreateHtml_CreateMessageHtml("更新が終了しました")
	End Select


'************************************************************************
'*	関数名      : afUpdateKensakuData
'*	機能概要    : 更新処理
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'*              : Rev 23.5.11  V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'*              : Rev 24.8.28  V2A9-1113 配送・締時間設定(臨時）更新時のエラー対応 (help-12231) by 川村
'************************************************************************

Function afUpdateKensakuData()

    Dim xSql
    Dim xParameterList
    Dim xRecCnt
    Dim xIdx
    Dim yIdx

    afUpdateKensakuData = False    '初期値でFalse

    If UBound(xReqEigyoshoCD) - LBound(xReqEigyoshoCD) < 0 Then
        '更新対象が無いので更新処理はしない。
        afUpdateKensakuData = True
        Exit Function
    End If
    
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

    'ストアドプロシージャ[PM_WM_配送締時間設定_仕入先作成]の実行
    If Not afExecuteProcedure_ShimeTime_Setting() Then
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_MEISAI_KENSAKU_ERROR
        Exit Function
    End If
    
    'ﾘｰﾄﾞﾀｲﾑと発注締時間の組み合わせを取得
    If Not afCheckHaisoShimejikanSQL() Then
        objConn.RollbackTrans           'ロールバック
        apintResult = P_CON_LAYER_NG_DATA_ROLLBACK
    Else
        objConn.CommitTrans             'コミット
    End If

    'ワークデータの削除
    If Not afDeleteWorkDataSQL() Then
        Exit Function
    End If
    
    afUpdateKensakuData = True

End Function

Function afExecuteProcedure_ShimeTime_Setting()
'************************************************************************
'*  関数名      : Function afExecuteProcedure_ShimeTime_Setting
'*  機能概要    : ストアドプロシージャ「PM_WM_配送締時間設定_仕入先作成」の実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'*              : Rev 24.8.28 V2A9-1113 配送・締時間設定(臨時）更新時のエラー対応 (help-12231) by 川村
'************************************************************************
    Dim xCommand
    Dim xIdx

    Dim xIsAllKigyo
    Dim xIsAllEigyosho
    Dim xIsAllTenpo

    Dim xKigyoCodes
    Dim xEigyoshoCodes
    Dim xTenpoCodes

    afExecuteProcedure_ShimeTime_Setting = False
    
    '0（全企業、全営業所、全店舗）を含むかどうか
    xIsAllKigyo = False
    xIsAllEigyosho = False
    xIsAllTenpo = False
    
    For xIdx = LBound(xReqKigyoCD) To Ubound(xReqKigyoCD)
        If xReqKigyoCD(xIdx) = "0" Then
            xIsAllKigyo = True
            Exit For
        End If
    Next
    
    For xIdx = LBound(xReqEigyoshoCD) To Ubound(xReqEigyoshoCD)
        If xReqEigyoshoCD(xIdx) = "0" Then
            xIsAllEigyosho = True
            Exit For
        End If
    Next

    For xIdx = LBound(xReqTenpoCD) To Ubound(xReqTenpoCD)
        If xReqTenpoCD(xIdx) = "0" Then
            xIsAllTenpo = True
            Exit For
        End If
    Next

    'カンマ区切りに編集
    xKigyoCodes = Join(xReqKigyoCD, ",")
    xEigyoshoCodes = Join(xReqEigyoshoCD, ",")
    xTenpoCodes = Join(xReqTenpoCD, ",")

On Error Resume Next

	Set xCommand = Server.CreateObject ("ADODB.Command")
	
	With xCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定
		.CommandText = "PM_WM_配送締時間設定_仕入先作成"
		
		'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("varCreateDateTime", 200, 1, 26, apstrSysDateTime)	'作成日時
        .Parameters.Append .CreateParameter("varAspitID", 200, 1, 60, SESSION("AspitID"))	    'AspitID
        .Parameters.Append .CreateParameter("numShiiresakiCode",3,1,,aplngLogonShiiresakiCd)    '仕入先CD
        '企業CD
        If xIsAllKigyo Then
            '全企業を含む場合、空文字
            .Parameters.Append .CreateParameter("varKigyoCodes", 200, 1, 1, "")
        Else
            .Parameters.Append .CreateParameter("varKigyoCodes", 200, 1, Len(xKigyoCodes), xKigyoCodes)
        End If
        '営業所CD
        If xIsAllEigyosho Then
            '全営業所を含む場合、空文字
            .Parameters.Append .CreateParameter("varEigyoshoCodes", 200, 1, 1, "")
        Else
            .Parameters.Append .CreateParameter("varEigyoshoCodes", 200, 1, Len(xEigyoshoCodes), xEigyoshoCodes)
        End If
        '店舗CD 
        If xIsAllTenpo Then
            '全店舗を含む場合、空文字
            .Parameters.Append .CreateParameter("varTenpoCodes", 200, 1, 1, "")
        Else
            .Parameters.Append .CreateParameter("varTenpoCodes", 200, 1, Len(xTenpoCodes), xTenpoCodes)
        End If
        .Parameters.Append .CreateParameter("numHaisouPatternCode",3,1,,xReqHaisoCD)        '配送パターンCD
		'実行
		.Execute

	End With

    If Err.number <> 0 Then
        Call csOutputLogTxt(Err.number, "afExecuteProcedure_ShimeTime_Setting(meisai_ajax_kensaku_crud.asp):" & err.Description, "Error", apstrLogName)
        Exit Function
    End If
	
	Set xCommand = Nothing
	
	afExecuteProcedure_ShimeTime_Setting = True
	
End Function

Function afCheckHaisoShimejikanSQL()
'************************************************************************
'*	関数名		: Function afCheckHaisoShimejikanSQL()
'*	機能概要	: ﾘｰﾄﾞﾀｲﾑ = 0 かつ 発注締時間が24:00～28:00のデータをチェックする
'*  引数        : 無し
'*  戻り値      : True:不正データ存在無し、False:異常時または不正データ存在有り
'*  備考        : 無し
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
	Dim xSql
    Dim xIdx
	Dim xParameterList

	afCheckHaisoShimejikanSQL = False

	Set xParameterList = New ParameterList
	
	xSql = xSql & " SELECT "
    xSql = xSql & " [M_店舗].[店舗名称] "
    xSql = xSql & " , FORMAT( "
    xSql = xSql & "     DATEADD(DAY, 1, [WM_配送締時間設定_仕入先].[納品日]) "
    xSql = xSql & "     , 'yyyy年M月d日' "
    xSql = xSql & " ) AS [納品日の翌日] "
    xSql = xSql & " FROM "
    xSql = xSql & "     [WM_配送締時間設定_仕入先] WITH (NOLOCK) "
    xSql = xSql & "     LEFT JOIN [M_店舗] WITH (NOLOCK) "
    xSql = xSql & "         ON [WM_配送締時間設定_仕入先].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "         AND [WM_配送締時間設定_仕入先].[店舗CD] = [M_店舗].[店舗CD] "
	xSql = xSql & " WHERE "
	xSql = xSql & "     [AspitID] = ? "
	xSql = xSql & "     AND [作成日時] = ? "
    xSql = xSql & "     AND [リードタイム] = 0 "
    xSql = xSql & "     AND [発注締時間] BETWEEN '00:00' AND '04:00' "
    xSql = xSql & "     AND [納品日] <> '9999/99/99' "

    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)	        'AspitID …Varchar(60)
    Call xParameterList.AddVarchar(apstrSysDateTime, 26)	        '作成日時…Varchar(26)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblCnt, apListTblHaisoShimejikan, "afCheckHaisoShimejikanSQL(meisai_ajax_kensaku_crud.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    	apintResult = P_CON_LAYER_DELETE_ERROR
        Exit Function
    Case SQL_DATA_NONE
    Case Else
	    'SQL_SUCCESS
        '不正なデータが存在する場合ロールバック処理へ
        asCreateAlertData()
        Exit Function
    End Select
        
	Set xParameterList = Nothing

    afCheckHaisoShimejikanSQL	= True

End Function

Sub asCreateAlertData()
'************************************************************************
'*	関数名		: Function asCreateAlertData()
'*	機能概要	: アラート文言用の店舗名称と日付を作成する
'*  引数        : 無し
'*  備考        : ﾘｰﾄﾞﾀｲﾑと締時間の不正な組み合わせがある場合のみ使用する
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
    Dim xIdx

    For xIdx = 0 to apListTblCnt - 1
        If xstrErrorTenpoName <> "" Then
            xstrErrorTenpoName = xstrErrorTenpoName & ","
        End If
        xstrErrorTenpoName = xstrErrorTenpoName & apListTblHaisoShimejikan(0, xIdx)
    Next

    '該当納品日の翌日の日付をセット
    xNohinbiAdd1Day = apListTblHaisoShimejikan(1, 0)

End Sub

Function afDeleteWorkDataSQL()
'************************************************************************
'*	関数名		: Function afDeleteWorkDataSQL()
'*	機能概要	: [WM_配送締時間設定_仕入先]のレコード削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xRecCnt

	afDeleteWorkDataSQL = False

	Set xParameterList = New ParameterList

	xSql = ""	
    xSql = xSql & " DELETE FROM [WM_配送締時間設定_仕入先] "
    xSql = xSql & " WHERE "
	xSql = xSql & "     [AspitID] = ? "
	xSql = xSql & "     AND [作成日時] = ? "

    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)	        'AspitID …Varchar(60)
    Call xParameterList.AddVarchar(apstrSysDateTime, 26)	            '作成日時…Varchar(26)

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afDeleteWorkDataSQL(meisai_ajax_kensaku_crud.asp)", apstrLogName, apblnConst_DebugMode) Then
    	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
        Set xParameterList = Nothing
        apintResult = P_CON_LAYER_DELETE_ERROR
        Exit Function
    Else
        call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRecCnt)
    End If

    afDeleteWorkDataSQL = True

End Function

%>
