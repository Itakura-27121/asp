<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_ForAjax.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_order.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf170/const.asp"-->
<!--#INCLUDE FILE="../thf170/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../thf170/meisai_js.asp"-->
<!--#INCLUDE FILE="../thf170/UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 21.8.16  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
	
	Dim aparrHatchuHyojiKomoku()                                '明細表示項目ﾃﾞｰﾀ
    Dim apstrSysDateTime                                        'ワーク作成日時
    Dim aparrMeisaiData()                                       '明細データ
    Dim apProcessingResult	                                    '処理結果(P_CON_AJAX_RESULT_～～が格納される)
	
    Dim apTekiyo_DisplayFlag                                    '摘要表示フラグ(True：表示、False：非表示)
    Dim apShokuNoAnshin_DisplayFlag                             '食の安心情報表示フラグ(True：表示、False：非表示)
    Dim apUpdateResultCount                                     '更新結果件数
    Dim apShimeJikiKubun                                        'M_発注ｺﾝﾄﾛｰﾙ.発注入力ﾃﾞｰﾀの締時機(0:先付発注の入力ﾃﾞｰﾀは、納品日を考慮した締時間のタイミングで締める、1:納品日に関係無く、締時間のタイミングで締める)
    
    Dim objBASP
    Set objBASP = Server.CreateObject("BASP21")

    '【更新チェックエラー配列】エラー情報発生時に配列にする(宣言時は配列ではない)
    Dim apGetShimeTime_Error                                    '締時間無し配列
    Dim apCheckShimeTimeOver_Error                              '締時間跨ぎチェックエラー配列
    Dim apCheckShimeZumi_Error                                  '締済みチェックエラー配列
    Dim apCheckUpdateAnotherUser_Error                          '他ユーザ更新チェックエラー配列
    Dim apUpdateHacchuF_Error                                   'H_発注Fへの登録更新処理エラー配列
    
    '【発注関連共通関数用】
    Dim apObjVbs_Order
    Set apObjVbs_Order = New vbs_order
    Call apObjVbs_Order.SetRequiredItem(Request("strLogName"),apblnConst_DebugMode)
    
    
    '--------------------------------------------------------
    Dim apintTenpoCD                                       '店舗CD
    Dim apstrHacchuSoteibi                                 '発注想定日
    Dim aplngAllKensu                                      '総件数
	'【本部ログイン時、店舗CD検索用】
	Dim apstrKitenDay

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apintTenpoCD				= apRequestDataMap.GetInt("idTenpoSelector", 0)
	apintFcMode					= apRequestDataMap.GetInt("idSelect_Common_Mode", 0)
	apstrKitenDay				= apRequestDataMap.GetInt("idSelect_Common_KitenDay", 0)
	aplngAllKensu				= apRequestDataMap.GetLng("lngRecordCnt", 0)
	apProcessingResult = G_CON_RESULT_CODE_SUCCESSFUL
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	apProcessingResult = G_CON_RESULT_CODE_SUCCESSFUL
	
	'店舗Indexから店舗CD取得
	apintTenpoCD = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apintTenpoCD, apblnConst_DebugMode)
	
	Call afUpdate()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apProcessingResult = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateJSON_MeisaiUpdate()
	Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End If

'************************************************************************
'*  関数名      : afUpdate
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afUpdate()
    Dim xReturnValue          'SQL実行結果戻り値
    Dim xUpdateTargetData()   '更新対象データﾃｰﾌﾞﾙ
    Dim xIdx
    Dim xUpdateDateTime

    afUpdate = False

    'アクションログ出力(更新開始)
    Call asPutUserActionLog_Update_Start()
        
    '日付跨ぎチェック
    If Not apObjVbs_Order.cfCheckDateOver(Request("hidCreateDateTime")) Then
        apProcessingResult = P_CON_AJAX_RESULT_UPDATE_DATE_PAST
        Exit Function
    End If

    '更新対象データ取得
    If Not afGetUpdateTargetData(xReturnValue _
                                ,xUpdateTargetData _
                                ,Request("hidCreateDateTime") _
                                ,apintTenpoCD _
                                ,Request("intBumonCD")) Then
        apProcessingResult = P_CON_AJAX_RESULT_ERROR
        Exit Function
    Else
        If xReturnValue = SQL_DATA_NONE Then
            '更新対象データが無い場合は、処理を抜ける
            apProcessingResult = P_CON_AJAX_RESULT_UPDATE_NODATA
            Exit Function
        End If
    End If
	
	'発注入力ﾃﾞｰﾀの締時機を取得
    If Not afGetM_HatchuControl() Then
        apProcessingResult = P_CON_AJAX_RESULT_ERROR
        Exit Function
    End If

    Dim xShimeJikan         '締時間
    Dim xRinjiSetteiKubun   '臨時設定区分(ByRefの引数に必要)中身は使用していない
    Dim xCheckOKFlag        'チェックOKフラグ
    Dim xTempUpdateCount    '更新件数
    apUpdateResultCount = 0 '更新結果件数
    For xIdx = 0 To Ubound(xUpdateTargetData,2)
        xShimeJikan  = ""   '初期化
        xCheckOKFlag = True '初期化

        'アクションログ出力(更新処理対象)
        Call asPutUserActionLog_Update_Target(xUpdateTargetData(1,xIdx),xUpdateTargetData(2,xIdx),xUpdateTargetData(4,xIdx),xUpdateTargetData(5,xIdx))

        '更新日付をセットする
        xUpdateDateTime = cfSetDatetime()

        '発注締時間を取得する
        If CLng(xUpdateTargetData(1,xIdx)) <> 0 And CLng(xUpdateTargetData(2,xIdx)) = 0 Then
            '仕入先配送パターンの場合(仕入先CD <> 0 AND 配送部門CD = 0)
            xShimeJikan = apObjVbs_Order.cfGetShiireShimeTime(Session("Wk_ComCd") _
                                                             ,apintTenpoCD _
                                                             ,xUpdateTargetData(1,xIdx) _
                                                             ,xUpdateTargetData(3,xIdx) _
                                                             ,xUpdateTargetData(4,xIdx) _
                                                             ,Request("idSelect_Common_KitenDay") _
                                                             ,xRinjiSetteiKubun)
            Select Case xShimeJikan
            Case SQL_NG
                apProcessingResult = P_CON_AJAX_RESULT_ERROR
                Exit Function
            Case ""
                'エラー配列に情報をセットし、次のループ処理へ
                Call asSetErrorInformation(apGetShimeTime_Error _
                                          ,xUpdateTargetData(6,xIdx) _
                                          ,xUpdateTargetData(7,xIdx) _
                                          ,xUpdateTargetData(5,xIdx) _
                                          ,"設定無し" _
                                          ,xUpdateTargetData(0,xIdx))
                xCheckOKFlag = False
            End Select
        Else
            '配送部門の場合
            xShimeJikan = apObjVbs_Order.cfGetHaisoShimeTime(Session("Wk_ComCd") _
                                              ,apintTenpoCD _
                                              ,xUpdateTargetData(2,xIdx) _
                                              ,xUpdateTargetData(4,xIdx) _
                                              ,Request("idSelect_Common_KitenDay") _
                                              ,xRinjiSetteiKubun)
            Select Case xShimeJikan
            Case SQL_NG
                apProcessingResult = P_CON_AJAX_RESULT_ERROR
                Exit Function
            Case ""
                'エラー配列に情報をセットし、次のループ処理へ
                Call asSetErrorInformation(apGetShimeTime_Error _
                                            ,xUpdateTargetData(6,xIdx) _
                                            ,xUpdateTargetData(7,xIdx) _
                                            ,xUpdateTargetData(5,xIdx) _
                                            ,"設定無し" _
                                            ,xUpdateTargetData(0,xIdx))
                xCheckOKFlag = False
            End Select
        End If

        '締時間跨ぎチェックを行う
        If xCheckOKFlag Then
            If Not apObjVbs_Order.cfCheckShimeTimeOver(xShimeJikan _
                                                      ,Request("hidCreateDateTime") _
                                                      ,xUpdateDateTime) Then
                'アクションログ出力
                Call asPutUserActionLog_Update_Check("締時間跨ぎチェック","NG")

                'エラー配列に情報をセットし、次のループ処理へ
                Call asSetErrorInformation(apCheckShimeTimeOver_Error _
                                            ,xUpdateTargetData(6,xIdx) _
                                            ,xUpdateTargetData(7,xIdx) _
                                            ,xUpdateTargetData(5,xIdx) _
                                            ,xShimeJikan _
                                            ,xUpdateTargetData(0,xIdx))
                xCheckOKFlag = False
            End If
            'アクションログ出力
            Call asPutUserActionLog_Update_Check("締時間跨ぎチェック","OK")
        End If

        '締済みチェックを行う
       If xCheckOKFlag Then
            Select Case apObjVbs_Order.cfCheckShimeZumi(Request("hidCreateDateTime") _
                                                       ,apintTenpoCD _
                                                       ,Request("intBumonCD") _
                                                       ,0 _
                                                       ,xUpdateTargetData(1,xIdx) _
                                                       ,xUpdateTargetData(2,xIdx) _
                                                       ,xUpdateTargetData(4,xIdx) _
                                                       ,xUpdateTargetData(5,xIdx) _
                                                       ,xUpdateDateTime)
            Case SQL_NG
                apProcessingResult = P_CON_AJAX_RESULT_ERROR
                Call asPutUserActionLog_Update_Check("締済みチェック","NG")
                Exit Function
            Case 1  '締済みデータ有り
               'アクションログ出力
                Call asPutUserActionLog_Update_Check("締済みチェック","NG")

                'エラー配列に情報をセットし、次のループ処理へ
                Call asSetErrorInformation(apCheckShimeZumi_Error _
                                            ,xUpdateTargetData(6,xIdx) _
                                            ,xUpdateTargetData(7,xIdx) _
                                            ,xUpdateTargetData(5,xIdx) _
                                            ,xShimeJikan _
                                            ,xUpdateTargetData(0,xIdx))
                    xCheckOKFlag = False
            End Select
            'アクションログ出力
            Call asPutUserActionLog_Update_Check("締済みチェック","OK")
        End If

        '他ユーザ更新チェックを行う
        If xCheckOKFlag Then
            Select Case apObjVbs_Order.cfCheckUpdateAnotherUser(Request("hidCreateDateTime") _
                                                               ,apintTenpoCD _
                                                               ,Request("intBumonCD") _
                                                               ,0 _
                                                               ,xUpdateTargetData(1,xIdx) _
                                                               ,xUpdateTargetData(2,xIdx) _
                                                               ,xUpdateTargetData(4,xIdx) _
                                                               ,xUpdateTargetData(5,xIdx) _
                                                               ,False)
            Case SQL_NG
                apProcessingResult = P_CON_AJAX_RESULT_ERROR
                Exit Function
            Case 1  '他ユーザ更新有り
                'アクションログ出力
                Call asPutUserActionLog_Update_Check("他ユーザ更新チェック","NG")

                'エラー配列に情報をセットし、次のループ処理へ
                    xCheckOKFlag = False
                    Call asSetErrorInformation(apCheckUpdateAnotherUser_Error _
                                              ,xUpdateTargetData(6,xIdx) _
                                              ,xUpdateTargetData(7,xIdx) _
                                              ,xUpdateTargetData(5,xIdx) _
                                              ,xShimeJikan _
                                              ,xUpdateTargetData(0,xIdx))
            End Select
            'アクションログ出力
            Call asPutUserActionLog_Update_Check("他ユーザ更新チェック","OK")
        End If

        If xCheckOKFlag Then
            'チェックOKの場合、H_発注Fへの登録更新処理を行う。 
            
            'トランザクション開始
	         objConn.BeginTrans
            xTempUpdateCount = apObjVbs_Order.cfUpdateHacchuF(apShimeJikiKubun _
                                                             ,Request("hidCreateDateTime") _
                                                             ,apintTenpoCD _
                                                             ,Request("intBumonCD") _
                                                             ,0 _
                                                             ,xUpdateTargetData(1,xIdx) _
                                                             ,xUpdateTargetData(2,xIdx) _
                                                             ,xUpdateTargetData(4,xIdx) _
                                                             ,xUpdateTargetData(5,xIdx) _
                                                             ,xUpdateDateTime)
            Select Case xTempUpdateCount
            Case SQL_NG     '処理エラー
                'エラー配列に情報をセットし、次のループ処理へ
                    xCheckOKFlag = False
                    'ロールバック
                    objConn.RollbackTrans
                    Call asSetErrorInformation(apUpdateHacchuF_Error _
                                              ,xUpdateTargetData(6,xIdx) _
                                              ,xUpdateTargetData(7,xIdx) _
                                              ,xUpdateTargetData(5,xIdx) _
                                              ,xShimeJikan _
                                              ,xUpdateTargetData(0,xIdx))
            Case 0      '更新対象無し
                 'コミット
	             objConn.CommitTrans
            Case Else   '更新件数
            	'コミット
	            objConn.CommitTrans
	            
                '更新結果件数を加算
                apUpdateResultCount = apUpdateResultCount + xTempUpdateCount
           End Select
        End If
    Next
'
    'アクションログ出力(更新終了)
    Call asPutUserActionLog_Update_End(apUpdateResultCount)

    afUpdate = True
End Function


Function afGetUpdateTargetData(ByRef rReturnValue _
                              ,ByRef rUpdateTargetData() _
                              ,ByVal vCreateDateTime _
                              ,ByVal vTenpoCD _
                              ,ByVal vBumonCD)
'************************************************************************
'*  関数名      : afGetUpdateTargetData
'*  機能概要    : 更新対象データ取得
'*  引数        : rReturnValue      ：SQL実行結果戻り値
'*              : rUpdateTargetData ：更新対象データテーブル
'*              : vCreateDateTime   ：作成日時
'*              : vTenpoCD          ：店舗CD
'*              : vBumonCD          ：部門CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
        
    afGetUpdateTargetData = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      COUNT(*)          AS 件数 "
    xSql = xSql & "    , W.仕入先CD "
    xSql = xSql & "    , W.配送部門CD "
    xSql = xSql & "    , W.営業所CD "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , W.納品日  "
    xSql = xSql & "    , W.仕入先名 "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_発注入力更新2014 AS W  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    W.作成日時 = ? "
    xSql = xSql & "    AND W.AspitID = ? "
    xSql = xSql & "    AND W.企業CD = ? "
    xSql = xSql & "    AND W.店舗CD = ? "
    xSql = xSql & "    AND W.部門CD = ? "
    xSql = xSql & "    AND ((W.更新ﾌﾗｸﾞ = 1) OR (W.摘要更新ﾌﾗｸﾞ = 1 AND W.発注量 > 0)) "
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    W.仕入先CD "
    xSql = xSql & "    , W.配送部門CD "
    xSql = xSql & "    , W.営業所CD "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , W.納品日 "
    xSql = xSql & "    , W.仕入先名 "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    W.仕入先CD "
    xSql = xSql & "    , W.配送部門CD "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , W.納品日 "

    Call xParameterList.AddVarchar(vCreateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD

    rReturnValue = cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, rUpdateTargetData, "afGetUpdateTargetData(meisai_ajax.asp)",Request("strLogName"),apblnConst_DebugMode)
    Select Case rReturnValue
    Case SQL_SUCCESS,SQL_DATA_NONE
        afGetUpdateTargetData = True
    End Select
    Set xParameterList = Nothing
        
End Function


'************************************************************************
'*  関数名      : afGetM_HatchuControl
'*  機能概要    : 発注入力ﾃﾞｰﾀの締時機を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Function afGetM_HatchuControl()
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xTempTable()
	
    afGetM_HatchuControl = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "     M.発注入力ﾃﾞｰﾀの締時機 "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_発注ｺﾝﾄﾛｰﾙ AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD

	Select Case cfMkArraySearchData_Param(xSql, xParameterList,xTempCnt, xTempTable, "afGetM_HatchuControl(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
        apProcessingResult = P_CON_AJAX_RESULT_ERROR
	Case Else
		'SQL_SUCCESS
        apShimeJikiKubun     = Cint(xTempTable(0,0))  '発注入力ﾃﾞｰﾀの締時機
		afGetM_HatchuControl = True
	End Select
	
	Set xParameterList = Nothing
	
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
  Dim xIdx
%>
    <br />
    <div class="BoldRed DispCenter" style="width:100%;" id="idCommonResultMessageBlock" >
        <%If apUpdateResultCount = 0 Then%>
            <%=MSG_INF023%>
        <%Else%>
            <%=apUpdateResultCount%> / <%=aplngAllKensu%> 件 の発注データを確かに更新しました。<br />
            <br />
            <br />
                引続き発注入力する場合、検索条件を指定して、検索実行ボタンを押してください。<br />
                入力済みの食材を確認する場合、発注入力済検索実行ボタンを押してください。
        <%End If%>
    </div>
<%
    '締時間無し
    Call asCreateHtml_ErrorInformation(apGetShimeTime_Error,MSG_ERR049)

    '締時間跨ぎチェックエラー
    Call asCreateHtml_ErrorInformation(apCheckShimeTimeOver_Error,MSG_ERR050)

    '締済みチェックエラー
    Call asCreateHtml_ErrorInformation(apCheckShimeZumi_Error,MSG_ERR051)

    '他ユーザ更新チェックエラー
    Call asCreateHtml_ErrorInformation(apCheckUpdateAnotherUser_Error,MSG_ERR052)

    'H_発注Fへの登録更新処理エラー
    Call asCreateHtml_ErrorInformation(apUpdateHacchuF_Error,MSG_ERR053)

End Sub

'************************************************************************
'*  関数名      : asCreateHtml_ErrorInformation()
'*  機能概要    : エラー情報HTMLを生成する
'*  引数        : vErrorInfomation：エラー情報配列
'*              : vErrorMessage   ：エラーメッセージ
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asCreateHtml_ErrorInformation(ByVal vErrorInfomation(),ByVal vErrorMessage)
    Dim xIdx

    If IsArray(vErrorInfomation) Then%>
        <br />
        <div class="DispCenter" id="idCommonResultErrorMessageBlock">
            <span class="BoldRed"><%=vErrorMessage%></span>
            <table class="tbl_radius tbl_shadow tbl_border" align="center">
                <thead>
                    <tr>
                        <th class="sub_cell_header">仕入先(配送部門)名</th>
                        <th class="sub_cell_header">配送パターン</th>
                        <th class="sub_cell_header">納品日</th>
                        <th class="sub_cell_header">締時間</th>
                        <th class="sub_cell_header">対象件数</th>
                    </tr>
                </thead>
                <tbody>
                  <%For xIdx = 0 To Ubound(vErrorInfomation,2)%>
                        <tr>
                            <td class='cell_field'><%=vErrorInfomation(0,xIdx)%></td>             <!--仕入先(配送部門)名-->
                            <td class='cell_field'><%=vErrorInfomation(1,xIdx)%></td>             <!--配送パターン-->
                            <td class='cell_field cell_center'><%=vErrorInfomation(2,xIdx)%></td> <!--納品日-->
                            <td class='cell_field cell_center'><%=vErrorInfomation(3,xIdx)%></td> <!--締時間-->
                            <td class='cell_field cell_right'><%=vErrorInfomation(4,xIdx)%></td>  <!--対象件数-->
                        </tr>
                  <%Next%>
                </tbody>
            </table>
        </div>
<%
    End If
End Sub


'************************************************************************
'*  関数名      : asSetErrorInformation
'*  機能概要    : エラー情報を配列にセットする
'*  引数        : rErrorInfomation：エラー情報格納用配列
'*              : vShiiresakiMei  ：仕入先(配送部門)名
'*              : vHaisoPattern   ：配送パターン
'*              : vNohimbi        ：納品日
'*              : vShimeJikan     ：締時間
'*              : vUpdateCont     ：対象件数
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
Sub asSetErrorInformation(ByRef rErrorInfomation _
                         ,ByVal vShiiresakiMei _
                         ,ByVal vHaisoPattern _
                         ,ByVal vNohimbi _
                         ,ByVal vShimeJikan _
                         ,ByVal vUpdateCont)
    If IsArray(rErrorInfomation) Then
        Redim Preserve rErrorInfomation(4,Ubound(rErrorInfomation,2)+1)
    Else
        Redim rErrorInfomation(4,0)
    End If
    rErrorInfomation(0,Ubound(rErrorInfomation,2)) = vShiiresakiMei   '仕入先(配送部門)名
    rErrorInfomation(1,Ubound(rErrorInfomation,2)) = vHaisoPattern    '配送パターン
    rErrorInfomation(2,Ubound(rErrorInfomation,2)) = vNohimbi         '納品日
    rErrorInfomation(3,Ubound(rErrorInfomation,2)) = vShimeJikan      '締時間
    rErrorInfomation(4,Ubound(rErrorInfomation,2)) = vUpdateCont      '対象件数

End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の更新処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
	<input type="hidden" id="hidMeisaiSearchResult" value="<% = apProcessingResult %>" />
<%	
End Sub

%>
