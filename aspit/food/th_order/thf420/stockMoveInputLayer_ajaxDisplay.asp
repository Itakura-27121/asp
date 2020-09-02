<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf420/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : stockMoveInputLayer_ajaxDisplay.asp
'*  機能概要    : 在庫移動入力レイヤ表示時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Dim apDBResult_DestinationLogisticsCenter

    Call csMonitorLog("stockMoveInputLayer_ajaxDisplay.asp", "START")
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate  = apRequestDataMap.GetStr("strWorkCreateDate") 'ワーク作成日時
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("在庫移動入力レイヤ表示")
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_DestinationLogisticsCenter()
    End If
%>
<input type="hidden" id="hidStockMoveInputLayerAjaxDisplayResult" value="<% cwStr(aplngResultCode) %>" />
<%  
    Set apRequestDataMap = Nothing
    
    Call csMonitorLog("stockMoveInputLayer_ajaxDisplay.asp", "END" & vbCrLf)
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("stockMoveInputLayer_ajaxDisplay.asp", "asAjaxMain")
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetDataList() Then
        Exit Sub
    End If
    
End Sub

Function afGetDataList()
'************************************************************************
'*  関数名      : Function afGetDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("stockMoveInputLayer_ajaxDisplay.asp", "afGetDataList")
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    Dim xLogisticsCenterCode            '物流センターCD
    Dim xIngredientsCode                '企業食材CD
    Dim xSupplierCode                   '仕入先CD
    Dim xLogisticsCenterSupplierCode    '物流センター仕入先CD
    Dim xMovingDay                      '移動日
    
    afGetDataList = False
    
    Set xParameterList = New ParameterList
    
    xLogisticsCenterCode            = apRequestDataMap.GetStr("LogisticsCenterCode")
    xIngredientsCode                = apRequestDataMap.GetStr("IngredientsCode")
    xSupplierCode                   = apRequestDataMap.GetStr("SupplierCode")
    xLogisticsCenterSupplierCode    = apRequestDataMap.GetStr("LogisticsCenterSupplierCode")
    xMovingDay                      = apRequestDataMap.GetStr("MovingDay")

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD "                     '0
    xSql = xSql & "    , M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD "                         '1
    xSql = xSql & "    , M_物流ｾﾝﾀｰ取扱商品.企業CD "                             '2
    xSql = xSql & "    , M_物流ｾﾝﾀｰ取扱商品.仕入先CD "                           '3
    xSql = xSql & "    , M_物流ｾﾝﾀｰ取扱商品.企業食材CD "                         '4
    xSql = xSql & "    , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD 移動先ｾﾝﾀｰCD "                    '5
    xSql = xSql & "    , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 移動先ｾﾝﾀｰ名 "                  '6
    xSql = xSql & "    , ISNULL(G_物流ｾﾝﾀｰ在庫入力F.ID, 0)   AS 移動元ID "       '7
    xSql = xSql & "    , ISNULL(G_物流ｾﾝﾀｰ在庫入力F.数量, 0) AS 移動元数量 "     '8
    xSql = xSql & "    , G_物流ｾﾝﾀｰ在庫入力F.更新日付        AS 移動元更新日付 " '9
    xSql = xSql & "    , ISNULL(移動先在庫入力F.移動先ID, 0) AS 移動先ID "       '10
    xSql = xSql & "    , 移動先在庫入力F.数量 AS 移動先数量 "                    '11
    xSql = xSql & "    , ISNULL(移動先在庫入力F.ﾘｰﾄﾞﾀｲﾑ, 1)  AS ﾘｰﾄﾞﾀｲﾑ "        '12
    xSql = xSql & "    , 移動先在庫入力F.ﾒﾓ  "                                   '13
    xSql = xSql & "FROM "
    xSql = xSql & "    M_物流ｾﾝﾀｰ取扱商品  "
    xSql = xSql & "    LEFT JOIN M_物流ｾﾝﾀｰ  "
    xSql = xSql & "        ON M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD  "
    xSql = xSql & "    LEFT JOIN G_物流ｾﾝﾀｰ在庫入力F  "
    xSql = xSql & "        ON M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD  "
    xSql = xSql & "        AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD  "
    xSql = xSql & "        AND M_物流ｾﾝﾀｰ取扱商品.企業CD = G_物流ｾﾝﾀｰ在庫入力F.企業CD  "
    xSql = xSql & "        AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = G_物流ｾﾝﾀｰ在庫入力F.企業食材CD  "
    xSql = xSql & "        AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 = ? "
    xSql = xSql & "        AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = 4  "
    xSql = xSql & "        AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = 1  "
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            G_物流ｾﾝﾀｰ移動入力F.移動元ID "
    xSql = xSql & "            , G_物流ｾﾝﾀｰ移動入力F.移動先ID "
    xSql = xSql & "            , G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD "
    xSql = xSql & "            , G_物流ｾﾝﾀｰ在庫入力F.数量 "
    xSql = xSql & "            , G_物流ｾﾝﾀｰ在庫入力F.ﾘｰﾄﾞﾀｲﾑ "
    xSql = xSql & "            , G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            G_物流ｾﾝﾀｰ移動入力F  "
    xSql = xSql & "            LEFT JOIN G_物流ｾﾝﾀｰ在庫入力F  "
    xSql = xSql & "                ON G_物流ｾﾝﾀｰ在庫入力F.ID = G_物流ｾﾝﾀｰ移動入力F.移動先ID "
    xSql = xSql & "    ) AS 移動先在庫入力F  "
    xSql = xSql & "        ON G_物流ｾﾝﾀｰ在庫入力F.ID = 移動先在庫入力F.移動元ID  "
    xSql = xSql & "        AND M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD = 移動先在庫入力F.物流ｾﾝﾀｰCD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = ? "
    xSql = xSql & "    AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = ? "
    xSql = xSql & "    AND M_物流ｾﾝﾀｰ取扱商品.企業CD = ? "
    xSql = xSql & "    AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = ? "
    xSql = xSql & "    AND M_物流ｾﾝﾀｰ取扱商品.仕入先CD = ? "
    xSql = xSql & "    AND M_物流ｾﾝﾀｰ.仕入先CD = ? "
    xSql = xSql & "    AND M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD <> ? "

    Call xParameterList.AddVarchar(xMovingDay,10)                       '対象年月日
    Call xParameterList.AddNumeric(xLogisticsCenterCode, 4, 0)          '物流ｾﾝﾀｰCD
    Call xParameterList.AddNumeric(xLogisticsCenterSupplierCode, 8, 0)  '物流ｾﾝﾀｰ仕入先CD
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業CD
    Call xParameterList.AddVarchar(xIngredientsCode,13)                 '企業食材CD
    Call xParameterList.AddNumeric(xSupplierCode, 8, 0)                 '仕入先CD
    Call xParameterList.AddNumeric(xLogisticsCenterSupplierCode, 8, 0)  '物流ｾﾝﾀｰ仕入先CD
    Call xParameterList.AddNumeric(xLogisticsCenterCode, 4, 0)          '物流ｾﾝﾀｰCD

    xSql = xSql & "AND EXISTS (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            *  "
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_物流ｾﾝﾀｰ営業所店舗関連 WITH (NOLOCK) "
	If Not apblnIsTenpo Then
        '企業本部ログインの場合
        xSql = xSql & "    INNER JOIN ("
	    '新旧企業考慮のため共通SQLをもとに個別実装（cfGetSelectedTenpoSubQuery_Param()）
	    xSql = xSql & "                SELECT 表示企業CD AS 企業CD"
	    xSql = xSql & "                      ,表示店舗CD AS 店舗CD"
	    xSql = xSql & "                      ,表示順"
	    xSql = xSql & "                      ,表示名称 AS 店舗名称"
	    xSql = xSql & "                      ,表示店舗区分 AS 店舗区分"
	    xSql = xSql & "                  FROM MT_店舗選択表示 "
	    xSql = xSql & "                 WHERE ﾛｸﾞｵﾝ企業CD IN (SELECT DISTINCT 新企業CD "
        xSql = xSql & "                                         FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
    xSql = xSql & "                                            UNION "
    xSql = xSql & "                                           SELECT ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
        xSql = xSql & "                                      ) "
	    If CStr(xMovingDay) <> "" Then
		    xSql = xSql & "               AND 表示切替日 >= ?"
		    Call xParameterList.AddVarchar(xMovingDay, 10)		'表示切替日…Varchar(10)
	    End If
	    xSql = xSql & "               ) AS WK_店舗"
	    xSql = xSql & "        ON WK_店舗.企業CD = [M_物流ｾﾝﾀｰ営業所店舗関連].[企業CD]"
	    xSql = xSql & "        AND WK_店舗.店舗CD = [M_物流ｾﾝﾀｰ営業所店舗関連].[店舗CD]"
    End If
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_物流ｾﾝﾀｰ営業所店舗関連.企業CD IN (SELECT DISTINCT 新企業CD "
        xSql = xSql & "                                              FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
    xSql = xSql & "                                                 UNION "
    xSql = xSql & "                                                SELECT ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
        xSql = xSql & "                                           ) "
	If apblnIsTenpo Then
        '店舗ログインの場合
        xSql = xSql & "        AND M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD
    End If
    xSql = xSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD  "
    xSql = xSql & "            AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD "
    xSql = xSql & "    )  "

    xSql = xSql & "ORDER BY "
    xSql = xSql & "    移動先ｾﾝﾀｰCD "

    Call csSQLMonitorLog("stockMoveInputLayer_ajaxDisplay.asp", "  afGetDataList",xSql,xParameterList)
    Set apDBResult_DestinationLogisticsCenter = cfSelectArrayData(xSql, xParameterList, "afGetDataList(stockMoveInputLayer_ajaxDisplay.asp)")
    Select Case apDBResult_DestinationLogisticsCenter.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apDBResult_DestinationLogisticsCenter.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetDataList = True
    
End Function

Sub asCreateHtml_DestinationLogisticsCenter()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DestinationLogisticsCenter()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
    Call csMonitorLog("stockMoveInputLayer_ajaxDisplay.asp", "asCreateHtml_DestinationLogisticsCenter")
    Const CON_IDX_DESTINATIONCD   = 5    '移動先物流ｾﾝﾀｰCD
    Const CON_IDX_DESTINATIONNAME = 6    '移動先物流ｾﾝﾀｰ名
    Const CON_IDX_SOURCEDATETIME  = 9    '移動元更新日付
    Const CON_IDX_MOVECOUNT       = 11   '移動数
    Const CON_IDX_LEADTIME        = 12   'リードタイム
    Const CON_IDX_MEMO            = 13   'メモ
    
    Const CON_MAX_LEADTIME = 7  'リードタイムセレクトボックスの最大値

    Dim xIdx
    Dim xIdx_LeadTime       'リードタイム用インデックス
    Dim xLeadTimeSelected   'リードタイム初期値
    Dim xNoDisp()           '非表示クラス格納用配列
    Dim xExistDisplayTarget '表示対象存在フラグ
    Dim xSourceDateTime     '移動元更新日付

    Call asSetNoDispClass(xNoDisp,CON_IDX_DESTINATIONCD,xExistDisplayTarget)

    If Not xExistDisplayTarget Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    End If

    xSourceDateTime = apDBResult_DestinationLogisticsCenter.RecordTbl(CON_IDX_SOURCEDATETIME, 0)
%>
    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_center" style="width:20%">
                移動先
            </td>
            <td class="cell_header cell_center" style="width:20%">
                移動数
            </td>
            <td class="cell_header cell_center" style="width:10%">
                ﾘｰﾄﾞﾀｲﾑ
            </td>
            <td class="cell_header cell_center" style="width:50%">
                メモ
            </td>
        </tr>
        <%For xIdx = 0 To apDBResult_DestinationLogisticsCenter.RecordCnt - 1 %>
            <tr class="<%cwStr(xNoDisp(xIdx))%>">
                <td class="cell_field">
                    <% cwStr(apDBResult_DestinationLogisticsCenter.RecordTbl(CON_IDX_DESTINATIONNAME, xIdx)) %>
                    <input type="hidden" id="idDestinationLogisticsCenterCode_Y<%cwStr(cfZeroFmt(xIdx,2))%>" value="<% cwStr(apDBResult_DestinationLogisticsCenter.RecordTbl(CON_IDX_DESTINATIONCD, xIdx)) %>" />
                    <input type="hidden" id="idDestinationLogisticsCenterName_Y<%cwStr(cfZeroFmt(xIdx,2))%>" value="<% cwStr(apDBResult_DestinationLogisticsCenter.RecordTbl(CON_IDX_DESTINATIONNAME, xIdx)) %>" />
                </td>
                <td class="cell_field cell_center">
                    <input type="text" id="idMoveCount_Y<%cwStr(cfZeroFmt(xIdx,2))%>" class="class_MoveCount txt_right txtNum8" maxlength="8" value="<% cwStr(apDBResult_DestinationLogisticsCenter.RecordTbl(CON_IDX_MOVECOUNT, xIdx)) %>" />　<span class="classUnitPriceUnit"></span>
                    <input type="hidden" id="idMoveCountBeforeInput_Y<%cwStr(cfZeroFmt(xIdx,2))%>" value="<% cwStr(apDBResult_DestinationLogisticsCenter.RecordTbl(CON_IDX_MOVECOUNT, xIdx)) %>" />
                </td>
                <td class="cell_field cell_center">
                    <select id="idLeadTime_Y<%cwStr(cfZeroFmt(xIdx,2))%>">
                        <%For xIdx_LeadTime = 0 To CON_MAX_LEADTIME
                            If xIdx_LeadTime = CLng(apDBResult_DestinationLogisticsCenter.RecordTbl(CON_IDX_LEADTIME, xIdx)) Then
                                xLeadTimeSelected = "selected"
                            Else
                                xLeadTimeSelected = ""
                            End If
                            %>
                            <option value="<%cwStr(xIdx_LeadTime)%>" <%cwStr(xLeadTimeSelected)%>><%cwStr(xIdx_LeadTime)%></option>
                        <%Next%>
                    </select>
                    <input type="hidden" id="idLeadTimeBeforeInput_Y<%cwStr(cfZeroFmt(xIdx,2))%>" value="<%cwStr(apDBResult_DestinationLogisticsCenter.RecordTbl(CON_IDX_LEADTIME, xIdx))%>" />    
                </td>
                <td class="cell_field">
                    <input type="text" id="idMemo_Y<%cwStr(cfZeroFmt(xIdx,2))%>" class="class_Memo txt_100per" maxlength="50" value="<% cwStr(apDBResult_DestinationLogisticsCenter.RecordTbl(CON_IDX_MEMO, xIdx)) %>" />
                    <input type="hidden" id="idMemoBeforeInput_Y<%cwStr(cfZeroFmt(xIdx,2))%>" value="<% cwStr(apDBResult_DestinationLogisticsCenter.RecordTbl(CON_IDX_MEMO, xIdx)) %>" />
                </td>
            </tr>
        <%Next%>
    </table>
    <br />
    <table width="100%">
        <tr>
            <%If apstrWorkCreateDate < xSourceDateTime Then%>
                <!--ワーク作成日時より後に移動元データが更新されている場合、メッセージを表示-->
                <td class="forMessage vertical_align_top nowrap">
                    (注意)
                </td>
                <td class="forMessage vertical_align_top">
                    表示の在庫移動データはメイン画面（物流センター用発注入力）にて検索実行以降に更新されています。(メイン画面明細に表示されたデータは最新の在庫情報ではない可能性があるため、入力にはご注意ください。)
                </td>
            <%End If%>
            <td>
                <img id="StockMoveInputLayerUpdateButton" class="img_button img_right" src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>"/>
            </td>
        </tr>
    </table>

    <input type="hidden" id="idLayerKigyoCode"   value="<% cwStr(apRequestDataMap.GetStr("KigyoCode")) %>" />                                   <!--企業CD-->
    <input type="hidden" id="idDestinationLogisticsCenterRecordCount"   value="<% cwStr(apDBResult_DestinationLogisticsCenter.RecordCnt) %>" /> <!--移動先物流センターの行数-->
    <input type="hidden" id="strWorkCreateDate"                         value="<% cwStr(apstrWorkCreateDate) %>" />                             <!--ワーク作成日時-->
    <input type="hidden" id="idLayerUpdateDateTimeForOtherUserCheck"    value="<% cwStr(xSourceDateTime) %>" />                                 <!--他ユーザ更新チェック用日時-->
<%
End Sub

Sub asSetNoDispClass(ByRef rNoDisp,v_IDX_DESTINATIONCD,rExistDisplayTarget)
'************************************************************************
'*  関数名      : Sub asSetNoDispClass
'*  機能概要    : 表示対象でない物流センターにnodispクラスをセットする
'*  引数        : rNoDisp：nodispクラスセット用
'*              : v_IDX_DESTINATIONCD：移動先物流センターCDのインデックス
'*              : rExistDisplayTarget：True：表示対象存在、False：表示対象存在しない
'*  備考        :
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'************************************************************************
    Call csMonitorLog("stockMoveInputLayer_ajaxDisplay.asp", "asSetNoDispClass")
    Dim xIdx
    Dim xArrShiiresakiCdButsuryuCenterCd    '検索条件で選択した物流センターCD配列
    Dim xTmpShiiresakiCdButsuryuCenterCd
    Dim xLogisticsCenterSupplierCode        '物流ｾﾝﾀｰ仕入先CD

    Redim rNoDisp(apDBResult_DestinationLogisticsCenter.RecordCnt - 1)

    xArrShiiresakiCdButsuryuCenterCd = Split(apRequestDataMap.GetStr("SelectedLogisticsCenterCode"),",")    '選択物流センターCD
    xLogisticsCenterSupplierCode = apRequestDataMap.GetStr("LogisticsCenterSupplierCode")                   '物流ｾﾝﾀｰ仕入先CD

    rExistDisplayTarget = False

    '検索条件で選択した物流センターに選択無しが含まれている場合、全ての物流センターを表示
    For Each xTmpShiiresakiCdButsuryuCenterCd In xArrShiiresakiCdButsuryuCenterCd
        If xTmpShiiresakiCdButsuryuCenterCd = 0 Then
            rExistDisplayTarget = True
            Exit Sub
        End If
    Next

    '検索条件で選択した物流センターに一致する物流センターを表示
    For xIdx = 0 To apDBResult_DestinationLogisticsCenter.RecordCnt - 1
        rNoDisp(xIdx) = "nodisp"
        For Each xTmpShiiresakiCdButsuryuCenterCd In xArrShiiresakiCdButsuryuCenterCd
            If xTmpShiiresakiCdButsuryuCenterCd = xLogisticsCenterSupplierCode & apDBResult_DestinationLogisticsCenter.RecordTbl(v_IDX_DESTINATIONCD, xIdx) Then
                rExistDisplayTarget = True
                rNoDisp(xIdx) = ""
            End If
        Next
    Next

End Sub
%>
