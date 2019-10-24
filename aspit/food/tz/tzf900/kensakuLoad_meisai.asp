<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tzf900/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrAnkenNum_NenFrom       = apRequestDataMap.GetStr("strAnkenNum_NenFrom")
    apstrAnkenNum_BangoFrom     = apRequestDataMap.GetStr("strAnkenNum_BangoFrom")
    apstrAnkenNum_NenTo         = apRequestDataMap.GetStr("strAnkenNum_NenTo")
    apstrAnkenNum_BangoTo       = apRequestDataMap.GetStr("strAnkenNum_BangoTo")
    aplngAnkenKanriCodeMethod   = apRequestDataMap.GetLng("lngAnkenKanriCodeMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrReleasePhase           = apRequestDataMap.GetStr("strReleasePhase")
    apstrAnkenName              = apRequestDataMap.GetStr("strAnkenName")
    apstrTantoName              = apRequestDataMap.GetStr("strTantoName")
    apstrKintoneID              = apRequestDataMap.GetStr("strKintoneID")
    apblnKaihatuOnly            = apRequestDataMap.GetBool("blnKaihatuOnly")
    apblnKetugouOnly            = apRequestDataMap.GetBool("blnKetugouOnly")
    apblnTestOnly               = apRequestDataMap.GetBool("blnTestOnly")
    apblnHonbanOnly             = apRequestDataMap.GetBool("blnHonbanOnly")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngPageHoukou             = apRequestDataMap.GetLng("lngPageHoukou", 0)
    aplngRcdNumber              = apRequestDataMap.GetLng("lngRcdNumber", 0)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If

    If apstrAnkenNum_NenFrom = "00" Then
        apstrAnkenNum_NenFrom = ""
    End If

    If apstrAnkenNum_BangoFrom = "000" Then
        apstrAnkenNum_BangoFrom = ""
    End If

    '(値指定)置き換えTo値
    If aplngAnkenKanriCodeMethod = G_CON_SHITEI_METHOD_VALUE Then
        If apstrAnkenNum_NenFrom = "" Then
            apstrAnkenNum_NenTo = "99"
        Else
            apstrAnkenNum_NenTo = apstrAnkenNum_NenFrom
        End If

        If apstrAnkenNum_BangoFrom = "" Then
            apstrAnkenNum_BangoTo = "999"
        Else
            apstrAnkenNum_BangoTo = apstrAnkenNum_BangoFrom
        End If
    End If

    '(範囲指定)置き換えTo値
    If aplngAnkenKanriCodeMethod = G_CON_SHITEI_METHOD_MULTIPLE Then
        If apstrAnkenNum_NenTo = "" Then
            apstrAnkenNum_NenTo = "99"
        End If

        If apstrAnkenNum_BangoTo = "" Then
            apstrAnkenNum_BangoTo = "999"
        End If
    End If

    '置き換えFrom値
    If apstrAnkenNum_NenFrom = "" Then
        apstrAnkenNum_NenFrom = "00"
    End If

    If apstrAnkenNum_BangoFrom = "" Then
        apstrAnkenNum_BangoFrom = "000"
    End If

    'リリースフェーズの初期値
    If apstrReleasePhase = "" Then
        apstrReleasePhase = P_CON_RELEASE_PHASE_DEFAULT
    End If
    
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
        Call asCreateHtml_Result()
    Else
        Call asCreateHtml_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' 明細表示用データを取得
        '--------------------------------------------------------
        If Not afGetAnkenKanriMaster() Then
            Exit Sub
        End If
    End If
    
End Sub

Function afGetAnkenKanriMaster()
'************************************************************************
'*  関数名      : Function afGetAnkenKanriMaster()
'*  機能概要    : 管理_案件マスタからデータを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetAnkenKanriMaster = False
  
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "[管理_案件マスタ].[案件No]"
    xSql = xSql & ",[管理_案件マスタ].[リリースフェーズ]"
    xSql = xSql & ",[管理_案件マスタ].[KintoneID]"
    xSql = xSql & ",[管理_案件マスタ].[案件名]"
    xSql = xSql & ",[管理_案件マスタ].[主担当者名]"
    xSql = xSql & ",[管理_案件マスタ].[結合ﾘﾘｰｽ日]"
    xSql = xSql & ",[管理_案件マスタ].[テストﾘﾘｰｽ日]"
    xSql = xSql & ",[管理_案件マスタ].[本番ﾘﾘｰｽ日]"
    xSql = xSql & ",ISNULL([管理_案件オブジェクトマスタ].[オブジェクト設定],0)オブジェクト設定 "
    xSql = xSql & "FROM [管理_案件マスタ] WITH(NOLOCK)"
    xSql = xSql & "LEFT JOIN"
    xSql = xSql & "( "
    xSql = xSql & "     SELECT [案件No]"
    xSql = xSql & "           ,[リリースフェーズ]"
    xSql = xSql & "           ,COUNT(*) オブジェクト設定"
    xSql = xSql & "       FROM [管理_案件オブジェクトマスタ] WITH(NOLOCK)"
    xSql = xSql & "     GROUP BY [案件No]"
    xSql = xSql & "             ,[リリースフェーズ]"
    xSql = xSql & ") 管理_案件オブジェクトマスタ "
    xSql = xSql & "ON [管理_案件マスタ].[案件No] = [管理_案件オブジェクトマスタ].[案件No] "
    xSql = xSql & "AND [管理_案件マスタ].[リリースフェーズ] = [管理_案件オブジェクトマスタ].[リリースフェーズ] "
    xSql = xSql & "WHERE [管理_案件マスタ].[案件No] >= ? " 
    Call xParameterList.AddVarchar(apstrAnkenNum_NenFrom &"_"& apstrAnkenNum_BangoFrom,6)   '案件No, varchar(5) 
    xSql = xSql & "AND [管理_案件マスタ].[案件No] <= ? "
    Call xParameterList.AddVarchar(apstrAnkenNum_NenTo &"_"& apstrAnkenNum_BangoTo,6)   '案件No, varchar(5) 
    If apstrReleasePhase <> "" Then
        xSql = xSql & "AND [管理_案件マスタ].[リリースフェーズ] = ? "
           Call xParameterList.AddVarchar(apstrReleasePhase, 1)   'リリースフェーズ, varchar(1) 
    End If
    If apstrKintoneID <> "" Then
        xSql = xSql & "AND [管理_案件マスタ].[KintoneID] = ? "
           Call xParameterList.AddVarchar(apstrKintoneID, 4)   'KintoneID, varchar(4) 
    End If
    If apstrAnkenName <> "" Then
        xSql = xSql & "AND [管理_案件マスタ].[案件名] LIKE ? "
            Call xParameterList.AddVarchar("%" & apstrAnkenName & "%", 100)   '案件名, varchar(100) 
    End If
    If apstrTantoName <> "" Then
        xSql = xSql & "AND [管理_案件マスタ].[主担当者名] LIKE ? "
          Call xParameterList.AddVarchar("%" & apstrTantoName & "%", 10)   '主担当者名, varchar(10) 
    End If
 
    If apblnKaihatuOnly OR apblnKetugouOnly OR apblnTestOnly OR apblnHonbanOnly Then
        xSql = xSql & "AND ( "
 
        If apblnKaihatuOnly Then
            xSql = xSql & "(ISNULL([結合ﾘﾘｰｽ日],'')='' AND ISNULL([ﾃｽﾄﾘﾘｰｽ日],'')='' AND ISNULL([ﾃﾞﾓﾘﾘｰｽ日],'')='' AND ISNULL([本番ﾘﾘｰｽ日],'')='') "
        End If
 
        If apblnKetugouOnly Then
            If apblnKaihatuOnly Then
                 xSql = xSql & "OR (ISNULL([結合ﾘﾘｰｽ日],'')<>'' AND ISNULL([ﾃｽﾄﾘﾘｰｽ日],'')='' AND ISNULL([ﾃﾞﾓﾘﾘｰｽ日],'')='' AND ISNULL([本番ﾘﾘｰｽ日],'')='') "
            Else
                 xSql = xSql & "(ISNULL([結合ﾘﾘｰｽ日],'')<>'' AND ISNULL([ﾃｽﾄﾘﾘｰｽ日],'')='' AND ISNULL([ﾃﾞﾓﾘﾘｰｽ日],'')='' AND ISNULL([本番ﾘﾘｰｽ日],'')='') "
            End If
        End If
 
        If apblnTestOnly Then
             If apblnKaihatuOnly or apblnKetugouOnly Then
                     xSql = xSql & "OR (ISNULL([ﾃｽﾄﾘﾘｰｽ日],'')<>'' AND ISNULL([ﾃﾞﾓﾘﾘｰｽ日],'')='' AND ISNULL([本番ﾘﾘｰｽ日],'')='') "
             Else
                     xSql = xSql & "(ISNULL([ﾃｽﾄﾘﾘｰｽ日],'')<>'' AND ISNULL([ﾃﾞﾓﾘﾘｰｽ日],'')='' AND ISNULL([本番ﾘﾘｰｽ日],'')='') "
             End If
        End If
 
        If apblnHonbanOnly Then
             If apblnKaihatuOnly or apblnKetugouOnly or apblnTestOnly Then
                     xSql = xSql & "OR (ISNULL([本番ﾘﾘｰｽ日],'')<>'') "
             Else
                 xSql = xSql & "(ISNULL([本番ﾘﾘｰｽ日],'')<>'') "
             End If
        End If
 
        xSql = xSql & ") "
    End If

    Set apMeisaiDBResult = cfSelectPageData(xSql, xParameterList, "afGetAnkenKanriMaster(kensakuLoad_meisai.asp)", aplngPageHoukou, aplngDisplayCount, aplngRcdNumber)
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        afGetAnkenKanriMaster = True
    Case SQL_DATA_NONE
        afGetAnkenKanriMaster = False
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
End Function

Sub asCreateHtml_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Result()
'*  機能概要    : 処理結果HTMLの出力処理(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (CLng(apMeisaiDBResult.RecordCnt) + CLng(aplngDisplayCount) - 1) \ CLng(aplngDisplayCount)
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<form id="frmMeisai" name="frmMeisai">
<table id="tblPageButtons">
<tr>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(apMeisaiDBResult.RecordCnt) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To UBound(apMeisaiDBResult.RecordTbl,2)
        Call asCreateHtml_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult"          value="0" />
<input type="hidden" id="lngRecordCnt"                   value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="lngRcdNumber"                   value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />
<input type="hidden" id="hidlngCurrentPage"              value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="lngPageHoukou"                  value="<% cwStr(aplngPageHoukou) %>" />
<input type="hidden" id="hidlngMeisaiDisplayCount"       value="<% cwStr(aplngDisplayCount) %>" />
<input type="hidden" id="hidMaxPage"                     value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="lngKensakuflg"                  value="1" />
<input type="hidden" id="hidstrAnkenNum_NenFrom"         value="<% cwStr(apstrAnkenNum_NenFrom) %>" />
<input type="hidden" id="hidstrAnkenNum_BangoFrom"       value="<% cwStr(apstrAnkenNum_BangoFrom) %>" />
<input type="hidden" id="hidstrAnkenNum_NenTo"           value="<% cwStr(apstrAnkenNum_NenTo) %>" />
<input type="hidden" id="hidstrAnkenNum_BangoTo"         value="<% cwStr(apstrAnkenNum_BangoTo) %>" />
<input type="hidden" id="hidlngAnkenKanriCodeMethod"     value="<% cwStr(aplngAnkenKanriCodeMethod) %>" />
<input type="hidden" id="hidstrReleasePhase"             value="<% cwStr(apstrReleasePhase) %>" />
<input type="hidden" id="hidstrAnkenName"                value="<% cwStr(apstrAnkenName) %>" />
<input type="hidden" id="hidstrTantoName"                value="<% cwStr(apstrTantoName) %>" />
<input type="hidden" id="hidstrKintoneID"                value="<% cwStr(apstrKintoneID) %>" />
<input type="hidden" id="hidblnKaihatuOnly"              value="<% cwStr(cfIIf(apblnKaihatuOnly,1,0)) %>" />
<input type="hidden" id="hidblnKetugouOnly"              value="<% cwStr(cfIIf(apblnKetugouOnly,1,0)) %>" />
<input type="hidden" id="hidblnTestOnly"                 value="<% cwStr(cfIIf(apblnTestOnly,1,0)) %>" />
<input type="hidden" id="hidblnHonbanOnly"               value="<% cwStr(cfIIf(apblnHonbanOnly,1,0)) %>" />
</form>
<%
End Sub

Sub asCreateHtml_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableHeader()
'*  機能概要    : 処理結果HTMLの出力処理（テーブルヘッダ）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="45px" nowrap>案件No</td>
    <td class="cell_header cell_center" width="40px" nowrap>ﾌｪｰｽﾞ</td>
    <td class="cell_header cell_center" width="45px" nowrap>KintoneID</td>
    <td class="cell_header cell_center" width="80px" nowrap>案件名</td>
    <td class="cell_header cell_center" width="68px" nowrap>主担当者名</td>
    <td class="cell_header cell_center" width="74px" nowrap>結合ﾘﾘｰｽ日</td>
    <td class="cell_header cell_center" width="74px" nowrap>ﾃｽﾄﾘﾘｰｽ日</td>
    <td class="cell_header cell_center" width="74px" nowrap>本番ﾘﾘｰｽ日</td>
    <td class="cell_header cell_center" colspan="2" width="96px" nowrap>オブジェクト設定</td>
</tr>
<%
End Sub

Sub asCreateHtml_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableField()
'*  機能概要    : 処理結果HTMLの出力処理（テーブル明細）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Const IDX_ANKEN_NUMBER            = 0
    Const IDX_RELEASE_PHASE           = 1
    Const IDX_KINTONE_ID              = 2
    Const IDX_ANKEN_NAME              = 3
    Const IDX_TANTO_NAME              = 4
    Const IDX_KETUGOU_DAY             = 5
    Const IDX_TEST_DAY                = 6
    Const IDX_HONBAN_DAY              = 7
    Const IDX_OBJECT_KENSU            = 8
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <span class="forLinkText" name ="strAnkenNum_meisai"
        onclick="asOpenPopupUpdateLayer('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_ANKEN_NUMBER, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_RELEASE_PHASE, vIdx)) %>');">
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_ANKEN_NUMBER, vIdx)) %>
        </span>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_RELEASE_PHASE, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KINTONE_ID, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <span class="forLinkText" name ="Click_LinkLayer" 
        onclick="asOpenPopupUpdateLayer('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_ANKEN_NUMBER, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_RELEASE_PHASE, vIdx)) %>');">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_ANKEN_NAME, vIdx)) %>
        </span>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TANTO_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_Ketugou_DAY, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TEST_DAY, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_HONBAN_DAY, vIdx)) %>
    </td>
    <td class="cell_field cell_right" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_OBJECT_KENSU, vIdx)) %>
        件
    </td>
    <td class="cell_field cell_right" nowrap>
        <img src ="<% cwStr(G_CON_IMG_BTN_SUB_SETTING) %>" class="img_button" onclick="asOpenPopupAnkenObj('<% cwStr(apMeisaiDBResult.RecordTbl(IDX_ANKEN_NUMBER, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_RELEASE_PHASE, vIdx)) %>','<% cwStr(apMeisaiDBResult.RecordTbl(IDX_ANKEN_NAME, vIdx)) %>');">
    </td>
</tr>
<%
End Sub

Sub asCreateHtml_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : 処理結果HTMLの出力処理（エラー時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
