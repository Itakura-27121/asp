<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_baseSettingLayer.asp
'*  機能概要    : 基本設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) by 田原
'*              : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.02.21  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by メーダーヴィ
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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate  = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then

        'メイン処理呼び出し
        Call asAjaxSearchMain()
        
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
        Call asCreateHtml_BaseSettingSearch()
    Else
        Call asCreateHtml_BaseSettingSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxSearchMain()
'************************************************************************
'*  関数名      : Sub asAjaxSearchMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'************************************************************************
    
    '--------------------------------------------------------
    ' WM_取引設定_営業所情報_一時保存の削除
    '--------------------------------------------------------
    If Not afDeleteTempSave_EigyoshoInfoSetting() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' 基本設定用データを取得
    '--------------------------------------------------------
    If Not afGetTekikakuSeikyuStartDate() Then
        Exit Sub
    End If

    If Not afGetBaseSettingData() Then
        Exit Sub
    End If
    If apstrSourceId = "" And apMeisaiDBResult.RecordCnt = 0 Then
    
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If    
    
End Sub

Function afGetBaseSettingData()
'************************************************************************
'*  関数名      : Function afGetBaseSettingData
'*  機能概要    : 基本設定用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetBaseSettingData = False
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "      M_仕入先.仕入先CD "
    xSql = xSql & "     ,M_仕入先.仕入先名称 "
    xSql = xSql & "     ,M_仕入先.仕入先略称 "
    xSql = xSql & "     ,M_仕入先.所在地郵便番号 "
    xSql = xSql & "     ,M_仕入先.所在地1 "
    xSql = xSql & "     ,M_仕入先.所在地2 "
    xSql = xSql & "     ,M_仕入先.電話番号 "
    xSql = xSql & "     ,M_仕入先.FAX番号 "
    xSql = xSql & "     ,M_仕入先.取引銀行CD "
    xSql = xSql & "     ,M_仕入先.取引銀行支店CD "
    xSql = xSql & "     ,M_仕入先.預金種別 "
    xSql = xSql & "     ,M_仕入先.口座番号 "
    xSql = xSql & "     ,M_仕入先.口座名 "
    xSql = xSql & "     ,M_仕入先.適格請求書発行事業者登録番号 "
    xSql = xSql & "     ,M_仕入先.消費税率区分 "
    xSql = xSql & "     ,ISNULL(M_仕入先.事業者区分," & P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON & ") AS 事業者区分 "
    xSql = xSql & "     ,ISNULL(M_仕入先.税額算定区分," & P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL & ") AS 税額算定区分 "
    xSql = xSql & "     ,ISNULL(M_仕入先.事業者登録番号出力適用日," & apstrTekikakuSeikyuStartDate & ") AS 事業者登録番号出力適用日 "
    xSql = xSql & "     ,ISNULL(M_仕入先.新事業者区分," & P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON & ") AS 新事業者区分 "
    xSql = xSql & "     ,ISNULL(M_仕入先.新税額算定区分," & P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL & ") AS 新税額算定区分 "
    xSql = xSql & "     ,M_仕入先.新事業者区分開始日 AS 新事業者区分開始日 "
    xSql = xSql & " FROM "
    xSql = xSql & "     M_仕入先 WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "     M_仕入先.仕入先CD = ?  "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD, numeric(8, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetBaseSettingData(kensakuLoad_baseSettingLayser.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetBaseSettingData = True
    
End Function

Function afGetTekikakuSeikyuStartDate()
'************************************************************************
'*  関数名      : Function afGetTekikakuSeikyuStartDate
'*  機能概要    : 適格請求書開始日を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetTekikakuSeikyuStartDate = False
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql =  " SELECT M_ｺﾝﾄﾛｰﾙ.適格請求書開始日 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1 "
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetTekikakuSeikyuStartDate(kensakuLoad_baseSettingLayser.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrTekikakuSeikyuStartDate = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetTekikakuSeikyuStartDate = True
    
End Function

Function afDeleteTempSave_EigyoshoInfoSetting()
'************************************************************************
'*  関数名      : Function afDeleteTempSave_EigyoshoInfoSetting
'*  機能概要    : WM_取引設定_営業所情報_一時保存の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTempSave_EigyoshoInfoSetting = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM WM_取引設定_営業所情報_一時保存 "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 <= ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 仕入先CD = ?"
    xSql = xSql & " AND 企業CD = 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTempSave_EigyoshoInfoSetting(kensakuLoad_registLayser.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteTempSave_EigyoshoInfoSetting = True
    Case Else
        'SQL_NG
        afDeleteTempSave_EigyoshoInfoSetting = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Sub asCreateHtml_BaseSettingSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BaseSettingSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23  No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*              : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'************************************************************************
Dim xintShokuchiToriatukaiKubun
Dim xstrSeikyusyoHakkouZigyosyaNo
xstrSeikyusyoHakkouZigyosyaNo = Replace(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO, 0), INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO, "", 1, 1)
If apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DATE_ZIGYOSYA_START,0) = "9999/99/99" Then
    apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DATE_ZIGYOSYA_START,0) = ""
End If

%>
<form id="frmBaseSetting" name="frmBaseSetting">
	<div id="divShiiresakiName" style="margin-top:20px;margin-bottom:10px;">
		<table>
		<tr>
            <td width="720px">
                基本設定で設定した内容は、各企業の設定画面内にラベル表示されます。<br />
                基本設定の内容を変更すると、各企業の設定画面内のラベル表示も連動して変更されます。<br />
                各企業の設定画面内で「編集」を押して入力した内容は、基本設定を変更しても連動して変更されません。
            </td>
        </tr>
        <tr>
            <td>
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset_BaseSetting" class="img_button right" style="margin: 10px 10px 0px 0px;"
            alt="入力リセット" title="入力リセット" />
            </td>
		</tr>
		</table>
	</div>

    <div style="width: 100%">

    </div>

     <table width="100%" id="tbl_Shiiresaki" class="tbl_radius tbl_shadow tbl_border tbl_Tab">
        <tr>
            <td class="cell_header" style="width: 18%;">
                表示自社名称
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="idShiireName" style="width:330px" maxlength="50" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_NAME, 0)) %>" />
                （全角２５文字まで）
                <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" style="margin-left:5px;"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                仕入先略称
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="idShiireRyakusho" style="width:330px" maxlength="30" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_RYAKUSHO, 0)) %>" />
                （全角１５文字まで）
                <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" style="margin-left:5px;"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                郵便番号
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="idZipCode" style="width:80px;ime-mode:disabled;" maxlength="8" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_ZIPCODE, 0)) %>" />
                （例．999-9999）
                <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" style="margin-left:5px;"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                住所1
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="idAddress1" style="width:330px" maxlength="50" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_ADDR1, 0)) %>" />
                （全角２５文字まで）
                <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" style="margin-left:5px;"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                住所2
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="idAddress2" style="width:330px" maxlength="50" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_ADDR2, 0)) %>" />
                （全角２５文字まで）
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                電話番号
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="idTel" style="width:100px;ime-mode:disabled;" maxlength="13" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_TEL, 0)) %>" />
                （例．999-999-9999）
                <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" style="margin-left:5px;"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                FAX番号
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="idFax" style="width:100px;ime-mode:disabled;" maxlength="13" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_FAX, 0)) %>" />
                （例．999-999-9999）
            </td>
        </tr>
        <tr>
            <td id="tdCellHeaderBankSearchBase" class="cell_header cell_header_bank_search_Base">
                <span style="vertical-align:middle;line-height: 1.8;">取引銀行</span>
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" id="btnSearch_Bank_Base" style="float:right;">
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <select id="idBank_Base" style="float:left;width:210px;margin: 3px 0px;">
                </select>
            </td>
        </tr>
        <tr>
            <td id="tdCellHeaderBankBranchSearchBase" class="cell_header 
                <% If CLng(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_BANK_CODE,0)) > 0 Then %>
                cell_header_bank_branch_search_Base
                <% End If %>
                ">
                <span style="vertical-align:middle;line-height: 1.8;">取引銀行支店</span>
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" id="btnSearch_BankBranch_Base" style="float:right;">
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <select id="idBankBranch_Base" style="float:left;width:210px;margin: 3px 0px;">
                </select>
                <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="imgBaseSettingBankBranchRequired" style="margin-left:5px;"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                預金種別
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <label for="intYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU) %>">
                    <input type="radio" name="intYokinType"
                        id="intYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU) %>"
                        value="<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_YOKIN_TYPE,0), P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU)) %>
                        />普通
                </label>
                <label for="intYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA) %>">
                    <input type="radio" name="intYokinType"
                        id="intYokinType_<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA) %>"
                        value="<% cwStr(P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_YOKIN_TYPE,0), P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA)) %>
                        />当座
                </label>
                <input type="hidden" id="hidYokinType" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_YOKIN_TYPE,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                口座番号
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="idKouzaNumber" style="width:80px;ime-mode:disabled;" maxlength="7" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_KOUZA_NUMBER, 0)) %>" />
                （半角７文字まで）
                <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="imgBaseSettingKouzaNumberRequired" style="margin-left:5px;"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                口座名
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="idKouzaName" style="width:330px" maxlength="50" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_KOUZA_NAME, 0)) %>" />
                （全角２５文字まで）
                <img src="<% cwStr(G_CON_IMG_ICON_REQUIRED) %>" id="imgBaseSettingKouzaNameRequired" style="margin-left:5px;"/>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                営業所情報
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <img src="<% cwStr(G_CON_IMG_BTN_EIGYOSHO_INFO_SETTING) %>" name="imgBaseSettingEigyoshoInfo" class="img_button" alt="営業所情報設定" title="営業所情報設定">
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                代表消費税率区分
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <label for="intDaihyoTaxRateKubun_<% cwStr(P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN) %>">
                    <input type="radio" name="intDaihyoTaxRateKubun"
                        id="intDaihyoTaxRateKubun_<% cwStr(P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN) %>"
                        value="<% cwStr(P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DAIHYO_TAX_RATE_KUBUN,0), P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN)) %>
                        />軽減税率
                </label>
                <label for="intDaihyoTaxRateKubun_<% cwStr(P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_HYOZYUN) %>">
                    <input type="radio" name="intDaihyoTaxRateKubun"
                        id="intDaihyoTaxRateKubun_<% cwStr(P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_HYOZYUN) %>"
                        value="<% cwStr(P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_HYOZYUN) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DAIHYO_TAX_RATE_KUBUN,0), P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_HYOZYUN)) %>
                        />標準税率
                </label>
                <input type="hidden" id="hidDaihyoTaxRateKubun" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DAIHYO_TAX_RATE_KUBUN,0)) %>" />
            </td>
        </tr>

        <tr>
            <td class="cell_header" rowspan="6" nowrap style="border-bottom-left-radius:8px;">適格請求事業者情報
            </td>
        </tr>
        <tr>
            <td class="cell_field" colspan="2" nowrap></td>

            <td class="cell_header" nowrap><font size="-1">新事業者区分開始日</font>
            </td>
            <td class="cell_field" nowrap>
                <select id="dateZigyosyaStart_Y" class="dateZigyosyaStart" aspitdate="true">
                    <% Call csMakeNumberList(cfYear(apstrTekikakuSeikyuStartDate), cfYear(cfSetDatetime) + 1, 4, cfYear(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DATE_ZIGYOSYA_START,0)),"") %>
                </select>年
                    <select id="dateZigyosyaStart_M" class="dateZigyosyaStart" aspitdate="true">
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DATE_ZIGYOSYA_START,0)), "") %>
                    </select>月
                    <select id="dateZigyosyaStart_D" class="dateZigyosyaStart" aspitdate="true">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DATE_ZIGYOSYA_START,0)), "") %>
                    </select>日
                    <span id="dateZigyosyaStart_W" class="dateZigyosyaStart"></span>
                <img name="imgDateZigyosyaStart_Calender" id="idCalender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
                <input type="hidden" id="hidDateZigyosyaStart_MinYear" value="<%=cfYear(cfSetDatetime)%>" />
                <input type="hidden" id="hidDateZigyosyaStart_MaxYear" value="<%=cfYear(cfSetDatetime) + 1%>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header cell_header_zigyosya_kubun_Base" nowrap>事業者区分
            </td>
            <td class="cell_field" nowrap>
                <select id="idZigyosyaKubun_Base" class="selNum10">
                    <option value="<% cwStr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_ZIGYOSYA_KUBUN,0), P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON)) %>>未設定</option>
                    <option value="<% cwStr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_KAZEI) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_ZIGYOSYA_KUBUN,0), P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_KAZEI)) %>>課税事業者</option>
                    <option value="<% cwStr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_MENZEI) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_ZIGYOSYA_KUBUN,0), P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_MENZEI)) %>>免税事業者</option>
                </select>
            </td>
            <td class="cell_header  cell_header_zigyosya_kubun_Base" nowrap>新事業者区分
            </td>
            <td class="cell_field" nowrap>
                <select id="idZigyosyaKubun_BaseNew" class="selNum10">
                    <option value="<% cwStr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_ZIGYOSYA_KUBUN_NEW,0), P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON)) %>>未設定</option>
                    <option value="<% cwStr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_KAZEI) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_ZIGYOSYA_KUBUN_NEW,0), P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_KAZEI)) %>>課税事業者</option>
                    <option value="<% cwStr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_MENZEI) %>" <% cwStr(cfCompareToSelected(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_ZIGYOSYA_KUBUN_NEW,0), P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_MENZEI)) %>>免税事業者</option>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">税額算定区分
            </td>
            <td class="cell_field" nowrap>
                <label for="intTaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL) %>">
                    <input type="radio" name="intTaxSanteiKubun"
                        id="intTaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL) %>"
                        value="<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_TAX_SANTEI_KUBUN,0), P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL)) %> />一般課税
                </label>
                <label for="intTaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_SIMPLE) %>">
                    <input type="radio" name="intTaxSanteiKubun"
                        id="intTaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_SIMPLE) %>"
                        value="<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_SIMPLE) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_TAX_SANTEI_KUBUN,0), P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_SIMPLE)) %> />簡易課税
                </label>
            </td>
            <td class="cell_header" nowrap>新税額算定区分
            </td>
            <td class="cell_field" nowrap>
                <label for="intTaxSanteiKubunNew_<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL) %>">
                    <input type="radio" name="intTaxSanteiKubunNew"
                        id="intTaxSanteiKubunNew_<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL) %>"
                        value="<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_TAX_SANTEI_KUBUN_NEW,0), P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL)) %> />一般課税
                </label>
                <label for="intTaxSanteiKubunNew_<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_SIMPLE) %>">
                    <input type="radio" name="intTaxSanteiKubunNew"
                        id="intTaxSanteiKubunNew_<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_SIMPLE) %>"
                        value="<% cwStr(P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_SIMPLE) %>"
                        <% cwStr(cfCompareToChecked(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_TAX_SANTEI_KUBUN_NEW,0), P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_SIMPLE)) %> />簡易課税
                </label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">事業者登録番号出力適用日
            </td>
            <td class="cell_field" colspan="3" nowrap>
                <select id="dateZigyosyaNo_Y" class="dateZigyosyaNo" aspitdate="true">
                    <% Call csMakeNumberList(cfYear(apstrTekikakuSeikyuStartDate), cfYear(cfSetDatetime) + 1, 4, cfYear(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DATE_ZIGYOSYA_NO,0)), NULL) %>
                </select>年
                    <select id="dateZigyosyaNo_M" class="dateZigyosyaNo" aspitdate="true">
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DATE_ZIGYOSYA_NO,0)), NULL) %>
                    </select>月
                    <select id="dateZigyosyaNo_D" class="dateZigyosyaNo" aspitdate="true">
                        <% Call csMakeNumberList(1, 31, 2, cfDay(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_DATE_ZIGYOSYA_NO,0)), NULL) %>
                    </select>日
                    <span id="dateZigyosyaNo_W" class="dateZigyosyaNo"></span>
                <img name="imgDateZigyosyaNo_Calender" id="imgDateZigyosyaNo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
                <input type="hidden" id="hidDateZigyosyaNo_MinYear" value="<%=cfYear(apstrTekikakuSeikyuStartDate)%>" />
                <input type="hidden" id="hidDateZigyosyaNo_MaxYear" value="<%=cfYear(cfSetDatetime) + 1%>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header" nowrap style="border-bottom-left-radius:0px;">
                <font size="-1">  適格請求書発行事業者登録番号 </font>
            </td>
            <td class="cell_field" colspan="3" nowrap>
                <%=INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO%>
                <input type="text" id="idSeikyusyoHakkouZigyosyaNo" style="width: 110px" maxlength="13"
                    value="<%= xstrSeikyusyoHakkouZigyosyaNo %>" />
            </td>
        </tr>
    </table>

    <div>
        <p style="color: red;">※納品明細書と請求書で表示される名称は、「表示自社名称」となります。</p>
    </div>

    <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SETTEI) %>" name="imgBaseSettingUpdate" class="img_button right" style="margin: 10px 10px 0px 0px;"
            alt="設定" title="設定" />
    </div>

    <input type="hidden" id="strBaseSettingWorkCreateDate"                      value="<% cwStr(apstrWorkCreateDate) %>" />

    <input type="hidden" id="hidBaseSettingSearchResult_BaseSettingLayer"       value="<% cwStr(aplngResultCode) %>" />
    <input type="hidden" id="hidMeisaiSearchResult_bankCode_Base"               value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_BANK_CODE, 0)) %>" />
    <input type="hidden" id="hidMeisaiSearchResult_bankBranchCode_Base"         value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_BASE_SETTING_DATA_INDEX_BANK_BRANCH_CODE, 0)) %>" />

</form>
<%

End Sub

Sub asCreateHtml_BaseSettingSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BaseSettingSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidBaseSettingSearchResult_BaseSettingLayer" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
