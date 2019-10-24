<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb30/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_registLayer.asp
'*  機能概要    : 回答者指定レイヤのajax処理
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************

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
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apdateUriageDate            = apRequestDataMap.GetStr("dateUriageDate")
    apintTenpoIndex             = apRequestDataMap.GetInt("intTenpo",0)
    aplngKigyoCd                = apRequestDataMap.GetLng("hidlngKigyoCd",0)
    apintGyotaiCd               = apRequestDataMap.GetInt("hidintGyotaiCd",0)
    apintTenpoCd                = apRequestDataMap.GetInt("hidintTenpoCd",0)
    apstrCommentCreateDate		= apRequestDataMap.GetStrNullToDefault("strCommentCheckDate", cfSetDatetime())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)
    apintTenpoKbn               = apRequestDataMap.GetInt("idSelect_Common_TenpoKubun",G_CON_TENPO_KBN_ALL)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintGatsudoFlg             = apRequestDataMap.GetInt("intGatsudoFlg",0)
    apintKessanDay              = apRequestDataMap.GetStr("intKessanDay")
    '▼回答/確認設定項目
    apstrKaitoshaKoumokuName    = apRequestDataMap.GetStr("hidKaitoshaKoumokuName")
    apintKaitoshaYouKaitoNum    = apRequestDataMap.GetInt("hidKaitoshaYouKaitoNum", 1)
    apintKaitoshaYouKakuninNum  = apRequestDataMap.GetInt("hidKaitoshaYouKakuninNum", 2)
    apintKaitoshaKakuninHuyoNum = apRequestDataMap.GetInt("hidKaitoshaKakuninHuyoNum", 3)
    apstrKaitoshaYouKaitoName   = apRequestDataMap.GetStr("hidKaitoshaYouKaitoName")
    apstrKaitoshaYouKakuninName = apRequestDataMap.GetStr("hidKaitoshaYouKakuninName")
    apstrKaitoshaKakuninHuyoName= apRequestDataMap.GetStr("hidKaitoshaKakuninHuyoName")
    '▼コメント情報部関係
    apintCommentInfo_Hoko         = apRequestDataMap.GetInt("intCommentInfo_Hoko",0)
	aplngCommentInfo_NipoKigyoCD  = apRequestDataMap.GetLng("lngCommentInfo_NipoKigyoCD",0)
	apstrCommentInfo_NipoUserId   = apRequestDataMap.GetStr("strCommentInfo_NipoUserId")
	aplngCommentInfo_KaitoKigyoCD = apRequestDataMap.GetLng("lngCommentInfo_KaitoKigyoCD",0)
	apstrCommentInfo_KaitoUserId  = apRequestDataMap.GetStr("strCommentInfo_KaitoUserId")
	apstrCommentInfo_TourokuDate  = apRequestDataMap.GetStr("strCommentInfo_TourokuDate")
	apintJotaiShiborikomi         = apRequestDataMap.GetInt("intJotaiShiborikomi",P_CON_JOTAI_SHIBORIKOMI_ALL)

    '--------------------------------------------------------
    ' 初期値設定
    '--------------------------------------------------------
    apintResultCode              = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    If Not  asMain_registLayer() Then
        If apintResultCode              = G_CON_RESULT_CODE_SUCCESSFUL Then
            apintResultCode = G_CON_RESULT_CODE_NG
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
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_KaitoshaShitei()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing




Function asMain_registLayer()
'************************************************************************
'*  関数名      : Sub asMain_registLayer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    asMain_registLayer = False

    '--------------------------------------------------------
    ' コメント情報部　回答者権限取得
    ' ※取得件数：aparrCommentInfoCnt、格納配列：aparrCommentInfo
    '--------------------------------------------------------
    If Not afGetCommentInfo_Kengen("", "") Then
        Exit Function
    End If
    
    If aparrCommentInfoCnt = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' 回答コメント状況データ存在チェック
    '--------------------------------------------------------
    Select Case afCheckKaitoCommentJokyo()
        Case SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            apblnExistKaitoCommentJokyo = False
        Case Else
        'SQL_SUCCESS
            apblnExistKaitoCommentJokyo = True
    End Select

    asMain_registLayer = True

End Function


Function afCheckKaitoCommentJokyo()
'************************************************************************
'*  関数名      : Function afCheckKaitoCommentJokyo
'*  機能概要    : 回答コメント状況データ存在チェック
'*  引数        : 
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT 企業CD "
    xSql = xSql & "   FROM A_営業日報_回答ｺﾒﾝﾄ状況F WITH(NOLOCK) "
	xSql = xSql & "  WHERE A_営業日報_回答ｺﾒﾝﾄ状況F.売上日 = ? "
	xSql = xSql & "    AND A_営業日報_回答ｺﾒﾝﾄ状況F.企業CD = ? "
	xSql = xSql & "    AND A_営業日報_回答ｺﾒﾝﾄ状況F.店舗CD = ? "
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)

    afCheckKaitoCommentJokyo = cfIsExistData_Param(xSql, xParameterList, "afCheckKaitoCommentJokyo(kensakuAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Set xParameterList = Nothing

End Function

Sub asCreateHtml_KaitoshaShitei()
'************************************************************************
'*  関数名      : Sub asCreateJSON_registLayer()
'*  機能概要    : 回答者レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
Dim xIdx '明細行
Dim xCheckFlg
%>
 <table style="width:700px;margin-top:10px;">
 <tr><td>
 <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset_KaitoushaShiteiLayer" id="imgReset_KaitoushaShiteiLayer"
      class="img_button img_right" alt="入力リセット" title="入力リセット" />
 </td></tr>
 </table>
 <table style="width:700px; height:70px; margin-top:5px;" class="tbl_radius tbl_shadow tbl_border">
     <colgroup>
        <col width="40%">
        <col width="25%">
        <col width="35%">
     </colgroup>
     <tr>
        <td class="common_search_cell_header cell_center">
           ユーザ名
        </td>
        <td class="common_search_cell_header cell_center">
           回答者<br>
           <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" name="imgSelectAll" class="img_button img_center" style="margin-top:10px;"
                 alt="全選択" title="全選択" />
           <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" name="imgSelectAll_Cancel" class="img_button img_center" style="margin-top:10px;"
                 alt="全選択解除" title="全選択解除" />
        </td>
        <td class="common_search_cell_header cell_center">
           <%cwStr(apstrKaitoshaKoumokuName)%>
           <br>
           <img src="<% cwStr(P_CON_IMG_BTN_ALL_ANSWER) %>" name="imgAllAnswer" class="img_button img_center" style="margin-top:5px;"
                 alt="要回答一括設定" title="要回答一括設定" />
           <img src="<% cwStr(P_CON_IMG_BTN_ALL_CONFIRM) %>" name="imgAllConfirm" class="img_button img_center" style="margin-top:5px;"
                 alt="要確認一括設定" title="要確認一括設定" />
           <img src="<% cwStr(P_CON_IMG_BTN_ALL_CONFIRM_NONE) %>" name="imgAllConfirm_None" class="img_button img_center" style="margin-top:5px;"
                 alt="確認不要一括設定" title="確認不要一括設定" />
        </td>
    </tr>
  </table>
  <div id="divKaitoshaShitei_Scroll" style="width:715px;">
  <table width="700px" class="tbl_radius tbl_shadow tbl_border">
     <colgroup>
        <col width="40%">
        <col width="25%">
        <col width="35%">
     </colgroup>
    <%
    For xIdx = 0 To Ubound(aparrCommentInfo,2)

        If apblnExistKaitoCommentJokyo Then
        '回答ｺﾒﾝﾄ状況Fにデータあり
            xCheckFlg = CInt(aparrCommentInfo(P_CON_ANSWERER_KAITOCOMMENT_EXIST, xIdx))
        Else
        '回答ｺﾒﾝﾄ状況Fにデータなし
            xCheckFlg = 1
        End If%>
        <tr>
            <td class="common_search_cell_field cell_left" style="word-break: break-all;">
                 <%cwStr(aparrCommentInfo(P_CON_ANSWERER_KAITO_NAME, xIdx))%>
                 <input type="hidden" id="hidKaitoshaShitei_KigyoCD_<% cwStr(xIdx) %>" value="<%= aparrCommentInfo(P_CON_ANSWERER_KAITO_KIGYOCD, xIdx)%>">
                 <input type="hidden" id="hidKaitoshaShitei_UserId_<% cwStr(xIdx) %>"  value="<%= aparrCommentInfo(P_CON_ANSWERER_KAITO_USERID, xIdx)%>">
            </td>
            <td class="common_search_cell_field cell_center">
               <input type="checkbox" id="intKaitoshaFlg_<% cwStr(xIdx) %>" value="1" class="intKaitoshaFlg"
                         <% cwStr(cfCompareToChecked(xCheckFlg, "1")) %> onclick="afChangeAnswererCheck(<%= xIdx%>)"/>
               <input type="hidden" id="intMaster_KaitoshaFlg_<% cwStr(xIdx) %>" value="<%cwStr(xCheckFlg)%>">
            </td>
            <td class="common_search_cell_field cell_center">
              <label for="intKaitoKakuninKbn_<% cwStr(xIdx) %>_<%= apintKaitoshaYouKaitoNum%>">
                    <input type="radio" name="intKaitoKakuninKbn_<% cwStr(xIdx) %>" id="intKaitoKakuninKbn_<% cwStr(xIdx) %>_<%= apintKaitoshaYouKaitoNum%>"
                     value="<%= apintKaitoshaYouKaitoNum%>" class="intKaitoKakuninKbn_<%= apintKaitoshaYouKaitoNum%> intKaitoKakuninKbn"
                    <% cwStr(cfCompareToChecked(aparrCommentInfo(P_CON_ANSWERER_KENGEN_MEISAIKBN, xIdx), apintKaitoshaYouKaitoNum)) %>
                    /><%cwStr(apstrKaitoshaYouKaitoName)%>
                </label>
                <label for="intKaitoKakuninKbn_<% cwStr(xIdx) %>_<%= apintKaitoshaYouKakuninNum%>">
                    <input type="radio" name="intKaitoKakuninKbn_<% cwStr(xIdx) %>" id="intKaitoKakuninKbn_<% cwStr(xIdx) %>_<%= apintKaitoshaYouKakuninNum%>"
                     value="<%= apintKaitoshaYouKakuninNum%>" class="intKaitoKakuninKbn_<%= apintKaitoshaYouKakuninNum%> intKaitoKakuninKbn"
                    <% cwStr(cfCompareToChecked(aparrCommentInfo(P_CON_ANSWERER_KENGEN_MEISAIKBN, xIdx), apintKaitoshaYouKakuninNum)) %>
                    /><%cwStr(apstrKaitoshaYouKakuninName)%>
                </label>
                <label for="intKaitoKakuninKbn_<% cwStr(xIdx) %>_<%= apintKaitoshaKakuninHuyoNum%>">
                    <input type="radio" name="intKaitoKakuninKbn_<% cwStr(xIdx) %>" id="intKaitoKakuninKbn_<% cwStr(xIdx) %>_<%= apintKaitoshaKakuninHuyoNum%>"
                     value="<%= apintKaitoshaKakuninHuyoNum%>" class="intKaitoKakuninKbn_<%= apintKaitoshaKakuninHuyoNum%> intKaitoKakuninKbn"
                    <% cwStr(cfCompareToChecked(aparrCommentInfo(P_CON_ANSWERER_KENGEN_MEISAIKBN, xIdx), apintKaitoshaKakuninHuyoNum)) %>
                    /><%cwStr(apstrKaitoshaKakuninHuyoName)%>
                </label>
                <input type="hidden" id="intMaster_KaitoKakuninKbn_<% cwStr(xIdx) %>" value="<%cwStr(aparrCommentInfo(P_CON_ANSWERER_KENGEN_MEISAIKBN, xIdx))%>">
            </td>
        </tr>
    <%Next%>
  </table>
  </div>
 <input type="hidden" id="hidKaitoshaSearchResult"   value="0" />
 <input type="hidden" id="hidKaitoshaCount"          value="<%= aparrCommentInfoCnt%>">
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidKaitoshaSearchResult" value="<% cwStr(apintResultCode) %>" />
<%
End Sub
%>
