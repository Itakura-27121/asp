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
	apintCommentInsertUpdateFlg = apRequestDataMap.GetStr("intCommentInsertUpdateFlg")
    '▼権限項目設定明細区分取得時必要項目
    apintSearchKengenSetKbn     = apRequestDataMap.GetInt("intSearchKengenSetKbn",0)
	aplngSearchKigyoCD          = apRequestDataMap.GetLng("lngSearchKigyoCD",0)
	apstrSearchUserID           = apRequestDataMap.GetStr("strSearchUserID")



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
    If apintCommentInsertUpdateFlg = "0" Then
        If Not  asMain_registLayer() Then
            apintKengenMeisaiKbn = P_CON_KENGENMEISAI_KAITO_KAKUNIN_KAKUNINHUYO
        End If
    End If
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateHtml_MeisaiSearch()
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
    
    If apintSearchKengenSetKbn = 1 Then
    '売上入力者宛
        apintKengenMeisaiKbn = P_CON_KENGENMEISAI_KAITO_KAKUNIN_KAKUNINHUYO
    Else
    '回答者宛
	    '--------------------------------------------------------
	    ' コメント情報部　回答者権限取得
	    ' ※取得件数：aparrCommentInfoCnt、格納配列：aparrCommentInfo
	    '--------------------------------------------------------
	    If Not afGetCommentInfo_Kengen(aplngSearchKigyoCD, apstrSearchUserID) Then
	        Exit Function
	    End If
	    
	    If aparrCommentInfoCnt = 0 Then
	        apintKengenMeisaiKbn = P_CON_KENGENMEISAI_KAITO_KAKUNIN_KAKUNINHUYO
	    Else
	        apintKengenMeisaiKbn = aparrCommentInfo(P_CON_ANSWERER_KENGEN_MEISAIKBN, 0)
	    End If
    End If

    asMain_registLayer = True

End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"intKomokuSettingKbn" : <% cwStr(apintKengenMeisaiKbn) %>
}
<%
End Sub
%>
