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
'*  ファイル名  : kensakuLoad_meisai_uriagemeisai_jiseki.asp
'*  機能概要    : 売上明細・売上実績再取得処理時(最新実績反映ボタン押下時)のajax処理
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
    apblnUriageInfoInputKengen  = apRequestDataMap.GetBool("hidUriageInfoInputKengen")
    apblnCommentInfoInputKengen = apRequestDataMap.GetBool("hidCommentInfoInputKengen")
    apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)
    apintTenpoKbn               = apRequestDataMap.GetInt("idSelect_Common_TenpoKubun",G_CON_TENPO_KBN_ALL)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintGatsudoFlg             = apRequestDataMap.GetInt("intGatsudoFlg",0)
    apintKessanDay              = apRequestDataMap.GetStr("intKessanDay")
    apintCategoryHaneiPressedFlg= apRequestDataMap.GetInt("intPressedMasterHaneiFlg",0)
	apblnHeitenTenpoFlg         = apRequestDataMap.GetBool("hidblnHeitenTenpoFlg")
	
	'--------------------------------------------------------
    ' 初期値設定
    '--------------------------------------------------------
    apintResultCode              = G_CON_RESULT_CODE_SUCCESSFUL
    apblnCategoryDataFlg         = False

    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    If Not asMain_MeisaiSearch() Then
        If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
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
       '売上情報部：売上明細・売上実績
       Call asCreateHtml_UriageInfo_UriageMeisaiJisseki()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing

Function asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Function asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
	asMain_MeisaiSearch = False
	Dim xGyotaiCd
	Dim xTenpoCd
	Dim xIdx

    '--------------------------------------------------------
    ' カテゴリの表示判断
    '--------------------------------------------------------
    If Not afGetDisplayCategory() Then
        Exit Function
    End If

    '--------------------------------------------------------
    '週(開始日・終了日)、月(開始日・終了日)取得
    '--------------------------------------------------------
    If Not afGetWeekStart() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' 売上情報部　実績項目列数取得 (列数：apintJissekiKomoku_ColNum)
    '--------------------------------------------------------
    If Not afGetCategoryInfo_JissekiKomoku_ColNum() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' ワークテーブルの削除
    '--------------------------------------------------------
    If Not afDeleteWk() Then
        Exit Function
    End If
    
    For xIdx = 0 To aparrDispCategoryCnt - 1
        Select Case Cint(aparrDispCategory(0,xIdx))
        Case 0
            If apintCategoryHaneiPressedFlg = 1 Then
                '--------------------------------------------------------
                ' カテゴリ項目の取得(明細設定F：企業設定、業態設定、店舗設定)
                '--------------------------------------------------------
                If Not afGetCategory_MeisaiSetteiF(xGyotaiCd, xTenpoCd) Then
                    Exit Function
                End If

                '--------------------------------------------------------
                ' カテゴリ項目を取得(明細設定F)
                ' ※取得件数：apintUriageMeisaiInfoCnt、格納配列：aparrUriageMeisaiInfo
                '--------------------------------------------------------
                If Not afGeUriageMeisaiInfo_MeisaiSetF(xGyotaiCd, xTenpoCd) Then
                    Exit Function
                End If
            Else
                '--------------------------------------------------------
                ' 売上情報部　カテゴリ情報(売上明細)取得
                '--------------------------------------------------------
                If Not afGetCategoryInfo_UriageMeisai() Then
                    Exit Function
                End If
            End If
        Case Else
            '--------------------------------------------------------
	        ' 売上情報部　カテゴリ情報(実績項目)
	        '--------------------------------------------------------
	        If Not afGetCategoryInfo_JissekiKomoku(Cint(aparrDispCategory(0,xIdx))) Then
	            Exit Function
	        End If
        End Select
    Next
    asMain_MeisaiSearch = True
    
End Function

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
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
