<%@ Language=VBScript %>
<% Option Explicit %>
<!--Rev 25.4.11-->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="./kensaku.asp"-->
<!--#INCLUDE FILE="./meisai.asp"-->
<!--#INCLUDE FILE="./title.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 売上メニュー別入力：開始画面
'*  備考        :
'*  更新履歴    : Rev 11.7.5   新規作成 by 橋本
'*              : Rev 11.11.22 管理者ログイン時のバグ対応　by 土井
'*              : Rev 11.12.9  管理者の場合に更新が行えなくなるバグ修正 by 鈴木
'*              : Rev 12.5.9   ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 13.6.7   アイビー向け開発 A_日別ﾒﾆｭｰ登録時にｽﾄｱﾄﾞﾌﾟﾛｼｰｼﾞｬ(PG_売上出庫対象登録)を実行 by 江崎
'*              : Rev 13.7.31  検索結果表示時のマスタJOIN条件から原価を外す（マスタ原価の小数以下可によるエラーに対応） by 鈴木
'*              : Rev 15.1.5   メニュー部門を選択して検索してから更新を行った場合に選択メニュー部門以外の既存データが削除されるバグ修正 by 鈴木
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'*              : Rev 16.12.9  店舗ログイン時、MT_店舗選択表示の先頭行店舗を参照するバグ修正 by tamura
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*  			: Rev 24.8.8   V2A9-856 iOS17・Android13対応 by 高柳
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by 川﨑
'************************************************************************

'変数宣言
Dim apStrPhase            'ボタンアクション
Dim apStrStartMode        '開始モード
Dim apStrSearchFlg        '検索フラグ

'★画面遷移用に追加★
Dim apIntFcMode                 'FCモード(※当画面では『0』のみ 0:通常、1:ｼﾞｰ本部、2:ｻﾞｰ本部、3:SVR)
Dim apIntShoriMode              '処理モード (0:初期表示時、1:『検索実行』押下時)
Dim apIntTenpoKbn               '店舗区分(※当画面では『0』のみ 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apStrNextSearchExecuteFlg   '検索実行フラグ
'★画面遷移用に追加★

'SessionIDを設定
Session("PROCID") = "TAF130"

'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfSessionCheck_t() Then
    Response.End()
End If

'使用可能ユーザであるかどうかチェック
Call csCheckUseFunction(Session("PROCID"))

'初期処理へ
Call asMainInit()

'リセット用の値設定
If apStrPhase = "TAF" And Cstr(apstrNextSearchExecuteFlg) = "1" Then
  apLngResetTenpoIdx = apIntSelTenpoCd
  apStrResetUriage = Cstr(apStrSelYear) &  "/" & Cstr(Right("00" & apStrSelMonth,2)) & "/" & Cstr(Right("00" & apStrSelDate,2))
ElseIf apStrPhase = "" Then
  apLngResetTenpoIdx = ""
  apStrResetUriage   = Cstr(Left(apStrSysDate,4)) &  "/" & Cstr(Mid(apStrSysDate,6,2)) & "/" & Cstr(Right(apStrSysDate,2))
Else
  apLngResetTenpoIdx = Request("hidResetTenpoIdx")
  apStrResetUriage = Request("hidResetUriage")
End If

'PC(タブレット)またはスマートフォンか判定し、HTMLを作成
If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
  Call asMakeDefaultHTMLForSmartPhone()
Else
    Call asMakeDefaultHTML()
End If

Sub asMainInit()
'************************************************************************
'*  関数名      : Sub asMainInit()
'*  機能概要    : 初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xStrSql             'SQL
  Dim xIntCnt           '件数
  Dim xArrData()      'データ
  Dim xStrTo        '終点日
  
  apIntDefault_ErrCd = 0
  apStrPhase      = CStr(Request("hidPhase"))
  apStrStartMode  = CStr(Request("hidStartMode"))
  apLngKigyoCd    = CStr(Session("Wk_ComCd"))
  apIntKbn        = Session("Wk_ComType")
  apStrSearchFlg  = CStr(Request("hidSearchDispFlg"))
  apIntGyotaiCd   = Request("hidSelGyotaiCd")
  '店舗表示順
  apIntSelTenpoCd = Request("hidSelTenpoCd")
  '店舗コード
  apIntTenpoCd = Request("hidTenpoCd")

  '★共通引継値取得(画面遷移用に追加)★
  If Trim(CStr(Request("hidShoriMode"))) <> "" Then
    apIintShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
  End If
  If Trim(CStr(Request("hidFcMode"))) <> "" Then
    apIntFcMode = CInt(Trim(CStr(Request("hidFcMode"))))
  End If
  If Trim(CStr(Request("hidKitenDay"))) <> "" Then
    apStrKitenDay = CInt(Trim(CStr(Request("hidKitenDay"))))
  End If
  '★共通引継値取得(画面遷移用に追加)★
  
  '店舗ログインの場合、店舗コード設定
  If Session("Wk_ComType") = "4" Then
    apIntTenpoCd   = Session("Wk_BrcCD")
  End If
  
  'DB接続
  If cfConnectDatabase = False Then
    apIntDefault_ErrCd = SQL_NG
    Exit Sub
  End If
  
  '更新処理(更新ボタン押下時)
  If apStrPhase = P_CON_UPDATE Then
    'Wk更新データ取得
    Call asGetWkUpdateData()
    'WKテーブル更新
    If Not afWkUpdate() Then
      Exit Sub
    End If
    '既存データ取得
    If Not afSelect() Then
      Exit Sub
    End If
    
    'トランザクション
    objConn.BeginTrans  
    
    '既存データ削除
    If Not afDelete() Then
      Exit Sub
    End If
    'WKからデータ取得
    If Not afUpdateData() Then
      Exit Sub
    End If
    'データ登録
    If Not afUpdate() Then
      Exit Sub
    End If

    'コミット
    objConn.CommitTrans 
    
  End If
  
  '年度取得
  If Not afGetHiduke() Then
    Call cfCloseDatabase
    Exit Sub
  End If
  
  '検索条件設定
  If Not afSetSearchCondition() Then
    Call cfCloseDatabase
    Exit Sub
  End If
  
  '店舗を取得
  If Not afGetTenpo() Then
    Call cfCloseDatabase
    Exit Sub
  End If
  
  '業態を取得
  If Not afGetGyotai() Then
    Call cfCloseDatabase
    Exit Sub
  End If
  
  '店舗リストデータ存在チェック
  If Not cfIsExsistTenpoList(Cint(Right(Session("PROCID"),1)), apLngKigyoCd, Session("LOGONID"), 0, apStrKitenDay, False) Then
    apIntDefault_ErrCd = 2
    Exit Sub
  End If
  
  'メニュー部門リストデータ存在チェック
  If Not afIsExsistMenuBumonList() Then
    Call cfCloseDatabase()
    Exit Sub
  End If

  If apIntDefault_ErrCd = 0 And apStrPhase <> P_CON_UPDATE Then
    '明細取得(検索ボタン押下時)
    If apStrSearchFlg <> "0" And apStrSearchFlg <> "" Then
      Call asGetInitData()
      'Wkテーブル作成処理
      If Not afMakeWkTbl() Then
        Exit Sub
      End If
      '検索
      If Not afGetWkData() Then
        Exit Sub
      End If
      'WKテーブルの合計値取得
      If Not afWkGoukei() Then
        Exit Sub
      End If
      '前へ次へボタン設定
      Call asSetPreNextBtnDisp()
    End If    
  End If
  
  'データベース接続解除
  Call cfCloseDatabase()
  
  '更新ボタン設定
  If apStrPhase = "" or apStrPhase = P_CON_UPDATE or apBlnInputable Then
    apBlnImgUpdateVisible = "false"
  Else
    apBlnImgUpdateVisible = "true"
  End If
  
  '検索ボタン設定
  apBlnImgSearchVisible = "true"
  
End Sub

Sub asMakeDefaultHTML()
'************************************************************************
'*  関数名      : Sub asMakeDefaultHTML()
'*  機能概要    : 初期表示画面のHTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.5 新規作成 by 橋本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="format-detection" content="telephone=no">
<title>
<%= P_CON_TITLE %>
</title>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
<script type="text/javascript" src="<%= P_CON_JS_ECL %>"></script>
<%
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
Call csIncludeCommonJavascript_Ta()
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
Call csGetCookie
Call csSetCookie
Call csSetCookieDdown
%>
</head>
<%
If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = SQL_DATA_NONE Or _
        apIntDefault_ErrCd = SQL_DATA_DEL Or apIntDefault_ErrCd = "4" Or _
        apIntDefault_ErrCd = "9" Then
%>
<body onload="afjGetYoubi();<% If (apStrPhase = P_CON_SEARCH Or apStrPhase = P_CON_CHANGE) And _
                                    apIntDefault_ErrCd = "0" And Not apBlnInputable Then _
                                    Response.Write "document.frmMeisai.txtSuryo0.focus();"End If%>">
<%Else%>
<body>
<%End If %>
<div id="idDivMain">
    <div class="divHeader">
        <div class="divCommand">
        <%'コマンド用のASPファイルをインクルード%>
        <!--#INCLUDE FILE="command.asp"-->
        </div>
        <div class="divTitle" style="width:95%">
        <% 'タイトル部の表示
        Call asMakeTitleHTML() %>
        </div>
    </div>
    <% '明細部の表示 %>
    <div class="divMain">
        <%
        If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = SQL_DATA_NONE Or _
                apIntDefault_ErrCd = SQL_DATA_DEL Or apIntDefault_ErrCd = "4" Or _
                apIntDefault_ErrCd = "9" Then
            '検索条件
            Call asMakeKensakuHTML()
            '更新の場合
            If apStrPhase = P_CON_UPDATE Then
                If apIntDefault_ErrCd = "4" Then
                    '更新しませんでした
                    Call asDisplayMsg(4)
                ElseIf apIntDefault_ErrCd = "0" Then
                    '正常終了メッセージ
                    Call asDisplayMsg(5)
                Else
                    Call asDisplayMsg(apIntDefault_ErrCd)
                End If
                '検索の場合
            ElseIf apStrSearchFlg = "1" Then
                If apIntDefault_ErrCd = "0" Then
                    '明細データ
                    %>
                    <div id="divMeisai" style="width:900px">
                    <%Call asMakeMeisaiHTML()%>
                    </div>
                    <%
                Else
                    Call asDisplayMsg(apIntDefault_ErrCd)
                End If
            End If
        Else 
            'エラーメッセージ
            Call asDisplayMsg(apIntDefault_ErrCd) 
        End If
        %>
    </div>
</div>
<%
'POPUP 店舗検索画面
Call csCreateTenpoSearchHtml()
Call csCommonDivHtml()
Call csCommonAjaxWaitHtml()
%>
</body>
<script Language="JavaScript">
<!--
/**
 * 初期ロード処理
 */
$(document).ready(function(){
    // コマンドボタン表示制御
    $("#imgSearch").toggle(<%= apBlnImgSearchVisible %>);
    $("#imgRtn").toggle(<%= apBlnImgRtnVisible %>);
    $("#imgUpdate").toggle(<%= apBlnImgUpdateVisible %>);
});
-->
</script>
</html>
<%
End Sub

Sub asMakeDefaultHTMLForSmartPhone()
'************************************************************************
'*  関数名      : Sub asMakeDefaultHTMLForSmartPhone()
'*  機能概要    : 初期表示画面のHTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.5 新規作成 by 橋本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="format-detection" content="telephone=no">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<title>
<% = P_CON_TITLE %>
</title>
<script type="text/javascript" src="<%= P_CON_JS_ECL %>"></script>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
<%
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
Call csIncludeCommonJavascript_Ta()
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
Call csGetCookie
Call csSetCookie
Call csSetCookieDdown 
Call csCommonAjaxWaitHtml()
%>
</head>
<% If apIntDefault_ErrCd = "0" Then %>
<body onload="afjGetYoubi();<% If (apStrPhase = P_CON_SEARCH Or apStrPhase = P_CON_CHANGE) And apIntDefault_ErrCd = "0" And Not apBlnInputable Then Response.Write "document.frmMeisai.txtSuryo0.focus();" %>">
<% Else %>
<body>
<% End If %>
<div id="idDivMain">
    <div class="divHeader">
        <div class="divCommand">
            <%'コマンド用のASPファイルをインクルード%>
            <!--#INCLUDE FILE="command.asp"-->
            </div>
            <div class="divTitle" style="width:95%">
            <%'タイトル部の表示
            Call asMakeTitleHTMLForSmartPhone() %>
        </div>
    </div>
    <% '明細部の表示 %>
    <div class="divMain">
        <%
        If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = SQL_DATA_NONE Or apIntDefault_ErrCd = SQL_DATA_DEL Or apIntDefault_ErrCd = "4" Or apIntDefault_ErrCd = "9" Then
            '検索条件
            Call asMakeKensakuHTMLForSmartPhone()
            '更新の場合
            If apStrPhase = P_CON_UPDATE Then
                If apIntDefault_ErrCd = "4" Then
                    '更新しませんでした
                    Call asDisplayMsg(4)
                ElseIf apIntDefault_ErrCd = "0" Then
                    '正常終了メッセージ
                    Call asDisplayMsg(5)
                Else
                    Call asDisplayMsg(apIntDefault_ErrCd)
                End If
            '検索の場合
            ElseIf apStrSearchFlg = "1" Then
                If apIntDefault_ErrCd = "0" Then
                    '明細データ
                    %>
                    <div id="divMeisai" style="width:96%;padding-left:2%;padding-right:2%">
                        <%Call asMakeMeisaiHTMLForSmartPhone()%>
                    </div>
                    <%
                Else
                    Call asDisplayMsg(apIntDefault_ErrCd)
                End If
            End If
        Else 
            'エラーメッセージ
            Call asDisplayMsg(apIntDefault_ErrCd) 
        End If
        %>
    </div>
    <%
    'POPUP 店舗検索画面
    Call csCommonDivHtml_NoFrame()
    Call csCreateTenpoSearchHtml_NoFrame()
    %>
</div>
</body>
<script Language="JavaScript">
<!--
/**
 * 初期ロード処理
 */
$(document).ready(function(){
    // コマンドボタン表示制御
    $("#imgSearch").toggle(<%= apBlnImgSearchVisible %>);
    $("#imgRtn").toggle(<%= apBlnImgRtnVisible %>);
    $("#imgUpdate").toggle(<%= apBlnImgUpdateVisible %>);
});
-->
</script>
</html>
<%
End Sub
%>

