<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.11.29 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="./kensaku.asp"-->
<!--#INCLUDE FILE="./meisai.asp"-->
<!--#INCLUDE FILE="./error.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 売上客層別入力：開始画面
'*  備考        :
'*  更新履歴    : Rev 11.7.27 新規作成 by 橋本
'*              : Rev 11.12.9 管理者の場合に更新が行えなくなるバグ修正 by 鈴木
'*              : Rev 13.5.30 「金額」追加対応 by 佐藤
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 19.10.25 No.19_035  ios12,android9対応(s-978) by 小川
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************
'定数宣言
Const P_CON_TITLE = "売上客層別入力"
Const P_CON_UPDATE = "UPDATE"
Const P_CON_SEARCH = "SEARCH"
Const P_CON_CHANGE = "CHANGE"
Const P_CON_LOG_NAME = "taf140"
Const P_CON_URL = "../taf140/default.asp"

'変数宣言
Dim apStrPhase            'ボタンアクション
Dim apStrStartMode        '開始モード
Dim apStrSearchFlg        '検索フラグ
Dim apStrSelGyotaiCd      '業態コード

'★画面遷移用に追加★
Dim apIntFcMode                'FCモード(※当画面では『0』のみ 0:通常、1:ｼﾞｰ本部、2:ｻﾞｰ本部、3:SVR)
Dim apIntShoriMode             '処理モード (0:初期表示時、1:『検索実行』押下時)
Dim apStrNextSearchExecuteFlg  '検索実行フラグ
'★画面遷移用に追加★

'SessionIDを設定
Session("PROCID") = "TAF140"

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

Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  引数        : 
'*  備考		  :
'*	更新履歴	: Rev 11.7.27 新規作成 by 橋本
'************************************************************************
  Dim xStrSql           'SQL
  Dim xIntCnt           '件数
  Dim xArrData()        'データ
  Dim xStrTo            '終点日
  
  apIntDefault_ErrCd = 0
  apStrPhase      = CStr(Request("hidPhase"))
  apStrStartMode  = CStr(Request("hidStartMode"))
  apLngKigyoCd    = CStr(Session("Wk_ComCd"))
  apIntKbn        = Session("Wk_ComType")
  apStrSearchFlg  = CStr(Request("hidSearchDispFlg"))
  '店舗表示順
  apIntSelTenpoCd   = Request("selTenpoList")
  '店舗コード
  apIntTenpoCd = Request("hidTenpoCd")
  '売上日
  apStrDate = Request("hidUriageBi")
  
  'システム年月日取得(yyyy/mm/dd)
  apStrSysDate = Left(cfSetDatetime(),10)
  'システム年
  apStrSelYear = Left(apStrSysDate,4)
  'システム月
  apStrSelMonth = Mid(apStrSysDate,6,2)
  'システム日
  apStrSelDate = Right(apStrSysDate,2)
  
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
    apIntTenpoCd = Session("Wk_BrcCD")
  End If
  
  'DB接続
  If Not cfConnectDatabase() Then
    apIntDefault_ErrCd = SQL_NG
    Exit Sub
  End If
  
  '更新処理(更新ボタン押下時)
  If apStrPhase = P_CON_UPDATE Then
  
    '既存データ取得
    If Not afSelect() Then
      Exit Sub
    End If
    
    '客層データ取得
    If Not afGetKyakusou() Then
      Exit Sub
    End If
    
    'トランザクション
    objConn.BeginTrans	
    
    '既存データ削除
    If Not afDelete() Then
      Exit Sub
    End If
    
    'データ登録
    If Not afUpdate() Then
      Exit Sub
    End If
    
    'コミット
    objConn.CommitTrans
    
  End If
  
  '決算日情報を取得(店舗リストデータ作成用)
  If Not afGetHiduke() Then
    Call cfCloseDatabase()
    Exit Sub
  End If
  
  '検索条件設定
  If Not afSetSearchCondition() Then
    Call cfCloseDatabase
    Exit Sub
  End If
  
  '店舗を取得
  If Not afGetTenpo() Then
    Call cfCloseDatabase()
    Exit Sub
  End If
  
  '店舗リストデータ存在チェック
  If Not cfIsExsistTenpoList(Cint(Right(Session("PROCID"),1)), apLngKigyoCd, Session("LOGONID"), 0, apStrKitenDay, False) Then
    apIntDefault_ErrCd = 2
    Exit Sub
  End If
  
  '客層データ取得
  If Not afGetKyakusou() Then
    apIntDefault_ErrCd = 3
    Exit Sub
  End If

  If apIntDefault_ErrCd = 0 And apStrPhase <> P_CON_UPDATE Then
    '明細取得(検索ボタン押下時)
    If apStrSearchFlg <> "0" And apStrSearchFlg <> "" Then
      Call asGetInitData()
      Call asGetData()
    End If
  End If
  
  'データベース接続解除
  Call cfCloseDatabase()
  
  '更新ボタン設定
  If apStrPhase = "" Or apStrPhase = P_CON_UPDATE Or apBlnInputable Then
    apBlnImgUpdateVisible = "false"
  Else
    apBlnImgUpdateVisible = "true"
  End If
  
  '検索ボタン設定
  apBlnImgSearchVisible = "true"
  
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

End Sub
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
    <% Call csIncludeCommonCssHtmlHeader()
       Call csIncludeCommonJavascriptHtmlHeader()
       Call csIncludeCommonJavascript_Ta()
       Call csIncludeTenpoSelectHeader()
       Call csIncludeTenpoSearchHeader()
       Call csGetCookie
       Call csSetCookie
       Call csSetCookieDdown %>
  </head>
    <% If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = "4" Or _
          apIntDefault_ErrCd = SQL_DATA_NONE Or apIntDefault_ErrCd = SQL_DATA_DEL Or _
          apIntDefault_ErrCd = "7" Then %>
    <body onload="afjGetYoubi()">
    <% Else %>
    <body>
    <% End If %>
    <div id="idDivMain">
      <div class="divHeader">
        <div class="divCommand">
        <% 'コマンド用のASPファイルをインクルード %>
        <!--#INCLUDE FILE="./command.asp"-->
        </div>
        <div class="divTitle" style="width:95%">
        <% 'タイトル用のASPファイルをインクルード %>
        <!--#INCLUDE FILE="./title.asp"-->
        </div>
      </div>
      <% '明細部の表示 %>
      <div class="divMain">
      <% If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = "4" Or _
            apIntDefault_ErrCd = SQL_DATA_NONE Or apIntDefault_ErrCd = SQL_DATA_DEL Or _
            apIntDefault_ErrCd = "7" Then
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
               Call asMakeMeisaiHTML()
             Else
               Call asDisplayMsg(apIntDefault_ErrCd)
             End If
           End If
         Else 
           'エラーメッセージ
           Call asDisplayMsg(apIntDefault_ErrCd) 
         End If %>
      </div>
    </div>
    <% 'POPUP 店舗検索画面
       Call csCommonDivHtml()
       Call csCreateTenpoSearchHtml()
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