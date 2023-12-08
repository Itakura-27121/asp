<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 23.11.17 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/gyotai/GyotaiSelect_js.asp"-->

<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="./kensaku.asp"-->
<!--#INCLUDE FILE="./meisai.asp"-->
<!--#INCLUDE FILE="./error.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 月別売上比率入力：開始画面
'*  備考        :
'*  更新履歴    : Rev 11.6.6 新規作成 by 橋本
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21&23 by 吉村
'*              : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
'定数宣言
Const P_CON_TITLE = "月別売上比率入力"
Const P_CON_LINK = "月別売上予算入力"
Const P_CON_UPDATE = "UPDATE"
Const P_CON_SEARCH = "SEARCH"
Const P_CON_LOG_NAME = "taf250"
Const P_CON_KINGAKU = "金額"
Const P_CON_KYAKUSU = "客数"
Const P_CON_URL = "../taf250/default.asp"

'変数宣言
Dim apStrPhase            'ボタンアクション
Dim apStrStartMode        '開始モード
Dim apStrSearchFlg        '検索フラグ
Dim apStrSelGyotaiCd      '業態コード
Dim apStrNextSearchExecuteFlg   '検索実行フラグ

'SESSIONIDを設定
SESSION("PROCID") = "TAF250"

'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfSessionCheck_t() Then
  Response.End()
End If

'使用可能ユーザであるかどうかチェック
Call csCheckUseFunction(SESSION("PROCID"))

'初期処理へ
Call asMainInit()

Sub asMainInit()
'************************************************************************
'*  関数名      : Sub asMainInit()
'*  機能概要    : 初期処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 11.6.6 新規作成 by 橋本
'*              : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xStrSql       'SQL
  Dim xIntCnt       '件数
  Dim xArrData()    'データ
  Dim xStrTo        '終点日
  
  apIntDefault_ErrCd = 0
  apStrPhase         = CStr(Request("hidPhase"))
  apStrStartMode     = CStr(Request("hidStartMode"))
  apLngKigyoCd       = CStr(Session("Wk_ComCd"))
  apStrSearchFlg     = CStr(Request("hidSearchDispFlg"))
  apStrBackUrl       = "../" & LCase(SESSION("PROCID")) & "/default.asp"
  
  'DB接続
  If cfConnectDatabase = False Then
    apIntDefault_ErrCd = SQL_NG
    Exit Sub
  End If
  
  '更新処理(更新ボタン押下時)
  If apStrPhase = P_CON_UPDATE Then
    '店舗情報取得
    If Request("rdoTanni") = "2" Then
      Call asGetTenpoInfo
    End If
    Call asSetSearchCondition()
    If Not afDataTouroku Then
      Exit Sub
    End If
  End If
      
  '年度取得
  If Not afGetHiduke() Then
    Call cfCloseDatabase
    Exit Sub
  End If
    
  '---*---*---業態取得(開始)---*---*---*---*---*---   
    
  '閉店の基点日を取得
  Call csGetGetudoDate(Mid(apStrSysDate,1,7), apStrKessanD, apIntGetudoFlg, apStrKitenDay, xStrTo)

  '店舗一覧をワークに登録
  If Not cfCheckSelectBoxMaster(CInt(Right(Session("PROCID"),1)), apLngKigyoCd, Session("LOGONID"), False) Then
    apIntDefault_ErrCd = SQL_NG
    Call cfCloseDatabase
    Exit Sub    
  End If
  
  '業態リストデータ存在チェック
  If Not cfIsExsistGyotaiList(CInt(Right(Session("PROCID"),1)), apLngKigyoCd, Session("LOGONID"), 9, apStrKitenDay, False) Then
    apIntDefault_ErrCd = 2
    Call cfCloseDatabase
    Exit Sub
  End If

  '店舗リストデータ存在チェック
  If Not cfIsExsistTenpoList(CInt(Right(Session("PROCID"),1)), apLngKigyoCd, Session("LOGONID"), 9, apStrKitenDay, False) Then
    apIntDefault_ErrCd = 5
    Call cfCloseDatabase
    Exit Sub
  End If
  
  '---*---*---業態取得(終了)---*---*---*---*---*---
  
  '検索条件設定
  Call asSetSearchCondition()
  
  '店舗取得
  If Not afGetTenpo() Then
    Call cfCloseDatabase
    Exit Sub
  End If

  If apIntDefault_ErrCd = 0 Then
    '明細取得(検索ボタン押下時)
    If apStrSearchFlg <> "0" And apStrSearchFlg <> "" Then
      '店舗情報取得
      If apIntTransFlg = 1 Or apStrRdoTanni = "2" Then
        Call afGetTenpoInfo
      End If
      '店舗単位テーブル存在チェック
      If apIntTransFlg = 1 Then
         Call afExistM_TsukibetsuUriageHiritsuTenpoTanni
      End If
      Call asGetInitData
      Call afGetM_Data
    End If    
  End If
  
  'データベース接続解除
  Call cfCloseDatabase
  
  '更新ボタン設定
  If apStrPhase = "" or apStrPhase = P_CON_UPDATE Then
    apBlnImgUpdateVisible = "false"
  Else
    apBlnImgUpdateVisible = "true"
  End If
  
  '検索ボタン設定
  apBlnImgSearchVisible = "true"
  
  'リセット用の値設定
  If apStrPhase = "TAF240" Then
    apStrResetSelNendo  = apStrSelNendo
    apStrResetRdoJyoken = apStrRdoJyoken
    apStrResetRdoTanni  = apStrRdoTanni
    apIntResetGyotaiCd  = Right("00000000" & apLngKigyoCd, 8) & Right("0000" & apStrSelGyotai, 4) 
  ElseIf apStrPhase = "" Then
    apStrResetSelNendo   = apStrNendo
    apStrResetRdoJyoken = "1"
    apStrResetRdoTanni  = "1"
    apIntResetGyotaiCd = ""
  Else
    apStrResetSelNendo  = Request("hidResetNendo")
    apStrResetRdoJyoken = Request("hidResetRdoJyoken")
    apStrResetRdoTanni  = Request("hidResetRdoTanni")
    apIntResetGyotaiCd  = Request("hidResetGyotaiCd")
  End If
End Sub
%>

<html>
  <head>
    <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
    <meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
    <meta name="format-detection" content="telephone=no">
    <title>
    <% = P_CON_TITLE %>
    </title>
    <link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
    <% Call csIncludeCommonCssHtmlHeader()
       Call csIncludeCommonJavascriptHtmlHeader()
       Call csIncludeCommonJavascript_Ta()
       Call csIncludeGyotaiSelectHeader()
       Call csIncludeTenpoSelectHeader()
       Call csIncludeTenpoSearchHeader()
       Call csGetCookie
       Call csSetCookie
       Call csSetCookieDdown %>
  </head>
  <body<% If apStrPhase = P_CON_SEARCH And apIntDefault_ErrCd = "0" Then Response.Write " onload=document.getElementById('txtUriage_This0').focus();" %>>
    <div id="idDivMain">
      <div class="divHeader">
        <div class="divCommand">
        <%'コマンド用のASPファイルをインクルード%>
        <!--#INCLUDE FILE="command.asp"-->
        </div>
        <div class="divTitle" style="width:95%">
        <%'タイトル用のASPファイルをインクルード%>
        <!--#INCLUDE FILE="title.asp"-->
        </div>
      </div>
      <% '明細部の表示 %>
      <div class="divMain">
      <% If apIntDefault_ErrCd <> 0 And apIntDefault_ErrCd <> 4 Then
           'エラーメッセージ
           Call asDisplayMsg(apIntDefault_ErrCd)
         Else
           '検索条件
           Call asMakeHTML()
           '更新の場合
           If apStrPhase = P_CON_UPDATE Then
             '正常終了メッセージ
             Call asDisplayMsg(3)
             '検索の場合
           ElseIf apStrSearchFlg = "1" Then
             '明細データ
             Call asMakeMeisaiHTML
           End If
         End If %>
      </div>
      <%'ポップアップ時背景 & カレンダー%>
      <%Call csCommonDivHtml()%>

      <%'【POPUP】店舗検索画面%>
      <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
      <input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
      <%Call csCreateTenpoSearchHtml()%>
    </div>
  </body>
  <script Language="JavaScript">
  <!--
    /**
     * 初期ロード処理
     */
    $(document).ready(function()
    {
      // コマンドボタン表示制御
      $("#imgSearch").toggle(<%= apBlnImgSearchVisible %>);   
      $("#imgRtn").toggle(<%= apBlnImgRtnVisible %>);
      $("#imgUpdate").toggle(<%= apBlnImgUpdateVisible %>);
      asOnClickRdoTanni($("input[name='rdoTanni']:checked").val());
    });
    
    <% If apIntDefault_ErrCd = 0 Or apIntDefault_ErrCd = 4 Then %>
    asjSetCondition();
    <% End If %>
    //ブラウザの戻るボタンを無効化
    history.forward();
  
  -->
  </script>
</html>