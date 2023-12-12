<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 23.11.17 -->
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
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="./error.asp"-->
<!--#INCLUDE FILE="./kensaku.asp"-->
<!--#INCLUDE FILE="./meisai.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 日別売上予算入力：開始画面
'*  備考        : ※2021/12/01に本番環境のソースで上書き
'*              : これにより、「Rev 18.4.11 No.17_016 売上データアップロード(s-582)」の修正を破棄
'*              : 参照したい場合はそれ以前とのソース差分を比較する事
'*  更新履歴    : Rev 11.6.24 新規作成 by 橋本
'*              : Rev 12.11.16 iOS6,Android4対応 by 高木
'*              : Rev 13.2.27 A_日別売上予算F.売上年度が正しく登録されないバグ修正 by 神田
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 16.3.29  No.16_006 InputNumber追加対応 by 末永
'*              : Rev 21.6.22  No.256 月別売上予算入力(help-6774) by 鈴木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21&23 by 吉村
'*              : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
'定数宣言
Const P_CON_TITLE = "日別売上予算入力"
Const P_CON_TITLE_UPLOAD = "予算アップロード"
Const P_CON_LINK = "月別売上予算入力"
Const P_CON_UPDATE = "UPDATE"
Const P_CON_SEARCH = "SEARCH"
Const P_CON_UPLOAD = "UPLOAD"
Const P_CON_DOWNLOAD = "DOWNLOAD"
Const P_CON_LOG_NAME = "taf260"
Const P_CON_KINGAKU = "金額"
Const P_CON_KYAKUSU = "客数"
Const P_CON_URL = "../taf260/default.asp"

'変数宣言
Dim apStrDetail           'エラー内容
Dim apStrPhase
Dim apStrStartMode
Dim apStrSearchFlg
Dim apIntUpload_ErrCd
Dim apStrNextSearchExecuteFlg

'SESSIONIDを設定
SESSION("PROCID") = "TAF260"

'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfSessionChk() Then
  Response.End()
end if

'使用可能ユーザであるかどうかチェック
Call csCheckUseFunction(SESSION("PROCID"))
    
Call asMain_Init()

Sub asMain_Init()
'************************************************************************
'*  関数名      : Sub asMain_Init()
'*  機能概要    : 初期処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 11.6.24 新規作成 by 橋本
'*              : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************  
  apIntDefault_ErrCd = 0
  apStrPhase         = CStr(Request("hidPhase"))
  apStrStartMode     = CStr(Request("hidStartMode"))
  apLngKigyoCd       = CStr(Session("Wk_ComCd"))
  apStrSearchFlg     = CStr(Request("hidSearchDispFlg"))
  apStrBackURL       = "../" & LCase(SESSION("PROCID")) & "/default.asp"
  apIntKBN           = 0
  
  If Cstr(Request("resultUpload")) <> "" Then
    apIntDefault_ErrCd = 7
    apIntUpload_ErrCd = Cstr(Request("resultUpload"))
    Exit Sub
  End If
  
  If apStrPhase = P_CON_DOWNLOAD Then
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear()
    Response.AddHeader "Content-Disposition","filename=yosan.csv"
    Response.AddHeader "Content-Type","text/csv;charset=iso-8859-1"
    Response.ContentType = "application/x-download"
    Response.Write "企業CD,店舗CD,売上日,客数,金額"
    Response.Flush()
    Response.End()
  End If
    
  If Session("Wk_ComType") = "4" Then
    apIntTenpoCd = Session("wk_BrcCD")
    apStrSelTenpoName = Session("wk_BrcName")
  End If
  
  'DB接続
  If Not cfConnectDatabase Then
    apIntDefault_ErrCd = SQL_NG
    Exit Sub
  End If
  
  '更新
  If apStrPhase = P_CON_UPDATE Then
    Call asSetSearchCondition()
    If Not afDataTouroku Then
      Exit Sub
    End If
  End If
        
  '年度を取得
  If Not afGetHiduke() Then
    Call cfCloseDatabase
    Exit Sub
  End If
  
  '検索条件設定
  Call asSetSearchCondition()
  
  '店舗を取得
  If Not afGetTenpo() Then
    Call cfCloseDatabase
    Exit Sub
  End If
  
  '店舗リストデータ存在チェック
  If Not cfIsExsistTenpoList(Cint(Right(Session("PROCID"),1)), apLngKigyoCd, Session("LOGONID"), 0, apStrKitenDay, False) Then
    apIntDefault_ErrCd = 2
    Exit Sub
  End If
  
  If apIntDefault_ErrCd = 0 Then
    '明細を取得(検索ボタン押下時)
    If apStrSearchFlg <> "0" And apStrSearchFlg <> "" Then
      '店舗情報取得
      Call afGetTenpoInfo
      If afGetInitData() Then
        Call asGetM_Data()
      End If
    End If    
  End If
  
  'データベース接続解除
  Call cfCloseDatabase
  
  '更新ボタン設定
  If apStrPhase = "" or apStrPhase = P_CON_UPDATE or apStrPhase = P_CON_UPLOAD Then
    apBlnImgUpdateVisible = "false"
  Else
    apBlnImgUpdateVisible = "true"
  End If
  
  '検索ボタン設定
  If apStrPhase = P_CON_UPLOAD Then
    apBlnImgSearchVisible = "false"
  Else
    apBlnImgSearchVisible = "true"
  End If
  
  'ファイルアップロード系ボタン設定
  If Session("Wk_ComType") = "3" Then
    If apStrPhase = P_CON_UPLOAD Then
      apBlnImgSearchAgainVisible = "true"
    Else
      apBlnImgSearchAgainVisible = "false"
    End If
    If Request("hidDispCount") = ""  Or Request("hidDispCount") = "0" Then
      apBlnImgFileDLVisible = "true"
      apBlnImgUpLoadVisible = "true"
    Else
      apBlnImgFileDLVisible = "false"
      apBlnImgUpLoadVisible = "false"
    End If
  End If
  
  'リセット用の値設定
  If apStrPhase = "TAF240" Or apStrPhase = "TAF270" Then
    apStrResetSelNendo  = apStrSelNendo
    apStrResetSelMonth  = apStrSelMonth
    apStrResetRdoJyoken = apStrRdoJyoken
    apIntResetTenpoIdx  = apStrSelTenpo
  ElseIf apStrPhase = "" Then
    apStrResetSelNendo  = apStrNendo
    apStrResetSelMonth  = Cint(Right(apStrGetudo,2))
    apStrResetRdoJyoken = "1"
    apIntResetTenpoIdx = ""
  Else
    apStrResetSelNendo  = Request("hidResetNendo")
    apStrResetSelMonth  = Request("hidResetMonth")
    apStrResetRdoJyoken = Request("hidResetRdoJyoken")
    apIntResetTenpoIdx = Request("hidResetTenpoIdx")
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
    <%  Call csIncludeCommonCssHtmlHeader()
        Call csIncludeCommonJavascriptHtmlHeader()
        Call csIncludeCommonJavascript_Ta()
        Call csIncludeTenpoSelectHeader()
        Call csIncludeTenpoSearchHeader()
        Call csGetCookie
        Call csSetCookie
        Call csSetCookieDdown
        Call csCommonDivHtml() %>
    </head>
    <body<% If apStrPhase = P_CON_SEARCH And apIntDefault_ErrCd = "0" Then _
    Response.Write " onload=document.getElementById('txtTouYosan0').focus();" %>>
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
      <div class="divMain">
      <% '明細部の表示
         If apStrPhase = P_CON_UPLOAD Then 
         'ファイルアップロード用のASPファイルをインクルード %>
         <!--#INCLUDE FILE="./upload.asp"-->
      <% Else
          If apIntDefault_ErrCd <> 0  And apIntDefault_ErrCd <> 5 Then
            'エラーメッセージ
            Call asDisplayMsg(apIntDefault_ErrCd)
          Else
            '検索条件入力欄
            Call asMakeKensakuHTML()
            '更新の場合
            If apStrPhase = P_CON_UPDATE Then          
              If apIntDefault_ErrCd = 0 Then
                '正常終了メッセージ
                Call asDisplayMsg(3)
              Else
                Call asDisplayMsg(apIntDefault_ErrCd)
              End If
              '検索の場合
            ElseIf apStrSearchFlg = "1" Then
              If apIntDefault_ErrCd = 0 Then
                '明細データ
                Call asMakeMeisaiHTML()
              Else
                Call asDisplayMsg(apIntDefault_ErrCd)
              End If
            End If
          End If 
        End If %>
      </div>
      <% 'POPUP 店舗検索画面
        Call csCreateTenpoSearchHtml() %>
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
      $("#imgSearchAgain").toggle(<%= apBlnImgSearchAgainVisible %>);
      $("#imgFileDL").toggle(<%= apBlnImgFileDLVisible %>);
      $("#imgUpLoad").toggle(<%= apBlnImgUpLoadVisible %>);
    });
    
    <% If apStrPhase <> P_CON_UPLOAD And (apIntDefault_ErrCd = 0 Or apIntDefault_ErrCd = 5) Then %>
    asjSetCondition();
    <% End If %>
    
    //ブラウザの戻るボタンを無効化
    history.forward();
    -->
  </script>
</html>
