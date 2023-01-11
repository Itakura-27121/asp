<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="command_js.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="meisai_execute.asp"-->
<!--#INCLUDE FILE="error.asp"-->

<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.19 新規作成 by 井上
'*               : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
%>

<%
'定数宣言
Const P_CON_TITLE = "小口現金入金入力"
Const P_CON_DEFAULT = "DEFAULT"
Const P_CON_SEARCH  = "SEARCH"
Const P_CON_UPDATE  = "UPDATE"

'変数宣言
Dim apStrPhase            'ボタンアクション

'セッション情報
Dim aplngLogonKigyoCd
Dim aplngTenpoCd
Dim apintFcMode
Dim apstrLogonUserId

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

'画面表示
Call asCreateDefaultHtml()


Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  引数        : 
'*  備考		:
'*	更新履歴	: Rev 12.12.19 新規作成 by 井上
'*           : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
  Dim xTemp
  
  
  apIntDefault_ErrCd = 0
  
  'ｾｯｼｮﾝ値の取得
  aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
  aplngTenpoCd	    = CLng(Trim(CStr(Session("wk_BrcCD"))))
  apintFcMode       = CInt(Right(Session("PROCID"),1))
  apstrLogonUserId  = Session("LOGONID")

  'システム年月日取得(yyyy/mm/dd)
  apStrSysDate = Left(cfSetDatetime(),10)

  apStrPhase = Trim(CStr(cfNullToDefault(Request("hidPhase"),P_CON_DEFAULT)))
    
  'DB接続
  If Not cfConnectDatabase() Then
    apIntDefault_ErrCd = 99
    Exit Sub
  End If
  
  '更新処理(更新ボタン押下時)
  If apStrPhase = P_CON_UPDATE Then
  
    If afUpdate() Then
      '正常時、登録完了メッセージを表示
      apIntDefault_ErrCd = 3
    End If
        
  End If
  
  '小口現金基本マスタの情報を取得
  If Not afGetKoguchiSetting() Then
    Call cfCloseDatabase
	Exit Sub
  End If

  '店舗一覧をワークに登録
  If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, False) Then
  	Call cfCloseDatabase
  	apIntDefault_ErrCd = 2
  	Exit Sub
  End If

  'セレクトボックス存在チェック用の基点日を取得
  Call csGetGetudoDate(apstrGetudo, apintShimeDay, apintGatsudoFlag, apstrKitenDay, xTemp)

  '企業リストの存在ﾁｪｯｸ
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, apstrKitenDay, False) Then
		'企業リストが存在しません
		apIntDefault_ErrCd = 2
		Exit Sub	
	End If

  '店舗リストの存在チェック
  If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, apstrKitenDay, False) Then
  	Call cfCloseDatabase
  	apIntDefault_ErrCd = 2
  	Exit Sub
  End If

  '検索条件設定
  Call asSetSearchCondition()
    
  'データベース接続解除
  Call cfCloseDatabase()
  
  '検索ボタン設定
  apBlnImgSearchVisible = "true"

  '更新ボタン設定
  apBlnImgUpdateVisible = "false"

End Sub
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名　　　: Sub asCreateDefaultHtml()
'*  機能概要　　: 初期表示画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.19 新規作成 by 井上
'*             : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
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
    <link rel="StyleSheet" type="text/css" href="<%= TF_CSS %>">
    <% Call csIncludeCommonCssHtmlHeader()
       Call csIncludeCommonJavascriptHtmlHeader()
       Call asCommandJavaScript()
       Call asCreateMeisaiJavascript()
       Call csIncludeKigyoSelectHeader()
       Call csIncludeTenpoSelectHeader()
       Call csIncludeTenpoSearchHeader()
    %>
  </head>
    <% If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = "3" Or apIntDefault_ErrCd = "4" Or _
          apIntDefault_ErrCd = "5" Or (apIntDefault_ErrCd = "99" And apStrPhase = P_CON_UPDATE) Then %>
    <body onload="asjGetYoubi();">
    <% Else %>
    <body>
    <% End If %>
    <div id="idDivMain">
      <div class="divHeader">
        <div class="divCommand">
        <% 'コマンド用のASPファイルをインクルード %>
        <!--#INCLUDE FILE="command.asp"-->
        </div>
        <div class="divTitle" style="width:95%">
        <% 'タイトル用のASPファイルをインクルード %>
        <!--#INCLUDE FILE="title.asp"-->
        </div>
      </div>
      <% '明細部の表示 %>
      <div class="divMain" id="divKensakuMeisai">
      <% If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = "3" Or apIntDefault_ErrCd = "4" Or _
            apIntDefault_ErrCd = "5" Or (apIntDefault_ErrCd = "99" And apStrPhase = P_CON_UPDATE) Then
           '検索条件
           Call asMakeKensakuHTML()
         End If
       %>
       	 <div id="idDivMsg" style="width:100%;">
         <%If apIntDefault_ErrCd = "1" Or apIntDefault_ErrCd = "2" Or apIntDefault_ErrCd = "99" Or apStrPhase = P_CON_UPDATE Then
		     Call asDisplayMsg(apIntDefault_ErrCd)
           End If%>
		 </div>

	   <%'明細部%>
	   <div id="divMeisai"></div>
       <%Call csCommonAjaxWaitHtml()%>
      </div>
    <%
      Call csCommonDivHtml()
      Call csCreateTenpoSearchHtml()       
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
      $("#imgUpdate").toggle(<%= apBlnImgUpdateVisible %>);
    });
  -->
  </script>
</html>
<%
End Sub
%>
