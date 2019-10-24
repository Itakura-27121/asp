<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.5.14 新規作成 by 小川
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "店舗別操作履歴回数表"		'プログラム名
Const P_CON_COL_WIDTH = "730px"		        	'幅設定用
Const P_CON_TENPOALL = "9"

Dim apintErrFlg       'ｴﾗｰﾌﾗｸﾞ
Dim apstrPGID         'プログラムID
Dim apstrLogonId      'LOGONID
Dim apintFcKbn        'FC区分
Dim apstrSysDate	  'ｼｽﾃﾑ日付

Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　　: Rev 12.5.14 新規作成 by 小川
'************************************************************************

	'変数初期化
	apintErrFlg    = 0
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID = SESSION("PROCID")
	apstrLogonId = Session("LOGONID")
	apintFcKbn = CInt(Right(Session("PROCID"),1))
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    apstrSysDate = Left(cfSetDatetime(), 10)
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintErrFlg = SQL_NG
		Exit sub
	End If
	
	'売上初期日付を取得
	If (afGetInitHiduke = False) Then
		apintErrFlg = SQL_NG
		Exit Sub
	End If
	
	'対象期間に表示する日付を算出
	if apintInitHiduke = "0" then
	    'システム日付を表示
	    apstrTaisyoKikan = Left(cfSetDatetime(), 10)
	else
	    'システム日付 - 1日を表示
	    apstrTaisyoKikan = DateAdd("D", -1, Left(cfSetDatetime(), 10))
	end if
	
	'店舗一覧をワークに登録(apintFcKbn⇒0:通常、1:ｼﾞｰ企業本部)
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrFlg = SQL_NG
		Exit Sub
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistKigyoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrSysDate, False) Then
		'企業リストが存在しません
		apintErrFlg = 1
		Exit Sub
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrSysDate, False) Then
		'店舗リストが存在しません
		apintErrFlg = 2
		Exit Sub
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistChikuList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrSysDate, False) Then
		'地区リストが存在しません
		apintErrFlg = 3
		Exit Sub
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistGyotaiList(apintFcKbn, aplngKigyoCd, apstrLogonId, P_CON_TENPOALL, apstrSysDate, False) Then
		'業態リストが存在しません
		apintErrFlg = 4
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase()
	
End Sub
%>

<%
Sub asCreateHTML()
'************************************************************************
'*  関数名		: Sub asCreateHTML()
'*  機能概要	: HTML画面表示
'*  備考		:
'*  更新履歴　　: Rev 12.5.14 新規作成 by 小川
'************************************************************************
%>
<!-- HTML作成 -->
<html>
  <head>
  <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
  <meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
  <link rel="StyleSheet" type="text/css" href="<% = TB_CSS %>">

<%'*** 共通JavaScript読込 ***
  Call csIncludeCommonCssHtmlHeader()
  Call csIncludeCommonJavascriptHtmlHeader()

  '*** 個別JavaScript の読込 ***
  Call asCreateJavascriptForSearch()
  
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeKigyoSelectHeader()
  Call csIncludeTenpoSelectHeader()
  Call csIncludeTenpoSearchHeader()
  Call csIncludeChikuSelectHeader()
  Call csIncludeGyotaiSelectHeader()

%>
  </head>
  <title><%= P_CON_TITLE %></title>
  
  <body onload="asjOnLoad('<%=apintErrFlg%>')">
  <div id="idDivMain"> 
    <div class="divHeader">
	  <div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	  </div>
	  <div class="divTitle" style="width:<%=P_CON_COL_WIDTH%>;">
	  	<%'タイトル用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	  </div>
    </div>
	<div class="divMain">
<%	  if apintErrFlg = 0 then %>
		  <div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
		    <div id="divKensakuFrame" class="divKensakuFrame">
<%			  Call asKensakuMain() %>
		    </div>
		  </div>
<%	  else 
	      Call asEditError(apintErrFlg)
	  end if %>

	  <%'明細部%>
	  <div id="divMeisai" style="width:100%;"></div>
    
	  <%'検索待機中画像
	  Call csCommonAjaxWaitHtml()%>
    </div>
    
    <%'ポップアップ時背景 & カレンダー%>
    <%Call csCommonDivHtml()%>

    <%'【POPUP】店舗検索画面%>
    <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
    <%Call csCreateTenpoSearchHtml()%>
    

  </div>
  </body>
</html>
<% End Sub %>