<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->

<%'■個別includeﾌｧｲﾙの読み込み%>
<!DOCTYPE html>
<!--#INCLUDE FILE="include.asp"-->

<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->						
<!--#INCLUDE FILE="meisai_js.asp"-->

<%
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.10.5 新規作成 by 高木
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No31 by 吉村
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE		= "店舗価格マスタ"				'プログラム名
Const P_CON_TITLE_HASU	= "店舗価格マスタ(端数設定)"	'プログラム名

Const P_CON_JS_ECL		= "../../common/javascript/ecl.js"


' ﾌｪｲｽﾞ（agstrPhase）
Const P_CON_PHASE_SEARCH		= "0"	'検索実行
Const P_CON_PHASE_INSERT		= "1"	'登録（価格設定）
Const P_CON_PHASE_UPDATE		= "2"	'更新（価格設定）
Const P_CON_PHASE_DELETE		= "3"	'削除（価格設定）
Const P_CON_PHASE_COPY			= "4"	'複写登録
Const P_CON_PHASE_INSERT_HASU	= "5"	'登録（端数設定）
Const P_CON_PHASE_UPDATE_HASU	= "6"	'更新（端数設定）
Const P_CON_PHASE_DELETE_HASU	= "7"	'削除（端数設定）


'************************************************************************
' 変数定義
'************************************************************************
Dim aplngKigyoCd	  'ﾛｸﾞｲﾝ企業ｺｰﾄﾞ
Dim aplngTenpoCd	  'ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
Dim apstrLogonId	  'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apintErrorCd      'ｴﾗｰｺｰﾄﾞ
Dim apstrPGID         'プログラムID

Dim apintFcKbn        'FC区分
Dim apstrKiten        '基点日
Dim apintKbn          '本部 or 店舗
Dim apintTenpoTankaFlg	'--- 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）

Dim apintDispMode		'--- 画面ﾓｰﾄﾞ（0：価格設定、1：端数設定）
Dim apintStartingMode	'--- 起動ﾓｰﾄﾞ（0:ﾒﾆｭｰ画面から、1:企業食材マスタから）
Dim agstrPhase			'--- ﾌｪｲｽﾞ
%>

<%
Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev 11.10.5 新規作成 by 高木
'************************************************************************

	'変数の初期化
	apintErrorCd = 0
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apstrPGID = SESSION("PROCID")
	apintFcKbn = CInt(Right(Session("PROCID"),1))
	apstrLogonId = Session("LOGONID")
	
	apintDispMode = cstr(request("hidDispMode"))			'--- 画面ﾓｰﾄﾞ
	if apintDispMode = "" then	
		apintDispMode = 0
	end if
	
	apintStartingMode = cstr(request("hidStartingMode"))	'--- 起動ﾓｰﾄﾞ
	if apintStartingMode = "" then	
		apintStartingMode = 0
	end if
	
	agstrPhase = CStr(Request("hidPhase"))					'--- ﾌｪｲｽﾞ
	if agstrPhase = "" then
		agstrPhase = P_CON_PHASE_SEARCH
	end if
	
	If Session("wk_ComType") = "3" or Session("wk_ComType") = "5" Then
		'本部
		apintKbn = 1
	Else
		'店舗
		apintKbn = 0
	End If
	
	apintTenpoTankaFlg = 1	'--- 店舗単価適用する
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintErrorCd = SQL_NG
		Exit Sub
	End If
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If (afGetHiduke=False) Then
		Exit Sub
	End if
	
	Dim xTo
	
	'閉店の基点日を取得
	Call csGetGetudoDate(apstrDefMonth,apstrKessanD,apintGetudoFlg,apstrKiten,xTo)
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrorCd = SQL_NG
		Exit sub
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False) Then
		'店舗リストが存在しません
		apintErrorCd = 2
		Exit Sub
	End If
	
	'■FCｵｰﾅｰリストデータの存在チェック
	call cfIsExsistFCOwnerList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False)

	'■仕入先リストデータの存在チェック
	call cfIsExsistShiiresakiList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False)

	'■大分類リストデータの存在チェック
	call cfIsExsistDaiBunruiList(apintFcKbn, aplngKigyoCd, apstrLogonId, 0, apstrKiten, False)
	
	'DB接続解除
	Call cfCloseDatabase()
End Sub
%>

<%
Sub asCreateHTML()
'************************************************************************
'*  関数名      : Sub asCreateHTML()
'*  機能概要    : HTML画面表示
'*  備考        :
'*  更新履歴    : Rev 11.10.5 新規作成 by 高木
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No31 by 吉村
'************************************************************************

%>
<!-- HTML作成 -->
<html>
  <title><%= P_CON_TITLE %></title>
  <head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<!-- マスタ系共通CSS -->
	<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
	<!-- 独自CSS -->
	<link rel="StyleSheet" type="text/css" href="tmfg20.css?Rev=21.12.22">
	<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
	
	<% '共通CSS、JavaScriptファイルInclude
	   Call csIncludeCommonCssHtmlHeader()
	   Call csIncludeCommonJavascriptHtmlHeader()
	   'クッキー操作関数呼出
	   Call csGetCookie
	   Call csSetCookie
	   '個別JavaScript関数呼出
	   Call asCreateJavascriptForSearch()
	   Call asCreateJavascriptForMeisai()
	   '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
	   Call csIncludeTenpoSelectHeader()
	   Call csIncludeTenpoSecondSearchHeader()
	   call csIncludeFCOwnerSelectHeader()
	   call csIncludeFCOwnerSearchHeader()
	   call csIncludeShiiresakiSelectHeader()
	   call csIncludeShiiresakiSearchHeader()
	   call csIncludeDaiBunruiSelectHeader()
	   call csIncludeDaiBunruiSearchHeader()
	%>
  </head>
  
<% if apintErrorCd = 0 then 
       '遷移してきた場合は、検索条件のCookieからのﾛｰﾄﾞを行わない
       if apintStartingMode = 1 then %>
		   <body onload="asjSearchExecute();">
<%     else %>
		   <body onload="asjLoadCookie(<%= apintDispMode %>);">
<%     end if
   else 
   '画面初期表示時のｴﾗｰ発生時、全ｺﾏﾝﾄﾞﾎﾞﾀﾝを非表示に設定する %>
	  <body onload="asjSetItemHide('<%=apintErrorCd%>')">
<% end  if %>
  <div id="idDivMain">
    <div class="divHeader">
	  <div class="divCommand">
	    <%'コマンド用のASPファイルをインクルード%>
	    <!--#INCLUDE FILE="command.asp"-->
	  </div>
	  <div class="divTitle" style="width:95%;">
	    <%'タイトル用のASPファイルをインクルード%>
	      <!--#INCLUDE FILE="title.asp"-->
	  </div>
    </div>    
    <div class="divMain">
<%		If apintErrorCd = 0 Then
			
			select case agstrPhase
			case P_CON_PHASE_SEARCH		'--- 検索実行
				'検索部作成
				Call asKensakuMain()
			case P_CON_PHASE_COPY		'--- 複写登録
			
			end select
        Else
			'ｴﾗｰﾒｯｾｰｼﾞ表示
			Call asEditError(apintErrorCd)
	    End If 

	  '明細部
%>	  <div id="divMeisai" style="width:100%;"></div>
<%	  '--- 登録画面
%>	  <div id="divTouroku" class="PopupWrapper divTourokuArea"></div>
<%	  '--- 複写画面
%>	  <div id="divCopy" class="PopupWrapper divCopyArea"></div>
<%	  '--- 更新後画面表示切替処理エリア
%>	  <div id="divKoushin_Area" class="nodisp"></div>

<%	  '検索待機中画像
	  Call csCommonAjaxWaitHtml()
%>	</div>
	
<%	'ポップアップ時背景 & カレンダー
''	Call csCommonDivHtml
	Call csCommonDivHtmlSecond
    
    '【POPUP】検索画面
	'--- 店舗
%>  <input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
<%	Call csCreateTenpoSecondSearchHtml()
	'--- FCｵｰﾅｰ
%>	<input type="hidden" id="idSearch_FCOwner_LayerTop"  name="idSearch_FCOwner_LayerTop" value="50">
	<input type="hidden" id="idSearch_FCOwner_LayerLeft" name="idSearch_FCOwner_LayerLeft" value="50">
<%	Call csCreateFCOwnerSearchHtml()
	'--- 仕入先
%>	<input type="hidden" id="idSearch_Shiiresaki_LayerTop"  name="idSearch_Shiiresaki_LayerTop" value="50">
	<input type="hidden" id="idSearch_Shiiresaki_LayerLeft" name="idSearch_Shiiresaki_LayerLeft" value="50">
<%	Call csCreateShiiresakiSearchHtml()
	'--- 大分類
%>	<input type="hidden" id="idSearch_DaiBunrui_LayerTop"  name="idSearch_DaiBunrui_LayerTop" value="50">
	<input type="hidden" id="idSearch_DaiBunrui_LayerLeft" name="idSearch_DaiBunrui_LayerLeft" value="50">
<%	Call csCreateDaibunruiSearchHtml()
%>
  </div>	
  </body>
</html>
<% End Sub %>