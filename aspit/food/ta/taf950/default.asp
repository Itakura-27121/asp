<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 25.4.9 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2012/04/27 Rev 12.4.27 新規作成 by 橋本
'*              : Rev 12.11.16 iOS6,Android4対応 by 高木
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 15.1.5   返品伝票の金額が前年原価実績に加算されているバグ修正 by 鈴木
'*              : Rev 15.1.8   1日が祝日だとJSエラーとなるバグ修正 by 鈴木
'*              : Rev 19.10.28 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 23.5.29  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.7.19  V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'*              : Rev 25.4.9   V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by 川﨑
'************************************************************************
%>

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
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="./error.asp"-->
<!--#INCLUDE FILE="./kensaku.asp"-->
<!--#INCLUDE FILE="./meisai.asp"-->
<%
Const P_CON_TITLE = "F/L管理予算入力"
Const P_CON_JS_ECL = "../../common/javascript/ecl.js"

Dim apStrStartMode

'SESSIONIDを設定
SESSION("PROCID") = "TAF950"

'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfSessionCheck_t() Then
    Response.End()
End If

'使用可能ユーザであるかどうかチェック
Call csCheckUseFunction(Session("PROCID"))

apStrStartMode  = CStr(Request("hidStartMode"))


'初期処理へ
Call asMainInit()

'FC区分が空の場合、初期化
If apBlnFcKbnFlg = "" Then
	apBlnFcKbnFlg = False
End If

'画面表示処理
Call asHTMLInit()


Sub asMainInit()
'************************************************************************
'*  関数名      : Sub asMainInit()
'*  機能概要    : 初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.4.27 新規作成 by 橋本
'************************************************************************

	'システム日付
	apstrSysDate  = Left(cfSetDatetime(), 10)
	'更新ボタン表示制御(デフォルト非表示)
	apBlnImgUpdateVisible = "false"

	'年度
	If Request("selYear") = "" Then
		apStrSelNendo = Left(apstrSysDate,4)
	Else
		apStrSelNendo = Request("selYear")
	End If
	'月度
	If Request("selMonth") = "" Then
		apStrSelGetsudo = ""
	Else
		apStrSelGetsudo = Request("selMonth")
	End If
	'前年実績
	If Request("rdoJisseki") = "" Then
		apIntRdoJisseki = 1
	Else
		apIntRdoJisseki = Request("rdoJisseki")
	End If
	'企業
	If Request("selKigyoList") = "" Then
		apLngKigyoCd  = SESSION("Wk_ComCD")
	Else
		apLngKigyoCd  = Request("selKigyoList")
	End If
	'店舗
	If Request("selTenpoList") = "" Then
		apIntSelTenpoIdx  = 0
	Else
		apIntSelTenpoIdx  = Request("selTenpoList")
	End If
	'原価金額表示区分
	If Request("rdoGenka") = "" Then
		apIntRdoGenka = 1
	Else
		if (Request("rdoGenka") <> "undefined") then
			apIntRdoGenka = Request("rdoGenka")
		else
			apIntRdoGenka = 1
		end if
		
		
	End If
	'FC区分フラグ
	If Request("hidFcKbnFlg") = "" Then
		apBlnFcKbnFlg   = ""
	Else
		apBlnFcKbnFlg   = Request("hidFcKbnFlg")
	End If
	
	'年度フラグ
	apIntNendoFlg = Request("hidNendoFlg")
	'月度フラグ
	apIntGetsudoFlg = Request("hidGetsudoFlg")
	'決算月
	apStrKessanM = Request("hidKessanM")
	'決算日
	apStrKessanD = Request("hidKessanD")
	'開始日
	apStrStartDay = Request("hidStartDay")
	'終了日
	apStrEndDay = Request("hidEndDay")
	
	'エラーコード初期化
	apInitErrCd = ""
	
	'店舗リスト数初期化
	apIntTenpoCnt = 0
	
	'DB接続
	If cfConnectDatabase = False Then
		apInitErrCd = SQL_NG
		Exit Sub
	End If
	
	'年月度取得
	If Not afGetHiduke Then
		Exit Sub
	End If
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(CInt(Right(Session("PROCID"),1)), Session("Wk_ComCd"), Session("LOGONID"), False) Then
		apInitErrCd = SQL_NG
		Exit Sub   
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(CInt(Right(Session("PROCID"),1)), Session("Wk_ComCd"), Session("LOGONID"), 0, apStrStartDay, False) Then
		apInitErrCd = 2
		Exit Sub
	End If
	
	'店舗データ取得
	If Not afGetTenpo Then
		Exit Sub
	End If
	
	'閉店店舗チェック(店舗ログイン時のみ)
	If CStr(Session("wk_ComType")) = CON_TENPO Then
		Dim xResult
		Dim xTenpoIndex
		
		'(1)店舗リストIndex取得
		xTenpoIndex = cfGetLogonTenpoIndex(CInt(Right(Session("PROCID"),1)), _
										   Session("Wk_ComCd"), SESSION("WK_BrcCD"), Session("LOGONID"), False)
		
		'(2)閉店店舗チェック
		xResult = cfJudgeHeitenTenpo(CInt(Right(Session("PROCID"),1)), _
									 Session("Wk_ComCd"), Session("LOGONID"), 0, apStrStartDay, _
									 Session("Wk_ComCd"), xTenpoIndex, False)
		
		Select Case xResult
			case SQL_NG
			    'DBエラー
			    apInitErrCd = SQL_NG
			    Exit Sub
			case SQL_DATA_NONE
			    '閉店店舗でデータの入力はできません
			    apInitErrCd = 7
			    Exit Sub
		End Select
	End If
  
	'検索実行時
	If Request("hidExeFlg") = "1" Then
		If CStr(Session("wk_ComType")) <> CON_TENPO Then
			apIntSelTenpoCd = Request("hidSelTenpoCd")
		Else
			apIntSelTenpoCd = SESSION("WK_BrcCD")
		End If
		'明細データ取得
		If Not afGetMeisaiData Then
			'Call asDisplayMsg(apIntDefault_ErrCd)
			'Exit Sub
		End If
		apBlnImgUpdateVisible = "true"
	ElseIf Request("hidExeFlg") = "2" Then
		If CStr(Session("wk_ComType")) <> CON_TENPO Then
			apIntSelTenpoCd = Request("hidSelTenpoCd")
		Else
			apIntSelTenpoCd = SESSION("WK_BrcCD")
		End If
		'明細データ登録
		If Not afDeleteInsert Then
			'Call asDisplayMsg(apIntDefault_ErrCd)
			'Exit Sub
		End If
		apBlnImgUpdateVisible = "false"
	End If
End Sub
%>

<%
Sub asHTMLInit()
'************************************************************************
'*  関数名      : Sub asHTMLInit()
'*  機能概要    : 初期処理(画面表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.4.27 新規作成 by 橋本
'*              : Rev 19.10.28 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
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
    <link rel="StyleSheet" type="text/css" href="./taf950.css?Rev=21.12.24">
    <script type="text/javascript" src="<%= P_CON_JS_ECL %>"></script>
    <% Call csIncludeCommonCssHtmlHeader()
       Call csIncludeCommonJavascriptHtmlHeader()
       Call csIncludeCommonJavascript_Ta()
       Call csIncludeKigyoSelectHeader()
       Call csIncludeTenpoSelectHeader()
       Call csIncludeTenpoSearchHeader()
       Call csGetCookie
       Call csSetCookie 
       '検索画面用Javascript作成
	   Call asCreateKensakuJavascript()%>
	</head>
	<body onload="asjGetCondtion();">
	<div id="idDivMain">
		<div class="divHeader">
			<div class="divCommand">
			<%'コマンド用のASPファイルをインクルード%>
			<!--#INCLUDE FILE="command.asp"-->
			</div>
			<br>
			<!--#INCLUDE FILE="title.asp"-->
		</div>
		<% '明細部の表示 %>
		<div class="divMain">
			<%  '検索部の表示
				If apInitErrCd = "" Then
					Call asMakeKensakuHTML() 
				Else
					Call asDisplayMsg(apInitErrCd) 
				End If %>
			
			<br>
			<% '明細部(検索部でエラー発生時は表示しない)
			   If apInitErrCd = "" Then
				   If Request("hidExeFlg") = "1" And apIntDefault_ErrCd = "" Then
					   Call asMakeMeisaiHTML()
				   Else
					   Call asDisplayMsg(apIntDefault_ErrCd)
				   End If 
			   End If%>
			
			</div>
			<div id="divJinkenhiSetArea" class="PopupWrapper" style="background-color:white;">
			<% Call asMakeJinkenhiSetHTML() %>
			</div>
			<div id="divGenkaSetArea" class="PopupWrapper" style="background-color:white;">
			<% Call asMakeGenkaSetHTML() %>
		</div>
	</div>
	<% 'POPUP 店舗検索画面
       Call csCreateTenpoSearchHtml()
       Call csCommonDivHtml()
       Call csCommonAjaxWaitHtml() %>
	</body>
	<script Language="JavaScript">
	<!--
	  /**
	   * 初期ロード処理
	   */
	  $(document).ready(function(){
	      // コマンドボタン表示制御
	      $("#imgUpdate").toggle(<%= apBlnImgUpdateVisible %>);
	      	    
	      asToggleSearchLayerButton();
	      //原価金額表示区分
	      <% If apInitErrCd = "" Then %>
		      <% If CStr(Session("wk_ComType")) <> CON_TENPO And apBlnFcKbnFlg Then %>
			         asjChangeGenkaKingakuKbn($("#idTenpoSelector").val());
			  <% End If %>
		  <% End If %>
	  });
	-->
	</script>
</html>
<%
End Sub
%>
