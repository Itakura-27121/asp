<!-- common.asp -->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../tb/common_old/include.asp"-->
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.4.23 新規作成 by 江崎
'*                : Rev 16.1.13 tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'************************************************************************

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_TITLE = "店舗別日次損益表"		'プログラム名
Const P_CON_COL_WIDTH = "800px"				'幅設定用
Const P_CON_TENPO = "0"			

Dim apstrLogonKigyoCd		'ログイン企業CD
Dim apstrLogonTenpoCd		'ログイン店舗CD
Dim apstrLogonComType		'利用者区分
Dim apstrLogonUserId		'ログインユーザID

Dim apstrKitenDate			'基点日

Dim apstrSQL				'SQL

Dim aplngErrorCd			'ｴﾗｰﾌﾗｸﾞ
Dim apstrPGID				'プログラムID
Dim apintFcKbn				'FC区分
Dim apintTenpoKbn			'店舗区分
Dim aplngKHKbnFlg			'金額表示区分


	'初期処理
	Call asMain()



Sub asMain()
'************************************************************************
'*  関数名		: Sub asMain()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　　: Rev 13.4.23 新規作成 by 江崎
'************************************************************************

	'セッションの値設定
	Call cfSessionSet
		
	'セッションチェック
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'初期データ設定
	Call asMainInit()
	
	'HTML作成
	Call asCreateHTML()
End Sub


Sub asMainInit()
'************************************************************************
'*  関数名      : Sub asMainInit()
'*  機能概要    : 初期処理
'*  備考        :
'*  更新履歴    : Rev 13.4.23 新規作成 by 江崎
'*              : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
	Dim xIntFcKbn
    Call csCollectOperationLog("初期表示")

	'変数初期化
	apstrLogonKigyoCd = Session("wk_ComCD")
	apstrLogonTenpoCd = Session("wk_BrcCD")
	apstrLogonComType = Trim(Session("wk_ComType"))
	apstrLogonUserId  = Trim(Session("LogonId"))

	aplngErrorCd      = 0
	apstrPGID = SESSION("PROCID")
	
	apintFcKbn = CInt(Right(Session("PROCID"),1))

	'DB接続
	If Not cfConnectDatabase() Then
		aplngErrorCd = SQL_NG
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(common.asp):" & err.Description, "Error", apstrPGID)
		Exit sub
	End If

	'店舗区分を設定
	If CStr(Session("wk_ComType")) = CON_TENPO Then
        '店舗
        apintTenpoKbn = 0
    Else
        '本部
        apintTenpoKbn = 1
    End If

	'基点日取得
	If (afGetKitenbi = false) Then
		Exit Sub
	End If
	
	'店舗一覧をワークに登録(apintFcKbn ⇒ 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
	If Not cfCheckSelectBoxMaster(apintFcKbn, apstrLogonKigyoCd, apstrLogonUserId, False) Then
		'店舗マスタが存在しません
		aplngErrorCd = 2
		Exit Sub	
	End If

	'企業リスト存在チェック
	If Not cfIsExsistKigyoList(apintFcKbn, apstrLogonKigyoCd, apstrLogonUserId, P_CON_TENPO, apstrKitenDate, False) Then
		'店舗マスタが存在しません
		aplngErrorCd = 2
		Exit Sub	
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcKbn, apstrLogonKigyoCd, apstrLogonUserId, P_CON_TENPO, apstrKitenDate, False) Then
		'店舗マスタが存在しません
		aplngErrorCd = 2
		Exit Sub
	End If
		
	'金額表示区分の判断
	If (afGetKingakuDispKbn = False) Then
		'店舗マスタが存在しません
		aplngErrorCd = 2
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
'*  更新履歴　　: Rev 13.4.23 新規作成 by 江崎
'************************************************************************
%>
<!-- HTML作成 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../tf/tfr030/tfr030.css">

<%'*** 共通JavaScript読込 ***
  Call csIncludeCommonCssHtmlHeader()
  Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
  Call csFixKeyCookie

  '*** 個別JavaScript の読込 ***
  Call asCreateJavascriptForSearch()
  
  '*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
  Call csIncludeKigyoSelectHeader()

%>
</head>
<title><%= P_CON_TITLE %></title>
  
<body onload="asjOnLoad('<%=aplngErrorCd%>');">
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

		<div class="divMain" id="divKensakuMeisai">
<%	if aplngErrorCd = 0 then %>
			<div id="divKensaku" style="width:<%=P_CON_COL_WIDTH%>;">
				<div id="divKensakuFrame" class="divKensakuFrame">
<%				Call asKensakuMain() %>
				</div>
			</div>
<%	else 
		Call asEditError()
	end if %>

			<%'明細部%>
			<div id="divMeisai" style="width:100%;"></div>

			<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
			<div id="divMeisaiForPDF" style="width:100%;"></div>

			<%'検索待機中画像
			Call csCommonAjaxWaitHtml()%>
		</div>
	</div>

	<%'ポップアップ時背景 & カレンダー%>
	<%Call csCommonDivHtml()%>

	<%
	'タブレット端末の場合
	If cfEqDeviceType(G_CON_DEVICE_PC) = false Then
	%>

	<SCRIPT LANGUAGE="JavaScript">
	<!--
	var jScreenWidth = document.body.clientWidth;//画面サイズ

	var jTableWidth = 1500; // 明細のTABLE幅

	var jScreenZoom = jScreenWidth / jTableWidth * 98.5;

	document.body.style.zoom=jScreenZoom+'%';
	//-->
	</SCRIPT>
	
	<%
	End If
	%>


</body>
</html>
<% End Sub %>