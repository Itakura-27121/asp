<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 23.3.9 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./common.asp"-->
<!--#INCLUDE FILE="./kensaku.asp"-->
<%
'************************************************************************
'*  ファイル名      : default.asp
'*  機能概要        : 営業日確定/売上日更新
'*  備考            : 営業日確定(hidMenuPhase=0) / 売上日更新(hidMenuPhase=1)
'*  更新履歴        : Rev 13.3.19 新規作成 by tamura
'*          　      : Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　      : Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'*          　      : Rev 18.1.19 No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'*                  : Rev 18.9.6  No.18_034 売上データダウンロード項目追加の件②(s-853) by 八太
'*                  : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161) by 川上
'************************************************************************

Const P_CON_LOG_NAME = "tzf010"

'変数宣言
Dim apStrDetail           'エラー内容
Dim apIntKBN			'店舗区分

call asMain


Sub asMain()

	'SESSIONIDを設定
	SESSION("PROCID") = "TZF010"

	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionChk() Then
	  Response.End()
	end if

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'初期値設定   
	Call asInitSet()

	'DB接続
	If Not cfConnectDatabase Then
	  agintError = SQL_NG
	  Exit Sub
	End If

	'初期処理
	call asInitProcess	
		    
	'データベース接続解除
	Call cfCloseDatabase

	call asCreateDefaultHtml

end sub

Sub asInitSet()
'************************************************************************
'*  関数名      : Sub asInitSet()
'*  機能概要    : 初期値セット
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.3.19 新規作成 by tamura
'************************************************************************  

	agintError = 0
	if Trim(CStr(Request("hidMenuPhase"))) <> "" then
	  apMenuStrPhase   = Clng(Request("hidMenuPhase"))
	  apstrMainTable   = "A_日別売上F" 
	else
	  apMenuStrPhase		   = 0
	  apstrMainTable   = "AK_日別売上F" 
	end if
	if apMenuStrPhase = P_CON_EIGYOUBI_PHASE then			  
		apStrExistsTable = "AK_日別売上F"
	else			  
		apStrExistsTable = "M_売上基本"
	end if
	agintPhase         = CStr(Request("hidPhase"))
	If Trim(CStr(Session("ComType"))) = CON_ASPIT Then
		apLngKigyoCd       = ""
	else
		apLngKigyoCd       = CStr(Session("Wk_ComCd"))
	end if
	  
	apIntKBN		   = 0
		
	apintHyojiKensu = request("selKensu")		'表示件数
	aplngSelKigyoCd   = Cstr(request("hidSelKigyoCd"))
	apintSelYearFrom  = Clng(Request("selYearFrom"))
	apintSelMonthFrom = Clng(Request("selMonthFrom"))
	apintSelDayFrom   = Clng(Request("selDayFrom"))
	apintSelYearTo    = Clng(Request("selYearTo"))
	apintSelMonthTo   = Clng(Request("selMonthTo"))
	apintSelDayTo     = Clng(Request("selDayTo"))
	if request("rdoJyoken") <> "" then
		apStrRdoJyoken    = request("rdoJyoken")
	else
		apStrRdoJyoken    = 1
	end if
	  	  
	if apMenuStrPhase = 0 then
	  apStrTitle = P_CON_TITLE_EIGYOUBI
	else
	  apStrTitle = P_CON_TITLE_URIAGEBI
	end if

	agstrUserId = CStr(Session("LogonID"))
	    
	'システム日付取得(yyyy/mm/dd)
	apStrSysDate=left(cfSetDatetime(),10)
	    
	  
End Sub

Sub asInitProcess()
'************************************************************************
'*  関数名　　: Sub asInitProcess() 
'*  機能概要　: 初期処理
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'************************************************************************


	If Trim(CStr(Session("ComType"))) = CON_ASPIT Then  

	'管理者	
		'企業リストの存在チェック
		If Not cfIsExsistExistsKigyoList(false,apStrExistsTable) Then
			if apMenuStrPhase = P_CON_EIGYOUBI_PHASE then
				agintError = 5
			else
				agintError = 2
			end if
			exit sub
		End If
		if apMenuStrPhase = P_CON_URIAGEBI_PHASE then
		'売上日更新
			'店舗リストの存在チェック
			If Not cfIsExsistExsistTenpoList(0, apLngKigyoCd, agstrUserId, 0, apstrKitenDay, false,apStrExistsTable,1) Then
				agintError = 4
				exit sub
			End If		
		end if
	else 
	'本部
		'店舗一覧をワークに登録
		If Not cfCheckSelectBoxMaster(0, apLngKigyoCd, agstrUserId, False) Then
			agintError = SQL_NG
			exit sub
		End If
		'年度を取得
		If Not afGetHiduke() Then
			agintError = SQL_NG
			Exit Sub
		End If
		'店舗リストの存在チェック
		If Not cfIsExsistExsistTenpoList(0, apLngKigyoCd, agstrUserId, 0, apstrKitenDay, false,apStrExistsTable,1) Then
			if apMenuStrPhase = P_CON_EIGYOUBI_PHASE then
				agintError = 5
			else
				agintError = 4
			end if
			exit sub
		End If				  
	end if

End sub

%>
<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名		: Sub asCreateDefaultHtml()
'*  機能概要	: 初期表示画面のHTML作成
'*  備考		:
'*  更新履歴　　: Rev 13.3.19 新規作成 by tamura
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
    <title>
      <%= apStrTitle %>
    </title>
    <link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
    <link rel="StyleSheet" type="text/css" href="./tzf010.css?20170215">
    <%  Call csIncludeCommonCssHtmlHeader()
        Call csIncludeCommonJavascriptHtmlHeader()
        Call csIncludeCommonJavascript_Ta()
        Call csIncludeExistsKigyoSelectHeader()
        Call csIncludeExistsKigyoSearchHeader()
        Call csIncludeExistsTenpoSelectHeader()
        Call csIncludeExistsTenpoSearchHeader()
        Call csGetCookie
        Call csSetCookie
        Call csCommonDivHtml() 
        Call csCommonAjaxWaitHtml()
		'検索画面用Javascript作成
		Call asCreateKensakuJavascript()%>
    </head>
    <body>
      <div id="idDivMain">
      <div class="divHeader">
        <div class="divCommand">
          <%'コマンド用のASPファイルをインクルード%>
          <!--#INCLUDE FILE="command.asp"-->
        </div>
        <div class="divTitle" style="width:750px">
          <%'タイトル用のASPファイルをインクルード%>
          <!--#INCLUDE FILE="title.asp"-->
        </div>
      </div>
		<div class="divMain">
      <%if agintError = 0 then%>
		<% '明細部の表示
		   %>
			<div id="divKensaku" class="divKensakuFrame" style="width:750px">  
				<%'検索条件入力欄
		      if apMenuStrPhase = P_CON_EIGYOUBI_PHASE then
					Call asMakeKensakuHTML()
				else
					Call asMakeUribiUpdKensakuHTML()
				end if
		      %>     
			</div>
		  <div id="divMeisai" style="display:none;"></div>
		<% 'POPUP 企業検索画面
		  Call csCreateExistsKigyoSearchHtml() %>
		<% 'POPUP 店舗検索画面
		  Call csCreateTenpoSearchHtml() %>
	<%else%>
		<%call asErrorHTML(agintError)%>
	<%end if%>
		</div>
	</div>
    </body>
</html>
<%
end sub
%>