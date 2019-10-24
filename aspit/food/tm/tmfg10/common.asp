<!-- common.asp Rev 11.6.9 -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'************************************************************************
'*	ファイル名　: common.asp
'*  機能概要　　: 共通処理
'*  備考　　　　:
'*  更新履歴　　: Rev11.6.9 新規作成 by oisi
'************************************************************************
'■定数定義
Const P_CON_TITLE = "卸在庫警告メール送信設定マスタ"    'プログラム名

'■変数宣言
Dim apintDefault_ErrCd		'エラーコード
Dim apintComType
Dim apintEigyoshoCd
Dim apintKensakuFlg
Dim apintExistFlg
Dim apintPhase
Dim apstrSql
%>

<%
Sub asMain_Html()
'************************************************************************
'*  関数名		: Sub asMain_Html()
'*  機能概要	: HTML作成
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev11.6.9 新規作成 by oisi
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'* 共通部分のJavaScript / css *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
Call csCreateTenpoMultiSearchIncludeHtml()
'* 個別のJavaScript *
Call asCreateJavascript()
Call csGetCookie
Call csSetCookie
%>
<!-- 共通CSS -->
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<title><%=P_CON_TITLE%></title>
</head>
<%

%>
<body>
	<div class="divHeader">
		<div class="divCommand">
			<%Call asMakeHtml_Command()%>
		</div>
		<div class="divTitle">
			<%Call asMakeHtml_Title()%>
		</div>
	</div>
	<form action="default.asp" method="post" name="frmMain" target="_self" onsubmit="return false">
		<div class="divMain">
			<%
			if apintDefault_ErrCd = 0 then
				if apintKensakuFlg = 1 then
					Call asMakehtml_Kensaku()
				else
					Call asMakeHtml_Meisai()
				end if
			end if
			if apintDefault_ErrCd <> 0 then
				Call asDisplayMsg(apintDefault_ErrCd)
			end if
			%>
		</div>
		<%
		'共通使用div読込み用
		Call csCommonDivHtml()
		'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()
		%>
		<div id="divDummy">
		</div>
		<input type="hidden" name="hidPhase" id="hidPhase">
		<input type="hidden" name="hidKensakuFlg" id="hidKensakuFlg" value="<%=apintKensakuFlg%>">
		<input type="hidden" name="SelEigyoshoCd" id="SelEigyoshoCd">
	</form>
	<form action="default.asp" method="post" name="frmDummy" target="_self" onsubmit="return false">
	</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asMain_Init()
'************************************************************************
'*  関数名		: Sub asMain_Init()
'*  機能概要	: 初期処理
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev11.6.9 新規作成 by oisi
'************************************************************************
	'共通変数の初期化
	apintDefault_ErrCd = 0
	apintComType = Trim(Cstr(Session("wk_ComType")))
	apintPhase = Trim(CStr(Request("hidPhase")))
	
	if apintPhase <> "" then
	    if afUpdate(apintPhase) then
			apintDefault_ErrCd = apintPhase
	    end if
	end if
	
	if apintComType = CON_SIIRE and Trim(CStr(Request("SelEigyoshoCd"))) = "" and Trim(CStr(Session("wk_BrcCd"))) = "0" then
		apintKensakuFlg = 1
		apintEigyoshoCd = ""
	elseif apintComType = CON_SIIRE and Trim(CStr(Session("wk_BrcCd"))) = "0" then
		apintKensakuFlg = 0
		apintEigyoshoCd = Trim(CStr(Request("SelEigyoshoCd")))
	elseif apintComType = CON_SIIRE and Trim(CStr(Session("wk_BrcCd"))) <> "0" then
		apintKensakuFlg = 0
		apintEigyoshoCd = Trim(CStr(Session("wk_BrcCd")))
	else
		apintKensakuFlg = 0
		apintEigyoshoCd = 0
	end if
	
End Sub
%>

<%
Function afInsert()
'************************************************************************
'*	関数名	  : afInsert
'*	機能概要  : 登録処理
'*	引数	  : 無し
'*	備考	  :
'*  更新履歴　: Rev11.6.9 新規作成 by oisi
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xCounter
	Dim arrKigyoCd
	Dim arrMailAdrs1
	Dim arrMailAdrs2
	Dim arrSendTimeHour
	Dim arrSendTimeMin
	
	on error resume next
	
	arrKigyoCd = split(Request("hidKigyoCd"),",")
	arrMailAdrs1 = split(Request("txtMailAddress1"),",")
	arrMailAdrs2 = split(Request("txtMailAddress2"),",")
	arrSendTimeHour = split(Request("selHour"),",")
	arrSendTimeMin = split(Request("selMin"),",")
	
	if Request("hidCounter") = "" then
		xCounter = 0
	else
		xCounter = Request("hidCounter")
	end if
	
	for xIdx = 0 to CInt(xCounter)
		if UBound(arrMailAdrs1) = -1 then
			exit for
		end if
		if Trim(arrMailAdrs1(xIdx)) <> "" then
			xSql = ""
			xSql = xSql & " INSERT INTO M_卸在庫警告ﾒｰﾙ送信設定 "
			xSql = xSql & " ( "
			xSql = xSql & "		 企業区分 "
			xSql = xSql & "		,仕入先CD "
			xSql = xSql & "		,営業所CD "
			xSql = xSql & "		,企業CD "
			xSql = xSql & "		,基準日区分 "
			xSql = xSql & "		,送信先ﾒｰﾙｱﾄﾞﾚｽ "
			xSql = xSql & "		,送信先ﾒｰﾙｱﾄﾞﾚｽ2 "
			xSql = xSql & "		,ﾒｰﾙ送信時間 "
			xSql = xSql & "		,ﾕｰｻﾞID "
			xSql = xSql & "		,更新日付 "
			xSql = xSql & " ) "
			xSql = xSql & " VALUES "
			xSql = xSql & " ( "
			xSql = xSql & "		  " & Session("Wk_ComType")
			if apintComType = CON_SIIRE then
				xSql = xSql & "		, " & Session("Wk_ComCD")
				xSql = xSql & "		, " & Request("SelEigyoshoCd")
				xSql = xSql & "		, " & Trim(arrKigyoCd(xIdx)) 
			else
				xSql = xSql & "		, 0"
				xSql = xSql & "		, 0"
				xSql = xSql & "		, " & Session("Wk_ComCD")
			end if
			if xIdx = 0 then
				xSql = xSql & "		,'" & Trim(Request("rdoKijunbiKbn")) & "'"
			else
				xSql = xSql & "		,'" & Trim(Request("rdoKijunbiKbn" & xIdx - 1)) & "'"
			end if
			if UBound(arrMailAdrs1) = -1 then
				xSql = xSql & "		,''"
			else
				xSql = xSql & "		,'" & Trim(arrMailAdrs1(xIdx)) & "'"
			end if
			if UBound(arrMailAdrs2) = -1 then
				xSql = xSql & "		,''"
			else
				xSql = xSql & "		,'" & Trim(arrMailAdrs2(xIdx)) & "'"
			end if
			xSql = xSql & "		,'" & Trim(arrSendTimeHour(xIdx)) & ":" & Trim(arrSendTimeMin(xIdx)) & "'"
			xSql = xSql & "		,'" & Session("LogonID") & "'"
			xSql = xSql & "		,'" & cfSetDatetime() & "'"
			xSql = xSql & " ) "    

			'ログ出力
			If apintComType = CON_SIIRE Then
				Call csPutActionLog("action_asp", "登録", xSql, SESSION("PROCID"), "S", Session("Wk_ComCD"))
			Else
				Call csPutActionLog("action_asp", "登録", xSql, SESSION("PROCID"), "K", Session("Wk_ComCD"))
			End If
			Call csInsLog(1,xSql,0,err.number,err.description,False)
			
			objConn.execute xSql
			
			if err <> 0 then
				Call csOutputLogTxt(Err.Number, "afInsert(common.asp):" & Err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				exit function
			end if
		end if
	next
	
	afInsert = true
	
End Function
%>

<%
Function afDelete()
'************************************************************************
'*	関数名	  : afDelete
'*	機能概要  : 削除処理
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
	Dim xSql
	
	on error resume next
    
    xSql = ""
    xSql = xSql & " DELETE "
    xSql = xSql & " FROM "
    xSql = xSql & "     M_卸在庫警告ﾒｰﾙ送信設定"
    xSql = xSql & " WHERE "
    if apintComType = CON_HONBU then
		xSql = xSql & "     企業区分 = 3"
		xSql = xSql & " AND 企業CD = " & Session("Wk_ComCD")
    else
		xSql = xSql & "     企業区分 = 2"
		xSql = xSql & " AND 仕入先CD = " & Session("Wk_ComCD")
		xSql = xSql & " AND 営業所CD = " & Request("SelEigyoshoCd")
    end if
    
	'ログ出力
	If apintComType = CON_SIIRE Then
		Call csPutActionLog("action_asp", "削除", xSql, SESSION("PROCID"), "S", Session("Wk_ComCD"))
	Else
		Call csPutActionLog("action_asp", "削除", xSql, SESSION("PROCID"), "K", Session("Wk_ComCD"))
	End If
	Call csInsLog(1,xSql,0,err.number,err.description,False)
    
	objConn.execute xSql
	
	if err <> 0 then
		Call csOutputLogTxt(Err.Number, "afDelete(common.asp):" & Err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	end if
	
	afDelete = true
	
End Function
%>

<%
Function afUpdate(xPhase)
'************************************************************************
'*	関数名	  : afUpdate
'*	機能概要  : 更新処理
'*	引数	  : 無し
'*	備考	  : 
'*	更新履歴  : Rev11.6.10 新規作成 by 田坂
'************************************************************************
	Dim xSql
	
	on error resume next
	
	'データベース接続
	if cfConnectDatabase=false then
		call csOutputLogTxt(err.number, "afUpdate(common.asp):データベース接続エラー " &  err.Description, "Error",SESSION("PROCID"))
		apintDefault_ErrCd = 99
		exit function
	end if
	
	'トランザクション開始
	objConn.BeginTrans
    
	Call afDelete()
	'削除はここまで
	if xPhase = CStr(P_CON_PHASE_UPDATE) then
		Call afInsert()
	end if
	
	if err<>0 then
		'ロールバック
		objConn.RollbackTrans
		'データベース接続解除
		call cfCloseDatabase
		apintDefault_ErrCd = 99
		exit function
	end if
	
	'コミット
	objConn.CommitTrans

	'データベース接続解除
	call cfCloseDatabase
	
	afUpdate = true
	
End Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
	Dim apstrMsg

	select case apintMsgCd
	case "1"
		apstrMsg = Replace(MSG_INF005,"{0}","卸食材在庫情報")
	case CStr(P_CON_PHASE_UPDATE)
		apstrMsg = MSG_INF003
	case CStr(P_CON_PHASE_DELETE)
		apstrMsg = MSG_INF002
	case "99"
		apstrMsg = MSG_ERR001
	end select	
	%>
	<form action="default.asp" method="post" name="frmMeisai" id="frmMeisai" onsubmit="return false">
	  <table height="70%" width="70%" class="tbl_cener">
		<tr>
		  <td align="center" valign="middle">
		    <span style="color: red; font-weight: bold;"><% = apstrMsg %></span>
		  </td>
		</tr>
	  </table>
	</form>
	<script>
	<!--
		$("#imgSearchAgain").show();
		$("#imgUpdate").hide();
		$("#imgDelete").hide();
	//-->
	</script>
<% 
End sub
%>