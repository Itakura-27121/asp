<!-- Rev 12.9.18 -->
<!--#INCLUDE FILE="../../../common_t/timerecorder/include.asp"-->	<%' timerecorder共通%>
<!--#INCLUDE FILE="setPassword_js.asp"-->
<!--#INCLUDE FILE="../vbs_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名　: setPassword.asp
'*  機能概要　　: パスワード登録処理
'*  備考　　　　: セッションチェックは行わない！←メール送信後に設定するため
'*  　　　　　　: ※common_t/include.aspをインクルードしておくこと！
'*  更新履歴　　: Rev 12.9.18 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
%>

<%
Dim apstrSetPassWord_ErrorCd
Dim apstrSetPassWord_Phase
Dim apstrSetPassWord_KigyoCd
Dim apstrSetPassWord_ShainCd
Dim apstrSetPassWord_ProgramID
Dim apblnSetPassWord_CheckFlag
Dim apblnSetPassWord_CheckFlag_2
Dim apstrSetPassWord_ErrorString

Const P_CON_PASSWORD_ERR_PASSWORD_NONE = "1"
Const P_CON_PASSWORD_ERR_NYURYOKU      = "2"
Const P_CON_PASSWORD_ERR_KOUSHIN       = "3"
Const P_CON_PASSWORD_ERR_SAKUJO        = "4"
Const P_CON_PASSWORD_ERR_NULL_1        = "11"
Const P_CON_PASSWORD_ERR_NULL_2        = "12"
Const P_CON_PASSWORD_ERR_LENGTH        = "13"
Const P_CON_PASSWORD_ERR_UNMATCH       = "14"
Const P_CON_PASSWORD_ERR_WRONG         = "15"
Const P_CON_PASSWORD_ERR_DB_ERROR      = "99"
%>

<%
Function cfSetPassWord_CheckMaster(ByVal vKigyoCode, ByVal vShainCode, ByVal vDate, ByVal vDBConnect)
'************************************************************************
'*  関数名　　: Function cfSetPassWord_CheckMaster()
'*  機能概要　: パスワード要求有無の確認
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vShainCode : 社員CD
'*  　　　　　: vDate      : 日付[yyyy/mm/dd]
'*  　　　　　: vDBConnect : DB接続フラグ[True or False]
'*  戻り値　　: True:パスワード要求有り / False:要求無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'*            : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xData()

	cfSetPassWord_CheckMaster = False


	xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "  INNER JOIN VM_店舗別勤怠設定 "
	xSql = xSql & "     ON VM_店舗別勤怠設定.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND VM_店舗別勤怠設定.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & vDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "  WHERE M_社員.企業CD = " & vKigyoCode
	xSql = xSql & "    AND M_社員.表示用社員CD = " & vShainCode
	xSql = xSql & "    AND VM_店舗別勤怠設定.ﾒｰﾙﾊﾟｽﾜｰﾄﾞ = 1 "
	'検索データの取得
	Select Case cfMkArraySearchData(xSql, xCount, xData, vDBConnect)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "cfSetPassWord_CheckMaster(setPassword.asp):" & err.Description & "【SQL】" & xSql, "Error", "password")
			Exit Function
		Case SQL_DATA_NONE
		'データ無し時
			Exit Function
	End Select

	cfSetPassWord_CheckMaster = True

End Function
%>

<%
Function cfSetPassWord_IsMobile()
'************************************************************************
'*  関数名　　　: Function cfSetPassWord_IsMobile()
'*  機能概要　　: 使用端末が携帯かそれ以外か
'*  引数　　　　: 無し
'*  戻り値　　　: True:携帯 / False:携帯以外
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.18 新規作成 by 神田
'************************************************************************
Dim strAgentType	'ｷｬﾘｱ端末取得

	cfSetPassWord_IsMobile = False

	'キャリア端末取得
	strAgentType = Request.ServerVariables("HTTP_USER_AGENT")

	'キャリア判別
	If (Instr(1, strAgentType, "DOCOMO", 1) <> 0) Then

	ElseIf (Instr(1, strAgentType, "KDDI", 1) <> 0) Then

	ElseIf (Instr(1, strAgentType, "J-PHONE", 1) <> 0) Then  'ソフトバンクの歴史を全部書きます

	ElseIf (Instr(1, strAgentType, "Vodafone", 1) <> 0) Then

	ElseIf (Instr(1, strAgentType, "SoftBank", 1) <> 0) Then 'Disneyモバイルもここ含まれます

	ElseIf (Instr(1, strAgentType, "WILLCOM", 1) <> 0) Then

	ElseIf (Instr(1, strAgentType, "emobile", 1) <> 0) Then 'モバイルブラウザモードのみ
	Else    'その他、パソコンや、iphone、pcブラウザモード用
		Exit Function
	End If

	cfSetPassWord_IsMobile = True

End Function
%>

<%
Sub csSetPassWord_Main(ByVal vKigyoCode, ByVal vShainCode, ByVal vProgramId)
'************************************************************************
'*  関数名　　: Sub csSetPassWord_Main()
'*  機能概要　: パスワード登録画面メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'*            : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************

Dim apstrNaibuShainCD	'M_社員.表示用社員CDからM_社員.社員CDに変換した値

	'エラーCD初期化
	apstrSetPassWord_ErrorCd = 0
	'パスワードチェックフラグ初期化
	apblnSetPassWord_CheckFlag   = False
	apblnSetPassWord_CheckFlag_2 = False

	'企業CD・社員CDのセット
	If CStr(Trim(Request("hidSetPassWord_KigyoCode"))) = "" Then
		apstrSetPassWord_KigyoCd   = CStr(Trim(vKigyoCode))
		apstrSetPassWord_ShainCd   = CStr(Trim(vShainCode))
		apstrSetPassWord_ProgramID = CStr(Trim(vProgramId))
	Else
		apstrSetPassWord_KigyoCd   = CStr(Trim(Request("hidSetPassWord_KigyoCode")))
		apstrSetPassWord_ShainCd   = CStr(Trim(Request("hidSetPassWord_ShainCode")))
		apstrSetPassWord_ProgramID = CStr(Trim(Request("hidSetPassWord_ProgramID")))
	End If
	apstrSetPassWord_Phase = CStr(Request("hidSetPassWord_hidPhase"))
	If cfSetPassWord_IsMobile() Then
		'Mobile
		Select Case CStr(Trim(Request("btnInput")))
			Case "入力"
				apstrSetPassWord_Phase = "1"
			Case "パスワード変更"
				apstrSetPassWord_Phase = "3"
			Case "更新","削除"
				apstrSetPassWord_Phase = "2"
			Case ""
		End Select
	End If

	'DB接続するために必要
	SESSION("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_DB_ERROR
	Else
        If CStr(Trim(Request("hidSetPassWord_KigyoCode"))) = "" Then
            '(検索条件の)表示用社員CDから社員CDを取得　apstrSetPassWord_ShainCdに入れる
            If Not cfGetNaibuShainCD(apstrSetPassWord_KigyoCd, apstrSetPassWord_ShainCd, apstrSetPassWord_ShainCd) Then Exit Sub
        End If
		'データ取得
		Call csSetPassWord_DataMain()

		'DB接続解除
		Call cfCloseDatabase()
	End If

	'画面作成
	Call csSetPassWord_HtmlMain()


End Sub
%>

<%
Sub csSetPassWord_DataMain()
'************************************************************************
'*  関数名　　: Sub csSetPassWord_DataMain()
'*  機能概要　: パスワード登録画面データ取得メイン処理
'*  引数　　　: 無し
'*  備考　　　: tef060とtef200で使用
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'************************************************************************
Dim xPassWord
Dim xPassWord2
Dim xUserId


	'引継ぎ項目を取得
	xUserId    = ""	'ユーザーID
	xPassWord  = CStr(Trim(Request("txtPassWord")))		'検索用ﾊﾟｽﾜｰﾄﾞ
	xPassWord2 = CStr(Trim(Request("txtPassWord_2")))	'検索用ﾊﾟｽﾜｰﾄﾞ


	If apstrSetPassWord_Phase = "" Then
	'●初期表示処理●

	ElseIf apstrSetPassWord_Phase = "1" Or apstrSetPassWord_Phase = "3" Then
	'●パスワード認証●

		If apstrSetPassWord_Phase = "1" Then
			apblnSetPassWord_CheckFlag_2 = True
		End If
		'パスワードが合っているか
		Select Case cfCheckJugyouinPassWord(apstrSetPassWord_KigyoCd, apstrSetPassWord_ShainCd, xPassWord)
			Case SQL_NG
			'DBｴﾗｰ
				apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_DB_ERROR
				Exit Sub
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
				apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_PASSWORD_NONE
				Exit Sub
		End Select
		apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_NYURYOKU
		apblnSetPassWord_CheckFlag = True

	ElseIf apstrSetPassWord_Phase = "2" Then
	'●更新処理●

		apblnSetPassWord_CheckFlag = True

		If cfSetPassWord_IsMobile() Then
		'Mobile
			If CStr(Trim(Request("btnInput"))) = "更新" Then
				'入力チェック
				If Not cfSetPassWord_CheckKoushin(xPassWord, xPassWord2) Then Exit Sub
			Else
				xPassWord  = ""
				xPassWord2 = ""
			End If
		End If
        
		If Not cfUpdateJugyouinPassWord(apstrSetPassWord_KigyoCd, apstrSetPassWord_ShainCd, xPassWord, xUserId) Then
			'DBｴﾗｰ
			apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_DB_ERROR
			Exit Sub
		End If
		'更新完了
		If xPassWord <> "" Then
			apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_KOUSHIN
		Else
			apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_SAKUJO
		End If
		apblnSetPassWord_CheckFlag_2 = True

	End If

End Sub
%>

<%
Function cfSetPassWord_CheckKoushin(ByVal vValue1, ByVal vValue2)
'************************************************************************
'*  関数名　　: Function cfSetPassWord_CheckKoushin()
'*  機能概要　: 更新時の入力チェック
'*  引数　　　: 
'*  戻り値　　: True:チェックOK / False:チェックNG
'*  備考　　　: 携帯のみ使用
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'************************************************************************

	cfSetPassWord_CheckKoushin = False

	'必須チェック
	If CStr(Trim(vValue1)) = "" Then
		apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_NULL_1
		Exit Function
	End If
	If CStr(Trim(vValue2)) = "" Then
		apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_NULL_2
		Exit Function
	End If

	'桁数チェック
	If LenB(CStr(Trim(vValue1))) > 8 Then
		apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_LENGTH
		Exit Function
	End If

	'確認パスワードと合っているか
	If CStr(Trim(vValue1)) <> CStr(Trim(vValue2)) Then
		apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_UNMATCH
		Exit Function
	End If

	Dim xLower
	Dim xUpper
	Dim xNumber
	Dim xSign
	Dim xCheck
	Dim xIdx
	Dim xVal
	xLower  = "qwertyuiopasdfghjklzxcvbnm"
	xUpper  = "QWERTYUIOPASDFGHJKLZXCVBNM"
	xNumber = "1234567890"
	xSign   = "-^;.!#$=+_"
	xCheck = xLower & xUpper & xNumber & xSign
	apstrSetPassWord_ErrorString = xCheck
	
	For xIdx = 1 To Len(vValue1)
		xVal = Mid(vValue1, xIdx + 1, 1)
		If InStr(1, xCheck, xVal) = 0 Then
			apstrSetPassWord_ErrorCd = P_CON_PASSWORD_ERR_WRONG
			Exit Function
		End If
	Next
	
	cfSetPassWord_CheckKoushin = True

End Function
%>

<%
Sub csSetPassWord_HtmlMain()
'************************************************************************
'*  関数名　　: Sub csSetPassWord_HtmlMain()
'*  機能概要　: パスワード登録画面HTML作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'************************************************************************

	If cfSetPassWord_IsMobile() Then
		'Mobile
		Call csSetPassWord_HtmlMobile()
	Else
		'PC・タブレット・スマホ
		Call csSetPassWord_HtmlPC()
	End If

End Sub
%>

<%
Sub csSetPassWord_HtmlMobile()
'************************************************************************
'*  関数名　　: Sub csSetPassWord_HtmlMobile()
'*  機能概要　: パスワード登録画面HTML作成(携帯)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=Shift_JIS">
<META http-equiv="Pragma" content="no-cache">
<META http-equiv="Cache-Control" content="no-cache">
<META http-equiv="Expires" content="0"> 
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = COMMON_CSS %>">
<title>パスワード設定</title>
</head>

<body link=#0000ff vlink=#800080 alink=#808000>

<%
If apblnSetPassWord_CheckFlag = False Then
'■■■■■ パスワード入力 ■■■■■■
%>
	<%'タイトル部%>
	<br>

	<h2><font color=navy>パスワード入力</font></h2>

	<hr><center>パスワード入力</center><hr>

	<div>
		<span class="forMessage"><%= cfSetPassWord_ErrorMessage(apstrSetPassWord_ErrorCd) %></span>

		<form name="frmInputPassWord" method="post" action="">
			<font color=navy>■パスワード</font>
			<br>
			<input type="password" name="txtPassWord" maxlength="8">
			<br>
			<br>

			<div align=right>
				<input type="submit" name="btnInput" value="パスワード変更">
				<input type="submit" name="btnInput" value="入力">
			</div>

		<%'hidden項目
		Call csSetPassWord_MakeHtmlHidden()%>
		</form>
	</div>

<%
ElseIf apblnSetPassWord_CheckFlag_2 = False Then
'■■■■■ パスワード入力 ■■■■■■
%>

	<%'タイトル部%>
	<br>

	<h2><font color=navy>パスワード変更</font></h2>

	<hr><center>パスワード変更</center><hr>



	<div>
		<span class="forMessage"><%= cfSetPassWord_ErrorMessage(apstrSetPassWord_ErrorCd) %></span>

		<form name="frmChangePassWord" method="post" action="">
			<font color=navy>■新パスワード</font>
			<br>
			<input type="password" name="txtPassWord" maxlength="8">
			<br>
			<br>

			<font color=navy>■新パスワード(確認)</font>
			<br>
			<input type="password" name="txtPassWord_2" maxlength="8">
			<br>
			<br>

			<font class="forMessage">※8桁以内で設定してください</font>
			<br>
			<br>

			<div align=right>
				<input type="submit" name="btnInput" value="削除">
				<input type="submit" name="btnInput" value="更新">
			</div>

		<%'hidden項目
		Call csSetPassWord_MakeHtmlHidden()%>
		</form>
	</div>

<%
Else
'■■■■■ 入力および設定完了 ■■■■■■
%>
	<span class="forMessage"><%= cfSetPassWord_ErrorMessage(apstrSetPassWord_ErrorCd) %></span>
	<br>
	<form name="frmMovePassWord" method="post" action="<%=cfSetPassWord_ActionURL()%>">
		<table width="100%">
			<tr><td align="center">
			<br>
			<input type="submit" name="btnSubmit" value="<%= cfSetPassWord_ActionButtonName() %>">
			</td></tr>
		</table>
		<%'hidden項目
		Call csSetPassWord_MakeHtmlHidden()%>
	</form>
<%
End If
%>

</body>
</html>

<%
End Sub
%>

<%
Sub csSetPassWord_HtmlPC()
'************************************************************************
'*  関数名　　: Sub csSetPassWord_HtmlPC()
'*  機能概要　: パスワード登録画面HTML作成(PC・タブレット・スマホ)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'************************************************************************
Dim xOnLoad
Dim xTableWidth

	xOnLoad = ""
	If apblnSetPassWord_CheckFlag And apblnSetPassWord_CheckFlag_2 And cfSetPassWord_ErrorMessage(apstrSetPassWord_ErrorCd) = "" Then
		'パスワード入力OKの場合
		xOnLoad = "document.frmMovePassWord.submit();"
	End If

	xTableWidth = "250px"
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xTableWidth = "100%"
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%End If%>
<%'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
  '* 個別処理Inclide *
Call asJavaScript_SetPassword()%>
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS %>">
<title>パスワード設定</title>
</head>

<body onload="<%=xOnLoad%>">

<%
If apblnSetPassWord_CheckFlag = False Then
'■■■■■ パスワード入力 ■■■■■■
%>
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">パスワード入力</div>
		<div style="clear:both;">
		</div>
	</div>

	<div id="divShinseiMeisai" style="margin:5px;">
		<span class="forMessage"><%= cfSetPassWord_ErrorMessage(apstrSetPassWord_ErrorCd) %></span>

		<form name="frmInputPassWord" method="post" target="_self" action="" onsubmit="return false;">
		<table width="<%=xTableWidth%>">
		<colgroup>
			<col width="100px" nowrap>
			<col width="auto" nowrap>
		</colgroup>
		<tr>
			<td class="cell_header" nowrap>パスワード</td>
			<td class="cell_field">
				<input type="password" name="txtPassWord" class="txt_100per" maxlength="8">
			</td>
		</tr>
		<tr>
			<td colspan="2" nowrap>
<!--
				<img src="<%=G_CON_IMG_BTN_SUB_SETTEI%>" id="imgSubPW_Set" alt="設定" class="img_button right">
-->
				<input type="button" class="right" name="btnNyuryoku" value="入力" onclick="asSetPassWord_Input();">
				<span class="right">&nbsp;&nbsp;</span>
				<input type="button" class="right" name="btnHenkou" value="パスワード変更"
				 onclick="document.frmInputPassWord.hidSetPassWord_hidPhase.value='3';document.frmInputPassWord.submit();">
			</td>
		</tr>
		</table>
		<%'hidden項目
		Call csSetPassWord_MakeHtmlHidden()%>
		</form>
	</div>

<%
ElseIf apblnSetPassWord_CheckFlag_2 = False Then
'■■■■■ パスワード変更 ■■■■■■
%>

	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">パスワード変更</div>
		<div style="clear:both;">
		</div>
	</div>

	<div id="divShinseiMeisai" style="margin:5px;">
		<span class="forMessage"><%= cfSetPassWord_ErrorMessage(apstrSetPassWord_ErrorCd) %></span>

		<form name="frmChangePassWord" method="post" target="_self" action="" onsubmit="return false;">
		<table width="<%=xTableWidth%>">
		<colgroup>
			<col width="120px" nowrap>
			<col width="auto" nowrap>
		</colgroup>
		<tr>
			<td class="cell_header" nowrap>新パスワード</td>
			<td class="cell_field">
				<input type="password" name="txtPassWord" class="txt_100per" maxlength="8">
			</td>
		</tr>
		<tr>
			<td class="cell_header" nowrap>新パスワード(確認)</td>
			<td class="cell_field">
				<input type="password" name="txtPassWord_2" class="txt_100per" maxlength="8">
			</td>
		</tr>
		<tr>
			<td class="cell_left forMessage" colspan="2">※8桁以内で設定してください</td>
		</tr>
		<tr>
			<td colspan="2">
				<img src="<%=G_CON_IMG_BTN_SUB_SAVE%>"   id="imgSubPW_Save"   class="img_button right" onclick="asSetPassWord_Save();">
				<img src="<%=G_CON_IMG_BTN_SUB_DELETE%>" id="imgSubPW_Delete" class="img_button right" onclick="asSetPassWord_Delete();">
			</td>
		</tr>
		</table>
		<%'hidden項目
		Call csSetPassWord_MakeHtmlHidden()%>
		</form>
	</div>

<%
Else
'■■■■■ 入力および設定完了 ■■■■■■
%>
	<div id="divShinseiMeisai" style="margin-top:40px;">
	<form name="frmMovePassWord" method="post" target="_self" action="<%=cfSetPassWord_ActionURL()%>" onsubmit="return false;">
	<table width="<%=xTableWidth%>">
	<tr>
		<td align="center">
			<span class="forMessage"><%= cfSetPassWord_ErrorMessage(apstrSetPassWord_ErrorCd) %></span>
		</td>
	</tr>
<%	If cfSetPassWord_ErrorMessage(apstrSetPassWord_ErrorCd) <> "" Then%>
	<tr>
		<td align="center">
			<input type="button" name="btnMove" value="<%= cfSetPassWord_ActionButtonName() %>" onclick="document.frmMovePassWord.submit();">
		</td>
	</tr>
<%	End If%>
	</table>
		<%'hidden項目
		Call csSetPassWord_MakeHtmlHidden()%>
	</form>
	</div>
<%
End If
%>

</body>
</html>

<%
End Sub
%>

<%
Sub csSetPassWord_MakeHtmlHidden()
'************************************************************************
'*  関数名　　: Sub csSetPassWord_MakeHtmlHidden()
'*  機能概要　: 共通hidden項目作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'************************************************************************
%>

	<input type="hidden" name="hidSetPassWord_KigyoCode" value="<%= apstrSetPassWord_KigyoCd %>">
	<input type="hidden" name="hidSetPassWord_ShainCode" value="<%= apstrSetPassWord_ShainCd %>">
	<input type="hidden" name="hidSetPassWord_hidPhase"  value="">
	<input type="hidden" name="hidSetPassWord_ProgramID" value="<%= apstrSetPassWord_ProgramID %>">

<%	Select Case LCase(apstrSetPassWord_ProgramID)
		Case "tef200"
		'シフト変更申請入力(従業員用)%>
			<input type="hidden" name="KigyoCode" value="<%= aplngKigyoCd%>">
			<input type="hidden" name="ShainCode" value="<%= aplngShainCd%>">
			<input type="hidden" name="DateFrom"  value="<%= apstrDateFrom%>">
			<input type="hidden" name="DateTo"    value="<%= apstrDateTo%>">
			<%'フェーズ設定%>
			<input type="hidden" name="hidPhase" value="<%= P_CON_PHASE_START %>">
			<%'携帯用%>
			<input type="hidden" name="selYearFrom"  value="<%= Left(apstrDateFrom,4) %>">
			<input type="hidden" name="selMonthFrom" value="<%= Mid(apstrDateFrom,6,2) %>">
			<input type="hidden" name="selDateFrom"  value="<%= Right(apstrDateFrom,2) %>">
			<input type="hidden" name="selYearTo"  value="<%= Left(apstrDateTo,4) %>">
			<input type="hidden" name="selMonthTo" value="<%= Mid(apstrDateTo,6,2) %>">
			<input type="hidden" name="selDateTo"  value="<%= Right(apstrDateTo,2) %>">
			<%'キー項目%>
			<input type="hidden" name="key1" value="<%= Request("key1") %>">
			<input type="hidden" name="key2" value="<%= Request("key2") %>">
			<input type="hidden" name="key3" value="<%= Request("key3") %>">
			<input type="hidden" name="key4" value="<%= Request("key4") %>">


<%	End Select

End Sub
%>

<%
Function cfSetPassWord_ActionURL()
'************************************************************************
'*  関数名　　: Function cfSetPassWord_ActionURL()
'*  機能概要　: 画面遷移するURLを取得
'*  引数　　　: 無し
'*  戻り値　　: URL
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'************************************************************************
Dim xActionURL

	Select Case LCase(apstrSetPassWord_ProgramID)
		Case "tef200"
			If cfSetPassWord_IsMobile() Then
			'Mobile
				xActionURL = "../../mobile/tef200/default.asp"
			Else
			'PC・タブレット・スマホ
				xActionURL = "../tef200/default.asp"
			End If

	End Select

	cfSetPassWord_ActionURL = xActionURL

End Function
%>

<%
Function cfSetPassWord_ActionButtonName()
'************************************************************************
'*  関数名　　: Function cfSetPassWord_ActionButtonName()
'*  機能概要　: 画面遷移するボタン名称を取得
'*  引数　　　: 無し
'*  戻り値　　: URL
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'************************************************************************
Dim xButtonName

	Select Case LCase(apstrSetPassWord_ProgramID)
		Case "tef200"
			xButtonName = "シフト変更申請入力へ"

	End Select

	cfSetPassWord_ActionButtonName = xButtonName

End Function
%>

<%
Function cfSetPassWord_ErrorMessage(vErrCd)
'************************************************************************
'*  関数名　　: Function cfSetPassWord_ErrorMessage()
'*  機能概要　: エラーメッセージ取得
'*  引数　　　: vErrCd :情報CD
'*  戻り値　　: エラーメッセージ
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'************************************************************************
Dim xErrorMessage

	xErrorMessage = ""

	Select Case CStr(vErrCd)

		'●パスワード画面●
		Case P_CON_PASSWORD_ERR_PASSWORD_NONE
		'「パスワードが正しくありません。」
			xErrorMessage = "パスワードが正しくありません。"

		'●入力チェック●
		Case P_CON_PASSWORD_ERR_NULL_1
		'「新しいパスワードを入力してください。」
			xErrorMessage = "新しいパスワードを入力してください。"

		Case P_CON_PASSWORD_ERR_NULL_2
		'「確認のため、新しいパスワードを再度入力してください。」
			xErrorMessage = "確認のため、新しいパスワードを再度入力してください。"

		Case P_CON_PASSWORD_ERR_LENGTH
		'「8字数以内で入力してください。」
			xErrorMessage = "8字数以内で入力してください。"

		Case P_CON_PASSWORD_ERR_UNMATCH
		'「パスワードが一致しません。再度入力してください。」
			xErrorMessage = "パスワードが一致しません。再度入力してください。"

		Case P_CON_PASSWORD_ERR_WRONG
		'「パスワードには、半角英数字　および<br>半角記号　''　以外使用できません。」
			xErrorMessage = "パスワードには、半角英数字　および<br>半角記号　" & apstrSetPassWord_ErrorString & "　以外使用できません。"


		'●共通メッセージ
		Case P_CON_PASSWORD_ERR_KOUSHIN
		'「更新が終了しました。」
			xErrorMessage = "パスワードの" & MSG_INF003

		Case P_CON_PASSWORD_ERR_SAKUJO
		'「削除が終了しました。」
			xErrorMessage = "パスワードの" & MSG_INF002

		'●共通エラー
		Case P_CON_PASSWORD_ERR_DB_ERROR
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
			xErrorMessage = MSG_ERR001
	
	End Select

	cfSetPassWord_ErrorMessage = xErrorMessage

End Function
%>