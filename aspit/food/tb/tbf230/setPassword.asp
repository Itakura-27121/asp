<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include.asp"-->
<!--#INCLUDE FILE="setPassword_js.asp"-->
<%
'************************************************************************
'*	ファイル名　: setPassword.asp
'*  機能概要　　: パスワード登録処理(Ajaxにて処理させる)
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
	'メイン
	Call asMain


Sub asMain()


	'エラーCD初期化
	aplngErrorCd = 0

	'DB接続するために必要
	SESSION("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = P_CON_ERR_DB_ERROR
	Else
		'データ取得
		Call asMain_PassWord()

		'DB接続解除
		Call cfCloseDatabase
	End If

	'画面作成
	Call asMakeHtml_PassWord()

	'JavaScript関数
	Call asJavaScript_SetPassword()

End Sub
%>

<%
Sub asMain_PassWord()
'************************************************************************
'*  関数名　　: Sub asMain_PassWord()
'*  機能概要　: パスワード登録メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xReturn


	'引継ぎ項目を取得
	aplngKigyoCd = Request("hidKigyoCode")	'企業CD
	aplngTenpoCd = Request("hidTenpoCode")	'店舗CD
	apstrToDay   = Request("hidToDay")		'本日日付
	apstrUserId  = Request("hidUserId")		'ユーザーID
	aplngSearchJugyouinCode = CStr(Request("txtSearchJugyouin"))'検索用従業員CD
	apstrSearchPassWord     = CStr(Request("txtSetPassWord"))	'検索用ﾊﾟｽﾜｰﾄﾞ
	apintSubWinExeFlg       = CStr(Request("hidExeFlg"))		'実行ﾌﾗｸﾞ(1:従業員ﾊﾟｽﾜｰﾄﾞ / 2:GPSﾊﾟｽﾜｰﾄﾞ)


	If CStr(Request("hidPhase")) = "" Then
	'●初期表示処理●

		If CStr(apintSubWinExeFlg) = "1" Then
		'★★従業員パスワード★★

			'①従業員が存在するか
			Select Case cfCheckTenpoJugyouin(aplngKigyoCd, aplngTenpoCd, aplngSearchJugyouinCode, apstrToDay)
				Case SQL_NG
				'DBｴﾗｰ
					aplngErrorCd = P_CON_ERR_DB_ERROR
					Exit Sub
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
					aplngErrorCd = P_CON_ERR_SHAIN_SEARCH_NONE
					Exit Sub
			End Select

			'②パスワードが合っているか
			Select Case cfCheckJugyouinPassWord(aplngKigyoCd, aplngSearchJugyouinCode, apstrSearchPassWord)
				Case SQL_NG
				'DBｴﾗｰ
					aplngErrorCd = P_CON_ERR_DB_ERROR
					Exit Sub
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
					aplngErrorCd = P_CON_ERR_PASSWORD_NONE
					Exit Sub
			End Select

		Else
		'★★GPSパスワード★★

			'①パスワードが合っているか
			Select Case afCheckGPSPassWord(aplngKigyoCd, aplngTenpoCd, apstrSearchPassWord)
				Case SQL_NG
				'DBｴﾗｰ
					aplngErrorCd = P_CON_ERR_DB_ERROR
					Exit Sub
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
					aplngErrorCd = P_CON_ERR_PASSWORD_NONE
					Exit Sub
			End Select
		End If

	Else
	'●更新処理●

		If CStr(apintSubWinExeFlg) = "1" Then
		'★★従業員パスワード★★

			If Not cfUpdateJugyouinPassWord(aplngKigyoCd, aplngSearchJugyouinCode, apstrSearchPassWord, apstrUserId) Then
				'DBｴﾗｰ
				aplngErrorCd = P_CON_ERR_DB_ERROR
				Exit Sub
			End If

			'更新完了
			aplngErrorCd = P_CON_ERR_KOUSHIN

		Else
		'★★GPSパスワード★★

			If Not cfUpdateGPSPassWord(aplngKigyoCd, aplngTenpoCd, apstrSearchPassWord, apstrUserId) Then
				'DBｴﾗｰ
				aplngErrorCd = P_CON_ERR_DB_ERROR
				Exit Sub
			End If

			'更新完了
			aplngErrorCd = P_CON_ERR_KOUSHIN

		End If

	End If


End Sub
%>

<%
Sub asMakeHtml_PassWord()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_PassWord()
'*  機能概要　: パスワード登録画面HTML作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%'タイトル部%>
<div class="common_search_div_title">
	<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
	<div style="float:left;">パスワード変更</div>
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button" style="float:right;" onclick="cfClosePopupSecond();">
	<div style="clear:both;">
	</div>
</div>

<div class="divSubWindowMeisai">
<%If aplngErrorCd <> 0 Then%>

<span class="forMessage"><%= asGetMessage_Error(aplngErrorCd) %></span>

<%Else%>
	<form name="frmSubWinPassWord">

	<table>
	<tr>
		<td class="cellTime_header">新パスワード</td>
		<td class="cellTime_field">
			<input type="password" name="txtNewPassWord_1" maxlength="8">
		</td>
	</tr>
	<tr>
		<td class="cellTime_header">新パスワード(確認)</td>
		<td class="cellTime_field">
			<input type="password" name="txtNewPassWord_2" maxlength="8">
		</td>
	</tr>
	<tr>
		<td class="cell_left forMessage" colspan="2">※8桁以内で設定してください</td>
	</tr>
	<tr>
		<td colspan="2">
			<br>
			<img src="<%=G_CON_IMG_BTN_SUB_SAVE%>"   id="imgSubPW_Save"   class="img_button right" onclick="asSetPassWord_Save();">
			<img src="<%=G_CON_IMG_BTN_SUB_DELETE%>" id="imgSubPW_Delete" class="img_button right" onclick="asSetPassWord_Delete();">
		</td>
	</tr>
	</table>

	<input type="hidden" name="hidKigyoCode"      value="<%= aplngKigyoCd %>">	<%'企業CD%>
	<input type="hidden" name="hidTenpoCode"      value="<%= aplngTenpoCd %>">	<%'店舗CD%>
	<input type="hidden" name="hidToDay"          value="<%= apstrToDay %>">	<%'本日日付%>
	<input type="hidden" name="hidUserId"         value="<%= apstrUserId %>">	<%'ユーザID%>
	<input type="hidden" name="txtSearchJugyouin" value="<%= aplngSearchJugyouinCode %>">	<%'検索用従業員CD%>
	<input type="hidden" name="txtSetPassWord"    value="<%= apstrSearchPassWord %>">		<%'検索用ﾊﾟｽﾜｰﾄﾞ%>
	<input type="hidden" name="hidExeFlg"         value="<%= apintSubWinExeFlg %>">			<%'実行ﾌﾗｸﾞ(1:従業員ﾊﾟｽﾜｰﾄﾞ / 2:GPSﾊﾟｽﾜｰﾄﾞ)%>
	<input type="hidden" name="hidPhase"          value="0">	<%'処理フェーズ%>

	</form>
<%End If%>
</div>

<%
End Sub
%>