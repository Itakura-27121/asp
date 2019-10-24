<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*	ファイル名		: 0common_vbscript.asp
'*	版数			: 001
'*	機能概要		: VBScriptのプロジェクト内共通処理
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
'グローバル変数
Dim agstrSessionID			'セッションID
Dim agstrCreateDate			'WK作成日付

Dim agblnDegugMode			'デバッグモード
Dim agblnDummyMode			'ダミーデータモード
Dim agintError				'エラーコード
Dim agstrErrorDetail		'エラー詳細情報（デバッグモード用）

'グローバル定数
' ヘッダタイトル
Const P_CON_HEADER_TITLE		 	 = "食材在庫情報管理マスタ"
' 検索条件(管理単位)
Const P_CON_KANRI_TANI_KIGYO		 = 1
Const P_CON_KANRI_TANI_SYOKUZAI		 = 2
' 検索条件(在庫管理対象)
Const P_CON_ZAIKO_KANRI_TAISHO_ALL	 = 0
Const P_CON_ZAIKO_KANRI_TAISHO_YES	 = 1
Const P_CON_ZAIKO_KANRI_TAISHO_NO	 = 2
' 検索条件(警告数)
Const P_CON_KEIKOKU_NUM_ALL			 = 0
Const P_CON_KEIKOKU_NUM_INPUT		 = 1
Const P_CON_KEIKOKU_NUM_ZERO		 = 2
' エラーコード
Const P_CON_ERR_DATABASE_ERROR	 = 99	'データベースエラー
Const P_CON_ERR_SHIIRESAKI_NONE	 = 100	'M_仕入先データなし
Const P_CON_ERR_KIGYO_NONE		 = 200	'M_企業データなし
Const P_CON_ERR_DAIBUNRUI_NONE	 = 300	'M_大分類データなし
Const P_CON_ERR_CREATE_WORK		 = 401	'ワーク作成失敗
Const P_CON_ERR_UPDATE_WORK		 = 402	'ワーク更新失敗
Const P_CON_ERR_UPDATE_MEISAI	 = 403	'明細更新失敗

'デバッグモード/ダミーデータモード設定
	agblnDegugMode = False
'	agblnDegugMode = True
	agblnDummyMode = False

Function afIsKigyoLogin()
'************************************************************************
'*	関数名			: Function afIsKigyoLogin
'*	版数			: 001
'*	機能概要		: 企業ログインか仕入先ログインかを判定する
'*	引数			: 無し
'*	戻り値			: True:企業ログイン/False:仕入先ログイン
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
	If Session("wk_ComType") = 2 Then
		'仕入先ログイン
		afIsKigyoLogin = False
	Else
		afIsKigyoLogin = True
	End If
End Function
%>

<%
Sub asMake_Header()
'************************************************************************
'*	関数名			: Sub asMake_Header
'*	版数			: 001
'*	機能概要		: HTMLヘッダの中身作成（タイトル画面とエラー画面）
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_HEADER_TITLE %></title>
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
End Sub
%>

<%
Sub asMake_Html_Message(xstrMessage, xstrDetail, xblnBackMenu)
'************************************************************************
'*	関数名			: Sub asMake_Html_Message
'*	版数			: 001
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: xstrMessage：表示するメッセージ
'*					: xstrDetail：デバッグモード用
'*					: xblnBackMenu：メニューに戻るを表示する場合True
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
Dim xDetailBlock
	xDetailBlock = ""
	If xstrDetail <> "" Then
		If agblnDegugMode Then
			xDetailBlock = "<tr><td><textarea style='width:100%;height:200px;'>" & xstrDetail & "</textarea></td></tr>"
		Else
			xDetailBlock = "<!--" & xstrDetail & "-->"
		End if
	End If
%>
	<table width="100%" height="90%">
	<tr>
		<td width="100%" height="90%" align="center" valign="center">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
			<%	If xblnBackMenu Then %>
			<br>
			<br>
			<table>
			<tr>
				<td>
					<input type="button" id="btnReturnMenu" value="ﾒﾆｭｰに戻る" style="width: 100px; height: 25px;"
					 onclick="frmMenu.submit();" />
				</td>
			</tr>
			</table>
			<%	End If %>
			<% = xDetailBlock %>
		</td>
	</tr>
	</table>
	<%	If xblnBackMenu Then %>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent" onsubmit="return false">
	</form>
	<%	End If %>
<%
End Sub
%>

<%
Sub asGotoErrorPage()
'************************************************************************
'*	関数名			: Sub asGotoErrorPage
'*	版数			: 001
'*	機能概要		: エラーページへの遷移処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
Dim xstrUrl
	xstrUrl = "error.asp"
	xstrUrl = xstrUrl & "?errorCd=" & agintError
	If agblnDegugMode Then
		xstrUrl = xstrUrl & "&errDetail=" & agstrErrorDetail
	End If
%>
<script Language="JavaScript">
<!--
function GotoError() {
	top.location.href = "<% = xstrUrl %>";
}
-->
</script>
<body onload="GotoError();"></body>
<%
End Sub
%>

<%
Function afGetErrorMessage(xErrorCd)
'************************************************************************
'*	関数名			: Function afGetErrorMessage
'*	版数			: 001
'*	機能概要		: エラーコードからエラーメッセージを取得
'*	引数			: xErrorCd：エラーコード
'*	戻り値			: エラーメッセージ
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
	
	afGetErrorMessage = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	
	If IsNumeric(xErrorCd) Then
		Select Case CInt(xErrorCd)
		Case P_CON_ERR_DATABASE_ERROR
			'データベースエラー
			afGetErrorMessage = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
			
		Case P_CON_ERR_SHIIRESAKI_NONE
			'M_仕入先データなし
			afGetErrorMessage = "取引設定データが存在しませんでした"
			
		Case P_CON_ERR_KIGYO_NONE
			'M_企業データなし
			afGetErrorMessage = "取引設定データが存在しませんでした"
			
		Case P_CON_ERR_DAIBUNRUI_NONE
			'M_大分類データなし
			afGetErrorMessage = "大分類マスタに必要なデータが存在しませんでした"
			
		Case P_CON_ERR_CREATE_WORK
			'ワーク作成失敗
			afGetErrorMessage = "データ取得に失敗しました"
			
		Case P_CON_ERR_UPDATE_WORK
			'ワーク更新失敗
			afGetErrorMessage = "更新に失敗しました"
			
		Case P_CON_ERR_UPDATE_MEISAI
			'明細更新失敗
			afGetErrorMessage = "更新に失敗しました"
			
		End Select
	End If
End Function
%>

<%
Sub asMakeCalendarList(vintFrom, vintTo, vintDigit, vstrDefault, vstrblankValue)
'************************************************************************
'*	関数名			: Sub asMakeCalendarList
'*	版数			: 001
'*	機能概要		: カレンダー向けのリスト作成処理。<option>を出力する。
'*	引数			: vintFrom：開始
'*					: vintTo：終了
'*					: vintDigit：ゼロ埋め桁数。年なら4、月・日なら2。
'*					: vstrDefault：デフォルト選択値
'*					: vstrblankValue：先頭に空白追加する場合の値。Nullならば先頭空白なし。
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
Dim xIdx
Dim xValue
	If Not(IsEmpty(vstrblankValue)) And Not(IsNull(vstrblankValue)) Then
		If vstrblankValue = vstrDefault Then
			Response.Write "<option value=""" & vstrblankValue & """ selected>　</option>" & vbCrLf
		Else
			Response.Write "<option value=""" & vstrblankValue & """>　</option>" & vbCrLf
		End If
	End If
	For xIdx = vintFrom to vintTo
		xValue = cfZeroFmt(xIdx, vintDigit)
		If xValue = vstrDefault Then
			Response.Write "<option value=""" & xValue & """ selected>" & xIdx & "</option>" & vbCrLf
		Else
			Response.Write "<option value=""" & xValue & """>" & xIdx & "</option>" & vbCrLf
		End If
	Next
End Sub
%>
