<!--Revision 12.4.27 -->
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2012/04/27 Rev 12.4.27 新規作成 by 橋本
'************************************************************************
Dim apBlnImgUpdateVisible		'更新ボタン表示制御フラグ
Dim apBlnImgSearchVisible		'検索ボタン表示制御フラグ

Sub asDisplayMsg(ByVal vMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg()
'*  機能概要　: メッセージ表示HTML文作成
'*  引数　　　: vMsgCd:メッセージCD
'*  備考　　　:
'*  更新履歴  : Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xStrMsg
	
	Select Case vMsgCd
	Case 1
		'「企業マスタより決算月・決算日を取得できませんでした」
		xStrMsg = MSG_INF009
		apBlnImgUpdateVisible = "false"
		apBlnImgSearchVisible = "false"
	Case 2
		'「店舗マスタに必要なデータが存在しませんでした」
		xStrMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
		apBlnImgUpdateVisible = "false"
		apBlnImgSearchVisible = "false"
	Case 3
		'「更新が終了しました」
		xStrMsg = MSG_INF003
	Case 4
		'「当画面では範囲外のデータが指定されています。<br>「戻る」ボタンで前画面へ戻って再度検索してください」
		xStrMsg = MSG_ERR020
		apBlnImgUpdateVisible = "false"
		apBlnImgSearchVisible = "false"
	Case 5
		'「指定期間(日付)のデータは入力できません<br>期間を選択し直してください」
		xStrMsg = MSG_ERR021
		apBlnImgUpdateVisible = "false"
		apBlnImgSearchVisible = "true"
	Case 6
		'「売上基本マスタに必要なデータが存在しませんでした」
		xStrMsg = Replace(MSG_INF006,"{0}","売上基本マスタ")
		apBlnImgUpdateVisible = "false"
		apBlnImgSearchVisible = "false"
	Case 7
		'「ログインした店舗は既に閉店店舗として設定されています<br>閉店店舗でデータの入力はできません」
		xStrMsg = MSG_ERR030
		apBlnImgUpdateVisible = "false"
		apBlnImgSearchVisible = "false"
	Case SQL_DATA_NONE
		'「検索データはありませんでした」
		xStrMsg = MSG_INF007
		apBlnImgUpdateVisible = "false"
		apBlnImgSearchVisible = "false"
	Case SQL_NG
		'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xStrMsg = MSG_ERR001
		apBlnImgUpdateVisible = "false"
		apBlnImgSearchVisible = "false"
	End Select
%>
<div id="divMsg" style="width:100%;height:200px;">
  <table width="90%" height="200px">
    <tr>
      <td width="90%" height="200px" align="center" valign="middle">
        <span style="color: red; font-weight: bold;"><% = xStrMsg %></span>
      </td>
    </tr>
  </table>
</div>

<% End Sub %>
