<!-- error.asp Rev 11.6.24 -->
<%
'************************************************************************
'*  ファイル名      : error.asp
'*  機能概要        : メッセージ画面のHTML作成
'*  備考            :
'*  更新履歴        : Rev 11.6.24 新規作成 by 橋本
'************************************************************************
Dim apBlnImgRtnVisible         '戻るボタン表示フラグ
Dim apBlnImgUpdateVisible      '更新ボタン表示フラグ
Dim apBlnImgSearchVisible      '検索ボタン表示フラグ
Dim apBlnImgSearchAgainVisible '再検索ボタン表示フラグ
Dim apBlnImgFileDLVisible      'ファイルレイアウトDLボタン表示フラグ
Dim apBlnImgUpLoadVisible      'アップロードボタン表示フラグ

Sub asDisplayMsg(ByVal vMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg()
'*  機能概要　: メッセージ表示HTML文作成
'*  引数　　　: vMsgCd:メッセージCD
'*  備考　　　:
'*  更新履歴  : Rev 11.6.24 新規作成 by 橋本
'************************************************************************
  Dim xStrMsg
  
  Select Case vMsgCd
  Case 1
    '「企業マスタより決算月・決算日を取得できませんでした」
    xStrMsg = MSG_INF009
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
    apBlnImgSearchAgainVisible = "false"
    apBlnImgFileDLVisible = "false"
    apBlnImgUpLoadVisible = "false"
  Case 2
    '「店舗マスタに必要なデータが存在しませんでした」
    xStrMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
    apBlnImgSearchAgainVisible = "false"
    apBlnImgFileDLVisible = "false"
    apBlnImgUpLoadVisible = "false"
  Case 3
    '「更新が終了しました」
    xStrMsg = MSG_INF003
  Case 4
    '「当画面では範囲外のデータが指定されています。<br>「戻る」ボタンで前画面へ戻って再度検索してください」
    xStrMsg = MSG_ERR020
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
    apBlnImgSearchAgainVisible = "false"
    apBlnImgFileDLVisible = "false"
    apBlnImgUpLoadVisible = "false"
  Case 5
    '「指定期間(日付)のデータは入力できません<br>期間を選択し直してください」
    xStrMsg = MSG_ERR021
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "true"
    apBlnImgSearchAgainVisible = "false"
    apBlnImgFileDLVisible = "false"
    apBlnImgUpLoadVisible = "false"
  Case 6
    '「コントロールマスタに必要なデータが存在しませんでした」
    xStrMsg = Replace(MSG_INF006,"{0}","コントロールマスタ")
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
    apBlnImgSearchAgainVisible = "true"
    apBlnImgFileDLVisible = "true"
    apBlnImgUpLoadVisible = "true"
  Case SQL_DATA_NONE
    '「検索データはありませんでした」
    xStrMsg = MSG_INF007
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
    apBlnImgSearchAgainVisible = "false"
    apBlnImgFileDLVisible = "false"
    apBlnImgUpLoadVisible = "false"
  Case SQL_NG
    '「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
    xStrMsg = MSG_ERR001
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
    apBlnImgSearchAgainVisible = "false"
    apBlnImgFileDLVisible = "false"
    apBlnImgUpLoadVisible = "false"
  Case 7
    Select Case apIntUpload_ErrCd
	Case 0
	  xStrMsg = "正常に送信されました"
      apBlnImgUpdateVisible = "false"
      apBlnImgSearchVisible = "false"
      apBlnImgSearchAgainVisible = "true"
      apBlnImgFileDLVisible = "true"
      apBlnImgUpLoadVisible = "true"
	Case 1
	  xStrMsg = "送信に失敗しました"
      apBlnImgUpdateVisible = "false"
      apBlnImgSearchVisible = "false"
      apBlnImgSearchAgainVisible = "true"
      apBlnImgFileDLVisible = "true"
      apBlnImgUpLoadVisible = "true"
	Case 99
	  xStrMsg = "データの更新に失敗しました"
      apBlnImgUpdateVisible = "false"
      apBlnImgSearchVisible = "false"
      apBlnImgSearchAgainVisible = "true"
      apBlnImgFileDLVisible = "true"
      apBlnImgUpLoadVisible = "true"
	Case Else
	  xStrMsg = MSG_ERR001
      apBlnImgUpdateVisible = "false"
      apBlnImgSearchVisible = "false"
      apBlnImgSearchAgainVisible = "false"
      apBlnImgFileDLVisible = "false"
      apBlnImgUpLoadVisible = "false"
    End Select
  Case 8
    '「ログインした店舗は既に閉店店舗として設定されています<br>閉店店舗でデータの入力はできません」
    xStrMsg = MSG_ERR030
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
    apBlnImgSearchAgainVisible = "false"
    apBlnImgFileDLVisible = "false"
    apBlnImgUpLoadVisible = "false"
  End Select
  
  If vMsgCd <> "3" And vMsgCd <> "5" Then %>
<form id="frmSearch" name="frmSearch" action="" method="post">
  <input type="hidden" name="hidPhase" value="<%= SESSION("PROCID") %>">
  <input type="hidden" id="hidSearchDispFlg" name="hidSearchDispFlg" value="<%= apStrSearchFlg %>">
  <input type="hidden" id="hidSelGyotaiCd" name="hidSelGyotaiCd" value="<%= Request("hidSelGyotaiCd") %>">
  <input type="hidden" id="hidSelGyotaiName" name="hidSelGyotaiName" value="<%= Request("hidSelGyotaiName") %>">
  <input type="hidden" id="selNendo" name="selNendo" value="<%= Request("selNendo") %>">
  <input type="hidden" id="selMonth" name="selMonth" value="<%= Request("selMonth") %>">
  <input type="hidden" id="hidTenpoTbl" name="hidTenpoTbl" value="<%= Request("hidTenpoTbl") %>">
  <input type="hidden" id="hidSelTenpoName" name="hidSelTenpoName" value="<%= Request("hidSelTenpoName") %>">
  <input type="hidden" name="selTenpoList" value="<%= Request("selTenpoList") %>">
  <input type="hidden" name="hidKessanM" value="<%= Request("hidKessanM") %>">
  <input type="hidden" name="hidKessanD" value="<%= Request("hidKessanD") %>">
  <input type="hidden" name="hidNendoFlg" value="<%= Request("hidNendoFlg") %>">
  <input type="hidden" name="hidGetudoFlg" value="<%= Request("hidGetudoFlg") %>">
  <input type='hidden' id='hidTenpoTbl' name='hidTenpoTbl' value="<%= Request("hidTenpoTbl") %>">
  <input type="hidden" name="hidInputChk" value="0">
  <input type="hidden" id="hidRdoJyoKen" name="hidRdoJyoKen" value="<%= Request("hidRdoJyoKen") %>">
  <% 'セッションチェック用hidden項目
     Call csSessionCheck_hiddenHtml() %>
  <% 'ドリルダウン用hidden項目 %>
  <% Call csMoveDisp_hiddenHtml(apStrDispCount, apStrCookieCount, "0", P_CON_URL, apStrSeniMotoURL, apStrNextSearchExecuteFlg) %>
</form>
<form id="frmChange" name="frmChange" action="default.asp" method="post">
  <input type="hidden" name="hidPhase">
  <% 'セッションチェック用hidden項目
     Call csSessionCheck_hiddenHtml() %>
</form>
<% End If %>
<div id="divMsg" style="width:100%;height:200px;">
  <table width="90%" height="200px">
    <tr>
      <td width="90%" height="200px" align="center" valign="middle">
        <span style="color: red; font-weight: bold;"><% = xStrMsg %></span>
      </td>
    </tr>
  </table>
</div>
<% 
End Sub
%>