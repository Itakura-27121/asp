<!-- error.asp Rev 11.7.5 -->
<%
'************************************************************************
'*  ファイル名      : error.asp
'*  機能概要          : メッセージ画面のHTML作成
'*  備考                :
'*  更新履歴          : Rev 11.7.5 新規作成 by 橋本
'************************************************************************
Dim apBlnImgRtnVisible    '戻るボタン表示フラグ
Dim apBlnImgUpdateVisible '更新ボタン表示フラグ
Dim apBlnImgSearchVisible '検索ボタン表示フラグ
Dim apBlnImgSearchLayerVisible  '検索条件部表示フラグ

Sub asDisplayMsg(ByVal vMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg()
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: vMsgCd:ﾒｯｾｰｼﾞCD
'*  備考　　　:
'*  更新履歴    : Rev 11.7.5 新規作成 by 橋本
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
    '「店舗メニュー部門マスタに必要なデータが存在しませんでした」
    xStrMsg = Replace(MSG_INF006,"{0}","店舗メニュー部門マスタ")
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case 4
    '「入力データが存在しないため、更新を行いませんでした」
    xStrMsg = MSG_INF016
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "true"
  Case 5
    If apIntONFlg = 0 Then
      '「登録が終了しました」
      xStrMsg = MSG_INF001
    Else
      '「更新が終了しました」
      xStrMsg = MSG_INF003
    End If
  Case 6
    '画面遷移時のエラー(対象期間外)
    xStrMsg = MSG_ERR020
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case 7
    '「メニュー部門マスタに必要なデータが存在しませんでした」
    xStrMsg = Replace(MSG_INF006,"{0}","メニュー部門マスタ")
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case 8
    '「業態マスタに必要なデータが存在しませんでした」
    xStrMsg = Replace(MSG_INF006,"{0}","業態マスタ")
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case 9
    'BKデータ時のエラー
    xStrMsg = MSG_ERR021
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "true"
  Case 10
    '画面遷移時のエラー(閉店店舗)
    xStrMsg = MSG_ERR020_1
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case 11
    '閉店店舗ログイン時のエラー
    xStrMsg = MSG_ERR030
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case SQL_DATA_NONE
    '「検索データはありませんでした」
    xStrMsg = MSG_INF007
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "true"
    apBlnImgSearchLayerVisible = "true"
  Case SQL_NG
    '「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
    xStrMsg = MSG_ERR001
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
    apBlnImgSearchLayerVisible = "false"
  Case SQL_DATA_DEL
    '「ユーザによりデータが削除されています<br>検索をやり直してください」
    xStrMsg = MSG_ERR002
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "true"
    apBlnImgSearchLayerVisible = "true"
  End Select

  If vMsgCd <> "4" And vMsgCd <> "5" And vMsgCd <> SQL_DATA_NONE And vMsgCd <> SQL_DATA_DEL And vMsgCd <> "9" Then %>
<form id="frmSearch" name="frmSearch" action="" method="post">
  <% 'セッションチェック用hidden項目
     Call csSessionCheck_hiddenHtml() %>
  <% 'ドリルダウン用hidden項目 %>
  <% Call csMoveDisp_hiddenHtml(apStrDispCount, apStrCookieCount, "0", P_CON_URL, apStrSeniMotoURL, apStrNextSearchExecuteFlg) %>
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
<% If Request("hidPhase") = P_CON_CHANGE Then %>
  <script Language="JavaScript">
  <!--
    $(document).ready(function(){
      // コマンドボタン表示制御
      $("#imgSearchLayer").toggle(<%= apBlnImgSearchLayerVisible %>);
      <% If vMsgCd = SQL_DATA_NONE Or vMsgCd = SQL_DATA_DEL Then %>
      $("#imgSearch").show();
      <% End If %>
      $("#imgUpdate").hide();
      $("#imgPageBack").show();
    });
  -->
 </script>
<% End If %>
<% 
End Sub
%>