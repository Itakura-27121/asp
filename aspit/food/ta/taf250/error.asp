<!-- error.asp Rev 23.11.17 -->
<%
'************************************************************************
'*  ファイル名      : error.asp
'*  機能概要        : メッセージ画面のHTML作成
'*  備考            :
'*  更新履歴        : Rev 11.6.6 新規作成 by 橋本
'*                  : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
Dim apBlnImgRtnVisible    '戻るボタン表示フラグ
Dim apBlnImgUpdateVisible '更新ボタン表示フラグ
Dim apBlnImgSearchVisible '検索ボタン表示フラグ

Sub asDisplayMsg(ByVal vMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg()
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: vMsgCd:ﾒｯｾｰｼﾞCD
'*  備考　　　:
'*  更新履歴  : Rev 11.6.6 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xStrMsg
  Dim xIntIdx

  Select Case vMsgCd
  Case 1
    '「企業マスタより決算月・決算日を取得できませんでした」
    xStrMsg = MSG_INF009
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case 2
    '「業態マスタに必要なデータが存在しませんでした」
    xStrMsg = Replace(MSG_INF006,"{0}","業態マスタ")
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case 3
    '「更新が終了しました」
    xStrMsg = MSG_INF003
  Case 4
    '「指定期間(日付)のデータは入力できません<br>期間を選択し直してください」
    xStrMsg = MSG_ERR021
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case 5
    '「店舗マスタに必要なデータが存在しませんでした」
    xStrMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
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
  
  If vMsgCd <> "3" And vMsgCd <> "4" Then %>
<form id="frmSearch" name="frmSearch" action="" method="post">
  <input type="hidden" name="hidPhase" value="<%= SESSION("PROCID") %>">
  <input type="hidden" id="selNendo" name="selNendo" value="<%= Request("selNendo") %>">
  <input type="hidden" id="hidSearchDispFlg" name="hidSearchDispFlg" value="<%= apStrSearchFlg %>">
  <input type="hidden" name="hidKessanM" value="<%= Request("hidKessanM") %>">
  <input type="hidden" name="hidKessanD" value="<%= Request("hidKessanD") %>">
  <input type="hidden" name="hidNendoFlg" value="<%= Request("hidNendoFlg") %>">
  <input type="hidden" name="hidGetudoFlg" value="<%= Request("hidGetudoFlg") %>">
  <input type="hidden" name="selTenpoList" value="<%= Request("selTenpoList") %>">
  <input type="hidden" name="hidTenpoCnt" value="<%= Request("hidTenpoCnt") %>">
  <input type="hidden" id="hidSelTenpoName" name="hidSelTenpoName" value="<%= Request("hidSelTenpoName") %>">
  <input type="hidden" id="hidRdoJyoKen" name="hidRdoJyoKen" value="<%= Request("hidRdoJyoKen") %>">
  <input type="hidden" id="hidTenpoTbl" name="hidTenpoTbl" value="<%= Request("hidTenpoTbl") %>">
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
<% 
End Sub
%>