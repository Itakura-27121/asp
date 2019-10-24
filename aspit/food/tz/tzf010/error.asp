<!-- error.asp Rev 16.12.19 -->
<%
'************************************************************************
'*  ファイル名      : error.asp
'*  機能概要        : メッセージ画面のHTML作成
'*  備考            :
'*  更新履歴        : Rev 13.3.19 新規作成 by tamura
'*          　      : Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'************************************************************************

Sub asDisplayMsg(ByVal vMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg()
'*  機能概要　: メッセージ表示HTML文作成
'*  引数　　　: vMsgCd:メッセージCD
'*  備考　　　:
'*  更新履歴  : Rev 13.3.19 新規作成 by tamura
'*          　: Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'************************************************************************
  Dim xStrMsg
  
  Select Case vMsgCd
  Case 2
    '「該当企業が存在しません」
    xStrMsg = "該当企業が存在しません"
  Case 3
    '「更新が終了しました」
    xStrMsg = MSG_INF003
  Case SQL_DATA_NONE
    '「検索データはありませんでした」
    xStrMsg = "条件に該当するデータはありません"
  Case SQL_NG
    '「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
    xStrMsg = MSG_ERR001
  Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
    '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
    xStrMsg = MSG_ERR001

  Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xStrMsg = MSG_ERR057
  End Select
  
  If vMsgCd <> "3" Then %>
<form id="frmSearch" name="frmSearch" action="" method="post">
  <% 'セッションチェック用hidden項目
     Call csSessionCheck_hiddenHtml() %>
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
  <script Language="JavaScript">
  <!--
	asjChangeKensakuDisplay(0);
    $("#imgUpdate").toggle(false);
    $("#imgConfirm").toggle(false);
    $("#hidErrorCd").val(<%=vMsgCd%>);
    
  -->
</script>
<% 
End Sub
%>