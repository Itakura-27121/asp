<!-- error.asp Rev 12.12.19 -->
<%
'************************************************************************
'*	ファイル名		: error.asp
'*	機能概要		: メッセージ画面のHTML作成
'*	備考			:
'*	更新履歴		: Rev 12.12.19 新規作成 by 井上
'************************************************************************
Dim apBlnImgUpdateVisible '更新ボタン表示フラグ
Dim apBlnImgSearchVisible '検索ボタン表示フラグ

Sub asDisplayMsg(ByVal vMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg()
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: vMsgCd:ﾒｯｾｰｼﾞCD
'*  備考　　　:
'*	更新履歴  : Rev 12.12.19 新規作成 by 井上
'************************************************************************
  Dim xStrMsg
    
  Select Case vMsgCd
  Case 1
    '「小口現金基本マスタが登録されていません。」
    xStrMsg = Replace(MSG_INF005,"{0}","小口現金基本")
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case 2
    '「店舗マスタに必要なデータが存在しませんでした」
    xStrMsg = Replace(MSG_INF006,"{0}","店舗マスタ")
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "false"
  Case 3
    '「登録が終了しました」
    xStrMsg = MSG_INF001
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "true"
  Case 4
    '「検索データはありませんでした」
    xStrMsg = MSG_INF007
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "true"
  Case 5
    '「締処理が行われたためデータは入力できません。」
    xStrMsg = "締処理が行われたためデータは入力できません。"
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "true"
  Case 6
    '「締処理済みのため入金入力は行えません。」
    xStrMsg = "締処理済みのため入金入力は行えません。"
    apBlnImgUpdateVisible = "false"
    apBlnImgSearchVisible = "true"
  Case 99
    '「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
    xStrMsg = MSG_ERR001
    apBlnImgUpdateVisible = "false"
    If apStrPhase = P_CON_DEFAULT Then
      apBlnImgSearchVisible = "false"
    Else
      apBlnImgSearchVisible = "true"
    End If
  End Select
  
  If vMsgCd = "1" Or vMsgCd = "2" Then %>
<form id="frmSearch" name="frmSearch" action="" method="post" target="_self">
  <% 'セッションチェック用hidden項目 %>
  <% Call csSessionCheck_hiddenHtml() %>
</form>
<% End If %>
<div id="divMsg" style="width:100%;">
    <table width="90%" height="200px">
    <tr>
        <td width="90%" height="200px" align="center" valign="middle">
            <span style="color: red; font-weight: bold;"><% = xStrMsg %></span>
        </td>
    </tr>
</table>
</div>

<script language="javascript">
<!--
    <% If apStrPhase = P_CON_UPDATE Then %>
		//検索部非表示
		$("#divKensaku").hide();
		asjChangeKensakuDisplay();
	<% End If %>
//-->
</script>

<% 
End Sub
%>