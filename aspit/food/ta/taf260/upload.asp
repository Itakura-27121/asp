<!-- upload.asp Rev 18.4.11 -->
<%
'************************************************************************
'*	ファイル名		: upload.asp
'*	機能概要		: アップロード画面表示
'*	備考			:
'*	更新履歴		: Rev 11.8.9 新規作成 by 橋本
'*	        		: Rev 18.4.11 No.17_016 売上データアップロード(s-582) by 矢俣
'*
'* ☆★No.17_016　売上データアップロード(s-582)により、
'*               この画面でのアップロード機能は使用しなくなりました。★☆
'*
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./upload_js.asp"-->
<%
Dim xStrSql

'データベース接続
If Not cfConnectDatabase() Then 
  apIntDefault_ErrCd = 99
  Call csOutputLogTxt(err.number, "(upload.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)
  Call asDisplayMsg(apIntDefault_ErrCd)
End If
	
xStrSql = "SELECT ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"

objRS.Open xStrSql,objConn,3,3
	
If objRS.EOF Or objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")="" Or isnull(objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")) Then
  agintDefault_ErrCd = 3
  Call csOutputLogTxt(err.number, "ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽの所得に失敗(search.asp)" & err.Description, "Error","tmf670")
  Call cfCloseDatabase
Else
  Session("UploadFileSavePath") = objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")
End If

'データベース接続解除
Call cfCloseDatabase()
	
'アップロードファイル名指定
Session("UploadFileName") = "yosan"

Call asMakeUpLoadHTML()
	
Sub asMakeUpLoadHTML()
'************************************************************************
'*  関数名　　: Sub asMakeUpLoadHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.8.9 新規作成 by 橋本
'************************************************************************
  'アップロード画面用Javascript作成
  Call asCreateUpLoadJavascript()
%>
<br>
<div align="center">
  <form enctype="multipart/form-data" id="frmUpLoad" name="frmUpLoad" action="../../common_t/upload.asp" method="post">
    <table>
      <tr>
	    <td nowrap class="common_search_cell_header cell_center" width="100px">
          送信ファイル
        </td>
	    <td nowrap class="cell_field" width="300px">
	      <input type="file" id="upLoadFile" name="uploadFile1" style="width:290px">
	    </td>
      </tr>
      <tr>
        <td colspan="2" class="cell_right">
          <img src="<%= G_CON_IMG_BTN_SUB_TRANSMIT %>" class="img_button" onclick="asjUpLoadCheck()" alt="送信" style="margin-top:5px;">
          <img src="<%= G_CON_IMG_BTN_SUB_RESET %>" class="img_button" onclick="asjUpLoadReset()" alt="入力リセット" style="margin-top:5px;">
        </td>
      </tr>
    </table>
    <% 'セッションチェック用hidden項目
	   Call csSessionCheck_hiddenHtml() %>
  </form>
  
  <form id="frmChange" name="frmChange" action="default.asp" method="post">
	<input type="hidden" name="hidPhase">
	<% 'セッションチェック用hidden項目
	   Call csSessionCheck_hiddenHtml() %>
  </form>
</div>
<%
End Sub
%>