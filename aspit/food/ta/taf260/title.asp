<!-- title.asp Rev 11.6.24 -->
<%
'************************************************************************
'*  ファイル名      : title.asp
'*  機能概要        : タイトル画面表示
'*  備考            :
'*  更新履歴        : Rev 11.6.24 新規作成 by 橋本
'************************************************************************
%>
<div class="divTitleBox1">
  <div class="divTitleBox2">
    <table width="430px">
      <tr>
      <% If apStrPhase = P_CON_UPLOAD Then %>
        <td>
          <div class="divTitleBox3"><%= P_CON_TITLE_UPLOAD %></div>
        </td>
      <% Else %>
        <td>
          <div class="divTitleBox3"><%= P_CON_TITLE %></div>
        </td>
        <% If apIntDefault_ErrCd = 0 Or apIntDefault_ErrCd = 5 Then %>
        <td>
          <% If apStrSearchFlg = "1" Then %>
          <img src="<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>" id="imgSearchLayer" name="imgSearchLayer"
               alt="出力条件を表示します"class="img_button" onclick="asjChangeKensakuDisplay();">
          <% Else %>
          <img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="imgSearchLayer" name="imgSearchLayer"
               alt="出力条件を非表示にします"class="img_button" onclick="asjChangeKensakuDisplay();">
          <% End If %>
        </td>
        <% End If %>
      <% End If %>
      </tr>
    </table>
  </div>
</div>
