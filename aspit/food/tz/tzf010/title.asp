<!-- title.asp Rev 13.3.19 -->
<%
'************************************************************************
'*  ファイル名      : title.asp
'*  機能概要        : タイトル画面表示
'*  備考            :
'*  更新履歴        : Rev 13.3.19 新規作成 by tamura
'************************************************************************
%>
<div class="divTitleBox1">
  <div class="divTitleBox2">
    <table width="100%">
      <tr>
      <% If apMenuStrPhase = P_CON_EIGYOUBI_PHASE Then %>
        <td>
          <div class="divTitleBox3"><%= P_CON_TITLE_EIGYOUBI %></div>
        </td>
      <% Else %>
        <td>
          <div class="divTitleBox3"><%= P_CON_TITLE_URIAGEBI %></div>
        </td>
      <% End If %>
        <td align="right">
          <img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="imgSearchLayer" name="imgSearchLayer"
               alt="出力条件を非表示にします"class="img_button" onclick="asjChangeKensakuDisplayAuto();">
        </td>
      </tr>
    </table>
  </div>
</div>
