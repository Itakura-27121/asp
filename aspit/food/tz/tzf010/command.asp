<!-- command.asp Rev 13.3.19 -->
<%
'************************************************************************
'*	ファイル名		: command.asp
'*	機能概要		: コマンド画面表示
'*	備考			:
'*  更新履歴        : Rev 13.3.19 新規作成 by tamura
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
'画面表示カウントを取得
Dim xDispCount
Dim xCookieCount
Call cfMoveCount(xCookieCount,xDispCount)

%>
<div class="divImageBox">
  <% '左側 %>
	<img src="<% = G_CON_IMG_CMD_SEARCHEXECUTE %>" id="imgSearch" alt="検索" class="img_left img_button" onclick="asjOnclickSearch()">

  <% '右側 %>
<%'【右側】
	Dim xMsg
	
	xMsg = Replace(MSG_COMF001, "{0}", apStrTitle)
%>

  <%if apMenuStrPhase = P_CON_EIGYOUBI_PHASE then%>
	<%Call asCommonCommandButton(P_CON_TITLE_EIGYOUBI, CStr(Request("hidStartMode")), SYS_PORTAL_ID_URIAGE) %>
  <img src="<% = G_CON_IMG_CMD_URIBIUPD_SENI %>" id="imgUSeni" alt="売上日更新" class="img_right img_button" onclick="asjOnclickUribiUpdSeni()">
  <form id="frmUribiUpdSeni" name="frmUribiUpdSeni" action="default.asp?hidMenuPhase=1" method="post">
      <input type="hidden" id="hidStartMode" name="hidStartMode" value="<%=Request("hidStartMode")%>">
  </form>
  <%else%>
	<%Call asCommonCommandButton(P_CON_TITLE_URIAGEBI, CStr(Request("hidStartMode")), SYS_PORTAL_ID_URIAGE) %>
  <img src="<% = G_CON_IMG_CMD_EIGYOBIKAKUTEI_SENI %>" id="imgESeni" alt="営業日確定" class="img_right img_button" onclick="asjOnclickEigyobiKakuteiSeni()">
  <form id="frmEigyobiKakuteiSeni" name="frmEigyobiKakuteiSeni" action="default.asp" method="post">
      <input type="hidden" id="hidStartMode" name="hidStartMode" value="<%=Request("hidStartMode")%>">
  </form>
  <%end if%>
  <img src="<% = G_CON_IMG_CMD_CHECK %>" id="imgConfirm" alt="確認" class="img_right img_nodisp img_button" onclick="asjOnclickConfirm()">
  <img src="<% = G_CON_IMG_CMD_UPDATE %>" id="imgUpdate" alt="更新" class="img_right img_nodisp img_button" onclick="asjOnclickUpdate()">
  <img src="<% = G_CON_IMG_CMD_BACK_TO_PREURL %>" id="imgRtn" alt="戻る" class="img_right img_nodisp img_button" onclick="asjOnclickRtn()">


	<%Call csBackCommandButton("frmSearch",xDispCount) %>
</div>
  <script Language="JavaScript">
  <!--
  //戻るボタン押下時
  function asjOnclickRtn()
  {
    $("input[name='hidPhase']").val("<%= P_CON_RTN %>");
      var xDispMaxCnt = $("#selKensu").val();
      asjMovePage(1,  xDispMaxCnt * (1 - 2));
	return true;
  }
   //売上日更新遷移ボタン押下時
  function asjOnclickUribiUpdSeni()
  {
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	if(confirm("処理途中の場合、入力データは破棄されます。\nよろしいですか？")){
		frmUribiUpdSeni.submit();
	}
	<%else%>
	if(confirm("処理途中の場合、\n入力データは破棄されます。\nよろしいですか？")){
		frmUribiUpdSeni.submit();
	}
	<%end if%>
	return true;
  } 
   //営業日確定遷移ボタン押下時
  function asjOnclickEigyobiKakuteiSeni()
  {
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	if(confirm("処理途中の場合、入力データは破棄されます。\nよろしいですか？")){
		frmEigyobiKakuteiSeni.submit();
	}
	<%else%>
	if(confirm("処理途中の場合、\n入力データは破棄されます。\nよろしいですか？")){
		frmEigyobiKakuteiSeni.submit();
	}
	<%end if%>
	return true;
  } 
  -->
</script>
