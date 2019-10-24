<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴      : Rev 13.3.19 新規作成 by tamura
'*          　    : Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　    : Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************

Sub asCreateKensakuJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateKensakuJavascript()
'*  機能概要　: 検索画面のJavaScript関数文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 13.3.19 新規作成 by tamura
'*          　: Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　: Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************
%>
  
  <script Language="JavaScript">
  <!--

$(function () {
	if (document.frmSearch){
		//表示件数セット
		　asSetKensu();
		  afGetYoubiFrom();
		  afGetYoubiTo();
		  <%if Clng(apMenuStrPhase) = 1 and Trim(CStr(Session("ComType"))) = CON_ASPIT then%>
			afGetYoubiUpdDateFrom();
			afGetYoubiUpdDateTo();
		  <%end if%>
	}
})
  <% Call csFuncIsBlank %>

//曜日名表示
function afGetYoubiFrom()
{
  	<% csGetDayname "document.frmSearch.selYearFrom","document.frmSearch.selMonthFrom","document.frmSearch.selDayFrom","selYoubiFrom" %>
  	return true;
}
function afGetYoubiTo()
{
    <% csGetDayname "document.frmSearch.selYearTo","document.frmSearch.selMonthTo","document.frmSearch.selDayTo","selYoubiTo" %>
    return true;
}
  
//曜日名表示
function afGetYoubiUpdDateFrom()
{
  	<% csGetDayname "document.frmSearch.selUpdDateYearFrom","document.frmSearch.selUpdDateMonthFrom","document.frmSearch.selUpdDateDayFrom","selYoubiUpdDateFrom" %>
  	return true;
}
function afGetYoubiUpdDateTo()
{
    <% csGetDayname "document.frmSearch.selUpdDateYearTo","document.frmSearch.selUpdDateMonthTo","document.frmSearch.selUpdDateDayTo","selYoubiUpdDateTo" %>
    return true;
}
//検索ボタン押下時
function asjOnclickSearch()
{
  //クッキー保存
  asjSetCondition();
  
  if(afCheck()){
  	$("input[name='hidPhase']").val(<%=P_CON_SEARCH%>);

  	$("#imgSearch").toggle(false);
  	$("#imgConfirm").toggle(false);
  	$("#imgUpdate").toggle(false);    
  	$("#imgRtn").toggle(false);    
	
  	// Wait画像表示
  	$("#Ajax_divWait").show();
  	// Ajax処理実行  timeoutの設定は3分
  	$.ajaxSetup({timeout:180000, type:"GET"});
  	$("#divMeisai").load
  	  ("meisai.asp"
  	     , {selKensu      : $("#selKensu").val()
  	       ,hidMenuPhase  : <%=apMenuStrPhase%>
  	       ,hidPhase      : $("#hidPhase").val()
  	       ,hidSelKigyoCd : $("#frmSearch [name='hidSelKigyoCd']").val()
  	       ,hidSelTenpoCd : $("#frmSearch [name='hidSelTenpoCd']").val()
  	       ,selYearFrom   : $("#idSelYearFrom").val()
  	       ,selMonthFrom  : $("#idSelMonthFrom").val()
  	       ,selDayFrom    : $("#idSelDayFrom").val()
  	       ,selYearTo     : $("#idSelYearTo").val()
  	       ,selMonthTo    : $("#idSelMonthTo").val()
  	       ,selDayTo      : $("#idSelDayTo").val()
  	       ,rdoJyoken	  : $("#frmSearch input:radio[name='rdoJyoken']:checked").val()
  	       <%if Clng(apMenuStrPhase) = 1 and Trim(CStr(Session("ComType"))) = CON_ASPIT then%>
  	       ,selUpdDateYearFrom   : $("#idSelUpdDateYearFrom").val()
  	       ,selUpdDateMonthFrom  : $("#idSelUpdDateMonthFrom").val()
  	       ,selUpdDateDayFrom    : $("#idSelUpdDateDayFrom").val()
  	       ,selUpdDateYearTo     : $("#idSelUpdDateYearTo").val()
  	       ,selUpdDateMonthTo    : $("#idSelUpdDateMonthTo").val()
  	       ,selUpdDateDayTo      : $("#idSelUpdDateDayTo").val()
  	       <%end if%>
  	     }
  	     , function(text, status) {asjExecute_CallBack(text, status);}
  	  );
  }
  return true;
    
}
function asjExecute_CallBack(text, status)
{
  //セッションチェック
  if(!csSessionCheck_Ajax(text))
  {
   return;
  }
    
  // Wait画像非表示
  $("#Ajax_divWait").hide();
  if(status == "success")
  {
    // 通信成功
	if($("#hidErrorCd").val() == 0){
		$("#imgConfirm").toggle(true);
	}
  } else if (status == "timeout") {
    // タイムアウト
    asjSetTimeOutHtml();
  } else {
    // 通信失敗
    alert(MSG_ERR010);
  }
  $("#divMeisai").show();	
  //ボタン非表示
  $("#imgSearch").toggle(true);
  asjChangeKensakuDisplay(0);
}
  /*
  	Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
  */
  function asjSetTimeOutHtml(){
  var jHtml = '';
  	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
  	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
  	jHtml = jHtml + '	<tr valign="center">'
  	jHtml = jHtml + '		<td nowrap align="center">'
  	jHtml = jHtml + '			<span class="forMessage"><strong><%=MSG_ERR001%></strong></span>'
  	jHtml = jHtml + '		</td>'
  	jHtml = jHtml + '	</tr>'
  	jHtml = jHtml + '</table>'
  	jHtml = jHtml + '</div>'
  	$("#divMeisai").html(jHtml);
  }
  //更新前チェック
function afCheck(){
var dayF
var dayT

    //企業名チェック
    if ($("#frmSearch [name='hidSelKigyoCd']").val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, '企業'));
        $("#frmSearch [name='hidSelKigyoCd']").focus();
        return false;
    }

    //店舗名チェック
    if ($("#frmSearch [name='hidSelTenpoCd']").val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, '店舗'));
        $("#frmSearch [name='hidSelTenpoCd']").focus();
        return false;
    }

	//売上日チェック
	//■■売上日Fromチェック■■
	if (($("#idSelYearFrom").val() != "" && $("#idSelYearFrom").val() != "0") || ($("#idSelMonthFrom").val() != "" && $("#idSelMonthFrom").val() != "0") || ($("#idSelDayFrom").val() != "" && $("#idSelDayFrom").val() != "0")){
		if (!cfValidateIsDate_ById("idSelYearFrom", "idSelMonthFrom", "idSelDayFrom")) {
			return false;
		}
	}	
	//■■売上日Toチェック■■
	if (($("#idSelYearTo").val() != "" && $("#idSelYearTo").val() != "0") || ($("#idSelMonthTo").val() != "" && $("#idSelMonthTo").val() != "0") || ($("#idSelDayTo").val() != "" && $("#idSelDayTo").val() != "0")){
		if (!cfValidateIsDate_ById("idSelYearTo", "idSelMonthTo", "idSelDayTo")) {
			return false;
		}
	}
	if ($("#idSelYearFrom").val() != "" && $("#idSelYearTo").val() != ""){
		if ((($("#idSelYearFrom").val() != "" && $("#idSelYearFrom").val() != "0") || ($("#idSelMonthFrom").val() != "0") || ($("#idSelDayFrom").val() != "0")) || (($("#idSelYearTo").val() != "" && $("#idSelYearTo").val() != "0") || ($("#idSelMonthTo").val() != "0") || ($("#idSelDayTo").val() != "0"))){
			//From,To大小比較チェック	
			dayF = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
			dayT = $("#idSelYearTo").val() + "/" + $("#idSelMonthTo").val() + "/" + $("#idSelDayTo").val();	
			if(dayF > dayT){
				// 「売上日の範囲指定が間違っています」
				<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
					$("#idSelYearFrom").focus();
				<%end if%>
				alert(cfReplaceMessage(MSG_ERR002_1, '売上日'));
				return false;
			}
		}
	}
		
	<%if Clng(apMenuStrPhase) = 1 and Trim(CStr(Session("ComType"))) = CON_ASPIT then%>
	//売上日更新
		//■■更新日付Fromチェック■■
		if (($("#idSelUpdDateYearFrom").val() != "" && $("#idSelUpdDateYearFrom").val() != "0") || ($("#idSelUpdDateMonthFrom").val() != "" && $("#idSelUpdDateMonthFrom").val() != "0") || ($("#idSelUpdDateDayFrom").val() != "" && $("#idSelUpdDateDayFrom").val() != "0")){
			if (!cfValidateIsDate_ById("idSelUpdDateYearFrom", "idSelUpdDateMonthFrom", "idSelUpdDateDayFrom")) {
				return false;
			}
		}
		//■■更新日付Toチェック■■
		if (($("#idSelUpdDateYearTo").val() != "" && $("#idSelUpdDateYearTo").val() != "0") || ($("#idSelUpdDateMonthTo").val() != "" && $("#idSelUpdDateMonthTo").val() != "0") || ($("#idSelUpdDateDayTo").val() != "" && $("#idSelUpdDateDayTo").val() != "0")){
			if (!cfValidateIsDate_ById("idSelUpdDateYearTo", "idSelUpdDateMonthTo", "idSelUpdDateDayTo")) {
				return false;
			}
		}
		
		if ($("#idSelUpdDateYearFrom").val() != "" && $("#idSelUpdDateYearTo").val() != ""){
			if ((($("#idSelUpdDateYearFrom").val() != "" && $("#idSelUpdDateYearFrom").val() != "0") || ($("#idSelUpdDateMonthFrom").val() != "0") || ($("#idSelUpdDateDayFrom").val() != "0")) || (($("#idSelUpdDateYearTo").val() != "" && $("#idSelUpdDateYearTo").val() != "0") || ($("#idSelUpdDateMonthTo").val() != "0") || ($("#idSelUpdDateDayTo").val() != "0"))){
				//From,To大小比較チェック	
				dayF = $("#idSelUpdDateYearFrom").val() + "/" + $("#idSelUpdDateMonthFrom").val() + "/" + $("#idSelUpdDateDayFrom").val();
				dayT = $("#idSelUpdDateYearTo").val() + "/" + $("#idSelUpdDateMonthTo").val() + "/" + $("#idSelUpdDateDayTo").val();	
				if(dayF > dayT){
					// 「更新日付の範囲指定が間違っています」
					<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
						$("#idSelUpdDateYearFrom").focus();
					<%end if%>
					alert(cfReplaceMessage(MSG_ERR002_1, '更新日付'));
					return false;
				}
			}
		}
		
		if ($("#idSelYearFrom").val() == "" && $("#idSelYearTo").val() == "" && $("#idSelUpdDateYearFrom").val() == "" && $("#idSelUpdDateYearTo").val() == ""){
			alert("売上日もしくは更新日付を選択してください");
			return false;
		}
	<%end if%>
	return true;
}
//検索条件の保存(検索ボタン押下時)
function asjSetCondition()
{
	csSetCookie("SelectHyojiKensu<%=request("hidMenuPhase")%>",$("#selKensu").val());
}
  
function asjChangeKensakuDisplay(xVal)
{
  if (xVal == 1)
  {
    //表示
    $("#divKensaku").show();
    //CLOSEの画像
    $("#imgSearchLayer").attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
    $("#imgSearchLayer").attr("alt","出力条件を非表示にします");
    $("*[name=hidKensakuDisp]").val(1);
  } else {
    //非表示
    $("#divKensaku").hide();
    //OPENの画像
    $("#imgSearchLayer").attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
    $("#imgSearchLayer").attr("alt","出力条件を表示します");
    $("*[name=hidKensakuDisp]").val(0);
  }
}
function asjChangeKensakuDisplayAuto()
{
  if ($("#divKensaku").css("display") == "none")
  {
    //表示
    $("#divKensaku").show();
    //CLOSEの画像
    $("#imgSearchLayer").attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
    $("#imgSearchLayer").attr("alt","出力条件を非表示にします");
    $("*[name=hidKensakuDisp]").val(1);
  } else {
    //非表示
    $("#divKensaku").hide();
    //OPENの画像
    $("#imgSearchLayer").attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
    $("#imgSearchLayer").attr("alt","出力条件を表示します");
    $("*[name=hidKensakuDisp]").val(0);
  }
}
//デフォルト表示件数設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("SelectHyojiKensu<%=request("hidMenuPhase")%>");
	if (jchkNo==""){jchkNo=10}
	$("#selKensu").val(jchkNo);
}
//リセット
function asjSearchReset()
{
	       
  //表示件数
  asSetKensu();
  //売上日
  $("#idSelYearFrom").val($("#idSelResetYearFrom").val());
  $("#idSelMonthFrom").val($("#idSelResetMonthFrom").val());
  $("#idSelDayFrom").val($("#idSelResetDayFrom").val());
  $("#idSelYearTo").val($("#idSelResetYearTo").val());
  $("#idSelMonthTo").val($("#idSelResetMonthTo").val());
  $("#idSelDayTo").val($("#idSelResetDayTo").val());
    
  afGetYoubiFrom();
  afGetYoubiTo();
	
  <%if Clng(apMenuStrPhase) = 1 and Trim(CStr(Session("ComType"))) = CON_ASPIT then%>
  	$("#idSelUpdDateYearFrom").val($("#idSelResetUpdDateYearFrom").val());
  	$("#idSelUpdDateMonthFrom").val($("#idSelResetUpdDateMonthFrom").val());
  	$("#idSelUpdDateDayFrom").val($("#idSelResetUpdDateDayFrom").val());
  	$("#idSelUpdDateYearTo").val($("#idSelResetUpdDateYearTo").val());
  	$("#idSelUpdDateMonthTo").val($("#idSelResetUpdDateMonthTo").val());
  	$("#idSelUpdDateDayTo").val($("#idSelResetUpdDateDayTo").val());
		
  	afGetYoubiUpdDateFrom();
  	afGetYoubiUpdDateTo();
  <%end if%>
    
  //企業・店舗リスト
  <%if Trim(CStr(Session("ComType"))) = CON_ASPIT then%>
  //管理者
  	<%if Clng(apMenuStrPhase) = 0 then%>
  	//営業日確定
  		$("#idExistsKigyoSelector option:first-child").attr("selected","selected");
  	<%else%>
  	//売上日更新
  		$("#idExistsKigyoSelector option:first-child").attr("selected","selected");
  		// 企業セレクト変更イベント
		$("#idExistsKigyoSelector").trigger("change");
  	<%end if%>
  <%else%>
  //本部
  	<%if Clng(apMenuStrPhase) = 0 then%>
  	//営業日確定
  		$("#idExistsTenpoSelector option:first-child").attr("selected","selected");
  	<%else%>
  	//売上日更新
  		$("#idExistsTenpoSelector option:first-child").attr("selected","selected");
  	<%end if%>
  <%end if%>
  $("#rdoJyoKen1").attr("checked","checked")
        
}
  -->
</script>
<%
End Sub
%>