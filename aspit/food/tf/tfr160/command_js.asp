<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: command_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞﾎﾞﾀﾝJavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.10 新規作成 by 井上
'*               : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
Sub asCommandJavaScript()
'************************************************************************
'*  関数名　　　: Sub asCommandJavaScript()
'*  機能概要　　: ｺﾏﾝﾄﾞ画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'*             : Rev 24.12.02　V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

    //------------------------------------------------
    // 検索実行押下時処理
    //------------------------------------------------
    $("#imgSearch").click(function () {
		$("#divError").html('');
		$("#divMeisaiForPDF").html('');
		$("#divMeisaiForPDF").hide();
		$("#divMeisaiDownload").html('');
		$("#divMeisaiDownload").hide();
		$("input[name=hidselMeisaiTenpo]").val('');
		csjload("#divMeisai_jouken",<%= P_CON_PHASE_SEARCH %>);
    });

    //------------------------------------------------
    // プレビュー押下時処理
    //------------------------------------------------
    $("#imgPreview").click(function () {
		$("#divError").html('');
		$("#divMeisai_jouken").html('');
		$("#divMeisai_meisai").html('');
		$("#divMeisaiForPDF").html('');
		$("#divMeisaiForPDF").hide();
		$("#divMeisaiDownload").html('');
		$("#divMeisaiDownload").hide();
		csjload("#divMeisaiForPDF",<%= P_CON_PHASE_PREVIEW %>);
    });
  
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
     //------------------------------------------------
    // ダウンロード押下時処理
    //------------------------------------------------
    $("#imgDownload").click(function () {
		$("#divError").html('');
		$("#divMeisai_jouken").html('');
		$("#divMeisai_meisai").html('');
		$("#divMeisaiForPDF").html('');
		$("#divMeisaiForPDF").hide();
		$("#divMeisaiDownload").html('');
		$("#divMeisaiDownload").hide();
		csjload("#divMeisaiDownload",<%= P_CON_PHASE_DOWNLOAD %>);
    });
    <% End If %>
        
})


//=================================================
// 検索処理
//=================================================
function csjload(vTarget,vPhase){

var jKigyoCd;
var jTenpoCd;
var jShuturyoku;

	//入力ﾁｪｯｸ
	if (csjChkKensaku()==false){return false;}
	
	//企業CD・店舗CDをｾｯﾄ
	jKigyoCd = $("[name=selKigyo]").val();
	jTenpoCd = $("[name=selTenpo]").val();
	jTenpoCd = String(jTenpoCd);

	//出力内容のｾｯﾄ
	<%If Cstr(Session("PROCID")) = P_CON_HONBU and Cstr(Session("wk_ComType")) = CON_TENPO Then%>
		//店舗
		jShuturyoku = $("input[name=rdoShuturyoku]").val();
	<%Else%>
		//店舗以外
		jShuturyoku = $("input[name=rdoShuturyoku]:checked").val();
	<%End If%>

	//Cookie保存
	asjSaveCookieData();

	//ボタン非表示
	if (vPhase == <%= P_CON_PHASE_SEARCH %>){
		asDisplayProcessing(true,true,true);
	}else{
		asDisplayProcessing(false,false,true);
	}

	if ($('#btnPrevData').size != 0){
		$('#btnPrevData').css("visibility","hidden");
	}
	if ($('#btnNextData').size != 0){
		$('#btnNextData').css("visibility","hidden");
	}
	if ($('#btnPDFAll').size != 0){
		$('#btnPDFAll').css("visibility","hidden");
	}
	if ($('#btnPDFSELECT').size != 0){
		$('#btnPDFSELECT').css("visibility","hidden");
	}
	if ($('#selTenpo_meisai').size != 0){
		$('#selTenpo_meisai').attr('disabled','disabled');
	}

	 //Ajax処理
	 $(vTarget).load("../tfr160/crw.asp"
	, {
	 processing      : vPhase
<% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
	,TaisyoYear      : $("#idTaisyoYear").val()	            	   //対象月(年)
<% Else %>
	,TaisyoYear      : $("select[name=TaisyoYear]").val()		   //対象月(年)
<% End If %>
	,TaisyoMonth     : $("select[name=TaisyoMonth]").val()		   //対象月(月)
	,selKigyo        : jKigyoCd                                    //企業CD
	,selTenpo        : jTenpoCd                                    //店舗CD
	,rdoMeisai       : $("input[name=rdoMeisai]:checked").val()    //明細出力(0:無 , 1:有)
	,rdoShuturyoku   : jShuturyoku					               //出力内容(0:店舗明細 , 1:総合計 , 2:店舗明細+総合計)
	,rdoJigyosha     : $("input[name=rdoJigyosha]:checked").val()  //事業者情報(0:選択無し、1:登録番号あり、2:登録番号なし、9:全て)
	,selMeisaiTenpo  : $("input[name=hidselMeisaiTenpo]").val()
	,hidPage         : csGetCookie('hidPage')
	,hidDate         : csGetCookie('hidDate')
	,hidTime         : csGetCookie('hidTime')
	}
	, function(text, status) {
	    if (csjExecute_CallBack(text, status)){			
			if (vPhase == <%= P_CON_PHASE_DOWNLOAD %>){
				if ($("#idfrmDownload").length!=0){
					frmDownload.submit();
				}
			}	
		}
	})

}

//-->
</script>
<%
End Sub
%>