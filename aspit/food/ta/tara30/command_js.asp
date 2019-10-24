<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: command_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞﾎﾞﾀﾝJavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
'************************************************************************
%>

<%
Sub asCommandJavaScript()
'************************************************************************
'*  関数名　　　: Sub asCommandJavaScript()
'*  機能概要　　: ｺﾏﾝﾄﾞ画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　    : Rev 13.3.6 新規作成 by 福岡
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

		//引継明細店舗CDをﾘｾｯﾄ
		$("input[name=selMeisaiTenpo]").val('');

		asjload("#divMeisai_jouken",<%= P_CON_PHASE_SEARCH %>);

    });

    //------------------------------------------------
    // プレビュー押下時処理
    //------------------------------------------------
    $("#imgPreview").click(function () {
			
		asjload("#divMeisaiForPDF",<%= P_CON_PHASE_PREVIEW %>);
    });
    
})


//=================================================
// 検索処理
//=================================================
function asjload(vTarget,vPhase){

var jKigyoCd;
var jTenpoCd;
var jShuturyoku;

	//企業CD・店舗CDのｾｯﾄ
	//入力ﾁｪｯｸ
	if (asChkKensaku(vPhase)==false){return false;}
	//企業CD・店舗CDをｾｯﾄ
	jKigyoCd = $("[name=selKigyo]").val();
	jTenpoCd = $("[name=selTenpo]").val();
	jTenpoCd = String(jTenpoCd);

	//出力内容のｾｯﾄ
	<%If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
		//店舗以外
		jShuturyoku = $("input[name=rdoShuturyoku]:checked").val();
	<%Else%>
		//店舗
		jShuturyoku = $("input[name=rdoShuturyoku]").val();
	<%End If%>

	//Cookie保存
	asSaveCookieData();

	 //ボタン非表示
	asDisplayProcessing(true,true,true);

	//対象年のｾｯﾄ
	var jSelYearFrom  = '';
	var jSelMonthFrom = '';
	if ( $("select[name=TaisyoYearFrom]").val() ) {jSelYearFrom  = $("select[name=TaisyoYearFrom]").val();}
	if ( $("input[name=TaisyoYearFrom]").val() )  {jSelYearFrom  = $("input[name=TaisyoYearFrom]").val();}
	if ( $("select[name=TaisyoMonthFrom]").val() ){jSelMonthFrom = $("select[name=TaisyoMonthFrom]").val();}

	 //Ajax処理
	 $(vTarget).load("../tara30/crw.asp"
	, {
	 processing      : vPhase
	,selKigyo        : jKigyoCd
	,selTenpo        : jTenpoCd
	,rdoShuturyoku   : jShuturyoku									//出力内容(0:店舗明細 , 1:総合計 , 2:店舗明細+総合計)
	,rdoOutputType   : $("input[name=rdoOutputType]:checked").val()	//出力種類(1:パターン１ , 2:パターン２ , 3:両方 )
	,TaisyoYearFrom  : jSelYearFrom									//対象年(年From)
	,TaisyoMonthFrom : jSelMonthFrom								//対象年(月From)
	,selMeisaiTenpo  : $("input[name=selMeisaiTenpo]").val()
	,hidPage         : csGetCookie('hidPage')
	,hidDate         : csGetCookie('hidDate')
	,hidTime         : csGetCookie('hidTime')
	,hidProcId		 : $("input[name=hidProcId]").val()
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		}
	})

}

//-->
</script>
<%
End Sub
%>