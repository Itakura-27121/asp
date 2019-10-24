<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: command_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｺﾏﾝﾄﾞﾎﾞﾀﾝJavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.22 新規作成 by 神田
'************************************************************************
%>

<%
Sub asCommandJavaScript()
'************************************************************************
'*  関数名　　　: Sub asCommandJavaScript()
'*  機能概要　　: ｺﾏﾝﾄﾞ画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.22 新規作成 by 神田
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

		if ($("input[name=nextSearchExecuteFlg]").val() != 1){
			//画面遷移でない場合
			//引継明細店舗CDをﾘｾｯﾄ
			$("input[name=selMeisaiTenpo]").val('');
		}
		
		asjload("#divMeisai_jouken",<%= P_CON_PHASE_SEARCH %>);

    });

    //------------------------------------------------
    // プレビュー押下時処理
    //------------------------------------------------
    $("#imgPreview").click(function () {
			
		asjload("#divMeisaiForPDF",<%= P_CON_PHASE_PREVIEW %>);
    });
    
    //------------------------------------------------
    // グラフ出力押下時処理
    //------------------------------------------------
    $("#imgGraph").click(function () {
		asjload("#divMeisaiForPDF",<%= P_CON_PHASE_GRAPH %>);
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
	if ($("input[name=nextSearchExecuteFlg]").val() != 1){
		//画面遷移でない場合、入力ﾁｪｯｸ
		if (asChkKensaku()==false){return false;}
		//企業CD・店舗CDをｾｯﾄ
		jKigyoCd = $("[name=selKigyo]").val();
		jTenpoCd = $("[name=selTenpo]").val();
	}else{
		//画面遷移時、ﾌﾗｸﾞをﾘｾｯﾄ
		$("input[name=nextSearchExecuteFlg]").val(0);
		//企業CD・店舗CDをｾｯﾄ
		jKigyoCd = $("input[name=hidCookieSelKigyo]").val();
		jTenpoCd = $("input[name=hidCookieSelTenpo]").val();
	}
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
	var jSelTaisyo = '';
	var jSelYear   = '';
	var jSelMonth  = '';
	var jSelDay    = '';
	if ( $("select[name=TaisyoYear]").val() )    {jSelTaisyo = $("select[name=TaisyoYear]").val();}
	if ( $("input[name=TaisyoYear]").val() )     {jSelTaisyo = $("input[name=TaisyoYear]").val();}
	if ( $("select[name=selTaisyoDateY]").val() ){jSelYear   = $("select[name=selTaisyoDateY]").val();}
	if ( $("input[name=selTaisyoDateY]").val() ) {jSelYear   = $("input[name=selTaisyoDateY]").val();}
	if ( $("select[name=selTaisyoDateM]").val() ){jSelMonth  = $("select[name=selTaisyoDateM]").val();}
	if ( $("select[name=selTaisyoDateD]").val() ){jSelDay    = $("select[name=selTaisyoDateD]").val();}

	 //Ajax処理
	 $(vTarget).load("../tar190/crw.asp"
	, {
	 processing      : vPhase
	,selKigyo        : jKigyoCd
	,selTenpo        : jTenpoCd
	,rdoSort         : $("input[name=rdoSort]:checked").val()	//表示順(1:週順 , 2:金額順 , 3;客数順 )
	,rdoUriage       : $("input[name=rdoUriage]:checked").val()	//表示条件(1:純売上(税込) , 2:純売上(税抜) , 3:総売上(税込) , 4:総売上(税抜) )
	,rdoHyoji        : $("input[name=rdoHyoji]:checked").val()	//対象期間(1:年度指定 , 2:日付指定)
	,TaisyoYear      : jSelTaisyo								//対象年(年度)
	,selTaisyoDateY  : jSelYear									//対象年(年)
	,selTaisyoDateM  : jSelMonth								//対象年(月)
	,selTaisyoDateD  : jSelDay									//対象年(日)
	,selWeekPerPage  : $("select[name=selWeekPerPage]").val()	//ｸﾞﾗﾌ表示用ﾍﾟｰｼﾞ数
	,rdoShuturyoku   : jShuturyoku								//出力内容(0:店舗明細 , 1:総合計 , 2:店舗明細+総合計)
	,hidNendoFlg     : $("input[name=hidNendoFlg]").val()
	,hidGetudoFlg    : $("input[name=hidGetudoFlg]").val()
	,hidSyu_Syonichi : $("input[name=hidSyu_Syonichi]").val()
	,hidSyu_Yobi     : $("input[name=hidSyu_Yobi]").val()
	,hidKessanM      : $("input[name=hidKessanM]").val()
	,hidKessanD      : $("input[name=hidKessanD]").val()
	,selMeisaiTenpo  : $("input[name=selMeisaiTenpo]").val()
	,hidPage         : csGetCookie('hidPage')
	,hidDate         : csGetCookie('hidDate')
	,hidTime         : csGetCookie('hidTime')
	}
	, function(text, status) {
	    asExecute_CallBack(text, status)
	})

}


//-->
</script>
<%
End Sub
%>