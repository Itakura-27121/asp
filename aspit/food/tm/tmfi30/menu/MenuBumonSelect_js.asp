<!-- Rev 12.5.25 MenuBumonSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: MenuBumonSelect_js.asp
'*  機能概要		: メニューセレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 12.5.25 新規作成 by 佐藤
'************************************************************************
%>

<%
Sub asIncludeMenuBumonSelectHeader()
'************************************************************************
'*  関数名		: Sub asIncludeMenuBumonSelectHeader()
'*  機能概要	: メニュー部門セレクト用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.5.25 新規作成 by 佐藤
'************************************************************************
%>
<script type="text/javascript">
<!--

var agMenuBumonSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agMenuBumonSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agMenuBumonSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agMenuBumonSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agMenuBumonSelect_TenpoKbn     = "0";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agMenuBumonSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agMenuBumonSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agMenuBumonSelect_FormId       = "";           // フォーム名
var agMenuSearch_LayerTop          = ""            // メニュー検索レイヤーのTOP位置
var agMenuSearch_LayerLeft         = ""            // メニュー検索レイヤーのLEFT位置
var agMenuBumonSelect_CoupledFlag  = false;        // 連動フラグ
var agMenuBumonSelect_InitFlag     = true;         // 初期表示フラグ
var agMenuBumonSelect_DisabledFlag = false;        // 不活性フラグ


  $(function(){

    // 指定値を取得
    if ($("#idMenuBumonSelector").size() != 0)
    {
        if($("#idSelect_Common_Mode").size()         != 0) {
          agMenuBumonSelect_Mode         = $("#idSelect_Common_Mode").val();
        }
        if($("#idSelect_Common_LogonKigyoCd").size() != 0) {
          agMenuBumonSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();
        }
        if($("#idSelect_Common_LogonUserId").size()  != 0) {
          agMenuBumonSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();
        }
        if($("#idSelect_Common_KitenDay").size()     != 0) {
          agMenuBumonSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();
        }
        if($("#idSelect_Common_TenpoKubun").size()   != 0) {
          agMenuBumonSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();
        }
        if($("#idSelect_Common_FormId").size()       != 0) {
          agMenuBumonSelect_FormId       = $("#idSelect_Common_FormId").val();
        }
        if($("#idSelect_MenuBumon_InitValue").size()     != 0)
        {
          agMenuBumonSelect_InitValue    = $("#idSelect_MenuBumon_InitValue").val();
        }
        if($("#idSelect_MenuBumon_FlagNoSelect").size()  != 0){
          agMenuBumonSelect_FlagNoSelect = $("#idSelect_MenuBumon_FlagNoSelect").val();
        }
    }

  })

  // メニューグループセレクトの再読込み
  function afjLoadMenuBumonSelect() {
	var xKigyoCd;
    var xTenpoCd;
    
    // メニュー部門セレクトが存在しない場合は処理を行わない
    if($("#idMenuBumonSelector").size() == 0) {
		return;
    }
    
    // SELECTタグではない場合は処理を行わない
    if($("#idMenuBumonSelector")[0].nodeName.toLowerCase() != "select") {
		return;
    }
    
    // メニュー部門セレクト無効化
    agMenuBumonSelect_DisabledFlag = $("#idMenuBumonSelector").attr("disabled");
    $("#idMenuBumonSelector").attr("disabled", "disabled");

    // 選択企業CD取得
    xSelKigyoCd = <%= aplngKigyoCd %>;
   
	//店舗CD取得
	xTenpoCd = $("#selMenuTepo").val();
    
    // Ajax処理実施
    $.ajaxSetup({timeout:10000, type:"GET"});
    
    $("#idMenuBumonSelector").load
        ("../tmfi30/menu/MenuBumonSelect_ajax.asp"
         , {  Mode				: agMenuBumonSelect_Mode
            , LogonKigyoCd		: agMenuBumonSelect_LogonKigyoCd
            , LogonId           : agMenuBumonSelect_LogonUserId
            , InitSelected      : agMenuBumonSelect_InitValue
            , FlagNoSelect      : agMenuBumonSelect_FlagNoSelect
            , SelKigyoCd        : xSelKigyoCd
            , SelTenpoCd        : xTenpoCd
            }
           , function(text, status) {afjLoadMenuBumonSelect_CallBack(text, status);}
       );
  }

	// メニューグループセレクトの再読込み(コールバック)
  function afjLoadMenuBumonSelect_CallBack(text, status)
  {
    if(status == "success")
    {
      // メニューグループセレクト無効化解除
      if (agMenuBumonSelect_DisabledFlag == false)
      {
        $("#idMenuBumonSelector").removeAttr("disabled");
      }
      // 初期設定値をクリア
      agMenuBumonSelect_InitValue = "";
    }
  }
//-->
</script>
<%
End Sub
%>
