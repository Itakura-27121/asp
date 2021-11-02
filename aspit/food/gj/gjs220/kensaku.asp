<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面
'*  備考        :
'*  更新履歴    : 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*              : 2009/04/16 Rev 9.4.16 入力リセット押下時は初期値が入るように修正  by 片平
'*              : 2011/04/18 Rev 11.4.18 カレンダー追加  
'*              :                        ユーザID単位での店舗情報保持機能追加 by 樋野
'*              : Rev 12.10.2 ログ埋め込み（ボタン制御処理/店舗選択件数表示追加） by 土井  
'*              : Rev 17.8.30 No.17_049  受注データダウンロード画面の抽出条件機能追加(イートアンド専用)(s-747) by 藤本
'*              : Rev 20.10.1  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 鈴木
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/calender.js"></script>


<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


//曜日名表示
function afGetYoubiNouhin(){
	<% csGetDayname "document.frmKensaku.selNouhinY","document.frmKensaku.selNouhinM","document.frmKensaku.selNouhinD","idYoubiNouhin" %>
}
function afGetYoubiJyutyu(){
	<% csGetDayname "document.frmKensaku.selJyutyuY","document.frmKensaku.selJyutyuM","document.frmKensaku.selJyutyuD","idYoubiJyutyu" %>
}

//店舗検索ポップアップ画面
function asOpenTenpoSubWin(apstrTenpo,apstrKigyo,apstrEigyo){
	var url
	var option
	url = 'subwin_tenpo/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrEigyo=' + apstrEigyo + '&apstrBaseDate=<%=left(cfSetDatetime(),10)%>';
	option = 'width=350,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes,left=650,top=50'

	subWindowTenpo = window.open(url,'subWindowTenpo',option)
}

//クッキー取得、ラジオ、チェックボックスセット
function asjSetDefault(){		

  //各ラジオ、チェックボックス選択値セット
  <%if trim(request("hidReload"))="" then '初期表示時→ｸｯｷｰよりセット%>	
	var xFileType = csGetCookie("gjs220FileType");
	var xUpdMode = csGetCookie("gjs220UpdMode");
	var xDateKbn = csGetCookie("gjs220DateKbn");

	if (xFileType==''){xFileType=0} 
	if (xUpdMode==''){xUpdMode=0} 
	if (xDateKbn==''){xDateKbn=0}	
	
  <%else                                  'リロード時→引継値よりセット%>	
	var xDateKbn = <%=trim(request("rdoDateKbn"))%>
 	var xFileType = <%=trim(request("rdoFileType"))%>
 	var xUpdMode = <%=trim(request("rdoUpdMode"))%> 	
  <%end if%>
		
	frmKensaku.rdoUpdMode[xUpdMode].checked = true
	frmKensaku.rdoFileType[xFileType].checked = true
	frmKensaku.rdoDateKbn[xDateKbn].checked = true	
	
  <%if trim(request("chkSave"))<>"" then%>	
	frmKensaku.chkSave.checked = true	
  <%end if%>
  
  //納品日、受注日Disabled制御
    afjClkDateKbn();
}

//クッキー保存
function asjSetCookie(){
	//日付指定
	var xDateKbn = 0
	if (frmKensaku.rdoDateKbn[1].checked==true){xDateKbn=1}else{if(frmKensaku.rdoDateKbn[2].checked==true){xDateKbn=2}} 
	csSetCookie("gjs220DateKbn",xDateKbn);

	//ファイル形式
	var xFileType = 0
	if (frmKensaku.rdoFileType[1].checked==true){xFileType=1}else{if(frmKensaku.rdoFileType[2].checked==true){xFileType=2}} 
	csSetCookie("gjs220FileType",xFileType);

	//追記モード
	var xUpdMode = 0 		
	if (frmKensaku.rdoUpdMode[1].checked==true){xUpdMode=1} 	
	csSetCookie("gjs220UpdMode",xUpdMode);
}

//画面リロード
function afjReload(){
	afjDisNouhinbi(false);
	afjDisJyutyubi(false);
	frmKensaku.submit()
}

//日付指定ラジオ切替時処理
function afjClkDateKbn(){
	if (frmKensaku.rdoDateKbn[0].checked == true){
		afjDisNouhinbi(false);
		afjDisJyutyubi(true);
	}
	if (frmKensaku.rdoDateKbn[1].checked == true){
		afjDisNouhinbi(true);
		afjDisJyutyubi(false);		
	}
	if (frmKensaku.rdoDateKbn[2].checked == true){
		afjDisNouhinbi(false);
		afjDisJyutyubi(false);
	}	
}
//納品日制御
function afjDisNouhinbi(xBln){
	frmKensaku.selNouhinY.disabled = xBln;
	frmKensaku.selNouhinM.disabled = xBln;
	frmKensaku.selNouhinD.disabled = xBln;
	frmKensaku.imgNouhinCalender.disabled = xBln;
	if (xBln == false){
		//ｶﾚﾝﾀﾞｰ使用可
		frmKensaku.imgNouhinCalender.src = '../images/calender.gif';
		frmKensaku.imgNouhinCalender.className = 'point imgCalender';
	}else{
		//ｶﾚﾝﾀﾞｰ使用不可
		frmKensaku.imgNouhinCalender.src = '../images/calender_disable.gif';
		frmKensaku.imgNouhinCalender.className = 'imgCalender';
	}
}
//受注日制御
function afjDisJyutyubi(xBln){
	frmKensaku.selJyutyuY.disabled = xBln;
	frmKensaku.selJyutyuM.disabled = xBln;
	frmKensaku.selJyutyuD.disabled = xBln;
	frmKensaku.imgJuchuuCalender.disabled = xBln;
	if (xBln == false){
		//ｶﾚﾝﾀﾞｰ使用可
		frmKensaku.imgJuchuuCalender.src = '../images/calender.gif';
		frmKensaku.imgJuchuuCalender.className = 'point imgCalender';
	}else{
		//ｶﾚﾝﾀﾞｰ使用不可
		frmKensaku.imgJuchuuCalender.src = '../images/calender_disable.gif';
		frmKensaku.imgJuchuuCalender.className = 'imgCalender';
	}
}
//サブウィンドウクローズ
function afjWinClose(){
	if(window.subWindowTenpo){
		window.subWindowTenpo.close();
	}
}
//実行系ボタン押下時
function afClkButton(vButtonKubun,vSupecialButtonId){

	if (afInputChk(vButtonKubun)==false){
		return false;
	}

	//Rev 12.10.2
	//選択店舗件数取得
	var xIdx;
	var xSelectCnt;
	xSelectCnt=0;
	for (xIdx=0;xIdx<frmKensaku.selTenpo.length;xIdx++){
		if (frmKensaku.selTenpo[xIdx].selected == true){
			xSelectCnt = xSelectCnt + 1;
		}
	}
    //    if (confirm("処理を実行します。よろしいですか？（選択店舗件数：" + xSelectCnt + "件）") == false) {
    //        return false;
    //    }
	
	//クッキー保存
	asjSetCookie();
	
	frmKensaku.hidButtonKubun.value = vButtonKubun
	if( vButtonKubun == 3 ){
		frmKensaku.hidSpecialButtonId.value = vSupecialButtonId
	}
	//Rev 12.10.2 ボタン制御
	frmKensaku.btnLocalDL.disabled = true
	frmKensaku.btnPutFtp.disabled = true
	frmKensaku.hidSelectTenpoCnt.value = xSelectCnt; 
	frmKensaku.action="download.asp"
	frmKensaku.submit();
}

//選択･入力値チェック
function afInputChk(vButtonKubun)
{
	//日付の妥当性チェック
	if (frmKensaku.rdoDateKbn[1].checked == false){
	<% csChkDate "document.frmKensaku.selNouhinY","document.frmKensaku.selNouhinM","document.frmKensaku.selNouhinD" %>
	}
	if (frmKensaku.rdoDateKbn[0].checked == false){
	<% csChkDate "document.frmKensaku.selJyutyuY","document.frmKensaku.selJyutyuM","document.frmKensaku.selJyutyuD" %>
	}
	//大小比較チェック
	if (frmKensaku.rdoDateKbn[2].checked == true){
		if (asDatecompare()==false){
			frmKensaku.selNouhinY.focus();
			return false;
		}
	}
	//特別ボタン押下時のみ ※Rev 20.10.1 コメント化
	//if (vButtonKubun == 3){
	//	if (frmKensaku.selKigyo.value=='NOSELECT'){
	//		alert("企業を選択してください");
	//		return false;
	//	}	
	//}
	if (frmKensaku.selTenpo.value==''){
		alert("店舗を選択してください");
		return false;
	}	
	return true;
}

//大小比較チェック
function asDatecompare(){
	<% csDatecompare "document.frmKensaku.selJyutyuY","document.frmKensaku.selJyutyuM","document.frmKensaku.selJyutyuD","document.frmKensaku.selNouhinY","document.frmKensaku.selNouhinM","document.frmKensaku.selNouhinD" %>		
}

function asClkSelect(){

	var xIdx;
	for (xIdx=0;xIdx<frmKensaku.selTenpo.length;xIdx++){
		frmKensaku.selTenpo[xIdx].selected=true;	
	}
}

//calender位置設定
function asSetCalenderPosition(vImgId){

    var width  = $("#" + vImgId).position().left;
    var height = $("#" + vImgId).position().top;
    $("#divCalender").css("top", height-50);
    $("#divCalender").css("left", width-100);
}

//-->
</script>
</head>

<%
'変数宣言
Dim aglngGyoshaCd						'企業コード
Dim aglngEigyoCd                        '営業所コード
Dim aglngKigyoCd                        '企業コード
Dim agstrEigyoDataTbl()					'営業所保存配列
Dim agintEigyoDataCnt					'営業所保存配列・件数
Dim agstrKigyoDataTbl()					'企業所保存配列
Dim agintKigyoDataCnt					'企業所保存配列・件数
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agintUserId							'ログオンユーザID
Dim aglngSelectTenpoCnt					'店舗選択件数	Rev 12.10.2


	'クッキー値取得
	call csGetCookie
	call csSetCookie

	'メイン
	call asMain()

    'データベース接続解除
	call cfCloseDatabase

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*          　: 2011/04/18 Rev 11.4.18 ユーザID単位での店舗情報保持機能追加  by 樋野
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	On Error Resume Next

	'ユーザID --110418追加
	agintUserId     = Session("LogonID")
	'仕入先CD
	aglngGyoshaCd = Session("wk_ComCD")
	'Rev 12.10.2
	aglngSelectTenpoCnt = 0
	
	'営業所CD
	if trim(request("selEigyo"))="" then 
		'初期表示時
		if cstr(Session("wk_BrcCD"))="0" then
			aglngEigyoCd = "NOSELECT"			
		else
			aglngEigyoCd = Session("wk_BrcCD")
		end if
	else
		'リロード時
		aglngEigyoCd = trim(request("selEigyo"))
	end if

	'データベース接続
	if Not(cfConnectDatabase) then 
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ " &  err.Description, "Error","gjs220")
		call asErrorHTML(99)
		exit sub
	end if
	
	'検索条件の営業所データ取得
	if cstr(Session("wk_BrcCD"))="0" then
		if not (afGetEigyoData()) then
			exit sub
		end if
	end if

	'検索条件の企業データ取得
	if not (afGetKigyo()) then
		exit sub
	end if
	
	'検索条件の店舗データ取得
	if not (afGetTenpo()) then
		exit sub
	end if

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetEigyoData()
'************************************************************************
'*  関数名　　: function afGetEigyoData() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の営業所関連データ取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'************************************************************************
Dim xSql	'SQL文

	afGetEigyoData = false
	
	'営業所マスタからデータ取得
	xSql = "SELECT 0, '未設定' UNION "
	xSql = xSql & "SELECT DISTINCT 営業所CD, 営業所名称 FROM M_仕入先営業所 "
	xSql = xSql & " WHERE 仕入先CD = " & aglngGyoshaCd

	select case cfMkArraySearchData(xSql,agintEigyoDataCnt,agstrEigyoDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetEigyoData(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gjs220")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	end select

	afGetEigyoData = true
	
End function
%>


<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*          　: 2011/04/18 Rev 11.4.18 ユーザID単位での店舗情報保持機能追加  by 樋野
'************************************************************************
Dim xSql	'SQL文
Dim xIdx

	afGetKigyo = false
	
	'企業マスタからデータ取得
	xSql =	"SELECT DISTINCT M_店舗仕入先選択.企業CD, M_企業.企業略称 "
	xSql = xSql & "FROM M_店舗仕入先選択 "
	xSql = xSql & "LEFT JOIN M_仕入先営業所設定 "
	xSql = xSql & "  ON  M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD "
	xSql = xSql & "  AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD "
	xSql = xSql & "  AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD "
	xSql = xSql & "INNER JOIN M_企業仕入先 "
	xSql = xSql & "  ON  M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & "  AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD "
	xSql = xSql & "INNER JOIN M_企業 "
	xSql = xSql & "  ON M_店舗仕入先選択.企業CD = M_企業.企業CD "
	xSql = xSql & "WHERE M_店舗仕入先選択.仕入先CD = " & aglngGyoshaCd
	if aglngEigyoCd <> "NOSELECT" then
		xSql = xSql & "  AND IsNull(M_仕入先営業所設定.営業所CD,0) = " & aglngEigyoCd & " "
	end if
	xSql = xSql & "ORDER BY 1"

	select case cfMkArraySearchData(xSql,agintKigyoDataCnt,agstrKigyoDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp): " & err.Description & "【SQL】" & xSql, "Error","gjs220")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		'call asErrorHTML(1)
		'exit function
	end select
	
	for xIdx = 0 to agintKigyoDataCnt -1
		if trim(request("selKigyo")) = trim(agstrKigyoDataTbl(0,xIdx)) then
			'引継企業CDが今回も表示されるとき→引継企業CDをセット
			aglngKigyoCd = trim(request("selKigyo"))  
			afGetKigyo = true
			exit function
		end if
	next
	
	'引継企業CDが今回は表示されないとき→選択なしをセット
	aglngKigyoCd = "NOSELECT" 
	
	afGetKigyo = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*          　: 2011/04/18 Rev 11.4.18 ユーザID単位での店舗情報保持機能追加  by 樋野
'************************************************************************
Dim xSql	'SQL文


	afGetTenpo = false
	
	'相手先店舗取得
	xSql = " SELECT right('0000000' + convert(varchar,M_店舗.企業CD),8)"
	xSql = xSql & " +   right('000' + convert(varchar,M_店舗.店舗CD),4)"
	xSql = xSql & " +   right('00' + convert(varchar,IsNull(M_仕入先営業所設定.営業所CD,0)),3)"
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & ",isnull(M_受注ﾃﾞｰﾀDL店舗.仕入先CD,0) as 選択ﾌﾗｸﾞ"
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " INNER JOIN M_店舗仕入先選択"
	xSql = xSql & "   ON  M_店舗.企業CD = M_店舗仕入先選択.企業CD" 
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" 
	xSql = xSql & " Left join (Select * from M_仕入先営業所設定 where 仕入先CD=" & aglngGyoshaCd & ") M_仕入先営業所設定"
	xSql = xSql & "   On  M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
	xSql = xSql & "   And M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
	xSql = xSql & "   And M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
	'閉店対応
	xSql = xSql & " LEFT JOIN M_店舗詳細 "
	xSql = xSql & "   ON  M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業修正 "
	xSql = xSql & "   ON  M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " LEFT JOIN M_受注ﾃﾞｰﾀDL店舗 "
	xSql = xSql & "   ON  M_店舗仕入先選択.仕入先CD = M_受注ﾃﾞｰﾀDL店舗.仕入先CD"
	xSql = xSql & "   AND IsNull(M_仕入先営業所設定.営業所CD,0) = M_受注ﾃﾞｰﾀDL店舗.営業所CD"
	xSql = xSql & "   AND M_店舗仕入先選択.企業CD = M_受注ﾃﾞｰﾀDL店舗.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_受注ﾃﾞｰﾀDL店舗.店舗CD"
	xSql = xSql & "   AND  M_受注ﾃﾞｰﾀDL店舗.指定ﾕｰｻﾞID = '" & agintUserId & "'"
	xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD= " & aglngGyoshaCd
	if aglngEigyoCd <> "NOSELECT" then
		xSql = xSql & "   AND IsNull(M_仕入先営業所設定.営業所CD,0) = " & aglngEigyoCd & " "	
	end if
	xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "             ELSE '9999/99/99' END)>='" & format(now(),"yyyy/mm/dd") & "'"
	if aglngKigyoCd <>"NOSELECT" then
		xSql = xSql & " AND M_店舗仕入先選択.企業CD=" & aglngKigyoCd
	end if
	
	xSql = xSql & " ORDER BY 1,2,3"
	select case cfMkArraySearchData(xSql,agintTenpoDataCnt,agstrTenpoDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp): & " & err.Description & "【SQL】" & xSql, "Error","gjs220")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		'call asErrorHTML(2)
		'exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true
	
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'*              : 2009/04/16 Rev 9.4.16 入力リセット押下時は初期値が入るように修正  by 片平
'*              : 2011/04/18 Rev 11.4.18 カレンダー追加  by 樋野
'*              : Rev 17.8.30 No.17_049  受注データダウンロード画面の抽出条件機能追加(イートアンド専用)(s-747) by 藤本
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
Const P_CON_JUCHU_DATA_BUTTON_ID = 0   'ボタンID
Const P_CON_JUCHU_DATA_BUTTON_NAME = 1 'ボタン名称

Dim xYear_First	
Dim xYear_Last	
Dim xIdx		
Dim xSql
Dim xTemp
Dim xEigyobi
Dim xYokuEigyobi
Dim xSysDate
Dim xBtnValueCnt
Dim xBtnValueArr()
Dim xDefNouhinbiY
Dim xDefNouhinbiM
Dim xDefNouhinbiD
Dim xDefJyutyubiY
Dim xDefJyutyubiM
Dim xDefJyutyubiD

	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	select case cfGetSearchData(xSql,xTemp,false)
	case SQL_DATA_NONE
		call asErrorHTML(3)
		exit sub
	case SQL_NG     'エラー
		call csOutputLogTxt(err.number, "asMakeHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gjs220")	
		call asErrorHTML(99)
		exit sub
	end select
	
	'営業日、翌営業日取得
	xSysDate = cfSetDatetime()
	if cstr(xTemp) > cstr(mid(xSysDate,12,5)) then   '日付またぎ
		xEigyobi = left(dateadd("d",-1,xSysDate),10)
		xYokuEigyobi = left(xSysDate,10)
	else
		xEigyobi = left(xSysDate,10)
		xYokuEigyobi = left(dateadd("d",1,xSysDate),10)
	end if
	
	'納品日初期値
	if trim(request("selNouhinY"))="" then
		xDefNouhinbiY = DatePart("yyyy",xYokuEigyobi)
	else
		xDefNouhinbiY = cint(request("selNouhinY"))
	end if
	if trim(request("selNouhinM"))="" then
		xDefNouhinbiM = DatePart("m",xYokuEigyobi)
	else
		xDefNouhinbiM = cint(request("selNouhinM"))
	end if
	if trim(request("selNouhinD"))="" then
		xDefNouhinbiD = DatePart("d",xYokuEigyobi)
	else
		xDefNouhinbiD = cint(request("selNouhinD"))
	end if
	
	'受注日初期値
	if trim(request("selJyutyuY"))="" then
		xDefJyutyubiY = DatePart("yyyy",xEigyobi)
	else
		xDefJyutyubiY = cint(request("selJyutyuY"))
	end if
	if trim(request("selJyutyuM"))="" then
		xDefJyutyubiM = DatePart("m",xEigyobi)
	else
		xDefJyutyubiM = cint(request("selJyutyuM"))
	end if
	if trim(request("selJyutyuD"))="" then
		xDefJyutyubiD = DatePart("d",xEigyobi)
	else
		xDefJyutyubiD = cint(request("selJyutyuD"))
	end if
	
'2009/04/16:ADD-start by katahira		
	'入力リセット押下時は初期値が入るように修正
	if trim(request("hidPhase"))="reset" then
		'納品日初期値
		xDefNouhinbiY = DatePart("yyyy",xYokuEigyobi)	
		xDefNouhinbiM = DatePart("m",xYokuEigyobi)
		xDefNouhinbiD = DatePart("d",xYokuEigyobi)
		'受注日初期値			
		xDefJyutyubiY = DatePart("yyyy",xEigyobi)
		xDefJyutyubiM = DatePart("m",xEigyobi)
		xDefJyutyubiD = DatePart("d",xEigyobi)		
	end if
'2009/04/16:ADD-end by katahira		
	
	'M_受注ﾃﾞｰﾀDLﾎﾞﾀﾝからデータ取得
    xBtnValueCnt = 0
	if aglngEigyoCd <> "NOSELECT" then
		xSql = "SELECT ﾎﾞﾀﾝID,ﾎﾞﾀﾝ名称 FROM M_受注ﾃﾞｰﾀDLﾎﾞﾀﾝ "
		xSql = xSql & "WHERE 仕入先CD=" & aglngGyoshaCd
		xSql = xSql & "  AND 営業所CD=" & aglngEigyoCd
		xSql = xSql & "  AND 使用ﾌﾗｸﾞ=1"
		xSql = xSql & " ORDER BY ﾎﾞﾀﾝID "
		select case cfMkArraySearchData(xSql,xBtnValueCnt,xBtnValueArr,false)
		case SQL_DATA_NONE
		case SQL_NG     'エラー
			call csOutputLogTxt(err.number, "asMakeHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gjs220")	
			call asErrorHTML(99)
			exit sub
		end select
	end if

%>
<!--HTML本文開始-->
<body onload="afGetYoubiNouhin();afGetYoubiJyutyu();asjSetDefault();" onunload="afjWinClose();">
<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=40); background-color:black; opacity:0.4;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender"  align="center" style="z-index:3;position:absolute; width:350px;height:100% top:20%;left:40%; background-color:white; display:none;">
</div>

<div id="divMeisai" style="z-index:1;">
	<table height="100%" width="100%" align="center">
	<tr><td>
	<form action method="POST" name="frmKensaku">	
		<table WIDTH="600px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>" bgcolor="<% = REFER_TABLE_FIELD %>">
		<%if cstr(Session("wk_BrcCD"))="0" then %>
	<!--営業所-->
		<tr>
			<td bgcolor="<% = REFER_TABLE_TITLE %>" WIDTH="80px"><font color="white">&nbsp;営業所名</font></td>
			<td colspan="3">
				<select name="selEigyo" style="WIDTH:400px" onchange="afjReload()">
					<option value="NOSELECT" selected>選択なし</option>
			<%for xIdx = 0 to agintEigyoDataCnt -1%>
				<%if trim(agstrEigyoDataTbl(0,xIdx)) = trim(aglngEigyoCd) then%>
					<option value="<%=agstrEigyoDataTbl(0,xIdx)%>" selected><%=agstrEigyoDataTbl(1,xIdx)%></option>
				<%else%>
					<option value="<%=agstrEigyoDataTbl(0,xIdx)%>"><%=agstrEigyoDataTbl(1,xIdx)%></option>
				<%end if%>				
			<%next%>			
				</select>
			</td>
		</tr>
		<%else%>
			<input type="hidden" name="selEigyo" value="<%=aglngEigyoCd%>">
		<%end if%>
	<!--日付指定-->
		<tr>
			<td bgcolor="<% = REFER_TABLE_TITLE %>" WIDTH="80px"><font color="white">&nbsp;日付指定</font></td>
			<td colspan="3">
				<input type="radio" name="rdoDateKbn" value="0" onclick="afjClkDateKbn();">納品日&nbsp;
				<input type="radio" name="rdoDateKbn" value="1" onclick="afjClkDateKbn();">受注日&nbsp;
				<input type="radio" name="rdoDateKbn" value="2" onclick="afjClkDateKbn();">複合
			</td>
		</tr>
	<!--納品日-->
		<tr>
			<td  align="left" bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;納品日</font></td>
			<td colspan="3">
				<table border="0" cellpadding="0" cellspacing="0" height="100%">
				<tr><td>
				<select size="1" name="selNouhinY" id="idSelNYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiNouhin();">
				<%for xIdx = DatePart("yyyy",dateadd("yyyy",-1,xYokuEigyobi)) to  DatePart("yyyy",dateadd("yyyy",1,xYokuEigyobi))%>
					<%if xIdx = xDefNouhinbiY then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if%>					
				<%next%>
				</select>年				
				<select size="1" name="selNouhinM" id="idSelNMonth" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiNouhin();">
				<%for xIdx = 1 to 12%>
					<%if xIdx = xDefNouhinbiM then%>
						<option value="<%=Right(0 & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=Right(0 & xIdx,2)%>"><%=xIdx%></option>
					<%end if%>					
				<%next%>
				</select>月		
				<select size="1" name="selNouhinD" id="idSelNDate" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiNouhin();">
				<%for xIdx = 1 to 31%>
					<%if xIdx = xDefNouhinbiD then%>
						<option value="<%=Right(0 & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=Right(0 & xIdx,2)%>"><%=xIdx%></option>
					<%end if%>					
				<%next%>
				</select>日
				<font id="idYoubiNouhin"></font>&nbsp;
				</td>
				<td>
				<%'ｶﾚﾝﾀﾞｰ記述：開始%>
				<img src="../images/calender.gif" name="imgNouhinCalender" id="idNouhinCalender" align="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14" 
				 onclick="csSetCalender('idSelNYear','idSelNMonth','idSelNDate','納品日','<%=xYokuEigyobi%>',afGetYoubiNouhin,'<%=Clng(Left(xYokuEigyobi,4))-1%>','<%=Clng(Left(xYokuEigyobi,4))+1%>',100,200);
				 asSetCalenderPosition('idNouhinCalender');" >
				<%'ｶﾚﾝﾀﾞｰ記述：終了%>
				</td>
				</tr>
				</table>
			</td>
		</tr>
	<!--受注日-->
		<tr>
			<td bgcolor="<% = REFER_TABLE_TITLE %>" WIDTH="80px"><font color="white">&nbsp;受注日</font></td>
			<td nowrap colspan="3">
				<table border="0" cellpadding="0" cellspacing="0" height="100%">
				<tr><td>
				<select size="1" name="selJyutyuY" id="idSelJYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiJyutyu();">
				<%for xIdx = DatePart("yyyy",dateadd("yyyy",-1,xEigyobi)) to  DatePart("yyyy",dateadd("yyyy",1,xEigyobi))%>
					<%if xIdx = xDefJyutyubiY then%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<%end if%>					
				<%next%>
				</select>年				
				<select size="1" name="selJyutyuM" id="idSelJMonth" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiJyutyu();">
				<%for xIdx = 1 to 12%>
					<%if xIdx = xDefJyutyubiM then%>
						<option value="<%=Right(0 & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=Right(0 & xIdx,2)%>"><%=xIdx%></option>
					<%end if%>					
				<%next%>
				</select>月
				<select size="1" name="selJyutyuD" id="idSelJDate" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiJyutyu();">
				<%for xIdx = 1 to 31%>
					<%if xIdx = xDefJyutyubiD then%>	
						<option value="<%=Right(0 & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=Right(0 & xIdx,2)%>"><%=xIdx%></option>
					<%end if%>					
				<%next%>
				</select>日
				<font id="idYoubiJyutyu"></font>&nbsp;
				</td>
				<td>
				<%'ｶﾚﾝﾀﾞｰ記述：開始%>
				<img src="../images/calender.gif" name="imgJuchuuCalender" id="idJuchuuCalender" align="middle" class="point imgCalender" alt="カレンダーを表示します" WIDTH="15" HEIGHT="14" 
				 onclick="csSetCalender('idSelJYear','idSelJMonth','idSelJDate','受注日','<%=xEigyobi%>',afGetYoubiNouhin,'<%=Clng(Left(xEigyobi,4))-1%>','<%=Clng(Left(xEigyobi,4))+1%>',100,200);
				 asSetCalenderPosition('idJuchuuCalender');" >
				<%'ｶﾚﾝﾀﾞｰ記述：終了%>
				</td>
				</tr>
				</table>
			</td>
		</tr>
	<!--企業-->
		<tr>
			<td bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;企業名</font></td>
			<td colspan="3">
				<select name="selKigyo" style="WIDTH:400px" onchange="afjReload();">
				<option value="NOSELECT" selected>選択なし</option>
			<%for xIdx = 0 to agintKigyoDataCnt -1%>
				<%if trim(agstrKigyoDataTbl(0,xIdx)) = aglngKigyoCd then%>
					<option value="<%=agstrKigyoDataTbl(0,xIdx)%>" selected><%=agstrKigyoDataTbl(1,xIdx)%></option>
				<%else%>
					<option value="<%=agstrKigyoDataTbl(0,xIdx)%>"><%=agstrKigyoDataTbl(1,xIdx)%></option>
				<%end if%>				
			<%next%>
				</select>
			</td>
		</tr>
	<!--店舗-->
		<tr>
			<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap><font color="white">&nbsp;店舗名</font></td>
			<td>
				<select name="selTenpo" multiple size="10" style="WIDTH:400px">
			<%for xIdx = 0 to agintTenpoDataCnt -1%>
				<%if trim(agstrTenpoDataTbl(2,xIdx)) ="0" then%>
					<option value="<%=agstrTenpoDataTbl(0,xIdx)%>" selected><%=agstrTenpoDataTbl(1,xIdx)%></option>
					<!-- Rev 12.10.2 -->
					<% aglngSelectTenpoCnt = aglngSelectTenpoCnt + 1 %>
				<%else%>
					<option value="<%=agstrTenpoDataTbl(0,xIdx)%>" ><%=agstrTenpoDataTbl(1,xIdx)%></option>
				<%end if%>				
			<%next%>	
				</select>
			</td>
			<td align="center" valign="bottom" width="100Px" colspan="2">
            <!--
                初期選択件数：<br><label id="selectCount"><%=aglngSelectTenpoCnt%>／<%=agintTenpoDataCnt%></label><br><br><br>
            -->
				<input type="button" name="btnKaijyo" value="全選択" style="width:80px" onclick="asClkSelect()"><br><br>
				<input type="button" name="btnSearch" value="店舗検索" style="width:80px" 
				onclick="asOpenTenpoSubWin('frmKensaku.selTenpo',frmKensaku.selKigyo.value,frmKensaku.selEigyo.value);">
			</td>
		</tr>
	<!--ファイル形式-->
		<tr>
			<td bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;ファイル形式</font></td>
			<td colspan="3">			
				<input type="radio" name="rdoFileType" value="0">Jyutyu.dat&nbsp;
				<input type="radio" name="rdoFileType" value="1">shiire.dat&nbsp;
				<input type="radio" name="rdoFileType" value="2">CSV
			</td>
		</tr>
	<!--追記モード-->
		<tr>
			<td bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;追記モード</font></td>
			<td colspan="3">		
				<input type="radio" name="rdoUpdMode" value="0">既存ファイルに上書き&nbsp;
				<input type="radio" name="rdoUpdMode" value="1">既存ファイルに追記
			</td>
		</tr>
	<!--内容セーブ-->
		<tr>
			<td bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">&nbsp;内容セーブ</font></td>
			<td>			
				<input type="checkbox" name="chkSave" value="1">店舗選択内容を保持
			</td>
			<td align="center" colspan="2">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px;" name="btnReset" onclick="frmReset.submit();">
			</td>
		</tr>		
		</table>
	<!--実行ボタン-->
		<table WIDTH="600px" align="center">
		<tr style="text-align:center;height:35px;vertical-align:bottom;">
			<td><input type="button" name="btnLocalDL" style="width:140px;" value="ローカルダウンロード" onclick="afClkButton(1)"></td>
			<td><input type="button" name="btnPutFtp" style="width:140px;" value="FTPサーバに配置" onclick="afClkButton(2)"></td>
            <% For xIdx = 0 to xBtnValueCnt - 1 %>
                <%' ボタンは(上の固定ボタン2個を含め)5個ごとに改行する '%>
                <% If ( xIdx + 2 ) MOD 5 = 0 Then %>
                    </tr><tr style="text-align:center;height:35px;vertical-align:bottom;">
                <% End If %>
			<td><input type="button" name="btnSpecial" style="width:140px;" value="<%=xBtnValueArr(P_CON_JUCHU_DATA_BUTTON_NAME,xIdx) %>" onclick="afClkButton(3,<%=xBtnValueArr(P_CON_JUCHU_DATA_BUTTON_ID,xIdx) %>)"></td>
            <% Next %>
		</tr>
		</table>
		<input type="hidden" name="hidReload" value="1">
		<input type="hidden" name="hidDLPhase" value="0">
		<input type="hidden" name="hidButtonKubun" value="">
		<input type="hidden" name="hidSpecialButtonId" value="-1">
		<input type="hidden" name="hidPhase" value="">
		<input type="hidden" name="hidSelectTenpoCnt" value="0">	
	</form>
	<%'リセット用FORM%>
	<form name="frmReset" target action method="POST">	
		<input type="hidden" name="hidPhase" value="reset">	
	</form>
	</td></tr>	
	</table>
</div>

</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(xErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/03/23 Rev 9.3.23 新規作成  by 大庭
'************************************************************************
Dim apstrMsg
	
	select case cint(xErrCd)
		case "1"
			apstrMsg="企業仕入先マスタが登録されていません<br>企業様にお問い合わせください"
		case "2"
			apstrMsg="取引対象店舗が登録されていません<br>企業様にお問い合わせください"
		case "3"
			apstrMsg="コントロールマスタが登録されていません<br>管理者にお問い合わせください"	
		case "99"
			apstrMsg="処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	end select
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="95%" width="100%">
	<tr align="center" height="40%">
		<td NOWRAP align="center" valign="bottom">
			<center><font color="red"><strong><%=apstrMsg%></strong></font></center>
		</td>
	</tr>
	<tr align="center" height="20px"><td NOWRAP align="center"></td></tr>	
	<tr align="center" height="40%">
		<td NOWRAP align="center" valign="top">
			<center>
			<input type="button" value="戻る" name="btnBack" onClick="frmBack.submit();" style="width:100px">
			</center>
		</td>
	</tr>
	</table>
	
	<%'戻る用FORM%>
	<form target="_self" name="frmBack" action="kensaku.asp">
	</form>
</body>
</html>
<%
end sub
%>	