<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名  : search_goods.asp
'*  機能概要    : 項目絞込み画面
'*  備考        :
'*  更新履歴    : 2009/11/4  新規作成  by Seike
'*              : 2010/07/12 Rev 10.7.12 PB/NB分類項目を追加　by 神田
'*              : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<%'↓文字化け対策のためheadタグ以下でinclude%>
<!--#INCLUDE FILE="vbscriptConst.asp" -->
<!--#INCLUDE FILE="javascript.asp" -->
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward(); 

//入力チェック
function afNyuryokuChk(){
    var xTxt
	//メーカコード入力チェック
	<%call ajMojiRemove("document.frmShouhinTouroku.txtMakerCDFr")%>	
	if (document.frmShouhinTouroku.txtMakerCDFr.value != ''){
		<%call csChkSyokuzaiCd("document.frmShouhinTouroku.txtMakerCDFr","メーカコード")%>
	}
	<%call ajMojiRemove("document.frmShouhinTouroku.txtMakerCDTo")%>
	if (document.frmShouhinTouroku.txtMakerCDTo.value != ''){
		<%call csChkSyokuzaiCd("document.frmShouhinTouroku.txtMakerCDTo","メーカコード")%>
	}
	//メーカプライベートコード入力チェック
	<%call ajMojiRemove("document.frmShouhinTouroku.txtMakerPrivateCDFr")%>	
	if (document.frmShouhinTouroku.txtMakerPrivateCDFr.value != ''){
		<%call csChkSyokuzaiCd("document.frmShouhinTouroku.txtMakerPrivateCDFr","メーカプライベートコード")%>
	}
	<%call ajMojiRemove("document.frmShouhinTouroku.txtMakerPrivateCDTo")%>	
	if (document.frmShouhinTouroku.txtMakerPrivateCDTo.value != ''){
		<%call csChkSyokuzaiCd("document.frmShouhinTouroku.txtMakerPrivateCDTo","メーカプライベートコード")%>
	}
	//共通商品コード入力チェック
	<%call ajMojiRemove("document.frmShouhinTouroku.txtCommonGoodsCDFr")%>	
	if (document.frmShouhinTouroku.txtCommonGoodsCDFr.value != ''){
		<%call csChkSyokuzaiCd("document.frmShouhinTouroku.txtCommonGoodsCDFr","共通商品コード")%>
	}
	<%call ajMojiRemove("document.frmShouhinTouroku.txtCommonGoodsCDTo")%>	
	if (document.frmShouhinTouroku.txtCommonGoodsCDTo.value != ''){
		<%call csChkSyokuzaiCd("document.frmShouhinTouroku.txtCommonGoodsCDTo","共通商品コード")%>
	}
	//メーカ名入力チェック
	if (document.frmShouhinTouroku.hidMakerName.value != ''){
		<%call csChkLength("document.frmShouhinTouroku.hidMakerName",30)%>
		<%call csChkSQL("document.frmShouhinTouroku.hidMakerName")%>
	}
	//商品名入力チェック	
	if (document.frmShouhinTouroku.txtShohinName.value != ''){
		<%call csChkLength("document.frmShouhinTouroku.txtShohinName",30)%>
		<%call csChkSQL("document.frmShouhinTouroku.txtShohinName")%>
	}
	//企業食材コード入力チェック
	<%call ajMojiRemove("document.frmShouhinTouroku.txtKFoodCDFr")%>	
	if (document.frmShouhinTouroku.txtKFoodCDFr.value != ''){
		<%call csChkSyokuzaiCd("document.frmShouhinTouroku.txtKFoodCDFr","企業食材コード")%>
	}
	<%call ajMojiRemove("document.frmShouhinTouroku.txtKFoodCDTo")%>	
	if (document.frmShouhinTouroku.txtKFoodCDTo.value != ''){
		<%call csChkSyokuzaiCd("document.frmShouhinTouroku.txtKFoodCDTo","企業食材コード")%>
	}
	//企業食材名称入力チェック
	if (document.frmShouhinTouroku.txtShokuzaiName.value != ''){
		<%call csChkLength("document.frmShouhinTouroku.txtShokuzaiName",30)%>
		<%call csChkSQL("document.frmShouhinTouroku.txtShokuzaiName")%>
	}
	//メーカコード大小チェック
	if (afChkfromto(document.frmShouhinTouroku.txtMakerCDFr,document.frmShouhinTouroku.txtMakerCDTo) ==false){
		return false;
	}
	//メーカプライベートコード大小チェック
	if (afChkfromto(document.frmShouhinTouroku.txtMakerPrivateCDFr,document.frmShouhinTouroku.txtMakerPrivateCDTo) ==false){
		return false;
	}
	//共通商品コード大小チェック
	if (afChkfromto(document.frmShouhinTouroku.txtCommonGoodsCDFr,document.frmShouhinTouroku.txtCommonGoodsCDTo) ==false){
		return false;
	}
	//企業食材コード大小チェック
	if (afChkfromto(document.frmShouhinTouroku.txtKFoodCDFr,document.frmShouhinTouroku.txtKFoodCDTo) ==false){
		return false;
	}

	//
	parent.fraselect_item.frmSelectGoodsNew.hidStartflg.value=''
	return true;
}



//画面項目をClearする。
function afClear(){
	document.frmShouhinTouroku.txtMakerCDFr.value		=	'';
	document.frmShouhinTouroku.txtMakerCDTo.value		=	'';
	document.frmShouhinTouroku.txtMakerPrivateCDFr.value=	'';
	document.frmShouhinTouroku.txtMakerPrivateCDTo.value=	'';
	document.frmShouhinTouroku.txtCommonGoodsCDFr.value	=	'';
	document.frmShouhinTouroku.txtCommonGoodsCDTo.value	=	'';
	document.frmShouhinTouroku.hidMakerName.value		=	'';
	document.frmShouhinTouroku.txtShohinName.value		=	'';
	document.frmShouhinTouroku.txtKFoodCDFr.value		=	'';
	document.frmShouhinTouroku.txtKFoodCDTo.value		=	'';
	document.frmShouhinTouroku.txtShokuzaiName.value	=	'';
	document.frmShouhinTouroku.selSiire.selectedIndex	=	0;
	document.frmShouhinTouroku.rdoPBNB(0).checked		=	true;
}
//■FromTo文字型チェック■
function afChkfromto(xFrom,xTo){
	if (xFrom.value!='' ){
		if (xTo.value!='' ){
			if (xFrom.value>xTo.value){
				alert("範囲指定が誤っています");
				xFrom.focus();
				return false;
			}
		}
	}
}

var apSiireSubWin;
//仕入先選択サブウィンドウ
function csOpenSiireSubWin(apstrSiire,apstrTenpoCd){
	var url
	var option
	ajSiireWindowChk();
	url = '../../subwin/siire/siire_serch.asp?selSiire=' + apstrSiire + '&cgintTenpoCd=' + apstrTenpoCd;
	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	apSiireSubWin = window.open(url,'subWindow',option)
}

//画面ｳｲﾝﾄﾞｳを閉じる
function ajSiireWindowChk()
{	
	if (apSiireSubWin==null){
		return true;	}
	if (apSiireSubWin.closed){
		return true;
	}else{
		apSiireSubWin.close();}
}
//-->
</script>
<%
	Dim agstrItemInfo()		'商品情報テーブル
	Dim agstrItemNumber		'商品情報アイテム数
	Dim agstrITFInfo()		'ITF情報テーブル
	Dim agstrITFNumber		'ITF情報アイテム数
	Dim agstrNaiyakuInfo()	'内訳情報テーブル
	Dim agstrImgfileInfo()	'画像添付ファイル情報テーブル
	Dim xIdx				'Index用変数
	Dim xSql				'SQL文
	Dim xSelectItemCnt		'アイテム数
	Dim xSelectItemTbl()	'アイテムテーブル
	Dim apstrResult			'結果格納用変数
	Dim agstrSiireTbl()		'仕入先テーブル
	Dim agstrSiireNumber	'仕入先数

	Dim xSentaku			'
	Dim xChked				'
	Dim xChkValue			'
	Dim xChkName(5)			'
	Dim xChkidx				'
	
	Dim xChk0				'
	Dim xChk1				'
	Dim xChk2				'
	Dim xChk9

	Dim ItemDispOn			'
	Dim ItemDispOff			'
	Dim ITFDispOn			'
	Dim ITFDispOff			'
	Dim NaiyakuDispOn		'
	Dim NaiyakuDispOff		'
	Dim ImgDispOn			'
	Dim ImgDispOff			'


	call Main()
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "Main(search_goods.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
		call asDisplayMsg(99)
		exit Sub
	end if
	'■仕入先の情報を取得する■
	xSQL = " select 仕入先CD, 仕入先略称 "
	xSQL = xSQL & " FROM M_企業仕入先 "
	xSQL = xSQL & " WHERE 企業CD= " & Session("wk_ComCD")
	apstrResult= cfMkArraySearchData(xSQL,agstrSiireNumber,agstrSiireTbl,false)
	select case apstrResult
	case SQL_NG
		call csOutputLogTxt(err.number, "Main(search_goods.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
		call asDisplayMsg(99)
		exit sub
	case SQL_DATA_NONE
		call asDisplayMsg(12)
		exit sub
	case else

	end select
	
	call cfCloseDatabase
%>
<body onload="" onunload="ajSiireWindowChk()">		
<%	'■対象選択設定■
	call asMakeSelectTenpo
	call asMakedivShohin
%>
</body>
</html>
<%
end sub
%>


<% sub ajMojiRemove(txtBox)%>
	
	var xValue=<%=txtBox%>.value;
	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}

	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	<%=txtBox%>.value = xValue;

<% end sub %>