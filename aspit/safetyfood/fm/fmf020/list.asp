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
'*  ファイル名  : list.asp
'*  機能概要    : リストを表示
'*  備考        : FDB専用画面
'*  更新履歴    : 2008/12/18  新規作成  by 土井
'*              : 2009/04/09  メーカー対応  by 土井
'*              : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*              : Rev12.10.1 品質230対応にあわせて各所既存バグの修正 by 鈴木
'*              : 2014/08/05 Rev 14.6.19 食の安心２次対応 で発覚した障害の対応 by 鶴田
'*              : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 岩武
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.14  No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<!--#INCLUDE FILE="javascript.asp"-->
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward(); 

//ﾁｪｯｸﾎﾞｯｸｽ押下時（全選択）
function afAllSelectChk(){
	var apIdx = 1;
	var apFlg;

	if (parent.fraMeisai.document.frmMeisai.hidHyojiFlg.value == 'execute') {
		document.frmList.list_chk_all.checked=false
		return false;
	}

	 //全選択
	if (document.frmList.list_chk_all.checked==true) {
		apFlg=true;
	} 
	//全解除
	else {
		apFlg=false;
	}
	while (apIdx <= document.frmList.hidRecCnt.value){
		document.frmList.elements["list_chk" + apIdx].checked = apFlg;
		apIdx++;
	}
		
	//hidden値の設定
	if(parent.fraMeisai.document.frmMeisai.hidRecCnt.value!=0){
		apIdx=0;
		while (apIdx <= document.frmList.hidRecCnt.value-1){
			if (apFlg==true) {
				document.frmList.hidSentaku[apIdx].value='1';
			}else{
				document.frmList.hidSentaku[apIdx].value='0';
			}
			parent.fraMeisai.document.frmMeisai.hidSentaku[apIdx].value = document.frmList.hidSentaku[apIdx].value
			apIdx++;
		}
	}
	return true;
}

//選択行のセット
function asSetData(intValue, HyojiFlg){
	var strurl;
	var strValue;
	var apIndex;

	asSetKey(HyojiFlg)
	
	parent.fraMeisai.document.frmMeisai.hidLinkNo.value = ''
	if (parent.fraMeisai.document.frmMeisai.hidHyojiFlg.value == 'execute') {
		parent.fraList.document.frmList.hidSelectID.value = 0
		parent.fraList.document.frmList.submit();
		return false;
	}

	//ITFコード,内訳商品コードがNullの場合、ｴﾗｰﾁｪｯｸはせずに次のｶﾃｺﾞﾘを表示する。
	if (parent.fraMeisai.document.frmMeisai.hidRecCnt.value==0) {
	} else {
		if (parent.fraMeisai.document.frmMeisai.hidCtgryName[0].value=='ITFコード') {
			if (parent.fraMeisai.document.frmMeisai.hidCtgryData[0].value=='') {
				if(afInputChk2(0) == false){
					return false;
				}
				parent.fraList.document.frmList.hidSelectID.value = intValue;
				parent.fraList.document.frmList.selectID.value = intValue;
				asSetMastCtgryId(intValue);
				parent.fraList.document.frmList.submit();
				parent.fraMeisai.document.frmMeisai.hidPhase.value = 2
				parent.fraMeisai.document.frmMeisai.hidBtnClick.value=""
				apIndex = 0
				while (apIndex <= document.frmList.hidRecCnt.value-1) {
					parent.fraMeisai.document.frmMeisai.hidSentaku[apIndex].value = document.frmList.hidSentaku[apIndex].value
					apIndex++;
				}
				parent.fraMeisai.document.frmMeisai.submit();
				return true;
			}
		}
		if (parent.fraMeisai.document.frmMeisai.hidCtgryName[4].value=='内訳商品のメーカープライベートコード') {
			if (parent.fraMeisai.document.frmMeisai.hidCtgryData[4].value=='') {
				if(afInputChk2(4) == false){
					return false;
				}
				parent.fraList.document.frmList.hidSelectID.value = intValue;
				parent.fraList.document.frmList.selectID.value = intValue;
				asSetMastCtgryId(intValue);
				parent.fraList.document.frmList.submit();
				parent.fraMeisai.document.frmMeisai.hidPhase.value = 2
				parent.fraMeisai.document.frmMeisai.hidBtnClick.value=""
				apIndex = 0
				while (apIndex <= document.frmList.hidRecCnt.value-1) {
					parent.fraMeisai.document.frmMeisai.hidSentaku[apIndex].value = document.frmList.hidSentaku[apIndex].value
					apIndex++;
				}
				parent.fraMeisai.document.frmMeisai.submit();
				return true;
			}
		}
	}
	
	//入力ﾃﾞｰﾀﾁｪｯｸ
	if (afInputChk(HyojiFlg)==true) {
		asSetMastCtgryId(intValue);
		//選択情報
		parent.fraList.document.frmList.hidSelectID.value = intValue;
		parent.fraList.document.frmList.selectID.value = intValue;
		parent.fraList.document.frmList.submit();
		if (HyojiFlg!=2){ 
			parent.fraMeisai.document.frmMeisai.hidPhase.value = 1
		}
		parent.fraMeisai.document.frmMeisai.hidBtnClick.value=""
		apIndex = 0
		while (apIndex <= document.frmList.hidRecCnt.value-1) {
			parent.fraMeisai.document.frmMeisai.hidSentaku[apIndex].value = document.frmList.hidSentaku[apIndex].value
			apIndex++;
		}
		parent.fraMeisai.frmMeisai.action="meisai.asp";
		parent.fraMeisai.document.frmMeisai.submit();
	}	
}

//カテゴリーボタン押下時
function asCtgryBtnClk(xCtgryId, xHyojiFlg){

	var apIndex;

	if (afIsEnabled(frmList.master)==false) {
		return false;
	}
	parent.fraMeisai.document.frmMeisai.hidCtgryId.value = xCtgryId
	if (xHyojiFlg==0) {
		parent.fraCommand.document.frmCommand.hidHyojiFlg.value = 0
		parent.fraMeisai.document.frmMeisai.hidPhase.value = 1
	}else if (xHyojiFlg==1) {
		parent.fraCommand.document.frmCommand.hidHyojiFlg.value = 1
		parent.fraMeisai.document.frmMeisai.hidPhase.value = 1
	}
	parent.fraMeisai.document.frmMeisai.hidHyojiFlg.value = 1
	apIndex = 0
	while (apIndex <= document.frmList.hidRecCnt.value-1) {
		parent.fraMeisai.document.frmMeisai.hidSentaku[apIndex].value = document.frmList.hidSentaku[apIndex].value
		apIndex++;
	}
	parent.fraMeisai.document.frmMeisai.action='meisai.asp';
	parent.fraMeisai.document.frmMeisai.submit();
		
}

//入力値データチェック
function afInputChk(xHyojiFlg)
{
	var apIdx
	var msgKeta
	var msgKeta2
	var msgKeta3
	var msgKeta4
	var alMsg;
	var mathData
	var length
	
	// 初期化
	msgKeta = "";
	msgKeta2 = "";
	msgKeta3 = "";
	msgKeta4 = "";
	alMsg = "";

	if (parent.fraMeisai.document.frmMeisai.hidHyojiFlg.value == 'execute') {
		return false;
	}

	//閲覧モードはチェック不要
	if (xHyojiFlg==2 || parent.fraMeisai.document.frmMeisai.hyojiFlg.value == 2) {
		return true;
	}

	if (afIsEnabled(frmList.master)==false) {
		if (parent.fraMeisai.document.frmMeisai.hidWork.value=='work') {
			alert("新規登録ボタンまたは読込みボタンを押下してください。")
		} else {
			if (parent.fraMeisai.document.frmMeisai.hidWork.value=='hozon') {
				alert("新規登録ボタンまたは戻るボタンまたは処理一覧ボタンを押下してください。")
			}else{
				alert("新規登録ボタンを押下してください。")
			}
		}
		return false;
	}
	apIdx = 0
	if (parent.fraMeisai.document.frmMeisai.hidRecCnt.value==0) {
		if (parent.fraMeisai.document.frmMeisai.hidWork.value=='work') {
			alert("新規登録ボタンまたは読込みボタンを押下してください。")
		} else {
			if (parent.fraMeisai.document.frmMeisai.hidWork.value=='hozon') {
				alert("新規登録ボタンまたは戻るボタンまたは処理一覧ボタンを押下してください。")
			}else{
				alert("新規登録ボタンを押下してください。")
			}
		}
		parent.fraList.document.frmList.hidBeforeSelectID.value = 0
		parent.fraList.document.frmList.hidSelectID.value = 0
		parent.fraList.document.frmList.submit();
		return false;
	}
	while (apIdx <= parent.fraMeisai.document.frmMeisai.hidRecCnt.value-1){
		//必須ﾁｪｯｸ
		if (parent.fraMeisai.document.frmMeisai.hidHissu[apIdx].value=='1') {
			if (cfIsBlank(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx], parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx], parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				frmList.submit();
				return false;}
		}
		//数値ﾁｪｯｸ
		if (parent.fraMeisai.document.frmMeisai.hidSuuti[apIdx].value=='1') {
			if (cfChkNumber(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx], parent.fraMeisai.document.frmMeisai.hidKetasu[apIdx].value, parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				frmList.submit();
				return false;}
		}	
		//日付妥当性ﾁｪｯｸ
		if (parent.fraMeisai.document.frmMeisai.hidHiduke[apIdx].value=='1') {
			if (cfChkDate(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				frmList.submit();
				return false;}
		}
		//半角ﾁｪｯｸ
		if (parent.fraMeisai.document.frmMeisai.hidHankaku[apIdx].value=='1') {
			if (cfChkHankaku(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				frmList.submit();
				return false;}
		}
		//全角ﾁｪｯｸ
		if (parent.fraMeisai.document.frmMeisai.hidZenkaku[apIdx].value=='1') {
			if (cfChkZenkaku(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				frmList.submit();
				return false;}
		}
		//小文字ﾁｪｯｸ
		if (parent.fraMeisai.document.frmMeisai.hidKomoji[apIdx].value=='1') {

		}
		//指定文字ﾁｪｯｸ
		if (parent.fraMeisai.document.frmMeisai.hidSiteimoji[apIdx].value=='1') {
			if (asKigoChk(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
				parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				frmList.submit();
				return false;}
		}
		//改行ｺｰﾄﾞﾁｪｯｸ
		if (parent.fraMeisai.document.frmMeisai.hidKaigyo[apIdx].value=='1') {
			if (DeleteLineFeed(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value, parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				frmList.submit();
				return false;}
		}
		//桁数ﾁｪｯｸ
		if (parent.fraMeisai.document.frmMeisai.hidKetasu[apIdx].value>=1) {
			if (cfChkLength(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidKetasu[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				frmList.submit();
				return false;}
		}
		//特殊ﾁｪｯｸ（Javascript指定）
		if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value!='') {
			if (parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value=='メーカーコード') { 
				if (asKetasuChkCD(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx-1].value, parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
					parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					frmList.submit();
					return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asKetasuChk') {
				if (asKetasuChk(parent.fraMeisai.document.frmMeisai.hidKetasu[apIdx].value, parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
					parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					frmList.submit();
					return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asEISUChk') {
				if (asEISUChk(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
					parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					frmList.submit();
					return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asOndoChk') {
			//	if (asOndoChk(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx-1].value,parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
			//		parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
			//		frmList.submit();
			//		return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asBlnkChk') {
			//	if (asBlnkChk(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx-1].value,parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
			//		parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
			//		frmList.submit();
			//		return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asBlnkChk2') {
			//	if (asBlnkChk2(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx-3].value,parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx-2].value,parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx-1].value,parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
			//		parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
			//		frmList.submit();
			//		return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asKetasuChkOther') {
				if (asKetasuChkOther(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
					parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					frmList.submit();
					return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asKetasuChkOtherITF') {
				if (asKetasuChkOtherITF(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
					parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					frmList.submit();
					return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asZeroChk') {
			//	if (asZeroChk(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
			//		parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
			//		frmList.submit();
			//		return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asFugoChk') {
				if (asFugoChk(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
					parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
					frmList.submit();
					return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asZenDollChk') {
			//	if (asZenDollChk(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
			//		parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
			//		frmList.submit();
			//		return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='cfChkHankaku2') {
			//	if (cfChkHankaku2(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
			//		parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
			//		frmList.submit();
			//		return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asEisuKigoChk') {
			//	if (asEisuKigoChk(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
			//		parent.fraList.document.frmList.hidSelectID.value=parent.fraMeisai.document.frmMeisai.hidSelectID.value;
			//		frmList.submit();
			//		return false;}
			}
			if (parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value!=''){
				if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asKirisute') {
					// 該当がある場合、アラートメッセージを出力する
					// 小数点以下がある場合
					mathData = parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value;
					length= mathData.indexOf(".");
					if(length != -1 && mathData.substring(length).length > 0){
						alert(parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点以下は切り捨てられます。");
					}				
					parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value = Math.floor(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value)
				}
				if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asKirisute2') {
					// 該当がある場合、アラートメッセージを出力する
					// 小数点以下がある場合
					mathData = parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value;
					length= mathData.indexOf(".");

					if(length != -1 && mathData.substring(length).length > 2){
						alert(parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点第2位以下は切り捨てられます。");
					}
					asKirisute2(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx])
				}
				if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asKirisute3') {
					// 該当がある場合、アラートメッセージを出力する
					// 小数点以下がある場合
					mathData = parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value;
					length= mathData.indexOf(".");

					if(length != -1 && mathData.substring(length).length > 3){
						alert(parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点第3位以下は切り捨てられます。");
					}
					asKirisute3(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx])
				}
				if (parent.fraMeisai.document.frmMeisai.hidJavascript[apIdx].value=='asKirisute4') {
					// 小数点以下がある場合
					mathData = parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value;
					length= mathData.indexOf(".");

					if(length != -1 && mathData.substring(length).length > 4){
						alert(parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value + " : 小数点第4位以下は切り捨てられます。");
					}
					asKirisute4(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx])
				}
			}
		}
		apIdx++;
	}	
		
	return true;
}

//入力値データチェック(ITF情報登録・内訳情報登録からの遷移時)
function afInputChk2(xDtIdx)
{
	var apIdx
	var mathData
	var length
	var alDataCnt
	var noDataCnt

	apIdx = 0

	while (apIdx <= parent.fraMeisai.document.frmMeisai.hidRecCnt.value-1){
		if(apIdx != xDtIdx){
			//数値ﾁｪｯｸ
			if (parent.fraMeisai.document.frmMeisai.hidSuuti[apIdx].value=='1') {
				if (cfChkNumber(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx], parent.fraMeisai.document.frmMeisai.hidKetasu[apIdx].value, parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value, parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				    parent.fraList.document.frmList.hidSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    frmList.submit();
				    return false;
				}
			}
			//日付妥当性ﾁｪｯｸ
			if (parent.fraMeisai.document.frmMeisai.hidHiduke[apIdx].value=='1') {
				if (cfChkDate(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				    parent.fraList.document.frmList.hidSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    frmList.submit();
				    return false;
				}
			}
			//半角ﾁｪｯｸ
			if (parent.fraMeisai.document.frmMeisai.hidHankaku[apIdx].value=='1') {
				if (cfChkHankaku(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				    parent.fraList.document.frmList.hidSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    frmList.submit();
				    return false;
				}
			}
			//全角ﾁｪｯｸ
			if (parent.fraMeisai.document.frmMeisai.hidZenkaku[apIdx].value=='1') {
				if (cfChkZenkaku(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				    parent.fraList.document.frmList.hidSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    frmList.submit();
    				return false;
				}
			}
			//指定文字ﾁｪｯｸ
			if (parent.fraMeisai.document.frmMeisai.hidSiteimoji[apIdx].value=='1') {
				if (asKigoChk(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false) {
				    parent.fraList.document.frmList.hidSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    frmList.submit();
				    return false;
				}
			}
			//改行ｺｰﾄﾞﾁｪｯｸ
			if (parent.fraMeisai.document.frmMeisai.hidKaigyo[apIdx].value=='1') {
				if (DeleteLineFeed(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				    parent.fraList.document.frmList.hidSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    frmList.submit();
				    return false;
				}
			}
			//桁数ﾁｪｯｸ
			if (parent.fraMeisai.document.frmMeisai.hidKetasu[apIdx].value>=1) {
				if (cfChkLength(parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx],parent.fraMeisai.document.frmMeisai.hidKetasu[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value,parent.fraMeisai.document.frmMeisai.hidCtgryInputName[apIdx].value)==false){
				    parent.fraList.document.frmList.hidSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    parent.fraList.document.frmList.hidBeforeSelectID.value = parent.fraMeisai.document.frmMeisai.hidSelectID.value;
				    frmList.submit();
				    return false;
				}
			}
		}
		apIdx++;
	}
	return true;
}

//業者使用設定ボタン押下
function asExecute()
{
	if(frmList.hyojiFlg.value == 2){//閲覧モード
		parent.fraMeisai.document.frmMeisai.hidPhase.value = 0
		parent.fraMeisai.document.frmMeisai.hidHyojiFlg.value = 'koukaiEtsuran'
		parent.fraMeisai.document.frmMeisai.action = 'touroku.asp'
		parent.fraMeisai.document.frmMeisai.submit();	
	}else{
		//各ｺﾏﾝﾄﾞﾎﾞﾀﾝ制御
		afShinkiimg3(frmList.hyojiFlg.value);
		parent.fraMeisai.document.frmMeisai.hidPhase.value = 0
		parent.fraMeisai.document.frmMeisai.hidHyojiFlg.value = 'execute'
		parent.fraMeisai.document.frmMeisai.action = 'touroku.asp'
		parent.fraMeisai.document.frmMeisai.submit();
	}
}
function afShinkiimg3(Flg)
{
	//新規ﾓｰﾄﾞ
	if (Flg=='0') {
		parent.fraCommand.document.shinkiimg.setAttribute("disabled", true);
		parent.fraCommand.document.shinkiimg.src="../images/touroku_disable.gif";
	//更新ﾓｰﾄﾞ
	 } else if (Flg=='1') {
		afDeleteimg3(Flg)
		afFukusyaimg3(Flg)
		parent.fraCommand.document.shinkiimg.setAttribute("disabled", true);
		parent.fraCommand.document.shinkiimg.src="../images/touroku_disable.gif";
	}
}
function afDeleteimg3(Flg)
{
	if (Flg=='1') {
		parent.fraCommand.document.deleteimg.setAttribute("disabled", true);
		parent.fraCommand.document.deleteimg.src="../images/delete_disabled.gif";
	}
}
function afFukusyaimg3(Flg)
{
	if (Flg=='1') {
		parent.fraCommand.document.fukusyaimg.setAttribute("disabled", true);
		parent.fraCommand.document.fukusyaimg.src="../images/fukusya_disable.gif";
	}
}
function asSetMastCtgryId(intValue)
{
	parent.fraMeisai.document.frmMeisai.hidMastCtgryId.value = intValue;
}
function asSetKey(HyojiFlg)
{
	var apIdx
	if(HyojiFlg!=2 && parent.fraMeisai.document.frmMeisai.input2!=undefined){
		for (apIdx = 0;apIdx <= parent.fraMeisai.document.frmMeisai.hidRecCnt.value-1 ;apIdx++ ){
			if (parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value=='メーカーコード'){
				parent.fraMeisai.document.frmMeisai.makerCd.value = parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value;           //  メーカーコード
				parent.fraMeisai.document.frmMeisai.wkMakerCd.value = parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value;
			}
			if (parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value=='メーカープライベートコード'){
				parent.fraMeisai.document.frmMeisai.makerPrvCd.value = parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value;        //  メーカープライベートコード
				parent.fraMeisai.document.frmMeisai.wkMakerPrvCd.value = parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value;
			}
			if (parent.fraMeisai.document.frmMeisai.hidCtgryName[apIdx].value=='共通商品コード'){
				parent.fraMeisai.document.frmMeisai.cmGoodsCd.value = parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value;         //  共通商品コード
				parent.fraMeisai.document.frmMeisai.wkCmGoodsCd.value = parent.fraMeisai.document.frmMeisai.hidCtgryData[apIdx].value;
			}
		}
<%
'		if(frmList.hidBeforeSelectID.value==1){//変更前がITFの場合はずらす
'			parent.fraMeisai.document.frmMeisai.makerCd.value = parent.fraMeisai.document.frmMeisai.input3.value;
'			parent.fraMeisai.document.frmMeisai.makerPrvCd.value = parent.fraMeisai.document.frmMeisai.input4.value;
'			parent.fraMeisai.document.frmMeisai.cmGoodsCd.value = parent.fraMeisai.document.frmMeisai.input5.value;
'			parent.fraMeisai.document.frmMeisai.wkMakerCd.value = parent.fraMeisai.document.frmMeisai.input3.value;
'			parent.fraMeisai.document.frmMeisai.wkMakerPrvCd.value = parent.fraMeisai.document.frmMeisai.input4.value;
'			parent.fraMeisai.document.frmMeisai.wkCmGoodsCd.value = parent.fraMeisai.document.frmMeisai.input5.value;
'		}else{
'			parent.fraMeisai.document.frmMeisai.makerCd.value = parent.fraMeisai.document.frmMeisai.input2.value;
'			parent.fraMeisai.document.frmMeisai.makerPrvCd.value = parent.fraMeisai.document.frmMeisai.input3.value;
'			parent.fraMeisai.document.frmMeisai.cmGoodsCd.value = parent.fraMeisai.document.frmMeisai.input4.value;
'			parent.fraMeisai.document.frmMeisai.wkMakerCd.value = parent.fraMeisai.document.frmMeisai.input2.value;
'			parent.fraMeisai.document.frmMeisai.wkMakerPrvCd.value = parent.fraMeisai.document.frmMeisai.input3.value;
'			parent.fraMeisai.document.frmMeisai.wkCmGoodsCd.value = parent.fraMeisai.document.frmMeisai.input4.value;
'		}
%>
	}
	
	frmList.hidBeforeSelectID.value=frmList.master.value;
}
//-->
</script>
<script language="JavaScript1.2" fptype="dynamicanimation" src="../../../food/common/animate.js">
</script>
<%

	Dim agstrTitle()		'画面表示ﾃﾞｰﾀ取得用
	Dim agMenuId
	Dim agSelectKbn
	Dim agSelected(3)
	Dim agSelectId
	Dim agKanrenUserID
	
	if Request("hidSelectID") = "" then
		agSelectId = 0
	else
		agSelectId = Request("hidSelectID")
	end if
	
	'仕入先ﾛｸﾞｲﾝ時
	asGetKanrenUserId()
 	
	call Main()
	
sub Main()

Dim xIdx
Dim xChkName(6)

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	for xIdx=0 to 3
		agSelected(xIdx) = ""
	next

	if Request("selectID")="" or Request("selectID")="0" then
		agSelected(0) = "selected"
	elseif Request("selectID")="1" then
		agSelected(1) = "selected"
	elseif Request("selectID")="2" then
		agSelected(2) = "selected"
	elseif Request("selectID")="3" then
		agSelected(3) = "selected"
	end if
	
	'ﾁｪｸﾎﾞｯｸｽ表示名
	xChkName(0) = "業務用商品（基本）"
	xChkName(1) = "業務用商品（品質）"
	xChkName(2) = "家庭用商品（基本）"
	xChkName(3) = "家庭用商品（品質）"
	xChkName(4) = "酒類（基本）"
	xChkName(5) = "必須項目"
	xChkName(6) = "カテゴリーなし"	
%>
<body>
<br>
<form name="frmList" action="list.asp" method="post" target="fraList">
	<!-- ﾒｰｶｰﾛｸﾞｲﾝの場合 -->
	<% if (cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"") and Request("hyojiFlg") <> "0" then %>
	<table align="center" >
	<tr>
		<td width="200px">
		<input type="button" style="width:150px;height:22px;background-color:tomato;color:white;font-size:10pt;font-weight:bold;" 
			onclick="if (afInputChk()){asSetKey(<%=Request("hyojiFlg")%>);asSetMastCtgryId(<%=Request("selectID")%>);asExecute();}" value="公開設定" id=button1 name=button1>
		</td>
	</tr>
	</table>
	<br>
	<% end if %>
		
	<!-- ﾏｽﾀ識別区分設定 -->
	<table align="center" >
	<tr>
		<td width="200px">
		<select onchange="asSetData(this[this.selectedIndex].value, '<%=Request("hyojiFlg")%>');" size="1" name="master">
			<option value="0" <%=agSelected(0)%>>商品情報登録</option>
			<option value="1" <%=agSelected(1)%>>ITF情報登録</option>
			<option value="2" <%=agSelected(2)%>>内訳情報登録</option>
			<option value="3" <%=agSelected(3)%>>画像･添付ファイル情報登録</option>
		<input type="hidden" name="hidSelectID" value="this[this.selectedIndex].value">
		<input type="hidden" name="hidBeforeSelectID" value="<%=Request("hidBeforeSelectID")%>">
		</select>
		</td>
	</tr>
	</table>
	
	<!-- ﾁｪｯｸﾎﾞｯｸｽ設定 -->
	<table class="tblList" align="center" width="90%">
	<tr>
		<td colspan="2" width="100%">
		<input type="checkbox" name="list_chk_all" value="0" onclick="afAllSelectChk();">&nbsp;全選択</td>
	</tr>
	<%
	dim xSentaku
	dim xChked
	dim xChkValue
	for xIdx=0 to ubound(xChkName,1)
		xSentaku = Split(Request("hidSentaku"),",")
		if Trim(xSentaku(xIdx))=1 then
			xChked = "checked"
		else
			xChked = ""
		end if
	%>
	<tr>
		<td width="10%"></td>
		<td width="90%"><input type="checkbox" name="list_chk<%=xIdx+1%>" 
			onclick="if (this.checked){frmList.hidSentaku[<%=xIdx%>].value='1'}else{frmList.hidSentaku[<%=xIdx%>].value='0'}" <%=xChked%>>
		&nbsp;<%=xChkName(xIdx)%></td>
	</tr>
	<%
	if xChked = "checked" then
		xChkValue = 1
	else
		xChkValue = 0
	end if
	%>
	<INPUT type="hidden" name="hidSentaku" value="<%=xChkValue%>">
	<%
	next
	%>	
	</table>
	<input type="hidden" name="hidRecCnt" value="<%=xIdx%>">

	<!-- ｶﾃｺﾞﾘｰﾘｽﾄ作成 -->
	<table width="90%" align="center" >
	<tr>
		<td>
		<%
		if (afGetCatgoryTitle()) then
		%>
		<table width="90%" align=center>
		<%
		'カテゴリーリスト作成
		For xIdx=0 to ubound(agstrTitle,2)
		%>
		<tr>
			<td width="90%" valign="top" align="center" height="35px">
			<%		
			Call asMakeCtgry(agstrTitle(2,xIdx), agstrTitle(1,xIdx)) 
			%>
			</td></tr>
		<%
		next
		%>
		</table>
		<%	
		end if
		%>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidHyojiFlg">
	<input type="hidden" name="hyojiFlg" value="<%=Request("hyojiFlg")%>">
	<input type="hidden" name="selectID" value="<%=Request("selectID")%>">
</form>

	<!--カテゴリー-->
	<form action="meisai.asp" method="POST" name="frmMeisai" onsubmit="return false" target="fraMeisai">
		<input type="hidden" name="hidCtgryId">
		<INPUT type="hidden" name="hidSentaku" value="0">
	</form>

</body>
</html>

<%
end sub
%>

<% 
function afGetCatgoryTitle()
'************************************************************************
'*  関数名　　: afGetCatgoryTitle() 
'*  版数　　　: 001
'*  機能概要　: FDBﾏｽﾀｶﾃｺﾞﾘｰﾃﾞｰﾀの取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*          　: 2009/04/09 Rev 9.4.9 メーカー対応  by 土井
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xTempAry()	'Temp

	afGetCatgoryTitle = false	'戻値初期化
	
	xSql = "SELECT ﾏｽﾀ識別CD, ｶﾃｺﾞﾘｰCD, ｶﾃｺﾞﾘｰ名称 "
	xSql = xSql & "FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & cint(Request("selectID")) & " "
	xSql = xSql & "ORDER BY ｶﾃｺﾞﾘｰCD"
	
	xResult = cfMkArraySearchData(xSql,xTemp,agstrTitle,true)
	select case xResult
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "afGetCatgoryTitle(list.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function	
	case SQL_DATA_NONE 'データ無し
		exit function	
	case SQL_SUCCESS  '成功
	end select
	
	afGetCatgoryTitle = True	'戻値設定
	
end function
%>

<%
Sub asMakeCtgry(ByVal apstrTitle,ByVal apstrCtgryCd)
'************************************************************************
'*  関数名　　: asMakeCtgry() 
'*  版数　　　: 001
'*  機能概要　: カテゴリー項目ボタンを表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
	Dim xOnClk
	dim xButton
	
	xOnClk = "asCtgryBtnClk(" & apstrCtgryCd & ", " & SESSION("HyojiFlg") & ");"
	xButton="btnCtgry" & apstrCtgryCd
%>
	<a onMouseOver="window.status='<%=apstrTitle%>';return true">
		<input type="button" style="width:200px;height:25px;background-color:tomato;color:white;font-size:10pt;font-weight:bold;" 
			onclick="if (afInputChk('<%=Request("hyojiFlg")%>')){asSetKey(<%=Request("hyojiFlg")%>);asSetMastCtgryId(<%=Request("selectID")%>);asCtgryBtnClk(<%=apstrCtgryCd%>, '<%=Request("hyojiFlg")%>')}" value="<%=apstrTitle%>" id="<%=xButton%>">
	</a>
<%
End Sub
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "表示できるメニューが<br>ありません<br>(管理者に<br>問い合わせて<br>ください)"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に<br>問い合わせて<br>ください)"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<body>
<br><br>
<form target="fraMeisai">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="200px">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center></td></tr>
	</table>
</form>
</body>
	
</html>
<% 

End sub
%>
<%
function asGetKanrenUserId()
'************************************************************************
'*  関数名　　: asGetKanrenUserId() 
'*  版数　　　: 001
'*  機能概要　: 関連ﾕｰｻﾞID情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04  新規作成  by 橋本
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()

	asGetKanrenUserId = false

	xSql = "SELECT M_ﾕｰｻﾞ関連付け.関連ﾕｰｻﾞID"
	xSql = xSql & " FROM M_ﾕｰｻﾞ関連付け"
	xSql = xSql & " INNER JOIN M_ﾒｰｶｰ ON M_ﾕｰｻﾞ関連付け.関連企業CD=M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
	xSql = xSql & " WHERE M_ﾕｰｻﾞ関連付け.ﾕｰｻﾞID = '" & SESSION("LogonID") & "'"
	xSql = xSql & " AND M_ﾕｰｻﾞ関連付け.企業CD = " & SESSION("wk_ComCd")

	select case cfMkArraySearchData(xSql,xTemp,xData,true)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetMakerCode(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		asGetKanrenUserId = true
		exit function
	case SQL_SUCCESS
		agKanrenUserID = xData(0,0)
	end select
		
	asGetKanrenUserId = true

end function
%>
