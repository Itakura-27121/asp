<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 販促チラシの検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'*  更新履歴　	  : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<% call csFuncIsBlank%>
//検索内容のチェック
function afChkSearch()
{	
	//全角から半角へ変更
	<% csToHankaku "document.frmSearch.txtYear_S" %>
	//数値チェック
	<% csIsNumeric "document.frmSearch.txtYear_S" %>
	//マイナス値チェック
	if (ChkMinus(frmSearch.txtFrom)==false){return false;}
	if (ChkMinus(frmSearch.txtTo)==false){return false;}
	if (ChkMinus(frmSearch.txtYear_S)==false){return false;}
	
	//ブランクチェック
	if (frmSearch.txtYear_S.value!="" || frmSearch.selMonth_S.value!="" || frmSearch.selDay_S.value!=""){
		if (csFuncIsBlank(frmSearch.txtYear_S,'開始日付')==false){
			frmSearch.txtYear_S.focus();
			return false;
		}
		if (csFuncIsBlank(frmSearch.selMonth_S,'開始日付')==false){
			frmSearch.selMonth_S.focus();
			return false;
		}
		if (csFuncIsBlank(frmSearch.selDay_S,'開始日付')==false){
			frmSearch.selDay_S.focus();
			return false;
		}
		//文字数チェック
		if (frmSearch.txtYear_S.value.length!=4){
			alert("開始年数が適切ではありません");
			frmSearch.txtYear_S.focus();	
			return false;
		}
		//日付チェック
		<% csChkDate "frmSearch.txtYear_S","frmSearch.selMonth_S","frmSearch.selDay_S" %>
	}

	return true;
}
//マイナス値チェック
function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}

//ｷｬﾝﾍﾟｰﾝ設定DISABLED
function afKyanpenDis(xFlg,xCount)
{
	var xIdx;
	for(xIdx=0;xIdx<xCount;xIdx++){
		if(xFlg==1){
			frmSearch.rdoSettei[xIdx].disabled=true;
		}else{
			frmSearch.rdoSettei[xIdx].disabled=false;
		}
	}
}

//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmSearch.selHyoujiKensuList.value=jchkNo;	
	
	for (xjIdx=0;xjIdx<frmSearch.selHyoujiKensuList.length;xjIdx++){
		if (frmSearch.selHyoujiKensuList[xjIdx].value==frmSearch.selHyoujiKensuList.value){
			frmSearch.selHyoujiKensuList[xjIdx].selected=true
			break;
		}
	}
}
//-->
</script>

<%

call csGetCookie
call csSetCookie

	Dim agstrGetGyotaiData()			'検索結果データ
	Dim aglngRcdNum						'レコードナンバー
	Dim aglngTotalGyotaiData			'検索データ総数
	Dim agstrGetTenpoData()				'検索結果データ
	Dim aglngTotalTenpoData				'検索データ総数
	Dim aglngTotalMiSetteiGyotai		'業態未設定ﾃﾞｰﾀ数
	Dim agstrMiSetteiGyotai()			'業態未設定ﾃﾞｰﾀ
	Dim aglngTotalMiSetteiTenpo			'店舗未設定ﾃﾞｰﾀ数
	Dim agstrMiSetteiTenpo()			'店舗未設定ﾃﾞｰﾀ
	Dim agstrMenuGrpCnt					'ﾒﾆｭｰｸﾞﾙｰﾌﾟ検索ﾃﾞｰﾀ総数
	Dim agstrMenuGrpTbl()				'ﾒﾆｭｰｸﾞﾙｰﾌﾟ検索ﾃﾞｰﾀ
	Dim agstrAllMenuGrp					'ﾒﾆｭｰｸﾞﾙｰﾌﾟ(All)
	Dim agResultMenuGrpFlg				'ﾒﾆｭｰｸﾞﾙｰﾌﾟ検索結果
	Dim agstrMenuBmnCnt					'ﾒﾆｭｰ部門検索総数
	Dim agstrMenuBmnTbl()				'ﾒﾆｭｰ部門検索ﾃﾞｰﾀ
	Dim apstrMBmnResult					'ﾒﾆｭｰ部門検索ﾃﾞｰﾀ結果
	Dim agstrAllMenuBmn					'ﾒﾆｭｰ部門(All)
	Dim aglngKigyoCd					'ログイン企業	
	Dim aglngCnt						'カウンタ
	Dim agstrKensakuNm					'検索条件名称
	Dim agintHyoujiKensu				'表示件数
	Dim agstrDateTime					'ﾜｰｸ用時間
	Dim xIdx
	Dim agstrKensakuFromDate			'日付指定開始日
	Dim agstrKensakuToDate				'日付指定終了日
	Dim agintSetteiTaisyo				'設定対象(0:業態,1:店舗,2:全店,3:ﾁﾗｼ毎)
	Dim agintHyojiGamenKbn				'検索部表示画面ﾌﾗｸﾞ(0:業態or店舗選択画面,1:業態or店舗確定画面)
	Dim agintSeniPhase					'0:ｷｬﾝﾍﾟｰﾝ商品設定, 1:販促ﾁﾗｼより遷移・新規, 2:販促ﾁﾗｼより遷移・更新
	                                    '3:販促ﾁﾗｼより遷移・新規２回目以降, 4:販促ﾁﾗｼより遷移・更新２回目以降
	Dim agintError
	Dim agSelTaisyoCd					'販促ﾁﾗｼより遷移で選択数を調べるためのCD
	Dim agstrSessionID					'ｾｯｼｮﾝID
	Dim agstrBunrui                     '分類
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
		
	aglngKigyoCd=Session("WK_ComCD")
	agstrSessionID = session.SessionID							'ｾｯｼｮﾝID
	
	agintSeniPhase = request("hidSeniPhase")
	agSelTaisyoCd=split(request("hidTaisyoCd"),",")
	
	if Request("hidBunrui") = "" then 'ﾁﾗｼからの遷移時
		agstrBunrui = "99"
	else
		agstrBunrui = Request("hidBunrui")
	end if

	agstrDateTime = request("hidDateTime")
	
	'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if

	''画面遷移設定
	select case cint(request("hidSetteiTaisyo"))
	case 0 '業態ﾁﾗｼ or 全店ﾁﾗｼ(業態選択)
		agintHyojiGamenKbn=1	'(業態or店舗確定画面)
	case 1 '店舗ﾁﾗｼ or 全店ﾁﾗｼ(店舗選択)
		agintHyojiGamenKbn=1	'(業態or店舗確定画面)
	case 2 '全店ﾁﾗｼ
		agintHyojiGamenKbn=0	'(業態or店舗選択画面)
	end select	

	'kensaku.asp 日付部より遷移で全店or業態より遷移(業態・店舗選択画面)
	if agintHyojiGamenKbn=0 then	
		if not(afGetTaisyoData()) then
			exit sub
		end if
	end if
	
	if not(afGetMenuGrp()) then
		exit sub
	end if

	if not(afGetMenuBmn()) then
		exit sub
	end if


	call asEdithtml	

	'kensaku.asp 日付部より遷移で全店or業態より遷移(業態・店舗選択画面)
	if agintHyojiGamenKbn=0 then		
		call asEditInnerHtml
	end if
		
	call cfCloseDatabase
	
end sub
%>
<%
function afGetTaisyoData()
'************************************************************************
'*  関数名	     : function afGetTaisyoData() 
'*  版数	     : 001
'*  機能概要	 : 検索データ取得
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'*  更新履歴　   : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
Dim xStr	
Dim DataNoneFlg
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo
Dim apstrSysDate
Dim apstrBaseDate           '閉店非表示基点日
	
	afGetTaisyoData=false
	DataNoneFlg=0
	
	'システム日付取得
	apstrSysDate=cfSetDatetime

	'◆◆◆月度情報取得◆◆◆◆◆◆◆◆◆
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"asGetMeisai(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
		agintError = 99
		call asErrorHTML()
		exit function
	end select

	call csGetGetudo(apstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),apstrBaseDate,xTempDay) '月度開始日取得
	

	select case cint(agintSeniPhase)
		case 0	'1:ｷｬﾝﾍﾟｰﾝ設定より遷移
	
			'業態未設定
			xStr = "select M_業態.業態CD,業態名称 "
			xStr = xStr & "  from (select 企業CD,業態CD,業態名称 from M_業態 where 企業CD=" & aglngKigyoCd
			if cint(request("hidSetteiTaisyo"))=0 then
				xStr = xStr & " and 業態CD in (" & request("hidTaisyoCd") & ")"
			end if
			xStr = xStr & " )M_業態 "
			xStr = xStr & " order by M_業態.業態CD"
		
			select case  cfMkArraySearchData(xStr,aglngTotalMiSetteiGyotai,agstrMiSetteiGyotai,false)
				case SQL_NG
					call csOutputLogTxt(Err.Number,"asGetMeisai(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
					agintError = 99
					call asErrorHTML()
					exit function
				case SQL_DATA_DEL
					agintError = 4
					call asErrorHTML()
					exit function
				case SQL_SUCCESS
					DataNoneFlg=1
			end select
	
			'店舗未設定
			xStr = "select 業態CD,M_店舗.店舗CD,店舗名称 "
			xStr = xStr & " from (select M_店舗.企業CD,M_店舗.店舗CD,店舗名称,業態CD from M_店舗 "
			xStr = xStr & " left join M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xStr = xStr & " left join M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
			xStr = xStr & " where M_店舗.企業CD=" & aglngKigyoCd & " and 店舗区分=0 "
			xStr = xStr & " and (case when M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xStr = xStr & " then CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xStr = xStr & " else '9999/99/99' END)>='" & apstrBaseDate & "'"
			
			if cint(request("hidSetteiTaisyo"))=0 then
				xStr = xStr & " and 業態CD in (" & request("hidTaisyoCd") & ")"
			end if
			xStr = xStr & " )M_店舗 "
			xStr = xStr & " order by M_店舗.店舗CD"
	
			select case  cfMkArraySearchData(xStr,aglngTotalMiSetteiTenpo,agstrMiSetteiTenpo,false)

				case SQL_NG
					call csOutputLogTxt(Err.Number,"asGetMeisai(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
					agintError = 99
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_DATA_DEL
					agintError = 4
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_SUCCESS
					DataNoneFlg=1
			end select	
	
		case else	'販促ﾁﾗｼより遷移
   			'全店
			'(業態)
			xStr = "select M_業態.業態CD,業態名称 "
			xStr = xStr & "  from (select 企業CD,業態CD,業態名称 from M_業態 where 企業CD=" & aglngKigyoCd
			xStr = xStr & " )M_業態 "
			xStr = xStr & " order by M_業態.業態CD"
		
			select case  cfMkArraySearchData(xStr,aglngTotalMiSetteiGyotai,agstrMiSetteiGyotai,false)
				case SQL_NG
					call csOutputLogTxt(Err.Number,"asGetMeisai(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
					agintError = 99
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_DATA_DEL
					agintError = 4
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_SUCCESS
					DataNoneFlg=1
			end select
						
			'(店舗)
			xStr = "select 業態CD,M_店舗.店舗CD,店舗名称 "
			xStr = xStr & " from (select M_店舗.企業CD,M_店舗.店舗CD,店舗名称,業態CD from M_店舗 "
			xStr = xStr & " left join M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xStr = xStr & " left join M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
			xStr = xStr & " where M_店舗.企業CD=" & aglngKigyoCd & " and 店舗区分=0 "
			xStr = xStr & " and (case when M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xStr = xStr & " then CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xStr = xStr & " else '9999/99/99' END)>='" & apstrBaseDate & "'"
			xStr = xStr & " )M_店舗 "
			xStr = xStr & " order by M_店舗.店舗CD"
	
			select case  cfMkArraySearchData(xStr,aglngTotalMiSetteiTenpo,agstrMiSetteiTenpo,false)

				case SQL_NG
					call csOutputLogTxt(Err.Number,"asGetMeisai(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
					agintError = 99
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_DATA_DEL
					agintError = 4
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_SUCCESS
					DataNoneFlg=1
			end select

	end select
	
	if 	DataNoneFlg=0 then
		agintError = 7
		call asErrorHTML()
		call cfCloseDatabase
		exit function
	end if	

	afGetTaisyoData=true
	
end function
%>
<%
function afGetMenuGrp()
'************************************************************************
'*  関数名	     : function afGetMenuGrp() 
'*  版数	     : 001
'*  機能概要	 : 検索データ取得
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
'HTML作成
Dim xStr	'ﾎﾞﾀﾝ制御用
	
	afGetMenuGrp = false
		
	select case request("hidSetteiTaisyo")

		case 0	'業態

			xStr = "select  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD " 
			xStr = xStr & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 +  '(' + convert(varchar,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD) + ')' "
			xStr = xStr & " from M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ " 
			xStr = xStr & " where 企業CD = " & aglngKigyoCd
			xStr = xStr & " and 業態CD in (" & request("hidTaisyoCd") & ")"
			xStr = xStr & " group by  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,業態CD "
			xStr = xStr & " order by  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "

			agResultMenuGrpFlg = cfMkArraySearchData(xStr,agstrMenuGrpCnt,agstrMenuGrpTbl,false)
			select case agResultMenuGrpFlg
				case SQL_NG
				'ｴﾗｰ			
					call csOutputLogTxt(err.number, "afGetMenuGrp(popkensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff00")
					agintError = 99
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_DATA_NONE
				'検索ﾃﾞｰﾀ無し
					agintError = 5
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_SUCCESS
	
			end select
	
		case 1	'店舗
	
			xStr = "select ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 + '(' + convert(varchar,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD) + ')'  " 
			xStr = xStr & " from M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ  "
			xStr = xStr & " left join (select 企業CD,店舗CD,業態CD from M_店舗 where 企業CD= " & aglngKigyoCd & " and 店舗区分=0 and 店舗CD in (" & request("hidTaisyoCd") & "))M_店舗 "
			xStr = xStr & "	on M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD=M_店舗.企業CD  " 
			xStr = xStr & "	and M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD=M_店舗.業態CD "
			xStr = xStr & "	where M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = " & aglngKigyoCd
			xStr = xStr & "	and 店舗CD in (" & request("hidTaisyoCd") & ")"
			xStr = xStr & "	group by  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
			xStr = xStr & " order by  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "

			agResultMenuGrpFlg = cfMkArraySearchData(xStr,agstrMenuGrpCnt,agstrMenuGrpTbl,false)
			select case agResultMenuGrpFlg
				case SQL_NG
				'ｴﾗｰ			
					call csOutputLogTxt(err.number, "afGetMenuGrp(popkensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff00")
					agintError = 99
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_DATA_NONE
				'検索ﾃﾞｰﾀ無し
					agintError = 5
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_SUCCESS
	
			end select
	
		case 2
		
			xStr = "select  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, " 
			xStr = xStr & " ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 +  '(' + convert(varchar,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD) + ')' "
			xStr = xStr & " from M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ " 
			xStr = xStr & " where 企業CD = " & aglngKigyoCd
			xStr = xStr & " group by  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,業態CD "
			xStr = xStr & " order by  ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "

			agResultMenuGrpFlg = cfMkArraySearchData(xStr,agstrMenuGrpCnt,agstrMenuGrpTbl,false)
			select case agResultMenuGrpFlg
				case SQL_NG
				'ｴﾗｰ			
					call csOutputLogTxt(err.number, "afGetMenuGrp(popkensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff00")
					agintError = 99
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_DATA_NONE
				'検索ﾃﾞｰﾀ無し
					agintError = 5
					call asErrorHTML()
					call cfCloseDatabase
					exit function
				case SQL_SUCCESS
			end select
	end select
	
	for xIdx=0 to agstrMenuGrpCnt-1
		if xIdx>0 then
			agstrAllMenuGrp="," & agstrMenuGrpTbl(0,xIdx)
		else
			agstrAllMenuGrp=agstrMenuGrpTbl(0,xIdx)
		end if
	next

	
	afGetMenuGrp = true
	
end function
%>
<%
function afGetMenuBmn()
'************************************************************************
'*  関数名	     : function afGetMenuBmn() 
'*  版数	     : 001
'*  機能概要	 : 検索データ取得
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
'HTML作成
Dim xStr	'ﾎﾞﾀﾝ制御用
	
	afGetMenuBmn = false

	xstr = "select M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD " 
	xstr = xstr & " ,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD "
	xstr = xstr & " ,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 + '(' + convert(varchar,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD) + ')' as ﾒﾆｭｰ部門名称 "
	xstr = xstr & "  from VM_ﾒﾆｭｰ構成 "
	xstr = xstr & "  left join M_ﾒﾆｭｰ部門 "
	xstr = xstr & "  on M_ﾒﾆｭｰ部門.企業CD=VM_ﾒﾆｭｰ構成.企業CD "
	xstr = xstr & "  and M_ﾒﾆｭｰ部門.業態CD=VM_ﾒﾆｭｰ構成.業態CD "
	xstr = xstr & "  and M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD=VM_ﾒﾆｭｰ構成.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
	xstr = xstr & "  and M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD=VM_ﾒﾆｭｰ構成.ﾒﾆｭｰ部門CD "
	if cint(request("hidSetteiTaisyo"))=1 then
		xStr = xStr & " left join M_店舗 "
		xStr = xStr & " on M_ﾒﾆｭｰ部門.企業CD=M_店舗.企業CD "
		xStr = xStr & " and M_ﾒﾆｭｰ部門.業態CD=M_店舗.業態CD "
	end if
	xstr = xstr & "  where M_ﾒﾆｭｰ部門.企業CD= " & aglngKigyoCd
	select case request("hidSetteiTaisyo")
		case 0 '業態
			xStr = xStr & " and M_ﾒﾆｭｰ部門.業態CD in (" & request("hidTaisyoCd") & ")"
		case 1 '店舗
			xStr = xStr & " and 店舗CD in (" & request("hidTaisyoCd") & ")"
	end select
	xstr = xstr & "  group by M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD  ,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD  ,M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"

	apstrMBmnResult = cfMkArraySearchData(xstr,agstrMenuBmnCnt,agstrMenuBmnTbl,false)
	select case apstrMBmnResult
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetMenuBmn(kensaku.asp):" & err.Description & "【SQL】" & xstr, "Error","gar631")
		agintError = 99
		call asErrorHTML()
		call cfCloseDatabase
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 6
		call asErrorHTML()
		call cfCloseDatabase
		exit function
	case SQL_SUCCESS
		
		for xIdx=0 to agstrMenuBmnCnt-1
			if xIdx>0 then
				agstrAllMenuBmn=agstrAllMenuBmn & "," & agstrMenuBmnTbl(1,xIdx)
			else
				agstrAllMenuBmn=agstrAllMenuBmn & agstrMenuBmnTbl(1,xIdx)
			end if
		next
	end select

	afGetMenuBmn = true
	
end function
%>
<%
Sub asEdithtml()
'************************************************************************
'*  関数名	     : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'*  更新履歴　	 : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
Dim apstrBunrui

'HTML作成

	cgstrSecondValueNm	= "valBmn"						
	cgstrSecondTextNm = "txtBmn"					
	cgstrSecondCountNm	= "cntBmn"				
	call	csMoveArray(agstrMenuGrpTbl,cgintFirst)
	call	csMoveArray(agstrMenuBmnTbl,cgintSecond)
	call	csMakeSecondArray(apstrMBmnResult,agstrMenuGrpCnt,0,0,1,2)
	call	csChgSecondListValue

	'分類の設定
	apstrBunrui = ""
	select case CStr(agstrBunrui)
	case "1"
		apstrBunrui = "キャンペーン"
	case "2"
		apstrBunrui = "引換"
	case "3"
		apstrBunrui = "契約"
	end select 
	
	'kensaku.asp 日付部より遷移で全店or業態より遷移(業態・店舗選択画面)
	if agintHyojiGamenKbn=0 then	
		%>
		<body onload="afTaisyoDataSet(1);asSetKensu();">
		<center>
			<form action="popmeisai.asp" method="post" name="frmSearch" target="fraMeisai">
			<table WIDTH="440px" height="25px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<colgroup width="88px"></colgroup>
				<colgroup width="108px" ></colgroup> 
				<colgroup width="80px"></colgroup>
				<colgroup width="88px"></colgroup>
				<colgroup width="70px"></colgroup>
				<tr>
					<td NOWRAP height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">表示件数</font></td>
					<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
						<%	
						for aglngCnt=5 to 25 step 5
							if aglngCnt=cint(agintHyoujiKensu) then	%>
							<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
							<%else%>
							<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
							<%end if
						next
						%>
						</select>件</td>
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="button" align="right" value="入力リセット" style="HEIGHT: 20px; WIDTH: 80px" id="reset1" name="reset1" 
						onclick="frmSearch.reset();afTaisyoDataSet(1);asSetKensu();csChgSecondListValue(frmSearch.selMenuBmnList,0,null,true,true,valBmn,txtBmn,cntBmn);afKyanpenDis(0,3);"></td>
					</td>
					</tr>
				<tr>
					<td NOWRAP height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">チラシ識別番号</font></td>
					<td colspan="4" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="hidden" name="hidTirasiCd" value="<%=request("hidTirasiCd")%>">
						<% if request("hidTirasiCd")<>"" then	%>
							&nbsp<%=request("hidTirasiCd")%>
						<% else	%>
							&nbsp****
						<% end if	%>
					</td>
				</tr>
				<tr>
					<td NOWRAP height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ｷｬﾝﾍﾟｰﾝ期間</font></td>
					<td colspan="4" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						&nbsp<%=request("hidKikan")%>
					</td>
				</tr>
				<tr>
					<td NOWRAP height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">チラシ名称</font>
					</td>
					<td colspan="4" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						&nbsp<%=request("hidTirasiNm")%>
					</td>
				</tr>
				<% if CStr(agstrBunrui) = "99" then%>
				<tr>
					<td NOWRAP WIDTH="90px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">分類</font>
					</td>
					<td colspan=4 bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoBunrui" value="1" checked onclick="afKyanpenDis(0,3);">ｷｬﾝﾍﾟｰﾝ
						<input type="radio" name="rdoBunrui" value="2" onclick="afKyanpenDis(0,3);">引換
						<input type="radio" name="rdoBunrui" value="3" onclick="afKyanpenDis(0,3);">契約
						<% 	'ﾁﾗｼから遷移時は分類:"全て"は選択できない
						if CInt(agintSeniPhase) = 0 then %>
						<input type="radio" name="rdoBunrui" value="99" onclick="afKyanpenDis(1,3);">全て
						<%else%>
						<input type="hidden" name="rdoBunrui">
						<%end if%>
					</td>
				</tr>
				<% else %>
				<tr>
					<td NOWRAP WIDTH="90px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">分類</font>
					</td>
					<td colspan=2 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						&nbsp<%=apstrBunrui%>
					</td>
				</tr>
				<% end if %>
				<tr>
					<td NOWRAP height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">設定対象</font>
					</td>
					<td colspan="4" width="125px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoSetteiTaisyo" value="0" onclick="hidSetteiKbn.value=this.value;afTaisyoDataSet(0)">業態&nbsp;
						<input type="radio" name="rdoSetteiTaisyo" value="1" onclick="hidSetteiKbn.value=this.value;afTaisyoDataSet(1)" checked>店舗
						<input type="hidden" name="hidSetteiKbn" value="1">
					</td>
				</tr>
				</table>
				<div id="idTaisyoData" ></div>
				<table WIDTH="440px" height="25px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<colgroup width="50px"></colgroup>
				<colgroup width="108px" ></colgroup> 
				<colgroup width="80px"></colgroup>
				<colgroup width="88px"></colgroup>
				<colgroup width="70px"></colgroup>
				<tr>
					<td NOWRAP height="25px" bgcolor=<% = MASTER_TABLE_TITLE %>>
						<font color="white"> ﾒﾆｭｰｸﾞﾙｰﾌﾟ</font>
					</td>
					<td colspan="4" bgcolor=<% = MASTER_TABLE_FIELD %>>
						<select name="selMenuGrpList"  size="1" style="HEIGHT: 20px; WIDTH: 100%;" 
							onchange="csChgSecondListValue(frmSearch.selMenuBmnList,this.selectedIndex,null,true,true,valBmn,txtBmn,cntBmn);">
							<%call csMakeList(agstrMenuGrpTbl,0,1,null,true,clng(agstrMenuGrpCnt))%>

						</select>
					</td>
				</tr>
				<tr height=22px>
					<td NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %>>
						<font color="white"> ﾒﾆｭｰ部門</font>
					</td>
					<td colspan="4" bgcolor=<% = MASTER_TABLE_FIELD %>>
						<select name="selMenuBmnList" size=3 style="WIDTH:100%; HEIGHT:50px;" multiple>
							<option selected value="NOSELECT">選択なし</option>
						</select>
					</td>
				</tr>
				<tr>
					<td NOWRAP height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ｷｬﾝﾍﾟｰﾝ設定</font>
					</td>
					<td colspan="4" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoSettei" value="0" checked>全て&nbsp;
						<input type="radio" name="rdoSettei" value="1" >設定済
						<input type="radio" name="rdoSettei" value="2" >未設定
					</td>
				</tr>
				<tr>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ﾒﾆｭｰCD</font>
					</td>
					<td colspan="4" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtMenuCdFrom" maxlength="8" style="text-align:right; HEIGHT: 22px; WIDTH: 80px">
						～
						<input type="text" name="txtMenuCdTo" maxlength="8" style="text-align:right; HEIGHT: 22px; WIDTH: 80px">
					</td>
				</tr>
				<tr>
					<td NOWRAP  bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ﾒﾆｭｰ名称</font>
					</td>
					<td colspan="4" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					＊<input type="text" name="txtMenuNm" style="HEIGHT: 22px; WIDTH: 200px" maxlength="50">＊
					</td>
				</tr>
		<%
		
	else
		%>
		<body onload="asSetKensu();">
		<center>
			<form action="popmeisai.asp" method="post" name="frmSearch" target="fraMeisai">
			<table WIDTH="440px" height="25px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td NOWRAP WIDTH="90px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">表示件数</font></td>
					<td width="250px" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
						<%	
						for aglngCnt=5 to 25 step 5
							if aglngCnt=cint(agintHyoujiKensu) then	%>
							<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
							<%else%>
							<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
							<%end if
						next
						%>
						</select>件</td>
					<td  bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="button" align="right" value="入力リセット" style="HEIGHT: 20px; WIDTH: 80px" id="reset1" name="reset1"
						onclick="frmSearch.reset();asSetKensu();csChgSecondListValue(frmSearch.selMenuBmnList,0,null,true,true,valBmn,txtBmn,cntBmn);afKyanpenDis(0,3);"></td>
					</td>
							</tr>
				<tr>
					<td NOWRAP WIDTH="90px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">チラシ識別番号</font></td>
					<td colspan=2 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="hidden" name="hidTirasiCd" value="<%=request("hidTirasiCd")%>">
						&nbsp<%=request("hidTirasiCd")%>
					</td>
				</tr>
				<tr>
					<td NOWRAP WIDTH="90px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ｷｬﾝﾍﾟｰﾝ期間</font></td>
					<td colspan=2 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						&nbsp<%=request("hidKikan")%>
					</td>
				</tr>
				<tr>
					<td NOWRAP WIDTH="90px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">チラシ名称</font>
					</td>
					<td colspan=2 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						&nbsp<%=request("hidTirasiNm")%>
					</td>
				</tr>
				<% if CStr(agstrBunrui) = "99" then%>
				<tr>
					<td NOWRAP WIDTH="90px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">分類</font>
					</td>
					<td colspan=4 bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoBunrui" value="1" checked onclick="afKyanpenDis(0,3);">ｷｬﾝﾍﾟｰﾝ
						<input type="radio" name="rdoBunrui" value="2" onclick="afKyanpenDis(0,3);">引換
						<input type="radio" name="rdoBunrui" value="3" onclick="afKyanpenDis(0,3);">契約
						<% 	'ﾁﾗｼから遷移時は分類:"全て"は選択できない
						if CInt(agintSeniPhase) = 0 then %>
						<input type="radio" name="rdoBunrui" value="99" onclick="afKyanpenDis(1,3);">全て
						<%else%>
						<input type="hidden" name="rdoBunrui">
						<%end if%>
					</td>
				</tr>
				<% else %>
				<tr>
					<td NOWRAP WIDTH="90px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">分類</font>
					</td>
					<td colspan=2 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						&nbsp<%=apstrBunrui%>
					</td>
				</tr>
				<% end if %>
			<% if cint(request("hidSetteiTaisyo"))=0 then	'業態	%>
				<tr>
					<td NOWRAP height="25px" WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">設定対象</font>
					</td>
					<td colspan=2 bgcolor="<% = MASTER_TABLE_FIELD %>">
						 &nbsp;業態
					</td>
				</tr>
				<tr>
					<td NOWRAP height="25px" WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">業態名</font>
					</td>
			<% else	'店舗	%>
				<tr>
					<td NOWRAP height="25px" WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">設定対象</font>
					</td>
					<td colspan=2 bgcolor="<% = MASTER_TABLE_FIELD %>">
						&nbsp;店舗
					</td>
				</tr>
				<tr>
					<td NOWRAP height="25px" WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">店舗名</font>
					</td>
			<% end if	%>
					<td colspan=2 bgcolor="<% = MASTER_TABLE_FIELD %>">
						&nbsp<% = request("hidTaisyoNm")%>
					</td>
				</tr>
				<tr height=22px>
					<td width="88px" bgcolor=<% = MASTER_TABLE_TITLE %>>
						<font color="white"> ﾒﾆｭｰｸﾞﾙｰﾌﾟ</font>
					</td>
					<td colspan=2 bgcolor=<% = MASTER_TABLE_FIELD %>>
						<select name="selMenuGrpList"  size="1" style='HEIGHT: 20px; WIDTH: 100%;' 
							onchange="csChgSecondListValue(frmSearch.selMenuBmnList,this.selectedIndex,null,true,false,valBmn,txtBmn,cntBmn);">
							<%call csMakeList(agstrMenuGrpTbl,0,1,null,true,clng(agstrMenuGrpCnt))%>

						
						</select>
					</td>
				</tr>
				<tr height=22px>
					<td width="90px" bgcolor=<% = MASTER_TABLE_TITLE %>>
						<font color="white"> ﾒﾆｭｰ部門</font>
					</td>
					<td colspan=2 bgcolor=<% = MASTER_TABLE_FIELD %>>
						<select name="selMenuBmnList" size=3 style="WIDTH:100%; HEIGHT:50px;" multiple>
							<option selected value="NOSELECT">選択なし</option>
						</select>	
					</td>
				</tr>
				<tr>
					<td NOWRAP WIDTH="90px" height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ｷｬﾝﾍﾟｰﾝ設定</font>
					</td>
					<td colspan=2 bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoSettei" value="0" checked>全て&nbsp;
						<input type="radio" name="rdoSettei" value="1" >設定済
						<input type="radio" name="rdoSettei" value="2" >未設定
					</td>
				</tr>
				<tr>
					<td NOWRAP WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ﾒﾆｭｰCD</font>
					<td colspan=2 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtMenuCdFrom" maxlength="8" style="text-align:right;HEIGHT: 22px; WIDTH: 80px">
						～
						<input type="text" name="txtMenuCdTo" maxlength="8" style="text-align:right;HEIGHT: 22px; WIDTH: 80px">
					</td>
				</tr>
				<tr>
					<td NOWRAP WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ﾒﾆｭｰ名称</font>
					</td>
					<td colspan=2 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					＊<input type="text" name="txtMenuNm" style="HEIGHT: 22px; WIDTH: 200px" maxlength="50">＊
					</td>
				</tr>
<%
	end if
%>
				</table>
				<input type="hidden" name="hidKikan" value="<%=request("hidKikan")%>">
				<input type="hidden" name="hidPushFlg" value="<%=request("hidPushFlg")%>">
				<input type="hidden" name="hidTaisyoCd" value="<%=request("hidTaisyoCd")%>">
				<input type="hidden" name="hidTaisyoNm" value="<%=request("hidTaisyoNm")%>">
				<input type="hidden" name="hidSetteiTaisyo" value="<%=request("hidSetteiTaisyo")%>">
				<input type="hidden" name="hidAllMenuGrp" value="<%=agstrAllMenuGrp%>">
				<input type="hidden" name="hidAllMenuBmn" value="<%=agstrAllMenuBmn%>">
				<input type="hidden" name="hidHyojiGamenKbn" value="<%=agintHyojiGamenKbn%>">
				<input type="hidden" name="hidTirasiNm" value="<%=request("hidTirasiNm")%>" >
				<input type="hidden" name="hidPhase" value="0">				
				<input type="hidden" name="hidSelTaisyoNm" value="<%'=request("hidSelTaisyoNm")%>">
				<input type="hidden" name="hidSeniPhase" value="<%=request("hidSeniPhase")%>">
				<input type="hidden" name="hidTirasiTaisyoKbn" value="<%=request("hidTirasiTaisyoKbn")%>">
				<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
				<input type="hidden" name="hidOldSetteiKbn">
				<input type="hidden" name="hidOldselTaisyo">
				<input type="hidden" name="hidSyukaiFlg" value="<%=request("hidSyukaiFlg")%>">
				<input type="hidden" name="txtKyanpenKakaku">
				<input type="hidden" name="hidMenuCd">
				<input type="hidden" name="hidMenuNm">
				<input type="hidden" name="hidTujoKakaku">
				<input type="hidden" name="hidMeisaiKobetuBasyo">
				<input type="hidden" name="hidBunrui" value="<%=agstrBunrui%>">
				<input type="hidden" name="hidBunruiSentaku" value="<%=agstrBunrui%>">
			</form>

		</center>
		</body>
		</html>
<%
end sub
%>

<%
Sub asEditInnerHtml()
'************************************************************************
'*  関数名      : Sub asEditInnerHtml() 
'*  版数        : 001
'*  機能概要    : innerHTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/11/07 Ver 7.11.7 新規作成 By 田村
'*  更新履歴　  : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
Dim apintIdx
%>

<script Language="JavaScript">
<!--

function afTaisyoDataSet(xjTaisyoKbn)
{
// innerHTML初期表示
var xHTML = ""

		if (xjTaisyoKbn==0)
		{
			xHTML = "<table WIDTH=440px height=25px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<tr><td width=87px bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>業態名</font></td>"
			xHTML=xHTML+ "<td colspan=4 bgcolor='<% = MASTER_TABLE_FIELD %>'>"
			xHTML=xHTML+ "<select name=selTaisyo style='HEIGHT: 22px; WIDTH: 100%;'size=1 >"
			
			<% for xIdx=0 to aglngTotalMiSetteiGyotai -1	%>
				xHTML=xHTML+ "<option value=<%=agstrMiSetteiGyotai(0,xIdx)%>><%=agstrMiSetteiGyotai(1,xIdx)%></option>"
			<% next	%>
			
			xHTML=xHTML+ "</select></td></tr></table>"
			idTaisyoData.innerHTML=xHTML
			frmSearch.hidSetteiKbn.value=xjTaisyoKbn

		}else{
			xHTML = "<table WIDTH=440px height=25px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<tr><td width=87px bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>店舗名</font></td>"
			xHTML=xHTML+ "<td colspan=4 bgcolor='<% = MASTER_TABLE_FIELD %>'>"
			xHTML=xHTML+ "<select name=selTaisyo style='HEIGHT: 22px; WIDTH: 100%;'size=1 >"
			
			<% for xIdx=0 to aglngTotalMiSetteiTenpo -1	%>
				xHTML=xHTML+ "<option value=<%=agstrMiSetteiTenpo(1,xIdx)%>><%=agstrMiSetteiTenpo(2,xIdx)%></option>"
			<% next	%>
			
			xHTML=xHTML+ "</select></td></tr></table>"
			idTaisyoData.innerHTML=xHTML
			frmSearch.hidSetteiKbn.value=xjTaisyoKbn
		}
		

}
-->
</script>
<%
end sub
%>
<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成 by 田村
'************************************************************************

	'HTML作成	
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		top.location.href = "../error.asp?errorCd=<% = agintError %>&Phase=1";
	}
	-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
	</html>
<%	
end sub
%>