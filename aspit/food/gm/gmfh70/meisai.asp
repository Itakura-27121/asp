<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 使用食材マスタの明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'*          　　　: 2011/07/18 Rev 11.7.18 仕入先CDのUpdate処理追加  by 土井
'*                : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


function afUpdateMsg()
{
	if (parent.fraMeisai.afNumChk()==false) {
		return false;
	}

	if (parent.fraMeisai.afChkMemo()==false) {
		return false;
	}

	if (confirm("更新しますか？")==false){	
		return false;
	}else{
		//更新処理中は各ボタンを使用不可とする
		parent.fraCommand.imgKensaku.disabled=true;
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
		if (<%=Session("wk_ComType")%>=='3') {
			parent.fraCommand.imgFukusya.disabled=true;
			parent.fraCommand.imgFukusya.src="../images/fukusya_disable.gif";
		}
		parent.fraCommand.imgKoushin.disabled=true;
		parent.fraCommand.imgKoushin.src="../images/Koushin_disable.gif";
		frmMeisai.button1.disabled=true;
		frmMeisai.btnAllCheck.disabled=true;
		frmMeisai.btnAllUncheck.disabled=true;
		frmMeisai.btnReset.disabled=true;
		frmMeisai.hidPhase.value=99;
	}
	
	frmMeisai.submit();		
	
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.disabled=false;
	parent.fraCommand.imgKoushin.src="../images/Koushin.gif";
	parent.fraCommand.imgFukusya.disabled=false;
	parent.fraCommand.imgFukusya.src="../images/fukusya.gif";
}
function CommandRedrawOK2()
{
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.disabled=false;
	parent.fraCommand.imgKoushin.src="../images/Koushin.gif";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgFukusya.disabled=false;
	parent.fraCommand.imgFukusya.src="../images/fukusya.gif";
	parent.fraCommand.imgKoushin.disabled=true;
	parent.fraCommand.imgKoushin.src="../images/Koushin_disable.gif";
}
function CommandRedrawNone2()
{
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKoushin.disabled=true;
	parent.fraCommand.imgKoushin.src="../images/Koushin_disable.gif";
}
//変更有無設定用
function setChanged() {
	frmMeisai.hidUpFlg.value=1;
//	parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1;
}

//-->
</script>
</head>

<%
'物流センター利用企業CD
Const P_CON_BUTSURYU_KIGYO_CODE      = "92005000"
Const P_CON_BUTSURYU_SHIIRESAKI_CODE = "11101692"
'変数宣言
Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrKensakuNm		'検索条件名称
Dim agintPhase			'フェイズ（0:検索,1:改ページ,2:選択分 3:未選択分 9:全件 99:更新）
Dim agintKensakuHoko	'検索方向
Dim agintDispCnt		'実表示件数
Dim agintFlg			'初期検索ﾌﾗｸﾞ
	
Dim agintHyojiKensu		'表示件数
Dim agintJyouken		'検索条件
Dim aglngButuShireCD	'物流ｾﾝﾀｰCD+仕入先CD
Dim aglngButuCd			'物流ｾﾝﾀｰCD
Dim aglngShireCd		'仕入先CD
Dim aglngKigyoCd		'企業CD
Dim agintDaibunrui		'大分類CD
Dim agintShokuzaiCD_F	'食材CD：開始 → 追加
Dim agintShokuzaiCD_T	'食材CD：終了 → 追加
Dim agintShokuzaiNM		'食材名 → 追加
Dim agstrTaisyoDate		'対象日付
Dim aglngZaikoKanri		'選択在庫管理
Dim aglngKankoku		'選択勧告数
Dim aglngMemo			'選択ﾒﾓ
Dim aglngNyuka			'選択入荷区分
Dim agvalTblKigyoData()	
Dim agvalTblKigyoCnt		
Dim aglntKigyoCsv
Dim xIdx				'一時INDEX

	
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agstrUserId			'ﾕｰｻﾞｰID

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if
	
Sub asMain()
'************************************************************************
'*  関数名　　: asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
	
	
	if cint(Request("Taisyo_Year")) = 0 then
		agstrTaisyoDate = ""
	else
		agstrTaisyoDate = Request("Taisyo_Year") & "/" & right("00" & cstr(request("Taisyo_Month")),2) & "/" & right("00" & cstr(request("Taisyo_Day")),2) 
	end if
	
	agintHyojiKensu		= Request("selKensu")				'表示件数
	aglngButuShireCD	= Request("selButu")				'物流ｾﾝﾀｰコード(左4:物流ｾﾝﾀｰCD、右8:仕入先CD)
'	agintDaibunrui		= Request("selDaibunrui")			'大分類コード	
	agintDaibunrui		= Request("hidDaibunruiCd")			'大分類コード	
	agintShokuzaiCD_F	= trim(Request("txtShokuzaiCD_F"))	'食材CD：開始 		 
	agintShokuzaiCD_T	= trim(Request("txtShokuzaiCD_T"))	'食材CD：終了	 
	agintShokuzaiNM		= trim(Request("txtShokuzaiNM"))	'食材名： 
	aglngZaikoKanri		= Request("rdoZaikoKanri")			'選択在庫管理
	aglngKankoku		= Request("rdoKankoku")				'選択勧告数
	aglngMemo			= Request("rdoMemo")				'選択ﾒﾓ
	aglngNyuka			= Request("rdoNyuka")				'選択入荷区分

	agintKensakuHoko    = Request("hidKensakuHoukou")		'検索方向
	agintPhase		    = Request("hidPhase")				'フェイズ(0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ 5：未選択)
	agintRcdNum		    = cint(Request("hidRcdNumber"))

	agstrUserId         = Session("LogonID")				'ﾕｰｻﾞｰID
	aglngKigyoCd        = Session("Wk_ComCD")				'企業コード
	agstrSessionID	    = Session.SessionID					'セッションID
	agstrSysDate	    = Request("hidSysDate")				'作成日付

	if agstrSysDate = "" then
		agstrSysDate    = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	end if

	if aglngButuShireCD <> "" then
		aglngButuCd  = left(aglngButuShireCD,4)		'物流ｾﾝﾀｰCD
		aglngShireCd = right(aglngButuShireCD,8)	'仕入先CD
	end if

	if Session("wk_ComType") = "2" then '仕入先ログイン 
		call afCreateKigyoCsv
	end if

	
	agintFlg = "0"
	Select case cstr(agintPhase)
	case "0" '初期表示
		if not (afCreateWkData()) then exit sub
		agintFlg = "1"
		agintPhase = "1"
		if not (afGetData()) then exit sub
		exit sub
	case "99","98" '更新
		if not (afWkUpdate()) then exit sub
		if not (afUpdate()) then exit sub
		call asDisplayMsg(100-cint(agintPhase))
		exit sub
	case else 
		if not (afWkUpdate()) then exit sub
	end select
	
	if not (afGetData()) then exit sub
	
end sub
%>

<%
sub afCreateKigyoCsv()
'************************************************************************
'*  関数名　　: afCreateKigyoCsv()
'*  版数　　　: 001
'*  機能概要　: 企業CSVデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xSql	'SQL
	
	if Session("wk_ComType") = "2" then '仕入先ログイン 
		xSql = "SELECT M_物流ｾﾝﾀｰ営業所店舗関連.企業CD "
		xSql = xSql & "  FROM   M_物流ｾﾝﾀｰ営業所店舗関連 "
		xSql = xSql & "  WHERE  M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & Session("wk_ComCD") 
		xSql = xSql & "  GROUP BY M_物流ｾﾝﾀｰ営業所店舗関連.企業CD " 
		select case cfMkArraySearchData(xSql,agvalTblKigyoCnt,agvalTblKigyoData,FALSE)
		case SQL_NG
			call asDisplayMsg(99)
			Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
			exit sub
		end select
		'企業CD CSV作成
		aglntKigyoCsv = ""
		For xIdx = 0 To agvalTblKigyoCnt - 1
			If aglntKigyoCsv <> "" Then
				aglntKigyoCsv = aglntKigyoCsv & ","
			End If
			aglntKigyoCsv = aglntKigyoCsv & "'" & Trim(CStr(agvalTblKigyoData(0,xIdx))) & "'"
		Next
	end if
	
end sub
%>

<%
function afCreateWkData()
'************************************************************************
'*  関数名　　: afCreateWkData
'*  版数　　　: 001
'*  機能概要　: マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Dim xSql	'SQL	

	afCreateWkData = false	'戻値初期化
	
	xSql = " INSERT INTO WM_物流ｾﾝﾀｰ取扱商品 ("
	xSql = xSql & "     SESSIONID,"
	xSql = xSql & "     作成日時,"
	xSql = xSql & "     物流ｾﾝﾀｰCD,"
	xSql = xSql & "     仕入先CD,"
	xSql = xSql & "     業者食材CD,"
	xSql = xSql & "     企業CD,"
	xSql = xSql & "     企業食材CD,"
	xSql = xSql & "     企業食材名称,"
	xSql = xSql & "     規格,"
	xSql = xSql & "     単位,"
	xSql = xSql & "     発注勧告数,"
	xSql = xSql & "     ﾒﾓ,"
	xSql = xSql & "     管理対象区分,"
	xSql = xSql & "     入荷区分)"
	xSql = xSql & " SELECT * FROM ("
	xSql = xSql & " SELECT '" 
	xSql = xSql &       agstrSessionID & "' AS セッション ,'"  
	xSql = xSql &       agstrSysDate   & "' AS 作成日時,  " 
	xSql = xSql & "     M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD AS 物流ｾﾝﾀｰCD,"
	xSql = xSql & "     M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD   AS 仕入先CD,"
	xSql = xSql & "     M_業者企業食材.業者食材CD           AS 業者食材CD,"
	xSql = xSql & "     M_業者企業食材.企業CD               AS 企業CD,"
	xSql = xSql & "     M_業者企業食材.企業食材CD           AS 企業食材CD,"
	xSql = xSql & "     M_企業食材.企業食材名称             AS 企業食材名称,"
	xSql = xSql & "     M_業者企業食材.規格                 AS 規格,"
	xSql = xSql & "     M_単位.単位名称                     AS 単位名称,"
'	xSql = xSql & "     ISNULL(M_物流ｾﾝﾀｰ取扱商品.発注勧告数,0) AS 発注勧告数,"
	xSql = xSql & "     M_物流ｾﾝﾀｰ取扱商品.発注勧告数       AS 発注勧告数,"
	xSql = xSql & "     ISNULL(M_物流ｾﾝﾀｰ取扱商品.ﾒﾓ,'')    AS ﾒﾓ,"
	xSql = xSql & "     CASE WHEN M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD IS NOT NULL THEN '1' "
	xSql = xSql & "          ELSE '0' "
	xSql = xSql & "          END  AS 管理対象区分,"
	xSql = xSql & "     M_物流ｾﾝﾀｰ取扱商品.入荷区分         AS 入荷区分"
	xSql = xSql & " FROM M_物流ｾﾝﾀｰ営業所店舗関連 "
	xSql = xSql & "     INNER JOIN M_業者企業食材 "
	xSql = xSql & "             ON M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD   = M_業者企業食材.業者CD AND "
	select case Session("wk_ComType")
	case "3"	'企業本部ﾛｸﾞｲﾝ
		xSql = xSql & "            M_業者企業食材.企業CD       = " & Session("wk_ComCD")
	case "2"	'仕入先ﾛｸﾞｲﾝ
		xSql = xSql & "            M_業者企業食材.企業CD       = (SELECT DISTINCT "
        xSql = xSql & "                                                  M_物流ｾﾝﾀｰ営業所店舗関連.企業CD "
		xSql = xSql & "                                             FROM M_物流ｾﾝﾀｰ営業所店舗関連 "
		xSql = xSql & "                                            WHERE M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & Session("wk_ComCD") 
        If Session("wk_ComCD") = P_CON_BUTSURYU_SHIIRESAKI_CODE Then
            'Ｅ＆仕入先の場合、物流センター利用企業以外の企業CDは見ない
		    xSql = xSql & "                                              AND M_物流ｾﾝﾀｰ営業所店舗関連.企業CD   = " & P_CON_BUTSURYU_KIGYO_CODE
        End If
		xSql = xSql & "                                          ) "
	end select
	xSql = xSql & "     INNER JOIN M_企業食材 "
	xSql = xSql & "             ON M_業者企業食材.企業CD               = M_企業食材.企業CD     AND "
	xSql = xSql & "                M_業者企業食材.企業食材CD           = M_企業食材.企業食材CD AND "
	xSql = xSql & "                M_業者企業食材.食材ID               = M_企業食材.旧食材ID "
	xSql = xSql & "     LEFT  JOIN M_物流ｾﾝﾀｰ取扱商品 "
	xSql = xSql & "             ON M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD       AND "
	xSql = xSql & "                M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD   = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD AND "
	xSql = xSql & "                M_業者企業食材.企業CD               = M_物流ｾﾝﾀｰ取扱商品.企業CD           AND "
	xSql = xSql & "                M_業者企業食材.企業食材CD           = M_物流ｾﾝﾀｰ取扱商品.企業食材CD "
	xSql = xSql & "     LEFT  JOIN M_単位 "
	xSql = xSql & "             ON M_単位.単位CD = M_業者企業食材.単価単位 "
	xSql = xSql & "     LEFT  JOIN M_物流ｾﾝﾀｰ "
	xSql = xSql & "             ON M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD "
	xSql = xSql & "     LEFT  JOIN M_大分類 "
	xSql = xSql & "             ON M_大分類.企業CD = M_物流ｾﾝﾀｰ営業所店舗関連.企業CD " 
	xSql = xSql & " WHERE "
	xSql = xSql & "     M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = " & aglngButuCd  & " AND "
	xSql = xSql & "     M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD   = " & aglngShireCd				'選択物流ｾﾝﾀｰに紐付く仕入先CD
	  
	select case Session("wk_ComType")
	case "3"	'企業本部ﾛｸﾞｲﾝ
		If Session("wk_ComCD") = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & " AND M_物流ｾﾝﾀｰ営業所店舗関連.企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                           FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 "
			xSql = xSql & "                                        ) "
		Else
			xSql = xSql & " AND M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = " & Session("wk_ComCD")   	'選択物流ｾﾝﾀｰに紐付く企業CD	
		End If
	case "2"	'仕入先ﾛｸﾞｲﾝ
		xSql = xSql & " AND M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = M_大分類.企業CD "			 	'選択物流ｾﾝﾀｰに紐付く企業CD	
	end select
	
	if 	agintDaibunrui = "0" then
		agintDaibunrui = "NOSELECT"
	end if
	'大分類選択有
	if agintDaibunrui <> "NOSELECT" then
'	if (agintDaibunrui = "") or (agintDaibunrui <> 0) then	
		xSql = xSql & " AND M_業者企業食材.企業CD     = M_大分類.企業CD "     				'選択大分類に紐付く企業CD
		xSql = xSql & " AND M_業者企業食材.大分類CD   = " & agintDaibunrui  
	end if

	'食材更新登録日指定有		
	if agstrTaisyoDate <> "" then			
		select case Session("wk_ComType")
		case "3"	'企業本部ﾛｸﾞｲﾝ
			xSql = xSql & " AND ISNULL(M_業者企業食材.企業反映日付,'9999/99/99 99:99:99') >= '" & agstrTaisyoDate & "' "  
		case "2"	'仕入先ﾛｸﾞｲﾝ
			xSql = xSql & " AND ISNULL(M_業者企業食材.修正日付,M_業者企業食材.登録日付)   >= '" & agstrTaisyoDate & "' "  
		end select		
	end if	
	
	'食材CD-FROM指定有
	if agintShokuzaiCD_F <> "" then		
		xSql = xSql & " AND M_業者企業食材.企業食材CD >= '" & agintShokuzaiCD_F & "'" 
	end if
	
	'食材CD-TO指定有
	if agintShokuzaiCD_T <> "" then		
		xSql = xSql & " AND M_業者企業食材.企業食材CD <= '" & agintShokuzaiCD_T & "'" 
	end if
		
	'食材名称入力有
	if agintShokuzaiNM <> "" then
		xSql = xSql & " AND M_企業食材.企業食材名称 Like'%" & agintShokuzaiNM & "%'  "
	end if
	
	'表示条件・在庫管理
	select case aglngZaikoKanri
	case  "1"	'在庫管理対象
		xSql = xSql & " AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD is not null "
	case  "2"	'在庫管理対象外
		xSql = xSql & " AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD is     null "
	end select
	
	'表示条件・発注勧告数
	select case aglngKankoku
	case  "1"	'発注勧告数入力済み
		xSql = xSql & " AND ((M_物流ｾﾝﾀｰ取扱商品.発注勧告数 is not null)  OR "
		xSql = xSql & "      (M_物流ｾﾝﾀｰ取扱商品.発注勧告数 <> ''      )  OR "
		xSql = xSql & "      (M_物流ｾﾝﾀｰ取扱商品.発注勧告数 =  0       ))  "
	case  "2"	'発注勧告数未入力
		xSql = xSql & " AND   M_物流ｾﾝﾀｰ取扱商品.発注勧告数 is  null  "
	end select
	
	'表示条件・ﾒﾓ
	select case aglngMemo
	case  "1"	'メモ入力済み
		xSql = xSql & " and     M_物流ｾﾝﾀｰ取扱商品.ﾒﾓ <> ''      "
	case  "2"	'メモ未入力
		xSql = xSql & " AND ((M_物流ｾﾝﾀｰ取扱商品.ﾒﾓ is     null)  OR "
		xSql = xSql & "      (M_物流ｾﾝﾀｰ取扱商品.ﾒﾓ  = ''      ))"
	end select
	
	'表示条件・入荷区分
	select case aglngNyuka
	case  "1"	'入荷対象食材
		xSql = xSql & " and     (M_物流ｾﾝﾀｰ取扱商品.入荷区分 = 0 or M_物流ｾﾝﾀｰ取扱商品.入荷区分 is null)"
	case  "2"	'入荷対象外食材
		xSql = xSql & " and     M_物流ｾﾝﾀｰ取扱商品.入荷区分 = 1 "
	end select
	xSql = xSql & "    ) AS WK_TBL "
	xSql = xSql & " GROUP BY "
	xSql = xSql & "   セッション,作成日時,物流ｾﾝﾀｰCD, 仕入先CD,業者食材CD,企業CD,企業食材CD,"
	xSql = xSql & "   企業食材名称,規格,単位名称,発注勧告数,ﾒﾓ,管理対象区分,入荷区分 "

	if not(cfExecSql(xSql)) then
		Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
		Call csInsLog(1,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit function
	end if
	
	afCreateWkData = true
	
end function
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xSql		'SQL
	
	xSql = " SELECT "
	xSql = xSql & " 企業食材CD,"	'0
	xSql = xSql & " 企業食材名称,"	'1
	xSql = xSql & " 規格,"			'2
	xSql = xSql & " 単位,"			'3
	xSql = xSql & " 発注勧告数,"	'4
	xSql = xSql & " ﾒﾓ,"			'5
	xSql = xSql & " 管理対象区分 ,"	'6
	xSql = xSql & " 入荷区分 ,"		'7
	xSql = xSql & " ROW_NUMBER() OVER(ORDER BY 企業食材CD) AS 番号"		'8
	xSql = xSql & " FROM WM_物流ｾﾝﾀｰ取扱商品 "
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql & " ORDER BY 企業食材CD " 
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(xSql,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,false)
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		if cstr(agintFlg) = "1" then
			call asDisplayMsg(3)	
			exit function	
		end if	
		agintDispCnt = -1
	case SQL_NG
		Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
		Call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)	
		exit function	
	case else
		agintDispCnt = ubound(agvalTblData,2)
	end select
	
	'HTML文作成
	call asEditHTML
	
end function
%>


<%
function afWkUpdate()
'************************************************************************
'*  関数名　　: afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: ワークテーブルにデータを更新
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xSql		'SQL
Dim xSyokuCd	'更新対象食材	
Dim xChk		'ﾁｪｯｸ
Dim xCnt		'ｶｳﾝﾀ
Dim xFlg		'選択ﾌﾗｸﾞ
Dim xChkRow		'ｶｳﾝﾀ
Dim xKankoku
Dim xKankokuSet
Dim xMemo
Dim xNyukaChk
Dim xNyukaCnt
Dim xNyukaFlg
Dim abc

	afWkUpdate=false
	
	xCnt = cint(Request("hidMeisaiCnt"))
	if xCnt < 0 then
		afWkUpdate = true
		exit function
	end if

	xSyokuCd = split(request("hidSyokuCd"),",")
	if trim(request("chkSentaku"))="" then
		xCnt = -1
		xFlg = 0
	else
		xChk = split(request("chkSentaku"),",")
		xCnt = ubound(xChk)
		xFlg = 1
	end if
	
	if trim(request("chkNyuka"))="" then
		xNyukaCnt = -1
		xNyukaFlg = 0
	else
		xNyukaChk = split(request("chkNyuka"),",")
		xNyukaCnt = ubound(xNyukaChk)
		xNyukaFlg = 1
	end if

	for xIdx = 0 to ubound(xSyokuCd)
		xFlg = 0
		for xChkRow = 0 to xCnt
			if trim(xChk(xChkRow)) = trim(xSyokuCd(xIdx)) then
				xFlg = 1
				exit for
			end if
		next
		xNyukaFlg = 0
		for xChkRow = 0 to xNyukaCnt
			if trim(xNyukaChk(xChkRow)) = trim(xSyokuCd(xIdx)) then
				xNyukaFlg = 1
				exit for
			end if
		next

		xKankoku = "txtKan"  & xIdx
		xMemo    = "txtMemo" & xIdx
		
		xSql = " UPDATE WM_物流ｾﾝﾀｰ取扱商品 "
		xSql = xSql & " SET "
		if isnumeric(Request(xKankoku)) then
			xSql = xSql & " 発注勧告数 = "  & Request(xKankoku) & ","
		end if
		if isnull(Request(xKankoku)) then
			xSql = xSql & " 発注勧告数 = null ,"
		end if
		if Request(xKankoku) = "" then
			xSql = xSql & " 発注勧告数 = null ,"
		end if
		xSql = xSql & " ﾒﾓ = '"				& Request(xMemo) & "'," 
		xSql = xSql & " 管理対象区分 = "	& xFlg & ","
		xSql = xSql & " 入荷区分 = "		& xNyukaFlg 
		xSql = xSql & " WHERE SESSIONID='"  & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時='"   & agstrSysDate & "'"
		xSql = xSql & "   AND 物流ｾﾝﾀｰCD="  & aglngButuCd 
		xSql = xSql & "   AND 仕入先CD="    & aglngShireCd 
		select case Session("wk_ComType")
		case "3"	'企業本部ﾛｸﾞｲﾝ
			xSql = xSql & "   AND 企業CD = "    & aglngKigyoCd 
		case "2"	'仕入先ﾛｸﾞｲﾝ
			xSql = xSql & "   AND 企業CD IN ("  & aglntKigyoCsv & ")" 
		end select
		xSql = xSql & "   AND 企業食材CD='" & trim(xSyokuCd(xIdx)) & "'"  
		if not(cfExecSql(xSql)) then
			Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
			Call csInsLog(1,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit function
		end if
	next
	
	afWkUpdate = true
	
end function
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'*          　: 2011/07/18 Rev 11.7.18 仕入先CDのUpdate処理追加  by 土井
'************************************************************************
Dim xSql	'SQL
Dim aglngKigyoSyokuCnt
Dim aglngKigyoSyokuTbl()
Dim aglngKigyoResult
Dim aglntKigyoSyokuCsv	
	
	afUpdate=false	'戻値初期化
	
	'ワークより抽出
	xSql = " SELECT "
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD, "	'0
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.仕入先CD, "		'1
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.業者食材CD, "	'2
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.企業CD, "		'3
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.企業食材CD, "	'4
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.企業食材名称, "	'5
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.規格, "			'6
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.単位, "			'7
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.発注勧告数, "	'8
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.ﾒﾓ, "			'9
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.管理対象区分, "	'10
	xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.入荷区分 "		'11
	xSql = xSql & " FROM WM_物流ｾﾝﾀｰ取扱商品 "
	xSql = xSql & " WHERE SESSIONID    = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時     = '" & agstrSysDate   & "'"
	xSql = xSql & "   AND 物流ｾﾝﾀｰCD   =  " & aglngButuCd 
	xSql = xSql & "   AND 仕入先CD     =  " & aglngShireCd  
'	xSql = xSql & "   AND 管理対象区分 = '1'"
	select case Session("wk_ComType")
	case "3"	'企業本部ﾛｸﾞｲﾝ
		xSql = xSql & "   AND 企業CD = " & aglngKigyoCd  
	case "2"	'仕入先ﾛｸﾞｲﾝ
		xSql = xSql & "   AND 企業CD IN (" & aglntKigyoCsv & ")"   
	end select
	select case cfMkArraySearchData(xSql,aglngKigyoSyokuCnt,aglngKigyoSyokuTbl,false)
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	end select 	

	For xIdx = 0 To aglngKigyoSyokuCnt - 1
		xSql = "SELECT M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD  "
		xSql = xSql & "FROM M_物流ｾﾝﾀｰ取扱商品 "
		xSql = xSql & "WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD       =  " & aglngKigyoSyokuTbl(0,xIdx) 
		xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD =  " & aglngKigyoSyokuTbl(1,xIdx) 
		xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業CD           =  " & aglngKigyoSyokuTbl(3,xIdx) 
		xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD       = '" & aglngKigyoSyokuTbl(4,xIdx) & "'" 
		select case cfMkArraySearchData(xSql,agintRcdCnt,agvalTblData,false)
		case SQL_SUCCESS				'データ有り処理	
			if aglngKigyoSyokuTbl(10,xIdx) = "1"	then	'管理対象あり			
				xSql = " UPDATE M_物流ｾﾝﾀｰ取扱商品  "
				xSql = xSql & " SET "
				if isnumeric(aglngKigyoSyokuTbl(8,xIdx)) then
					xSql = xSql & " 発注勧告数 = "  & aglngKigyoSyokuTbl(8,xIdx) & ","
				else
					if isnull(aglngKigyoSyokuTbl(8,xIdx)) then
						xSql = xSql & " 発注勧告数 = null ," 
					end if
				end if
				if isnull(aglngKigyoSyokuTbl(9,xIdx))	then
				else			
					xSql = xSql & " ﾒﾓ         = '" & aglngKigyoSyokuTbl(9,xIdx) & "',"
				end if
				if isnull(aglngKigyoSyokuTbl(11,xIdx))	then
				else			
					xSql = xSql & " 入荷区分   = '" & aglngKigyoSyokuTbl(11,xIdx) & "',"
				end if
				'Rev 11.7.18 add 仕入先CDもUPDATE対象に追加 by doi
				xSql = xSql & "     仕入先CD   = ("
				xSql = xSql & "						SELECT ISNULL(M_業者企業食材.業者CD,0) "
				xSql = xSql & "						FROM M_企業食材 LEFT JOIN M_業者企業食材 ON "
				xSql = xSql & "							(M_企業食材.企業CD=M_業者企業食材.企業CD AND M_企業食材.企業食材CD=M_業者企業食材.企業食材CD "
				xSql = xSql & "								AND M_業者企業食材.業者CD <> " & aglngKigyoSyokuTbl(1,xIdx) & ") "
				xSql = xSql & "						WHERE M_企業食材.企業CD = " & aglngKigyoSyokuTbl(3,xIdx)
				xSql = xSql & "							AND M_企業食材.企業食材CD = '" & aglngKigyoSyokuTbl(4,xIdx) & "'"
				xSql = xSql & "					 ),"
				'Rev 11.7.18 end
				xSql = xSql & "     ﾕｰｻﾞID     = '" & agstrUserId                & "',"
				xSql = xSql & "     更新日付   = '" & agstrSysDate               & "' "
				xSql = xSql & "WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD       =  " & aglngKigyoSyokuTbl(0,xIdx) 
				xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD =  " & aglngKigyoSyokuTbl(1,xIdx) 
				xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業CD           =  " & aglngKigyoSyokuTbl(3,xIdx) 
				xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD       = '" & aglngKigyoSyokuTbl(4,xIdx) & "'"
				if not(cfExecSql(xSql)) then 
					Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
					Call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					exit function
				end	if
			else										'管理対象なし
				xSql = " DELETE "
				xSql = xSql & "FROM  M_物流ｾﾝﾀｰ取扱商品 "
				xSql = xSql & "WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD       =  " & aglngKigyoSyokuTbl(0,xIdx) 
				xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD =  " & aglngKigyoSyokuTbl(1,xIdx) 
				xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業CD           =  " & aglngKigyoSyokuTbl(3,xIdx) 
				xSql = xSql & "  AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD       = '" & aglngKigyoSyokuTbl(4,xIdx) & "'"
				if not(cfExecSql(xSql)) then 
					Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
					Call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					exit function
				end	if				
			end if
		case SQL_DATA_NONE,SQL_DATA_DEL	'データ無し処理		
			if aglngKigyoSyokuTbl(10,xIdx) = "1"	then	'管理対象あり	
				xSql = " INSERT INTO M_物流ｾﾝﾀｰ取扱商品 ("
				xSql = xSql & " 物流ｾﾝﾀｰCD,"
				xSql = xSql & " 物流ｾﾝﾀｰ仕入先CD,"
				xSql = xSql & " 仕入先CD,"
				xSql = xSql & " 企業CD,"
				xSql = xSql & " 企業食材CD,"
				xSql = xSql & " 発注勧告数,"
				xSql = xSql & " ﾒﾓ,"
				xSql = xSql & " 入荷区分,"
				xSql = xSql & " ﾕｰｻﾞID,"
				xSql = xSql & " 更新日付)"
				xSql = xSql & " SELECT " 
				xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD,"	'物流ｾﾝﾀｰCD
				xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.仕入先CD,"		'ｾﾝﾀｰ仕入先CD
				xSql = xSql & " ISNULL(M_業者企業食材.業者CD,0),"	'仕入先CD
				xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.企業CD,"		'企業CD
				xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.企業食材CD,"	'企業食材CD
				xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.発注勧告数,"	'発注勧告数
				xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.ﾒﾓ,"			'ﾒﾓ
				xSql = xSql & " WM_物流ｾﾝﾀｰ取扱商品.入荷区分,'"		'入荷区分
				xSql = xSql &   agstrUserId  & "','"
				xSql = xSql &   agstrSysDate & "'"
				xSql = xSql & " FROM WM_物流ｾﾝﾀｰ取扱商品"
				xSql = xSql & " LEFT JOIN M_業者企業食材 "
				xSql = xSql & "        ON M_業者企業食材.業者CD     <> " & aglngKigyoSyokuTbl(1,xIdx) & "  AND "
				xSql = xSql & "           M_業者企業食材.企業CD     =  " & aglngKigyoSyokuTbl(3,xIdx) & "  AND "
				xSql = xSql & "           M_業者企業食材.企業食材CD = '" & aglngKigyoSyokuTbl(4,xIdx) & "'"
				xSql = xSql & " WHERE WM_物流ｾﾝﾀｰ取扱商品.SESSIONID    = '"  & agstrSessionID & "'"
				xSql = xSql & "   AND WM_物流ｾﾝﾀｰ取扱商品.作成日時     = '"  & agstrSysDate   & "'"
				xSql = xSql & "   AND WM_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD   = "   & aglngKigyoSyokuTbl(0,xIdx) 
				xSql = xSql & "   AND WM_物流ｾﾝﾀｰ取扱商品.仕入先CD     = "   & aglngKigyoSyokuTbl(1,xIdx) 
				xSql = xSql & "   AND WM_物流ｾﾝﾀｰ取扱商品.業者食材CD   = '"  & aglngKigyoSyokuTbl(2,xIdx) & "'" 
				xSql = xSql & "   AND WM_物流ｾﾝﾀｰ取扱商品.企業CD       = "   & aglngKigyoSyokuTbl(3,xIdx) 
				xSql = xSql & "   AND WM_物流ｾﾝﾀｰ取扱商品.企業食材CD   = '"  & aglngKigyoSyokuTbl(4,xIdx) & "'" 
				xSql = xSql & "   AND WM_物流ｾﾝﾀｰ取扱商品.管理対象区分 = 1" 
				if not(cfExecSql(xSql)) then
					Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
					Call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					exit function
				end if
			end if
		case SQL_NG
			Call csOutputLogtxt(err.number, Err.Description & "：" & xSql, "Error", "gmfh70")
			Call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)	
			exit function	
		end select
	Next

	Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	
	afUpdate=true	'戻値設定
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xButtonNext
Dim xButtonBack
Dim xChecked
Dim xCheckedNyuka
Dim xDisable
Dim xKankoku
Dim xKankokuValue


'HTML作成
%>
<script language="JavaScript">
<!--
function MovePage(xNum)
{

	if (parent.fraMeisai.afNumChk()==false) {
		return false;
	}

	if (parent.fraMeisai.afChkMemo()==false) {
		return false;
	}
	
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidPhase.value=<% = agintPhase %>;
	frmMeisai.hidRcdNumber.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmMeisai.submit();
}

function ajCheck(pjKbn)
{
var jIdx;
	if (frmMeisai.hidMeisaiCnt.value==0){
		if (frmMeisai.chkSentaku.disabled==false){
			if (pjKbn==1){
				frmMeisai.chkSentaku.checked=true;}
			else{
				frmMeisai.chkSentaku.checked=false;}}}
	else{
		for (jIdx=0;jIdx<=frmMeisai.hidMeisaiCnt.value;jIdx++){
			if (frmMeisai.chkSentaku[jIdx].disabled==false){
				if (pjKbn==1){
					frmMeisai.chkSentaku[jIdx].checked=true;}
				else{
					frmMeisai.chkSentaku[jIdx].checked=false;}}
		}
	}		
	frmMeisai.hidUpFlg.value=1;
}
function ajFilter(pjKbn)
{
	if (pjKbn==2){
		frmMeisai.hidBkPhase.value=3;
		frmMeisai.btnSearch.value="未選択分";
		frmMeisai.btnSearch.onclick="ajFilter(3)";}
	if (pjKbn==3){
		frmMeisai.hidBkPhase.value=2;
		frmMeisai.btnSearch.value="選択分";
		frmMeisai.btnSearch.onclick="ajFilter(2)";}
		
	frmMeisai.hidKensakuHoukou.value=0;
	frmMeisai.hidPhase.value=pjKbn;
	frmMeisai.hidRcdNumber.value=0;
	frmMeisai.submit();
}

function afSetteiChecked(check){

<%	For xIdx = 0 to agintDispCnt %>	
		<% if agintDispCnt = 0 then %>
			document.frmMeisai.chkSentaku.checked = check;
		<% else %>
  			document.frmMeisai.chkSentaku[<%=xIdx%>].checked = check;
  		<% end if %>	
<%	Next %>

}

//前のデータ
function moveBefore() {
	if (afNumChk()){
		if (afChkMemo()){
			frmMeisai.hidKensakuHoukou.value=2;
			frmMeisai.submit();	
		}
	}
}

//次のデータ
function moveAfter() {
	if (afNumChk()){
		if (afChkMemo()){
			frmMeisai.hidKensakuHoukou.value=1;
			frmMeisai.submit();	
		}
	}
}

<%
	call csFuncIsCode
%>
//数字チェック
function afNumChk(){
<% 
	For xIdx = 0 to agintDispCnt
%>	
//	if (document.frmMeisai.txtKan<%=xIdx%>.value == '')
//		{document.frmMeisai.txtKan<%=xIdx%>.value = 0;}
	
	if (csFuncIsCode(document.frmMeisai.txtKan<%=xIdx%>,0)==false) {
		return false;
	}
<% 
	Next
%>	
	return true;
}

//ﾒﾓチェック
function afChkMemo(){

<% 	For xIdx = 0 to agintDispCnt  %>
	
	if (document.frmMeisai.txtMemo<%=xIdx%>.value != "") {	
		if (frmMeisai.txtMemo<%=xIdx%>.value.search(",") > -1) {
			alert("不正な文字が使用されています");
			frmMeisai.txtMemo<%=xIdx%>.focus();
			return false;
		}	
//		if (frmMeisai.txtMemo<%=xIdx%>.value.search("'") > -1) {
//			alert("不正な文字が使用されています");
//			frmMeisai.txtMemo<%=xIdx%>.focus();
//			return false;
//		}		
		//メモSqlチェック
		<% csChkSQL "frmMeisai.txtMemo" & xIdx %>
	}
<%	Next %>
	
	
	return true;
}

//-->
</script>
<% select case Session("wk_ComType") %>
<% case "3" %>
	<body OnLoad="CommandRedrawOK();">
<% case "2" %>
	<body OnLoad="CommandRedrawOK2();">
<% end select %>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
	<TABLE WIDTH="970px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<TR>
		<TD NOWRAP align="center" valign="top"></td>
<%
	'改ページボタン表示判別
	select case agintResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='moveAfter();'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='moveBefore();'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();'>"
	end select
%>
		<input type="hidden" name="selKensu" value="<% = agintHyojiKensu %>">			<!--表示件数-->
		<input type="hidden" name="selButu" value="<% = aglngButuShireCD %>">			<!--物流ｾﾝﾀｰCD-->
		<input type="hidden" name="selDaibunrui" value="<% = agintDaibunrui %>">		<!--大分類CD-->
		<input type="hidden" name="txtShokuzaiCD_F" value="<% = agintShokuzaiCD_F %>">	<!--食材CDFROM-->
		<input type="hidden" name="txtShokuzaiCD_T" value="<% = agintShokuzaiCD_T %>">	<!--食材CDTO-->
		<input type="hidden" name="txtShokuzaiNM" value="<% = agintShokuzaiNM %>">		<!--食材名称-->
		<input type="hidden" name="rdoZaikoKanri" value="<%=aglngZaikoKanri%>">			<!--表示条件・在庫管理-->
		<input type="hidden" name="rdoKankoku" value="<%=aglngKankoku%>">				<!--表示条件・発注勧告数-->
		<input type="hidden" name="rdoMemo" value="<%=aglngMemo%>">						<!--表示条件・メモ-->
		<input type="hidden" name="rdoNyuka" value="<%=aglngNyuka%>">						<!--表示条件・メモ-->
		
		<input type="hidden" name="hidPhase" value="<%= agintPhase %>">					<!--ﾌｪｲｽﾞ-->
		<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
		<input type="hidden" name="hidRcdNumber" value="<%= agintRcdNum %>">			<!--開始ﾚｺｰﾄﾞ位置-->
		<input type="hidden" name="hidUpFlg" value="<%=Request("hidUpFlg")%>">			<!--更新ﾌﾗｸﾞ-->
		<input type="hidden" name="hidMeisaiCnt" value="<%= agintDispCnt %>">			<!--明細件数-->
		<input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">				<!--作成日付-->
		<input type="hidden" name="hidBkPhase" value="<%=Request("hidBkPhase")%>">		
		<input type="hidden" name="Taisyo_Year" value="<%=Request("Taisyo_Year")%>">		
		<input type="hidden" name="Taisyo_Month" value="<%=Request("Taisyo_Month")%>">		
		<input type="hidden" name="Taisyo_Day" value="<%=Request("Taisyo_Day")%>">		

		<!-- ボタン表示(ボタン全使用可) -->
<table width="970px"  BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="center">
		<tr height="20px">
			<td align="right" >
				<input type="button" name="btnKousin" value="更新" style="WIDTH: 100px; HEIGHT:25px; background-color:#FF82AB; color:#363636; font-weight:bold; font-size=14; " onclick="afUpdateMsg();" id="button1" name="button1">
			</td>
		</tr>	
</table>	
		<td width="970px" align="center">
			<table align="center" border="0" cellPadding="0" cellSpacing="0" width="970px">
				<tr height="21px">
				<td width="80px">
					<!--■全選択 -->
					<input type="button" name="btnAllCheck" value="全選択" style="width: 75px"
					 onclick="afSetteiChecked(true); setChanged();">
				</td>
				<td width="80px">
					<!--■全選択解除-->
					<input type="button" name="btnAllUncheck" value="全選択解除" style="width: 75px"
					 onclick="afSetteiChecked(false); setChanged();">
				</td>
					<td NOWRAP align="right" width="200px">
						<%=xButtonBack%>
					</td>
					<td NOWRAP width="250px">
						<table align="center" border="1" cellPadding="0" cellSpacing="0" width="250px">
							<tr height="21px">
								<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width="250px" border="1">
									<font color="white">件数：</font>
									<font color="white"><strong><% = agintRcdCnt %></strong></font>
									<font color="white">件（</font>
									<select name="selPage" style="WIDTH: 45px" onchange="if (MovePage(frmMeisai.selPage.value)){;}else{this.value=<%=clng(agintRcdNum)/clng(agintHyojiKensu)+1%>;}">
									<%for xIdx=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if xIdx = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
										else
											%><option value="<%=xIdx%>"><%=xIdx%></option><%
										end if
									next%></select>
									<font color="white"> / <% = (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
									</font>
								</td>
							</tr>
						</table>
					</td>
					<td NOWRAP align="left" width="200px">
						<%=xButtonNext%>
					</td>
					<td align="right" nowrap width="160px">
						<input type="reset" value="入力リセット" name="btnReset" style="width:70px">
					</td>
				</tr>
			</table>
		</td>

	</tr>
	</table>

	<!--見出し・明細部-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" >
		<td width="60px" align="center"><font color="white">管理対象</font></td>
		<td width="100px" align="center"><font color="white">食材コード</font></td>
		<td width="300px" align="center"><font color="white">食材名</font></td>
		<td width="150px" align="center"><font color="white">規格</font></td>
		<td width="120px" align="center"><font color="white">発注勧告数（単位）</font></td>
		<td width="240px" align="center"><font color="white">メモ</font></td>
		<td width="75px" align="center"><font color="white">入荷対象外</font></td></tr>
<%
	for xIdx = 0 to agintDispCnt
		if agvalTblData(6,xIdx) = "1" then		'管理対象区分＝1
			xChecked = "checked"
		else									'管理対象区分≠1
			xChecked = ""
		end if
		
		xKankokuValue = agvalTblData(4,xIdx)
		
		if isnull(agvalTblData(5,xIdx)) then 
			agvalTblData(5,xIdx) = ""
		end if

		if agvalTblData(5,xIdx) = "NULL" then 
			agvalTblData(5,xIdx) = ""
		end if
		'入荷区分
		if agvalTblData(7,xIdx) = "1" then
			xCheckedNyuka = "checked"
		else
			xCheckedNyuka = ""
		end if
%>
	<tr height="10px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<!--管理対象-->
		<td width="60px" height="10px" align="center">
			<input name="chkSentaku" type="checkbox" value="<% = agvalTblData(0,xIdx) %>" onclick="setChanged();" <%=xChecked%>>
		</td>
		<!--食材CD-->
		<td width="100px" height="10px" align="right"><% = cfSetSpace(agvalTblData(0,xIdx)) %>
			<input type="hidden" name="hidSyokuCd" value="<% = agvalTblData(0,xIdx) %>"></td>
		<!--食材名-->
		<td width="300px" height="10px"><% = cfSetSpace(agvalTblData(1,xIdx)) %></td>
		<!--規格-->
		<td width="150px" height="10px"><% = cfSetSpace(agvalTblData(2,xIdx)) %></td>
		<!--発注勧告数-->
		<td width="120px" height="10px">
			<INPUT type="text" name="txtKan<%=xIdx%>"  value="<% = xKankokuValue %>" 
				   maxlength="8" style="WIDTH:60px;text-align:right;ime-mode:disabled;" onchange="setChanged();">&nbsp;&nbsp;<% = agvalTblData(3,xIdx) %>
		</td>
		<!--メモ-->
		<td width="240px" height="10px">
			<INPUT type="text" name="txtMemo<%=xIdx%>" value="<% =agvalTblData(5,xIdx) %>" 
				   maxlength="50" style="WIDTH:230px;text-align:left" onchange="setChanged();">
		</td>
		<!--入荷区分-->
		<td width="75px" height="10px" align="center">
			<input name="chkNyuka" type="checkbox" value="<% = agvalTblData(0,xIdx) %>" onclick="setChanged();" <%=xCheckedNyuka%>>
		</td>
		<INPUT type="hidden" name="hidKanri<%=xIdx%>" value=<%=aglngZaikoKanri%>>
		<INPUT type="hidden" name="hidKankoku<%=xIdx%>" value=<%=aglngKankoku	%>>
		<INPUT type="hidden" name="hidMemo<%=xIdx%>" value=<%=aglngMemo%>>		
		
	</tr>
<%
	next
%>
	</table>
	</form>
	</center>
	
</body>
</html>

<%
end sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xMsg
Dim xLoad

	select case pMsgCd
	case 1
		xMsg = "更新が終了しました"
	case 2
		xMsg = ""
		xLoad = "parent.fraCommand.afFrmInfo();"
	case 3
		xMsg = "検索データがありません"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
%>
<% select case Session("wk_ComType") %>
<% case "3" %>
	<body onload="CommandRedrawNone();<%=xLoad%>">
<% case "2" %>
	<body onload="CommandRedrawNone2();<%=xLoad%>">
<% end select %>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
</html>
<% 

End sub
%>


