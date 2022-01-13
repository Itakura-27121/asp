<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名    : kensaku.asp
'*  機能概要      : 検索画面
'*  備考          :
'*  更新履歴      : 2003/01/09 Ver 001 ?A???d001?A?・?e  by ?a?a
'*				  : Rev 11.12.19 食材コード表示追加、終了食材背景グレー表示処理追加 by 田坂
'*				  : Rev 13.5.15 未承認食材のオーダーブック登録対応、オーダーブック自動生成対応 by 佐藤
'*				  : Rev 13.5.15 オーダーブック登録状況確認機能追加対応、オーダーブック全選択・全選択解除追加対応 by 佐藤
'*				  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<%Call csGetCookie%>
<script type="text/javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//食材の未選択チェック
function afShokuzaiChk(){
	if (parent.fraKensaku.document.frmKensaku.hidShokuzaiCd.value == "") {
		alert("食材を選択してください");
		return false;
	}
}

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//サブウィンドウから食材名表示 
function afSyokuzaiNmSet(aplngCode,aplngNM)
{

	parent.fraKensaku.document.frmKensaku.hidShokuzaiCd.value	= aplngCode;
	parent.fraKensaku.document.frmKensaku.hidShokuzaiNm.value	= aplngNM;

	parent.fraKensaku.fntShokuzai.innerText	= aplngNM;
	parent.fraKensaku.fntShokuzaiCD.innerText = aplngCode;
	
	return true;
}

-->
</script>

</head>

<%
'変数宣言
Dim aglngGyosyaCd						'所属業者CD
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrUserId							'ﾕｰｻﾞｰID

Dim	agstrShokuzaiCd						'企業食材コード
Dim	agstrShokuzaiNm						'企業食材名(業者食材マスタからの引継値) 2013/05/10 add sato
Dim	agstrShokuzaiKigyoCd				'企業コード(業者食材マスタからの引継値) 2013/05/10 add sato

Dim agstrChikuDataTbl()					'地区保存配列
Dim agintChikuDataCnt					'地区保存配列・件数
Dim agstrHacchuDataTbl()				'発注分類保存配列
Dim agintHacchuDataCnt					'発注分類保存配列・件数
Dim agstrDaibunruiDataTbl()				'大分類名保存配列
Dim agintDaibunruiDataCnt				'大分類名保存配列・件数
Dim agstrBumonDataTbl()					'部門保存配列
Dim agintBumonDataCnt					'部門保存配列・件数
Dim agstrShiireDataTbl()				'仕入名保存配列
Dim agintShiireDataCnt					'仕入名保存配列・件数
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agstrGyotaiDataTbl()				'業態保存配列
Dim agintGyotaiDataCnt					'業態保存配列・件数
Dim agstrKigyoDataTbl()					'企業保存配列
Dim agintKigyoDataCnt					'企業保存配列・件数
Dim agintError							'エラー処理コード
Dim apintI								'カウンタ
Dim agstrSql
Dim agintTenpoKbn						'店舗区分
Dim agblnResultFlg_S					'仕入先検索結果フラグ
Dim agblnResultFlg_H					'発注分類検索結果フラグ
Dim agblnResultFlg_GH					'業態発注分類検索結果フラグ
Dim agblnResultFlg_M					'店舗検索結果フラグ
Dim agblnResultFlg_GM					'業態検索結果フラグ
Dim agblnResultFlg_K					'発注分類検索結果フラグ
Dim agblnResultFlg_D					'大分類検索結果フラグ
Dim i
Dim agstrSessionID						'セッションID
Dim agintKidouFlg						'起動元フラグ
Dim agstrTopTbl()						'第一階層用配列	2001/11/16	miyagi

' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
Dim agstrDateG_F                        '決算月
Dim agintComType						'利用者区分
Dim agstrKigyoTbl()						'企業保存配列
Dim agintKigyoCnt						'企業保存配列・件数
Dim agblnResultFlg						'発注分類検索結果フラグ
' ---- add-end (Rev 9.11.25) by y.ikematsu ----



	call asMain()

	'2013/05/14 upd sato
	'call csOpenKigyoSyokuzaiSubWin()
	call csOpenKigyoSyokuzaiOrderbookSubWin()
	
	'call csOpenSiireSubWin()
	
' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
	call csOpenGyoSyokuSubWin3()
	call csOpenTenpoSubWinS_multiChk()

	'データベース接続解除
	Call cfCloseDatabase
' ---- add-end (Rev 9.11.25) by y.ikematsu ----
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
'*  更新履歴　: 2004/01/30 Ver 001 版数を001とする  by 井上
'*			  : 2009/11/25 Rev 9.11.25 閉店非表示対応  by 池松
'*			  : Rev 13.5.15 業者食材マスタから遷移時の引継ぎ情報対応 by 佐藤
'************************************************************************
	'セッションチェック
	if not cfSessionChk then exit sub

' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
	'DB接続
	call cfConnectDatabase
' ---- add-end (Rev 9.11.25) by y.ikematsu ----
	
	agintKidouFlg = 0			
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrTenpoNm = Session("wk_BrcName")
	agstrUserId  = Session("LogonID")
	agstrSessionID	= session.SessionID
	

	
	agintComType = cstr(Session("wk_ComType")) '利用者区分
	'仕入先取得
	if not(afGetKigyoCd()) then
		call asErrorHTML
		exit sub
	end if
			
	'仕入先起動 or 企業起動		
	if  agintComType = 2 then '【仕入先】
		agintKidouFlg = 1
		agintTenpoKbn = "1"
		
		'2013/05/10 add sato --
		agstrShokuzaiCd = Request("hidKSyokuzaiCd") '企業食材CD
		agstrShokuzaiNm = Request("hidKSyokuzaiNm") '企業食材名
		
		if (Request("hidKigyoCd") = "") then
			agstrShokuzaiKigyoCd = agstrKigyoTbl(0,0)
		else
			agstrShokuzaiKigyoCd = Request("hidKigyoCd") '業者食材マスタからの引継企業CD
		end if
		'2013/05/10 add sato --
		
	else
		'店舗マスタより店舗区分取得
		if Not (afGetTenpoKbn()) then
			call asErrorHTML
			exit sub
		end if
	end if
	
	'agintKidouFlg = 0			
	'検索条件の仕入データ取得
	if Not (afGetShiire()) then
		call asErrorHTML
		exit sub
	end if
		
' ---- upd-sta (Rev 9.11.25) by y.ikematsu ----
	'検索条件の業態データ取得(企業起動時のみ実行 Rev 9.11.25)
	if  agintComType <> 2 then
		if Not (afGetGyotai()) then
			call asErrorHTML
			exit sub
		end if
	end if
' ---- upd-end (Rev 9.11.25) by y.ikematsu ----
		
' ---- upd-sta (Rev 9.11.25) by y.ikematsu ----
	'本部起動時のみ３階層コンボ作成
	'if (agintTenpoKbn = "1") then
	'	'検索条件の店舗データ取得
	'	if Not (afGetTenpo()) then
	'		call asErrorHTML
	'		exit sub
	'	end if
	'end if
	
	'本部/仕入先起動時に実行
	if (agintTenpoKbn = "1" or agintComType = 2) then
		'検索条件の店舗データ取得
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
	end if
' ---- upd-end (Rev 9.11.25) by y.ikematsu ----
	
	'HTML作成
	call asMakeHTML
	
	
	if  agintComType = 2 then '【仕入先】
	%>
	
	<script language="javascript">
	<!--
		afSyokuzaiNmSet("<%= agstrShokuzaiCd %>","<%= agstrShokuzaiNm %>");
	//-->
	</script>
<%		
	end if

End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 引継ぎ情報の店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/30 Ver 001 版数を001とする  by 井上
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		agintError = 99
	' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmfa20")
	' ---- add-end (Rev 9.11.25) by y.ikematsu ----
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 4
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>
<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得(企業起動時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/14 Ver 001 版数を001とする  by 井上
'************************************************************************

	afGetGyotai = false
	
	'店舗マスタからデータ取得
	'agstrSql = "SELECT 業態CD as CD,業態名称 " _
	'			 & "FROM M_業態 " _
	'			 & "WHERE 企業CD = " & aglngKigyoCd & " " _
	'			 & "ORDER BY CD"
	
	agstrSql = "SELECT 業態CD as CD,業態名称, 企業CD " _
				 & "FROM M_業態 " _
				 & "WHERE 企業CD = " & aglngKigyoCd & " " _
				 & "ORDER BY CD"

	select case cfMkArraySearchData(agstrSql,agintGyotaiDataCnt,agstrGyotaiDataTbl,false)
	case SQL_NG
	'エラー
		agintError = 99
	' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
		call csOutputLogTxt(err.number, "afGetGyotai(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmfa20")
	' ---- add-end (Rev 9.11.25) by y.ikematsu ----
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetGyotai = true
		
End function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ&業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/30 Ver 001 版数を001とする  by 井上
'*			  : 2009/11/25 Rev 9.11.25 閉店非表示対応  by 池松
'************************************************************************
Dim apstrSql

	afGetTenpo= false
	
'---- add-sta (Rev 9.11.20) by y.ikematsu ----
	'決算月の取得
	if not (afGetHiduke()) then
		agintError = 99
		exit function
	end if
'---- add-end (Rev 9.11.20) by y.ikematsu ----
	
	if (agintKidouFlg = "1") then
		'仕入先---店舗用
	'---- upd-sta (Rev 9.11.20) by y.ikematsu ----
		'agstrSql = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 " & _			
		'		   "FROM M_企業仕入先 " & _
		'		   "inner JOIN  M_店舗 ON  M_企業仕入先.企業CD = M_店舗.企業CD " & _
		'		   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
		agstrSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称,M_店舗.企業CD " & _			
				   "FROM M_企業仕入先 " & _
				   "inner JOIN  M_店舗 ON  M_企業仕入先.企業CD = M_店舗.企業CD " & _
				   " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " & _
				   " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " & _
				   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " " & _
				   " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' " & _
				   " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " & _
				   " ELSE '9999/99/99' END)>='" & agstrDateG_F & "' "
	'---- upd-end (Rev 9.11.20) by y.ikematsu ----
		
		'仕入先---業態用
		'---- upd-sta (Rev 9.11.20) by y.ikematsu ----
		'apstrSql = "SELECT M_業態.企業CD,M_業態.業態CD,M_業態.業態名称 " & _			
		'		   "FROM M_企業仕入先 " & _
		'		   "inner JOIN  M_業態 ON  M_企業仕入先.企業CD = M_業態.企業CD " & _
		'		   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
		apstrSql = "SELECT M_業態.業態CD as CD,M_業態.業態名称, M_業態.企業CD " & _
				   "FROM M_企業仕入先 " & _
				   "inner JOIN  M_業態 ON  M_企業仕入先.企業CD = M_業態.企業CD " & _
				   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
		'---- upd-end (Rev 9.11.20) by y.ikematsu ----
		agblnResultFlg_GM = cfMkArraySearchData(apstrSql,agintGyotaiDataCnt,agstrGyotaiDataTbl,false)
		select case agblnResultFlg_GM
		case SQL_NG
		'エラー
			agintError = 99
		' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
			call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmfa20")
		' ---- add-end (Rev 9.11.25) by y.ikematsu ----
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 5
			exit function
		case SQL_SUCCESS
		end select
	else
		'店舗マスタ＆業態マスタからデータ取得(企業側起動時)
	'---- upd-sta (Rev 9.11.20) by y.ikematsu ----
		'agstrSql = "SELECT M_店舗.店舗CD as CD,M_店舗.店舗名称,0 " _
		'		 & "FROM M_店舗 " _
		'		 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
		'		 & "ORDER BY CD"
		
		agstrSql = "SELECT M_店舗.店舗CD as CD,M_店舗.店舗名称,0, M_店舗.企業CD " _
				 & "FROM M_店舗 " _
				 & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
				 & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
				 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
				 & "AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' " _
				 & "THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " _
				 & "ELSE '9999/99/99' END)>='" & agstrDateG_F & "' " _
				 & "ORDER BY CD"
	'---- upd-end (Rev 9.11.20) by y.ikematsu ----
	end if

	''Response.Write agstrSql
	agblnResultFlg_M = cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,false)

	select case agblnResultFlg_M
	case SQL_NG
	'エラー
		agintError = 99
	' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmfa20")
	' ---- add-end (Rev 9.11.25) by y.ikematsu ----
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 4
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo= true
	
End function
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得(仕入先起動時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/30 Ver 001 版数を001とする  by 井上
'************************************************************************
Dim apblnResult

	afGetKigyo = false
	
	agstrSql = "SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業仕入先 INNER JOIN M_企業 ON M_企業仕入先.企業CD = M_企業.企業CD " & _
			   "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
	
	apblnResult = cfMkArraySearchData(agstrSql,agintKigyoDataCnt,agstrKigyoDataTbl,false)
	select case apblnResult
	case SQL_NG
	'エラー
		agintError = 99
	' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
		call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmfa20")
	' ---- add-end (Rev 9.11.25) by y.ikematsu ----
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 7
		exit function
	case SQL_SUCCESS

	end select
	
	afGetKigyo = true
	
End function
%>
<%
function afGetShiire()
'************************************************************************
'*  関数名　　: function afGetShiire() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/14 Ver 001 版数を001とする  by 井上
'*            : 2009/12/17 Rev 9.11.25 閉店非表示・仕入先起動対応  by 池松
'************************************************************************

' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
Dim xlngKigyoCd
' ---- add-end (Rev 9.11.25) by y.ikematsu ----

	afGetShiire = false
	
' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
	'起動区分により、企業CDを設定
	if  agintComType = 2 then
		'仕入先起動時 -- 選択ボックスの企業の1番目を対象
		xlngKigyoCd = agstrKigyoTbl(0,0)
	else
		'企業起動時 -- ログイン企業CDを対象
		xlngKigyoCd = aglngKigyoCd
	end if
' ---- add-end (Rev 9.11.25) by y.ikematsu ----
	
	'企業仕入先マスタからデータ取得
	agstrSql = "SELECT M_企業仕入先.仕入先CD, M_企業仕入先.仕入先略称, M_企業仕入先.発注締時間 " _
			 & "FROM M_企業仕入先 " _
			 & "WHERE M_企業仕入先.企業CD = " & xlngKigyoCd & " " _
			 & "ORDER BY M_企業仕入先.仕入先CD"

	select case cfMkArraySearchData(agstrSql,agintShiireDataCnt,agstrShiireDataTbl,false)
	case SQL_NG
	'エラー
		agintError = 99
	' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
		call csOutputLogTxt(err.number, "afGetShiire(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmfa20")
	' ---- add-end (Rev 9.11.25) by y.ikematsu ----
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetShiire = true
End function
%>
<%
'2013/05/10 del sato
'Function afGetChiku()
''************************************************************************
''*  関数名　　: function afGetChiku()
''*  版数　　　: 001
''*  機能概要　: 検索条件の企業データ取得(企業起動時)
''*  引数　　　: 無し
''*  戻り値　　: 無し
''*  備考　　　:
''*  更新履歴　: 2003/01/12 Ver 001 版数を001とする  by 井上
''************************************************************************
'
'Dim apblnResult
'
'    afGetChiku = False
'
'    agstrSql = "SELECT M_地区.地区CD,M_地区.地区名称 FROM M_地区 left JOIN M_企業 ON M_地区.企業CD = M_企業.企業CD " & _
'               "WHERE M_地区.企業CD = " & aglngKigyoCd
'
'    apblnResult = cfMkArraySearchData(agstrSql, agintChikuDataCnt, agstrChikuDataTbl, False)
'    Select Case apblnResult
'    Case SQL_NG
'    'エラー
'        agintError = 99
'    ' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
'        Call csOutputLogTxt(Err.Number, "afGetChiku(kensaku.asp):" & Err.Description & "【SQL】" & agstrSql, "Error", "gmfa20")
'    ' ---- add-end (Rev 9.11.25) by y.ikematsu ----
'        Exit Function
'    Case SQL_DATA_NONE
'    '検索データ無し
'        agintError = 7
'        Exit Function
'    Case SQL_SUCCESS
'
'    End Select
'    '''''''Response.Write agstrSql
'    afGetChiku = True
'
'End Function
'



Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業側起動時HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/12 Ver 001 版数を001とする  by 井上
'*			  : Rev 13.5.15 業者食材マスタから遷移時の引継ぎ情報対応 by 佐藤
'************************************************************************
Dim apintidx
' ---- add-sta (Rev 9.11.25) by y.ikematsu ----
Dim xOnload
Dim xOnload_Tenpo
	'企業 - 店舗セレクトボックスの関連を作成
	'店舗用
	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm   = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(agstrKigyoTbl, cgintFirst)						'配列セット(企業)
	Call csMoveArray(agstrTenpoDataTbl, cgintSecond)				'配列セット(店舗)
	Call csMakeSecondArray(agblnResultFlg_M,agintKigyoCnt,0,2,0,1)	'Java配列セット

	'業態用
	cgstrSecondValueNm	= "valGyotai"								'名称リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtGyotai"								'名称リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGyotai"								'名称リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(agstrKigyoTbl, cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrGyotaiDataTbl,cgintSecond)				'配列セット(業態)
	call csMakeSecondArray(agblnResultFlg_GM,agintKigyoCnt,0,2,0,1)	'Java配列セット
	
	Call csChgSecondListValue

	if agintComType = CON_SIIRE then 
		xOnload="csChgSecondListValue(frmKensaku.selGyotaiList,frmKensaku.selKigyoNameList.selectedIndex,null,false,true,valGyotai,txtGyotai,cntGyotai);"
		xOnload_Tenpo = "csChgSecondListValue(frmKensaku.selTenpoList,frmKensaku.selKigyoNameList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);"
	end if
' ---- add-end (Rev 9.11.25) by y.ikematsu ----
%>
	<!--HTML本文開始-->
	<% if (agintTenpoKbn = "1") then '【本部】%>	  
		<body onUnload="asWindowChk();" 
			onload="afInnerHTML(1);afSortJyunCheck(1);<%=xOnload%>afGetCookie();">
	<% else '【店舗】%>
		<body onUnload="asWindowChk();" 
		      onload="Meisyo.innerHTML='&lt;font color=white&gt;店舗名&lt;/font&gt;';<%=xOnload_Tenpo%>">
	<% end if %>

	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table height="100%" width="100%" align="center">
	<tr><td>

	<!--検索条件-->
	<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">

	<!--企業名-->
<% '---- add-sta (Rev 9.11.24) by y.ikematsu ---- %>
<%	if agintComType = CON_SIIRE then '【仕入先】%>
	<tr height="23px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">企業名</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan="2">
			<select name="selKigyoNameList" style="WIDTH:100%"
					onchange="frmKensaku.hidShokuzaiCd.value = '';
							  parent.fraKensaku.fntShokuzaiCD.innerText='';
							  parent.fraKensaku.fntShokuzai.innerText='';
							  if(frmKensaku.rdoJyouken[0].checked==true){<%=xOnload%>}else{<%=xOnload_Tenpo%>}asWindowChk();">
				<%'call csMakeList(agstrKigyoTbl,0,1,agstrKigyoTbl(0,0),false,agintKigyoCnt)%>
				<%call csMakeList(agstrKigyoTbl,0,1,agstrShokuzaiKigyoCd,false,agintKigyoCnt)%>
			</select></td></tr>
			
<%	end if %>
<% '---- add-end (Rev 9.11.24) by y.ikematsu ---- %>

	<!--食材コード-->
	<tr>
		<td WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">食材コード</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="fntShokuzaiCD" style="WIDTH: 220px"></font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" colspan="1" rowspan=2>
		<%  if agintComType = CON_SIIRE then '【仕入先】%>
				 <input type="button" value="食材検索" name="btnSearchShokuzai_Siire" style="WIDTH:90px;height:30px" 
					onclick="asWindowChk();csOpenGyoSyokuSubWin3(frmKensaku.selKigyoNameList.value, 'parent.opener.afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm)')">	
		<%  else %>
				<input type="button" value="食材検索" name="btnSearchShokuzai" style="WIDTH:90px;height:30px" 
					onclick="asWindowChk();csOpenKigyoSyokuzaiOrderbookSubWin('parent.opener.afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm)')">
		<%  end if%>
		</td>
	</tr>

	<!--食材名称-->
	<tr>
		<td WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap>
			<font color="white">食材名</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<font id="fntShokuzai" style="WIDTH: 220px"></font>
		</td>
	</tr>

	<!--表示件数-->
	<tr>	
		<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select name="selKensu" style="WIDTH:45px">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>
			件
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
			<% if (agintTenpoKbn = "1") then '【本部】%>
				<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" onclick="reset();Meisyo.innerHTML='&lt;font color=white&gt;業態名&lt;/font&gt;';
						parent.fraKensaku.fntShokuzaiCD.innerText='';parent.fraKensaku.fntShokuzai.innerText='';afInnerHTML(1);afSortJyunCheck(1);afSyokuzaiNmSet('<%= agstrShokuzaiCd %>','<%= agstrShokuzaiNm %>');afGetCookie();">
			<% else '【店舗】%>
				<input type="reset" value="入力リセット" name="resClear" style="WIDTH: 90px">
			<% end if %>

		</td>
	</tr>
	<%  '---- del (Rev 9.11.24) by y.ikematsu ----
		'if (agintTenpoKbn = "1") then '【本部】%>
	<tr>
		<td WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="1" name="rdoJyouken" id="rdoJyokenGyotai" 
				onclick="Meisyo.innerHTML='&lt;font color=white&gt;業態名&lt;/font&gt;';afInnerHTML(1);afSortJyunCheck(1); 
				if(frmKensaku.rdoJyouken[0].checked==true){<%=xOnload%>}else{<%=xOnload_Tenpo%>}" checked>
				<label for="rdoJyokenGyotai">業態</label>
			<input type="radio" value="0" name="rdoJyouken" id="rdoJyokenTenpo" 
				onclick="Meisyo.innerHTML='&lt;font color=white&gt;店舗名&lt;/font&gt;';afInnerHTML(0);afSortJyunCheck(0);
				if(frmKensaku.rdoJyouken[0].checked==true){<%=xOnload%>}else{<%=xOnload_Tenpo%>}">
				<label for="rdoJyokenTenpo">店舗</label>		
		</td>
	</tr>
	<%  '---- del (Rev 9.11.24) by y.ikematsu ----
		'end if %>

	<!--名称-->
	<tr height="24px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" nowrap>
			<label id="Meisyo"></label>
		</td>
			<% if (agintTenpoKbn = "1") then '【本部】%>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<div id="idMeisyo"></div></td>
			<% else '【店舗】%>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				&nbsp;<% = agstrTenpoNm %>
				<!--
				<input type="hidden" name="selTenpoList" value="<% = aglngTenpoCd %>">
				-->
				<input TYPE="hidden" name="rdoJyouken" value="0">
			<% end if %>
		</td>
	</tr>
	<tr>
		<td WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
			<font color="white">ソート順</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="0" name="SortJyun" id="rdoSortGyotai" checked>
				<label for="rdoSortGyotai">業態</label>						
			<input type="radio" value="1" name="SortJyun" id="rdoSortChiku">
				<label for="rdoSortChiku">地区</label>
			<input type="radio" value="2" name="SortJyun" id="rdoSortTenpo">
				<label for="rdoSortTenpo">店舗</label>
		</td>
	</tr>
	<!--発注分類-->
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="10px" nowrap>
			<font color="white">発注分類</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
			＊
			<input type="text" name="txtHachuNM" style="HEIGHT: 18px; WIDTH:	200px;">
			＊
		</td>
	</tr>
	
	</table>	
	</td>
	</tr>
	</table>	
											  
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="selKigyoList" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">
	<input type="hidden" name="hidShokuzaiCd">
	<input type="hidden" name="hidShokuzaiNm">
	<input type="hidden" name="hidGyoshokuCd">
	<input type="hidden" name="hidPhase" value="3">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidBtnMode" value>
	<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn%>">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidBtnAllFlg">
	<input type="hidden" name="hidFirstFlg" value="0">
	<input type="hidden" name="hidKidou" value="<%=agintKidouFlg%>">
	<input type="hidden" name="hidDate" value="<%=cstr(YEAR(NOW)) & CSTR(MONTH(NOW)) & CSTR(DAY(NOW))%>">
	
	<input type="hidden" name="hidFromGMF210" value="<%=Request("hidFromGMF210")%>">
	
	</form>
	</body>
	
	
	</html>
<%
call afInnerHTMLV()

End Sub

function afInnerHTMLV()
'************************************************************************
'*  関数名　　: function afInnerHTML() 
'*  機能概要　: 企業側起動時innerHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/30 Ver 001 版数を001とする  by 井上
'*            : 2009/11/25 Rev9.11.25 店舗検索ﾎﾞﾀﾝ追加 by 池松
'*            : Rev 11.12.27 店舗検索サブウィンドウの引数(店舗フラグ)を修正 by 田坂
'*            : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim apintIdx

%>
<script type="text/javascript">
<!--
function afInnerHTML(xFlg)
{
	var apstrHTML = "";
	//xFlg=0 店舗
	//xFlg=1 業態
					
	if(xFlg==0){
		//店舗選択時
		apstrHTML = '<select name="selTenpoList" style="WIDTH: 220px" multiple>'
		apstrHTML = apstrHTML + "<option value='NOSELECT' selected>選択なし</option>";
		<%	for apintIdx = 0 to (agintTenpoDataCnt -1) %>
			apstrHTML = apstrHTML + "<option value=<% = agstrTenpoDataTbl(0,apintIdx) %>><%=agstrTenpoDataTbl(1,apintIdx)%></option>";
		<%	next %>
		apstrHTML = apstrHTML + '</select>';
	// ---- add-sta (Rev 9.11.25) by y.ikematsu ----
	// 店舗検索ﾎﾞﾀﾝ追加
		apstrHTML = apstrHTML + "<INPUT type='button' value='店舗検索' name='btnSearchTenpo' style='HEIGHT: 22px; WIDTH: 90px' "
		
		if(<%=agintComType%> == "2"){
			// 仕入先ログイン時
			apstrHTML = apstrHTML + " onclick=asWindowChk();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList',frmKensaku.selKigyoNameList.value,'<%=agstrDateG_F%>','','0','','','4');"
		}else{
			// 店舗ログイン時
			apstrHTML = apstrHTML + " onclick=asWindowChk();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList','<%=aglngKigyoCd%>','<%=agstrDateG_F%>','','0','','','4');"
		}
		
		apstrHTML = apstrHTML + ">";
	// ---- add-end (Rev 9.11.25) by y.ikematsu ----
		idMeisyo.innerHTML  = apstrHTML;
	}else{
		//業態選択時
		apstrHTML = '<select name="selGyotaiList" style="WIDTH: 220px" multiple>'
		apstrHTML = apstrHTML + "<option value='NOSELECT' selected>選択なし</option>";
		<%	for apintIdx = 0 to (agintGyotaiDataCnt -1) %>
			apstrHTML = apstrHTML + "<option value=<% = agstrGyotaiDataTbl(0,apintIdx) %>><%=agstrGyotaiDataTbl(1,apintIdx)%></option>";
		<%	next %>
		apstrHTML = apstrHTML + '</select>'
		idMeisyo.innerHTML  = apstrHTML;

	}
    
}

//2013/05/16 add sato
function afGetCookie()
{
    //クッキー値セット
    //表示件数
    if (csGetCookie("selKensu") != '') {
        parent.fraKensaku.document.frmKensaku.selKensu.value = csGetCookie("selKensu");
    }
    

	//検索条件
	var xValue = csGetCookie("Jyoken_orderbookMS");

	if (xValue == "") {
		xValue = "1";
	}
		
	if (xValue == "1") {
	//業態
		frmKensaku.rdoJyouken.value = "1";
		parent.fraKensaku.document.frmKensaku.rdoJyouken[0].click();
	}else{
	//店舗
		frmKensaku.rdoJyouken.value = "0";
		parent.fraKensaku.document.frmKensaku.rdoJyouken[1].click();
	} 
}
function afSortJyunCheck(xFlg)
{
	//xFlg=0 店舗
	//xFlg=1 業態
	if(xFlg==0){
		frmKensaku.SortJyun[0].checked	= true;	
		frmKensaku.SortJyun[0].removeAttribute("disabled");
		frmKensaku.SortJyun[1].removeAttribute("disabled");
		frmKensaku.SortJyun[2].removeAttribute("disabled");}
	else{
		frmKensaku.SortJyun[0].checked	= true;	
		frmKensaku.SortJyun[0].removeAttribute("disabled");
		frmKensaku.SortJyun[1].setAttribute("disabled", true);
		frmKensaku.SortJyun[2].setAttribute("disabled", true);}
}					
-->
</script>
<%
end function

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/30 Ver 001 版数を001とする  by 井上
'************************************************************************
%>
	<script type="text/javascript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/20 Rev.9.11.20 新規作成 by 池松
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xintGetudoFlg
	Dim xstrKessanM
	Dim xstrKessanD
	Dim xstrGetudo
	Dim xstrSysDate
	Dim xstrDateG_T
	Dim xstrDateG_F
	Dim xlngKigyoCd
	
	afGetHiduke = false
	
	'起動区分により、企業CDを設定
	if  agintComType = 2 then
		'仕入先起動時 -- 選択ボックスの企業の1番目を対象
		xlngKigyoCd = agstrKigyoTbl(0,0)
	else
		'企業起動時 -- ログイン企業CDを対象
		xlngKigyoCd = aglngKigyoCd
	end if
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & xlngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gmf260")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 7
		exit function
	case SQL_SUCCESS
	end select

	'月度ﾌﾗｸﾞ
	xintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	xstrKessanM = right("00" & clng(apstrData(0,0)),2)
	xstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	call csGetGetudo(format(xstrSysDate,"yyyy/mm/dd"),xstrKessanD,xintGetudoFlg,xstrGetudo)
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,xstrDateG_F,xstrDateG_T)
	
	agstrDateG_F = xstrDateG_F
	afGetHiduke = true

End function
%>

<%
function afGetKigyoCd()
'************************************************************************
'*  関数名　　: function afGetKigyoCd() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/20 Rev.9.11.20 新規作成 by 池松
'************************************************************************

	afGetKigyoCd = false
	
	if agintComType = CON_SIIRE then '【仕入先】
	'仕入先
		'企業仕入先マスタからデータ取得
		agstrSql = "SELECT M_企業仕入先.企業CD,M_企業.企業略称 " _
					 & "FROM M_企業仕入先,M_企業 " _
					 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " AND " _
					 & "M_企業仕入先.企業CD = M_企業.企業CD " _
					 & "ORDER BY M_企業仕入先.企業CD"
				 
		agblnResultFlg = cfMkArraySearchData(agstrSql,agintKigyoCnt,agstrKigyoTbl,false)
		select case agblnResultFlg
		case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetKigyoCd(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmfa20")
			agintError = 99
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 7
			exit function
		case SQL_SUCCESS

		end select
	else
		agstrSql = "SELECT " & aglngKigyoCd & ",M_企業.企業略称 " _
					 & "FROM M_企業 " _
					 & "WHERE M_企業.企業CD = " & aglngKigyoCd
				 
		agblnResultFlg = cfMkArraySearchData(agstrSql,agintKigyoCnt,agstrKigyoTbl,false)
		select case agblnResultFlg
		case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetKigyoCd(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmfa20")
			agintError = 99
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 7
			exit function
		case SQL_SUCCESS

		end select
	end if
	
	afGetKigyoCd = true
	
End function
%>