<!-- Revision 8.12.4 const -->
<%
'************************************************************************
'*  ファイル名　  : quaritycommon.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 品質管理共通関数
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************

function cfInsMainData()
'************************************************************************
'*  関数名　　: cfInsMainData() 
'*  機能概要　: サービス情報ワーク登録
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xIdx
Dim xKensa
Dim xSonota
Dim xFlg 
	
	on error resume next 
	
	cfInsMainData = false
	
	'検査サービス
	xFlg = 0
	xKensa=Split(request("hidKensa"),", ")
	for xIdx = 0 to ubound(xKensa)
		if ccur(xKensa(xIdx))<>0 then
		
			if xFlg= 0 then
				xSql = "Delete from WBZ_品質管理依頼明細 "
				xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
				xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
				xSql = xSql & "  and 検査ﾌﾗｸﾞ=" & GCON_KENSAFLG_KENSA
				xSql = xSql & "  and 連番=" &  request("hidKensaRenban")
				
				objConn.EXECUTE xSql
				if err <> 0 then
					call csOutputLogTxt(err.number, "cfInsMainData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
					exit function
				end if
			end if

			xSql = "insert into WBZ_品質管理依頼明細 ("
			xSql = xSql & "SESSIONID,作成日時,検査ﾌﾗｸﾞ,連番,小分類CD "
			xSql = xSql & ") values ("
			xSql = xSql & "'" & apstrSessionId & "','" & apstrSysDate & "'," & GCON_KENSAFLG_KENSA & ","
			xSql = xSql & request("hidKensaRenban") & "," & xKensa(xIdx) & ")"
		
			objConn.EXECUTE xSql
			if err <> 0 then
				call csOutputLogTxt(err.number, "cfInsMainData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
				exit function
			end if
			
			xFlg=1
						
		end if			
	next
	
	if xFlg = 1 then
		xSql = "Delete from WBZ_品質管理依頼商品 "
		xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
		xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
		xSql = xSql & "  and 検査ﾌﾗｸﾞ=" & GCON_KENSAFLG_KENSA
		xSql = xSql & "  and 連番=" &  request("hidKensaRenban")
				
		objConn.EXECUTE xSql
		if err <> 0 then
			call csOutputLogTxt(err.number, "cfInsMainData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
			exit function
		end if	
		
		xSql = "insert into WBZ_品質管理依頼商品 ("
		xSql = xSql & "SESSIONID,作成日時,検査ﾌﾗｸﾞ,連番,商品名,ﾒｰｶｰ,備考,試料状態,試料返却,概算見積 "
		xSql = xSql & ") select "
		xSql = xSql & "'" & apstrSessionId & "','" & apstrSysDate & "'," & GCON_KENSAFLG_KENSA & ","
		xSql = xSql & request("hidKensaRenban") & ",'" & cfEscape(request("txtSyohinNm")) & "',"
		xSql = xSql & "'" & cfEscape(request("txtMaker")) & "','" & cfEscape(request("txtBiko")) & "',"
		xSql = xSql & "'" & request("rdoSiryoJyotai") & "','" & request("rdoSiryoHenkyaku") & "',isnull(sum(料金),0) "
		xSql = xSql & "from M_品質管理小分類 "
		xSql = xSql & "inner join WBZ_品質管理依頼明細"
		xSql = xSql & "  on M_品質管理小分類.小分類CD=WBZ_品質管理依頼明細.小分類CD "
		xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
		xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
		xSql = xSql & "  and 検査ﾌﾗｸﾞ=" & GCON_KENSAFLG_KENSA 
		xSql = xSql & "  and 連番=" &  request("hidKensaRenban")		
		
		objConn.EXECUTE xSql
		if err <> 0 then
			call csOutputLogTxt(err.number, "cfInsMainData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
			exit function
		end if
	end if
	
	'その他サービス
	xFlg = 0
	xSonota=Split(request("hidSonota"),", ")
	for xIdx = 0 to ubound(xSonota)
		if ccur(xSonota(xIdx))<>0 then

			if xFlg= 0 then
				xSql = "Delete from WBZ_品質管理依頼明細 "
				xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
				xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
				xSql = xSql & "  and 検査ﾌﾗｸﾞ=" & GCON_KENSAFLG_SONOTA
				xSql = xSql & "  and 連番=" &  request("hidSonotaRenban")
				
				objConn.EXECUTE xSql
				if err <> 0 then
					call csOutputLogTxt(err.number, "cfInsMainData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
					exit function
				end if
			end if		

			xSql = "insert into WBZ_品質管理依頼明細 ("
			xSql = xSql & "SESSIONID,作成日時,検査ﾌﾗｸﾞ,連番,小分類CD "
			xSql = xSql & ") values ("
			xSql = xSql & "'" & apstrSessionId & "','" & apstrSysDate & "'," & GCON_KENSAFLG_SONOTA & ","
			xSql = xSql & request("hidSonotaRenban")& "," & xSonota(xIdx) & ")"
		
			objConn.EXECUTE xSql
			if err <> 0 then
				call csOutputLogTxt(err.number, "cfInsMainData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
				exit function
			end if
			
			xFlg=1
						
		end if			
	next
	
	if xFlg = 1 then
	
		xSql = "Delete from WBZ_品質管理依頼商品 "
		xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
		xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
		xSql = xSql & "  and 検査ﾌﾗｸﾞ=" & GCON_KENSAFLG_SONOTA 
		xSql = xSql & "  and 連番=" &  request("hidSonotaRenban")
				
		objConn.EXECUTE xSql
		if err <> 0 then
			call csOutputLogTxt(err.number, "cfInsMainData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
			exit function
		end if		
	
		xSql = "insert into WBZ_品質管理依頼商品 ("
		xSql = xSql & "SESSIONID,作成日時,検査ﾌﾗｸﾞ,連番,要望内容,概算見積 "
		xSql = xSql & ") select "
		xSql = xSql & "'" & apstrSessionId & "','" & apstrSysDate & "'," & GCON_KENSAFLG_SONOTA & ","
		xSql = xSql & request("hidSonotaRenban") & ",'" & cfEscape(request("txtYobo")) & "',isnull(sum(料金),0) "
		xSql = xSql & "from M_品質管理小分類 "
		xSql = xSql & "inner join WBZ_品質管理依頼明細"
		xSql = xSql & "  on M_品質管理小分類.小分類CD=WBZ_品質管理依頼明細.小分類CD "
		xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
		xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
		xSql = xSql & "  and 検査ﾌﾗｸﾞ=" & GCON_KENSAFLG_SONOTA 
		xSql = xSql & "  and 連番=" &  request("hidSonotaRenban")
		
		objConn.EXECUTE xSql
		if err <> 0 then
			call csOutputLogTxt(err.number, "cfInsMainData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
			exit function
		end if
	end if	
	
	cfInsMainData = true

end function
%>
<%
function cfInsCustomerData()
'************************************************************************
'*  関数名　　: cfInsCustomerData() 
'*  機能概要　: 顧客情報ワーク登録
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xchkSeikyu

	cfInsCustomerData = false
	
	on error resume next 
	
	xSql = "Delete from WM_品質管理顧客 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"

	objConn.EXECUTE xSql
	if err <> 0 then
		call csOutputLogTxt(err.number, "cfInsCustomerData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
		exit function
	end if

	if trim(request("txtSeikyu"))="" then
		xchkSeikyu = 1
	else
		xchkSeikyu = cint(request("chkSeikyu"))		
	end if

	xSql ="insert into WM_品質管理顧客 ("
	xSql = xSql & "SESSIONID,作成日時,顧客CD,ﾊﾟｽﾜｰﾄﾞ,"
	xSql = xSql & "会社名,会社名ｶﾅ,郵便番号,都道府県,住所1,住所2,ﾒｰﾙｱﾄﾞﾚｽ,TEL,FAX,"
	xSql = xSql & "担当者名,所属,役職,請求先ﾌﾗｸﾞ,請求先"
	xSql = xSql & ") values ("
	xSql = xSql & "'" & apstrSessionId & "','" & apstrSysDate & "','" & request("hidCustomerCd") & "','" & request("hidPassword") & "',"
	xSql = xSql & "'" & cfEscape(request("txtCompanyNm")) & "','"  & cfEscape(request("txtCompanyNmKana")) & "',"
	xSql = xSql & "'" & request("txtZipCd1") & "-" & request("txtZipCd2") & "','" & request("selKen") & "',"
	xSql = xSql & "'" & cfEscape(request("txtAddress1")) & "','" & cfEscape(request("txtAddress2")) & "',"
	xSql = xSql & "'" & request("txtMail") & "','" & request("txtTel") & "','" & request("txtFax") & "',"
	xSql = xSql & "'" & cfEscape(request("txtTantoNm")) & "','" & cfEscape(request("txtTantoSyozoku")) & "',"
	xSql = xSql & "'" & cfEscape(request("txtTantoYakusyoku")) & "','" & xchkSeikyu & "','" & cfEscape(request("txtSeikyu")) & "') "

	objConn.EXECUTE xSql
	if err <> 0 then
		call csOutputLogTxt(err.number, "cfInsCustomerData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
		exit function
	end if
	
	cfInsCustomerData = true

end function
%>
<%
function cfInsDeliveryData()
'************************************************************************
'*  関数名　　: cfInsDeliveryData() 
'*  機能概要　: 納品情報ワーク登録
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql

	cfInsDeliveryData = false
	
	on error resume next 
	
	xSql = "Delete from WBZ_品質管理依頼 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"

	objConn.EXECUTE xSql
	if err <> 0 then
		call csOutputLogTxt(err.number, "cfInsCustomerData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
		exit function
	end if

	xSql ="insert into WBZ_品質管理依頼 ("
	xSql = xSql & "SESSIONID,作成日時,顧客CD,"
	xSql = xSql & "受付日,依頼目的,依頼目的備考,希望納期日,希望納期時間,結果速報,"
	xSql = xSql & "検査証発送,検査証発送備考,検査証発送着日,検査証発行単位,検査証発行単位備考,"
	xSql = xSql & "発行部数,備考 "
	xSql = xSql & ") values ("
	xSql = xSql & "'" & apstrSessionId & "','" & apstrSysDate & "','',"
	xSql = xSql & "'" & left(apstrSysDate,10) & "','" & request("rdoAim") & "','" & cfEscape(request("txtAim")) & "',"
	xSql = xSql & "'" & request("selNoukiYear") & "/" & right("0" & request("selNoukiMonth"),2) & "/" & right("0" & request("selNoukiDay"),2) & "',"
	xSql = xSql & "'" & right("0" & request("selNoukiTime"),2) & "','" & request("rdoSokuhou") & "',"
	xSql = xSql & "'" & request("rdoHassou") & "','"  & cfEscape(request("txtHassou")) & "',"
	xSql = xSql & "'" & request("selChakubiYear") & "/" & right("0" & request("selChakubiMonth"),2) & "/" & right("0" & request("selChakubiDay"),2) & "',"
	xSql = xSql & "'" & request("rdoHakkouTani") & "','" & cfEscape(request("txtHakkouTani")) & "',"
	xSql = xSql &  cfEscape(request("txtBusuu")) & ",'" & cfEscape(request("txtBiko")) & "')"
	
	objConn.EXECUTE xSql
	if err <> 0 then
		call csOutputLogTxt(err.number, "cfInsDeliveryData(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
		exit function
	end if
	
	cfInsDeliveryData = true

end function
%>
<%
function csCreatePassword(ByVal vLength)
'************************************************************************
'*  関数名　　: csCreatePassword() 
'*  機能概要　: パスワード（ランダムな文字列）を生成
'*  引数　　　: vLength文字列の長さ
'*  戻り値　　: 文字列
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xPassword
Dim xPartPass
Dim xIdx
Dim intNum
Dim intUpper
Dim intLower
Dim intRand

	xPassword = ""
	Randomize
	For xIdx = 1 to vLength
	  intNum = Int(10 * Rnd + 48)
	  intUpper = Int(26 * Rnd + 65)
	  intLower = Int(26 * Rnd + 97)
	  intRand = Int(3 * Rnd + 1)
	  Select Case intRand
	    Case 1
	      xPartPass = Chr(intNum)
	    Case 2
	      xPartPass = Chr(intUpper)
	    Case 3
	      xPartPass = Chr(intLower)
	    End Select
	  xPassword = xPassword & xPartPass
	  
	  csCreatePassword = xPassword
	  
	Next

end function
%>
<%
function cfCheckPassword(ByVal vCd,ByVal vPassword)
'************************************************************************
'*  関数名　　: cfCheckPassword() 
'*  機能概要　: お客様番号、パスワード照合
'*  引数　　　: vCd            お客様番号
'*      　　　: vPassword      パスワード
'*  戻り値　　: true 成功 ; false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql 
Dim xTemp()
Dim xCnt

	cfCheckPassword = false
	
	xSql = "select ﾊﾟｽﾜｰﾄﾞ "
	xSql = xSql & "from M_品質管理顧客 "
	xSql = xSql & "where 顧客CD='" & vCd & "'"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "cfCheckPassword(quaritycommon.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		exit function
	case SQL_SUCCESS
		'ﾊﾟｽﾜｰﾄﾞ照合
		if trim(xTemp(0,0)) <> trim(vPassword) then
			exit function
		end if	
	end select
	
	cfCheckPassword = true

end function
%>
<%
function cfGetKen()
'************************************************************************
'*  関数名　　: cfGetKen() 
'*  機能概要　: 都道府県データ取得
'*  引数　　　: なし
'*  戻り値　　: true 成功 ; false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql

	on error resume next
	
	cfGetKen = false

	xSql = "select left(着店CD,2),県名 "
	xSql = xSql & "  from (select 着店CD,"
	xSql = xSql & "   case when right(left(上位住所,4),1)='県' then left(上位住所,4) else left(上位住所,3) end as 県名 "
	xSql = xSql & "  from M_住所) as WM_住所 "
	xSql = xSql & "   group by left(着店CD,2),県名"
	xSql = xSql & "   order by left(着店CD,2)"

	Select Case cfMkArraySearchData(xSql,apintKenCnt,apstrKen,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "cfGetKen(service.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_common")	
		exit function
	case SQL_DATA_NONE
		exit function
	end select
	cfGetKen = true

end function
%>
<%
sub csFuncToHankakuKana()
'************************************************************************
'*  関数名　　: csFuncToHankakuKana() 
'*  機能概要　: 全角カナ→半角カナ
'*  引数　　　: なし
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
function csFuncToHankakuKana(vTextbox){
	
	//配列を用意する
	hankaku = new Array("ｶﾞ", "ｷﾞ", "ｸﾞ", "ｹﾞ", "ｺﾞ", "ｻﾞ", "ｼﾞ", "ｽﾞ", "ｾﾞ", "ｿﾞ", "ﾀﾞ", "ﾁﾞ", "ﾂﾞ", "ﾃﾞ", "ﾄﾞ", "ﾊﾞ", "ﾊﾟ", "ﾋﾞ", "ﾋﾟ", "ﾌﾞ", "ﾌﾟ", "ﾍﾞ", "ﾍﾟ", "ﾎﾞ", "ﾎﾟ", "ｳﾞ", "ｧ", "ｱ", "ｨ", "ｲ", "ｩ", "ｳ", "ｪ", "ｴ", "ｫ", "ｵ", "ｶ", "ｷ", "ｸ", "ｹ", "ｺ", "ｻ", "ｼ", "ｽ", "ｾ", "ｿ", "ﾀ", "ﾁ", "ｯ", "ﾂ", "ﾃ", "ﾄ", "ﾅ", "ﾆ", "ﾇ", "ﾈ", "ﾉ", "ﾊ", "ﾋ", "ﾌ", "ﾍ", "ﾎ", "ﾏ", "ﾐ", "ﾑ", "ﾒ", "ﾓ", "ｬ", "ﾔ", "ｭ", "ﾕ", "ｮ", "ﾖ", "ﾗ", "ﾘ", "ﾙ", "ﾚ", "ﾛ", "ﾜ", "ｦ", "ﾝ", "｡", "｢", "｣", "､", "･", "ｰ", "ﾞ", "ﾟ");
	zenkaku  = new Array("ガ", "ギ", "グ", "ゲ", "ゴ", "ザ", "ジ", "ズ", "ゼ", "ゾ", "ダ", "ヂ", "ヅ", "デ", "ド", "バ", "パ", "ビ", "ピ", "ブ", "プ", "ベ", "ペ", "ボ", "ポ", "ヴ", "ァ", "ア", "ィ", "イ", "ゥ", "ウ", "ェ", "エ", "ォ", "オ", "カ", "キ", "ク", "ケ", "コ", "サ", "シ", "ス", "セ", "ソ", "タ", "チ", "ッ", "ツ", "テ", "ト", "ナ", "ニ", "ヌ", "ネ", "ノ", "ハ", "ヒ", "フ", "ヘ", "ホ", "マ", "ミ", "ム", "メ", "モ", "ャ", "ヤ", "ュ", "ユ", "ョ", "ヨ", "ラ", "リ", "ル", "レ", "ロ", "ワ", "ヲ", "ン", "。", "「", "」", "、", "・", "ー", "゛", "゜");
	thismoji = vTextbox.value; // 文字を取得
	//変換開始
	for (i=0; i<=88; i++) { 
		while (thismoji.indexOf(zenkaku[i])>= 0){
			thismoji = thismoji.replace(zenkaku[i], hankaku[i]); 
		}
	}
	vTextbox.value=thismoji;

}
<%	
end sub
%>
<% 
sub csFuncChkTelNo()
'************************************************************************
'*  関数名　　: csFuncChkTelNo()
'*  版数　　　: 001
'*  機能概要　: 電話番号チェックを行う
'*  引数　　　: txtBox テキストボックス名
'*  戻り値　　: true チェックOK ; false 不正
'*  備考　　　:
'*  更新履歴　: 2001/03/06 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
function csFuncChkTelNo(txtBox)
{
	var txt;
	var xValue=txtBox.value;
	var i;
	
	txt = "0123456789-";
	cnt = 0;
	for(i=0; i<xValue.length; i++){ 
		if (escape(xValue.charAt(i)).length >= 4){
			if(txt.indexOf(xValue.charAt(i),0) == -1){
				alert("電話番号が不正です");
				txtBox.focus(); 
				return false;
			}
		}
	}
	return true;
}
<%	
end sub
%>
<%
function cfEscape(vStr)
'************************************************************************
'*  関数名　　: cfEscape() 
'*  機能概要　: ['][""]を除外
'*  引数　　　: なし
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
	
	cfEscape = replace(replace(vStr,"""",""),"'","")

end function
%>