<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td align="center">
        <span style="color: red; font-weight: bold;">
			<%
			If apintDefault_ErrCd <> 0 Then
				Select Case apintDefault_ErrCd
					Case P_CON_ERROR_CODE_JUCHUKIHON_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "受注基本"))
					
					Case P_CON_ERROR_CODE_KIGYO_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "企業"))

'					Case P_CON_ERROR_CODE_GYOTAI_NONE
'						Response.Write(Replace(MSG_INF005, "{0}", "業態"))
'					Case P_CON_ERROR_CODE_TENPO_NONE
'						Response.Write(Replace(MSG_INF005, "{0}", "店舗"))

				    Case P_CON_ERROR_CODE_DISPKOUMOKU_NONE
						Response.Write(Replace(MSG_INF005, "{0}", "企業食材一覧表示項目"))

				    Case P_CON_ERROR_CODE_DAIBUNRUI_NONE
				        Response.Write(Replace(MSG_INF005, "{0}", "大分類"))

				    Case P_CON_ERROR_CODE_SHOKUZAI_DELETED_DISPLAY
				    	Response.Write("業者食材コード「" & apstrGyoshaShokuzaiCd & "」は、他のユーザーによりデータが削除されています。")  

				    Case P_CON_ERROR_CODE_UNAVAIRABLE_FOR_TOUROKURULE
				        Response.Write("食材登録ルール設定により、食材の新規登録ができません。") 

				    
				    Case P_CON_ERROR_CODE_SOUBAHIN_UNAVAIRABLE
				        Response.Write("相場品使用区分が「使用不可」のため「相場品」の登録はできません。")
				    
				    Case P_CON_ERROR_CODE_GYOSHASHOKUZAI_REGISTERED
				        Response.Write("業者コード「" & aplngLogonShiiresakiCd & "」・" & _
									   "業者食材コード「" & apstrGyoshaShokuzaiCd & "」・" & _
									   "企業コード「" & aplngKigyoCd & "」は、<br>" & _
									   "すでに登録済みです。")
					
					Case P_CON_ERROR_CODE_AUTONUMBERING_KETA
					    Response.Write("食材登録ルールによる企業食材コードの自動付番にてルールエラーが発生しました。<br>" & _
					                   "（桁数オーバー　自動付番コード：" & apstrKigyoShokuzaiCd_Confirm & "）<br>" &_
					                   "食材登録ルールを見直してください。")
					
					Case P_CON_ERROR_CODE_AUTONUMBERING_RANGE
					    Response.Write("食材登録ルールによる企業食材コードの自動付番にてルールエラーが発生しました。<br>" & _
					                   "（使用コード範囲外　自動付番コード：" & apstrKigyoShokuzaiCd_Confirm & "）<br>" &_
					                   "食材登録ルールを見直してください。")
					                   
					Case P_CON_ERROR_CODE_REGISTRULE_KETA
					    Response.Write("食材登録ルール設定の桁数" & apRegistRule.intKigyoShokuzaiCdKetasu & "桁以上の値が入力されています。（※頭文字込み）")
					
					Case P_CON_ERROR_CODE_REGISTRULE_RANGE
					    Response.Write("食材登録ルール設定の使用コード範囲外のコードが入力されています。")
					
					Case P_CON_ERROR_CODE_KIGYOSHOKUZAI_REGISTERED
					    Response.Write("業者コード「" & aplngLogonShiiresakiCd & "」・" & _
									   "企業食材コード（発注側）「" & apstrKigyoShokuzaiCd_Confirm & "」・" & _
									   "企業コード「" & aplngKigyoCd & "」は、<br>" & _
									   "すでに登録があります。")
					
					Case P_CON_ERROR_CODE_SHOKUZAI_DELETED_TOUROKU
					    Response.Write("業者コード「" & aplngLogonShiiresakiCd & "」・" & _
									   "業者食材コード「" & apstrGyoshaShokuzaiCd & "」・" & _
									   "企業コード「" & aplngKigyoCd & "」は、<br>" & _
									   "他のユーザによりすでにデータが削除されています。")
					
					Case P_CON_ERROR_CODE_UPDATED_BY_KIGYO
					    Response.Write("他のユーザからの更新があった為、更新できません。")
					    
					Case P_CON_ERROR_CODE_USED_BY_KIGYO
					    Response.Write("企業食材で使用中のため削除できません。")
					
					Case P_CON_ERROR_CODE_EXIST_SHIMEMAE_DATA
					    Response.Write("変更前の配送パターンで、発注締前のデータが存在します。<br>" & _
									      "変更を登録する場合は、対象データを０訂正して下さい。<br>" & _
									      "＜対象の配送パターン＞<br>" & aparrShiireTbl)
					
					Case P_CON_ERROR_CODE_AUTONUMBERING_CODE_NONE
					    Response.Write("企業食材コードが使用コード最大値まで使用されています。自動付番出来ません。<br>" & _
									   "食材登録ルールを見直してください。")
					
					Case P_CON_ERROR_CODE_AUTONUMBERING_REGISTERED
					    Response.Write("自動付番した企業食材コード「" & apstrKigyoShokuzaiCd_Confirm & "」が他のユーザにより先に登録されました。<br>" & _
									   "企業食材コードが使用コード最大値まで使用されています。自動付番出来ません。<br>" & _
									   "食材登録ルールを見直してください。")
									   
					Case P_CON_ERROR_CODE_SYOHIN_INFO_UNAVAIRABLE
					    Response.Write("関連商品情報で関連付けできない商品が選択されています。<br>" & _
									   "関連削除ボタンを押してください。")
									   
					Case P_CON_ERROR_CODE_SYOHIN_INFO_UNAVAIRABLE_BY_ALLKIGYO
					    Response.Write("関連商品情報で全企業と関連付けできない商品が選択されています。<br>" & _
									   "「企業毎」に変更するか、関連削除ボタンを押してください。")
					
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
		<br></span>
	</td>
</tr>
</table>
