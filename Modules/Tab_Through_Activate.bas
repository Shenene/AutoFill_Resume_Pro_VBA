Attribute VB_Name = "Tab_Through_Activate"
Public Sub HandleKeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer, ByVal CurrentControl As String, ByVal ActiveSheetName As String)
    ' Only handle Tab (vbKeyTab) and Down arrow (vbKeyDown) keys for navigation, NOT the Enter key
    If KeyCode = vbKeyTab Or KeyCode = vbKeyDown Then
        Select Case ActiveSheetName
            ' Dashboard sheet logic
            Case "Dashboard"
                Select Case CurrentControl
                    Case "FullName_Dashboard"
                        Sheet13.ProfessionalTitle_Dashboard.Activate
                    Case "ProfessionalTitle_Dashboard"
                        Sheet13.Phone_Dashboard.Activate
                    Case "Phone_Dashboard"
                        Sheet13.Email_Dashboard.Activate
                    Case "Email_Dashboard"
                        Sheet13.Location_Dashboard.Activate
                    Case "Location_Dashboard"
                        Sheet13.LinkedIn_Dashboard.Activate
                    Case "LinkedIn_Dashboard"
                        Sheet13.FullName_Dashboard.Activate ' Loops back
                End Select

            ' A4_Form_ProfessionalInfo logic
            Case "A4_Form_ProfessionalInfo"
                Select Case CurrentControl
                    Case "TextBox_ProfessionalSummary"
                        Sheet19.TextBox_Cert_1.Activate
                    Case "TextBox_Cert_1"
                        Sheet19.TextBox_Major_1.Activate
                    Case "TextBox_Major_1"
                        Sheet19.TextBox_College_1.Activate
                    Case "TextBox_College_1"
                        Sheet19.TextBox_Year_Year_1.Activate
                    Case "TextBox_Year_Year_1"
                        Sheet19.TextBox_Cert_2.Activate
                    Case "TextBox_Cert_2"
                        Sheet19.TextBox_Major_2.Activate
                    Case "TextBox_Major_2"
                        Sheet19.TextBox_College_2.Activate
                    Case "TextBox_College_2"
                        Sheet19.TextBox_Year_Year_2.Activate
                    Case "TextBox_Year_Year_2" ' Loops back to start or ends
                        Sheet19.TextBox_ProfessionalSummary.Activate
                End Select
                
                ' A4_Form_Skills logic
            Case "A4_Form_Skills"
                Select Case CurrentControl
                    Case "TextBox_Pro_Skill_1"
                        Sheet20.TextBox_Pro_Skill_2.Activate
                    Case "TextBox_Pro_Skill_2"
                        Sheet20.TextBox_Pro_Skill_3.Activate
                    Case "TextBox_Pro_Skill_3"
                        Sheet20.TextBox_Pro_Skill_4.Activate
                    Case "TextBox_Pro_Skill_4"
                        Sheet20.TextBox_Pro_Skill_5.Activate
                    Case "TextBox_Pro_Skill_5"
                        Sheet20.TextBox_Pro_Skill_6.Activate
                    Case "TextBox_Pro_Skill_6"
                        Sheet20.TextBox_Pro_Skill_7.Activate
                    Case "TextBox_Pro_Skill_7"
                        Sheet20.TextBox_Pro_Skill_8.Activate
                    Case "TextBox_Pro_Skill_8"
                        Sheet20.TextBox_Pro_Skill_9.Activate
                    Case "TextBox_Pro_Skill_9"
                        Sheet20.TextBox_Pro_Skill_10.Activate
                    Case "TextBox_Pro_Skill_10"
                        Sheet20.TextBox_Pro_Skill_11.Activate
                    Case "TextBox_Pro_Skill_11"
                        Sheet20.TextBox_Pro_Skill_12.Activate
                    Case "TextBox_Pro_Skill_12"
                        Sheet20.TextBox_Pro_Skill_13.Activate
                    Case "TextBox_Pro_Skill_13"
                        Sheet20.TextBox_Pro_Skill_14.Activate
                    Case "TextBox_Pro_Skill_14"
                        Sheet20.TextBox_Tech_Skill_1.Activate
                    Case "TextBox_Tech_Skill_1"
                        Sheet20.TextBox_Tech_Skill_2.Activate
                    Case "TextBox_Tech_Skill_2"
                        Sheet20.TextBox_Tech_Skill_3.Activate
                    Case "TextBox_Tech_Skill_3"
                        Sheet20.TextBox_Tech_Skill_4.Activate
                    Case "TextBox_Tech_Skill_4"
                        Sheet20.TextBox_Tech_Skill_5.Activate
                    Case "TextBox_Tech_Skill_5"
                        Sheet20.TextBox_Tech_Skill_6.Activate
                    Case "TextBox_Tech_Skill_6"
                        Sheet20.TextBox_Tech_Skill_7.Activate
                    Case "TextBox_Tech_Skill_7"
                        Sheet20.TextBox_Tech_Skill_8.Activate
                    Case "TextBox_Tech_Skill_8"
                        Sheet20.TextBox_Tech_Skill_9.Activate
                    Case "TextBox_Tech_Skill_9"
                        Sheet20.TextBox_Tech_Skill_10.Activate
                    Case "TextBox_Tech_Skill_10"
                        Sheet20.TextBox_Tech_Skill_11.Activate
                    Case "TextBox_Tech_Skill_11"
                        Sheet20.TextBox_Tech_Skill_12.Activate
                    Case "TextBox_Tech_Skill_12"
                        Sheet20.TextBox_Tech_Skill_13.Activate
                    Case "TextBox_Tech_Skill_13"
                        Sheet20.TextBox_Tech_Skill_14.Activate
                    Case "TextBox_Tech_Skill_14" ' Loops back to start or ends
                        Sheet20.TextBox_Pro_Skill_1.Activate
                End Select
                
                ' A4_Form_WorkExperience logic
            Case "A4_Form_WorkExperience"
                Select Case CurrentControl
                    Case "TextBox_PositionTitle_1"
                        Sheet29.TextBox_Company_1.Activate
                    Case "TextBox_Company_1"
                        Sheet29.TextBox_Location_1.Activate
                    Case "TextBox_Location_1"
                        Sheet29.TextBox_Year_1.Activate
                    Case "TextBox_Year_1"
                        Sheet29.TextBox_WorkExperience_1.Activate
                    Case "TextBox_WorkExperience_1"
                        Sheet29.TextBox_PositionTitle_2.Activate
                    Case "TextBox_PositionTitle_2"
                        Sheet29.TextBox_Company_2.Activate
                    Case "TextBox_Company_2"
                        Sheet29.TextBox_Location_2.Activate
                    Case "TextBox_Location_2"
                        Sheet29.TextBox_Year_2.Activate
                    Case "TextBox_Year_2"
                        Sheet29.TextBox_WorkExperience_2.Activate
                    Case "TextBox_WorkExperience_2" ' Loops back to start or ends
                        Sheet29.TextBox_PositionTitle_1.Activate
                End Select
                
                ' USLetter_Form_ProfessionalInfo logic
            Case "USLetter_Form_ProfessionalInfo"
                Select Case CurrentControl
                    Case "TextBox_ProfessionalSummary"
                        Sheet21.TextBox_Cert_1.Activate
                    Case "TextBox_Cert_1"
                        Sheet21.TextBox_Major_1.Activate
                    Case "TextBox_Major_1"
                        Sheet21.TextBox_College_1.Activate
                    Case "TextBox_College_1"
                        Sheet21.TextBox_Year_Year_1.Activate
                    Case "TextBox_Year_Year_1"
                        Sheet21.TextBox_Cert_2.Activate
                    Case "TextBox_Cert_2"
                        Sheet21.TextBox_Major_2.Activate
                    Case "TextBox_Major_2"
                        Sheet21.TextBox_College_2.Activate
                    Case "TextBox_College_2"
                        Sheet21.TextBox_Year_Year_2.Activate
                    Case "TextBox_Year_Year_2" ' Loops back to start or ends
                        Sheet21.TextBox_ProfessionalSummary.Activate
                End Select
                
                ' USLetter_Form_Skills logic
            Case "USLetter_Form_Skills"
                Select Case CurrentControl
                    Case "TextBox_Pro_Skill_1"
                        Sheet24.TextBox_Pro_Skill_2.Activate
                    Case "TextBox_Pro_Skill_2"
                        Sheet24.TextBox_Pro_Skill_3.Activate
                    Case "TextBox_Pro_Skill_3"
                        Sheet24.TextBox_Pro_Skill_4.Activate
                    Case "TextBox_Pro_Skill_4"
                        Sheet24.TextBox_Pro_Skill_5.Activate
                    Case "TextBox_Pro_Skill_5"
                        Sheet24.TextBox_Pro_Skill_6.Activate
                    Case "TextBox_Pro_Skill_6"
                        Sheet24.TextBox_Pro_Skill_7.Activate
                    Case "TextBox_Pro_Skill_7"
                        Sheet24.TextBox_Pro_Skill_8.Activate
                    Case "TextBox_Pro_Skill_8"
                        Sheet24.TextBox_Pro_Skill_9.Activate
                    Case "TextBox_Pro_Skill_9"
                        Sheet24.TextBox_Pro_Skill_10.Activate
                    Case "TextBox_Pro_Skill_10"
                        Sheet24.TextBox_Pro_Skill_11.Activate
                    Case "TextBox_Pro_Skill_11"
                        Sheet24.TextBox_Pro_Skill_12.Activate
                    Case "TextBox_Pro_Skill_12"
                        Sheet24.TextBox_Tech_Skill_1.Activate
                    Case "TextBox_Tech_Skill_1"
                        Sheet24.TextBox_Tech_Skill_2.Activate
                    Case "TextBox_Tech_Skill_2"
                        Sheet24.TextBox_Tech_Skill_3.Activate
                    Case "TextBox_Tech_Skill_3"
                        Sheet24.TextBox_Tech_Skill_4.Activate
                    Case "TextBox_Tech_Skill_4"
                        Sheet24.TextBox_Tech_Skill_5.Activate
                    Case "TextBox_Tech_Skill_5"
                        Sheet24.TextBox_Tech_Skill_6.Activate
                    Case "TextBox_Tech_Skill_6"
                        Sheet24.TextBox_Tech_Skill_7.Activate
                    Case "TextBox_Tech_Skill_7"
                        Sheet24.TextBox_Tech_Skill_8.Activate
                    Case "TextBox_Tech_Skill_8"
                        Sheet24.TextBox_Tech_Skill_9.Activate
                    Case "TextBox_Tech_Skill_9"
                        Sheet24.TextBox_Tech_Skill_10.Activate
                    Case "TextBox_Tech_Skill_10"
                        Sheet24.TextBox_Tech_Skill_11.Activate
                    Case "TextBox_Tech_Skill_11"
                        Sheet24.TextBox_Tech_Skill_12.Activate
                    Case "TextBox_Tech_Skill_12" ' Loops back to start or ends
                        Sheet24.TextBox_Pro_Skill_1.Activate
                End Select
                
                ' USLetter_Form_WorkExperience logic
            Case "USLetter_Form_WorkExperience"
                Select Case CurrentControl
                    Case "TextBox_PositionTitle_1"
                        Sheet30.TextBox_Company_1.Activate
                    Case "TextBox_Company_1"
                        Sheet30.TextBox_Location_1.Activate
                    Case "TextBox_Location_1"
                        Sheet30.TextBox_Year_1.Activate
                    Case "TextBox_Year_1"
                        Sheet30.TextBox_WorkExperience_1.Activate
                    Case "TextBox_WorkExperience_1"
                        Sheet30.TextBox_PositionTitle_2.Activate
                    Case "TextBox_PositionTitle_2"
                        Sheet30.TextBox_Company_2.Activate
                    Case "TextBox_Company_2"
                        Sheet30.TextBox_Location_2.Activate
                    Case "TextBox_Location_2"
                        Sheet30.TextBox_Year_2.Activate
                    Case "TextBox_Year_2"
                        Sheet30.TextBox_WorkExperience_2.Activate
                    Case "TextBox_WorkExperience_2" ' Loops back to start or ends
                        Sheet30.TextBox_PositionTitle_1.Activate
                End Select
                
                ' A4_CoverLetter_Info logic
            Case "A4_CoverLetter_Info"
                Select Case CurrentControl
                    Case "TextBox_Date"
                        Sheet22.TextBox_HiringManagerName.Activate
                    Case "TextBox_HiringManagerName"
                        Sheet22.TextBox_CompanyName.Activate
                    Case "TextBox_CompanyName"
                        Sheet22.TextBox_CompanyAddress.Activate
                    Case "TextBox_CompanyAddress"
                        Sheet22.TextBox_City.Activate
                    Case "TextBox_City"
                        Sheet22.TextBox_HiringManager_Last_Name.Activate
                    Case "TextBox_HiringManager_Last_Name"
                        Sheet22.TextBox_BodyText.Activate
                    Case "TextBox_BodyText"
                        Sheet22.TextBox_Your_FullName.Activate
                    Case "TextBox_Your_FullName" ' Loops back to start or ends
                        Sheet22.TextBox_Date.Activate
                End Select
                
                ' US_CoverLetter_Info logic
            Case "US_CoverLetter_Info"
                Select Case CurrentControl
                    Case "TextBox_Date"
                        Sheet23.TextBox_HiringManagerName.Activate
                    Case "TextBox_HiringManagerName"
                        Sheet23.TextBox_CompanyName.Activate
                    Case "TextBox_CompanyName"
                        Sheet23.TextBox_CompanyAddress.Activate
                    Case "TextBox_CompanyAddress"
                        Sheet23.TextBox_City.Activate
                    Case "TextBox_City"
                        Sheet23.TextBox_HiringManager_Last_Name.Activate
                    Case "TextBox_HiringManager_Last_Name"
                        Sheet23.TextBox_BodyText.Activate
                    Case "TextBox_BodyText"
                        Sheet23.TextBox_Your_FullName.Activate
                    Case "TextBox_Your_FullName" ' Loops back to start or ends
                        Sheet23.TextBox_Date.Activate
                End Select
                
                ' A4_Reference_Info logic
            Case "A4_Reference_Info"
                Select Case CurrentControl
                    Case "TextBox_ReferenceName_1"
                        Sheet26.TextBox_PositionTitle_1.Activate
                    Case "TextBox_PositionTitle_1"
                        Sheet26.TextBox_Organization_1.Activate
                    Case "TextBox_Organization_1"
                        Sheet26.TextBox_PhoneNo_1.Activate
                    Case "TextBox_PhoneNo_1"
                        Sheet26.TextBox_Email_1.Activate
                    Case "TextBox_Email_1"
                        Sheet26.TextBox_ReferenceName_2.Activate
                    Case "TextBox_ReferenceName_2"
                        Sheet26.TextBox_PositionTitle_2.Activate
                    Case "TextBox_PositionTitle_2"
                        Sheet26.TextBox_Organization_2.Activate
                    Case "TextBox_Organization_2"
                        Sheet26.TextBox_PhoneNo_2.Activate
                    Case "TextBox_PhoneNo_2"
                        Sheet26.TextBox_Email_2.Activate
                    Case "TextBox_Email_2"
                        Sheet26.TextBox_ReferenceName_3.Activate
                    Case "TextBox_ReferenceName_3"
                        Sheet26.TextBox_PositionTitle_3.Activate
                    Case "TextBox_PositionTitle_3"
                        Sheet26.TextBox_Organization_3.Activate
                    Case "TextBox_Organization_3"
                        Sheet26.TextBox_PhoneNo_3.Activate
                    Case "TextBox_PhoneNo_3"
                        Sheet26.TextBox_Email_3.Activate
                    Case "TextBox_Email_3"
                        Sheet26.TextBox_ReferenceName_4.Activate
                    Case "TextBox_ReferenceName_4"
                        Sheet26.TextBox_PositionTitle_4.Activate
                    Case "TextBox_PositionTitle_4"
                        Sheet26.TextBox_Organization_4.Activate
                    Case "TextBox_Organization_4"
                        Sheet26.TextBox_PhoneNo_4.Activate
                    Case "TextBox_PhoneNo_4"
                        Sheet26.TextBox_Email_4.Activate
                    Case "TextBox_Email_4"
                        Sheet26.TextBox_ReferenceName_5.Activate
                    Case "TextBox_ReferenceName_5"
                        Sheet26.TextBox_PositionTitle_5.Activate
                    Case "TextBox_PositionTitle_5"
                        Sheet26.TextBox_Organization_5.Activate
                    Case "TextBox_Organization_5"
                        Sheet26.TextBox_PhoneNo_5.Activate
                    Case "TextBox_PhoneNo_5"
                        Sheet26.TextBox_Email_5.Activate
                    Case "TextBox_Email_5" ' Loops back to start or ends
                        Sheet26.TextBox_ReferenceName_1.Activate
                End Select
                
                ' USLetter_Reference_Info logic
            Case "USLetter_Reference_Info"
                Select Case CurrentControl
                    Case "TextBox_ReferenceName_1"
                        Sheet28.TextBox_PositionTitle_1.Activate
                    Case "TextBox_PositionTitle_1"
                        Sheet28.TextBox_Organization_1.Activate
                    Case "TextBox_Organization_1"
                        Sheet28.TextBox_PhoneNo_1.Activate
                    Case "TextBox_PhoneNo_1"
                        Sheet28.TextBox_Email_1.Activate
                    Case "TextBox_Email_1"
                        Sheet28.TextBox_ReferenceName_2.Activate
                    Case "TextBox_ReferenceName_2"
                        Sheet28.TextBox_PositionTitle_2.Activate
                    Case "TextBox_PositionTitle_2"
                        Sheet28.TextBox_Organization_2.Activate
                    Case "TextBox_Organization_2"
                        Sheet28.TextBox_PhoneNo_2.Activate
                    Case "TextBox_PhoneNo_2"
                        Sheet28.TextBox_Email_2.Activate
                    Case "TextBox_Email_2"
                        Sheet28.TextBox_ReferenceName_3.Activate
                    Case "TextBox_ReferenceName_3"
                        Sheet28.TextBox_PositionTitle_3.Activate
                    Case "TextBox_PositionTitle_3"
                        Sheet28.TextBox_Organization_3.Activate
                    Case "TextBox_Organization_3"
                        Sheet28.TextBox_PhoneNo_3.Activate
                    Case "TextBox_PhoneNo_3"
                        Sheet28.TextBox_Email_3.Activate
                    Case "TextBox_Email_3"
                        Sheet28.TextBox_ReferenceName_4.Activate
                    Case "TextBox_ReferenceName_4"
                        Sheet28.TextBox_PositionTitle_4.Activate
                    Case "TextBox_PositionTitle_4"
                        Sheet28.TextBox_Organization_4.Activate
                    Case "TextBox_Organization_4"
                        Sheet28.TextBox_PhoneNo_4.Activate
                    Case "TextBox_PhoneNo_4"
                        Sheet28.TextBox_Email_4.Activate
                    Case "TextBox_Email_4"
                        Sheet28.TextBox_ReferenceName_5.Activate
                    Case "TextBox_ReferenceName_5"
                        Sheet28.TextBox_PositionTitle_5.Activate
                    Case "TextBox_PositionTitle_5"
                        Sheet28.TextBox_Organization_5.Activate
                    Case "TextBox_Organization_5"
                        Sheet28.TextBox_PhoneNo_5.Activate
                    Case "TextBox_PhoneNo_5"
                        Sheet28.TextBox_Email_5.Activate
                    Case "TextBox_Email_5" ' Loops back to start or ends
                        Sheet28.TextBox_ReferenceName_1.Activate
                End Select
        End Select
        KeyCode = 0 ' Prevent default behavior
    End If
End Sub





                        
                        
                        
