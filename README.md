# Application Record System

A production-grade .NET desktop application engineered to automate, track, and manage applicant records and application processing workflows. The system operates continuously to handle real-time database transactions, enforce application management rules, and eliminate redundant manual record-keeping processes.

## 🛠️ Tech Stack & Architecture

* **Language:** VB.NET (.NET Framework)
* **UI Framework:** Guna UI (Guna2 Suite) for modern desktop interfaces
* **Database:** MySQL (via MySQL Connector/NET)
* **Architecture:** Event-Driven Desktop Application with Parameterized Relational Database Access

## 📋 Company Problem Solved

Before this system was implemented, the Local Economic Entreprise encountered several operational challenges:

* **High Manual Overhead:** Staff spent several hours daily manually encoding, organizing, and updating applicant records using spreadsheets and paper-based documents.
* **Data Integrity Risks:** Manual data entry increased the likelihood of errors, duplicate records, and misplaced application documents.
* **System Instability:** Shared spreadsheets frequently experienced access conflicts, causing delays, data inconsistencies, and occasional record loss.

## 🚀 Key Features

* **Application Record Management:** Facilitates the creation, validation, storage, and retrieval of applicant information and supporting documents.
* **Real-Time Database Integration:** Securely stores and updates application records instantly through an optimized MySQL database connection.
* **Application Tracking:** Monitors application status from submission to approval, ensuring transparency and efficient processing.
* **Automated Reporting Module:** Generates accurate application summaries and statistical reports for management review.

## 📈 Business Impact & Metrics

* **Daily Active Users:** Utilized by administrative personnel to process and manage application records throughout the workday.
* **Time Saved:** Reduced manual processing and record management efforts by approximately **80%**.
* **Data Accuracy:** Improved record consistency and minimized duplicate or incomplete applicant information.
* **System Reliability:** Replaced spreadsheet-based tracking with a centralized database system, providing reliable and secure record management.

## 💻 Core Logic Implementation

```vb

 '=============================
 ' ADD SAVE BUTTON
 '=============================
 Private Sub Save1_Click(sender As Object, e As EventArgs) Handles Save.Click
     Try
         Dim connectionString As String =
      $"server={server};user id={username};password={password};database={database};"

         Using sqlConn As New MySqlConnection(connectionString)
             sqlConn.Open()

             Dim checkQuery As String =
          "SELECT COUNT(*) FROM `nwssdatabases`
           WHERE `Account No`=@account_no AND `Name`=@name;"

             Using checkCmd As New MySqlCommand(checkQuery, sqlConn)
                 checkCmd.Parameters.AddWithValue("@account_no", TextBox2.Text)
                 checkCmd.Parameters.AddWithValue("@name", TextBox3.Text)

                 Dim exists As Integer = Convert.ToInt32(checkCmd.ExecuteScalar())

                 If exists > 0 Then
                     MessageBox.Show("This Account No and Name already exist together!",
                              "Duplicate Found",
                              MessageBoxButtons.OK,
                              MessageBoxIcon.Warning)
                     Exit Sub
                 End If
             End Using

            
             Dim validId As String = If(ComboBox1.SelectedIndex = 0 AndAlso
                                 Not String.IsNullOrEmpty(SelectedValidIdImage),
                                 SelectedValidIdImage, ComboBox1.Text)

             Dim brgyCertValue As String = If(ComboBox5.SelectedIndex = 0 AndAlso
                                       Not String.IsNullOrEmpty(selectedBrgyCertImage),
                                       selectedBrgyCertImage, ComboBox5.Text)

             Dim brgyClea As String = If(ComboBox6.SelectedIndex = 0 AndAlso
                                  Not String.IsNullOrEmpty(selectedBrgyClearanceImage),
                                  selectedBrgyClearanceImage, ComboBox6.Text)

             Dim Appfrom As String = If(ComboBox7.SelectedIndex = 0 AndAlso
                                 Not String.IsNullOrEmpty(selectedAppForm),
                                 selectedAppForm, ComboBox7.Text)

             Dim Contract As String = If(ComboBox8.SelectedIndex = 0 AndAlso
                                  Not String.IsNullOrEmpty(selectedContract),
                                  selectedContract, ComboBox8.Text)

             Dim Land As String = If(ComboBox9.SelectedIndex = 0 AndAlso
                              Not String.IsNullOrEmpty(selectedLandTitle),
                              selectedLandTitle, ComboBox9.Text)

             Dim Waiver As String = If(ComboBox10.SelectedIndex = 0 AndAlso
                                Not String.IsNullOrEmpty(SelectedWaiver),
                                SelectedWaiver, ComboBox10.Text)

             Dim AuthoLet As String = If(ComboBox11.SelectedIndex = 0 AndAlso
                                  Not String.IsNullOrEmpty(SelectedAuthorizationLetter),
                                  SelectedAuthorizationLetter, ComboBox11.Text)

             Dim Paleco As String = If(ComboBox12.SelectedIndex = 0 AndAlso
                                Not String.IsNullOrEmpty(SelectedPaleco),
                                SelectedPaleco, ComboBox12.Text)

             Dim BusinessP As String = If(ComboBox13.SelectedIndex = 0 AndAlso
                                   Not String.IsNullOrEmpty(SelectedBusinessPermit),
                                   SelectedBusinessPermit, ComboBox13.Text)

             Dim Appformb As String = If(ComboBox14.SelectedIndex = 0 AndAlso
                                   Not String.IsNullOrEmpty(SelectedAppFormback),
                                   SelectedAppFormback, ComboBox14.Text)

       
             Dim query As String =
          "INSERT INTO `nwssdatabases`
          (`Account No`,`Name`,`Address`,`Contact No`,`Valid I.D`,
           `Tenant / Border`,`No of User`,`Brgy Certificate`,
           `Brgy Clearance`,`Application For`,`Date`,
           `Application Form`,`Contract`,`Land Title`,`Waiver`,
           `Authorization Letter`,`Paleco`,`Business Permit`,`Application Form Back`)
           VALUES
          (@account_no,@name,@address,@contact_no,@valid_id,
           @tenant_border,@no_of_user,@brgy_certificate,
           @brgy_clearance,@application_for,@date,
           @application_form,@contract,@land_title,@waiver,
           @authorization_letter,@paleco,@business_permit,@application_formb);"

             Using sqlCmd As New MySqlCommand(query, sqlConn)

                 sqlCmd.Parameters.AddWithValue("@account_no", TextBox2.Text)
                 sqlCmd.Parameters.AddWithValue("@name", TextBox3.Text)
                 sqlCmd.Parameters.AddWithValue("@address", ComboBox4.Text)
                 sqlCmd.Parameters.AddWithValue("@contact_no", TextBox5.Text)
                 sqlCmd.Parameters.AddWithValue("@valid_id", validId)
                 sqlCmd.Parameters.AddWithValue("@tenant_border", ComboBox2.Text)
                 sqlCmd.Parameters.AddWithValue("@no_of_user", TextBox6.Text)
                 sqlCmd.Parameters.AddWithValue("@brgy_certificate", brgyCertValue)
                 sqlCmd.Parameters.AddWithValue("@brgy_clearance", brgyClea)
                 sqlCmd.Parameters.AddWithValue("@application_for", ComboBox3.Text)
                 sqlCmd.Parameters.AddWithValue("@date", DateTimePicker1.Value)
                 sqlCmd.Parameters.AddWithValue("@application_form", Appfrom)
                 sqlCmd.Parameters.AddWithValue("@contract", Contract)
                 sqlCmd.Parameters.AddWithValue("@land_title", Land)
                 sqlCmd.Parameters.AddWithValue("@waiver", Waiver)
                 sqlCmd.Parameters.AddWithValue("@authorization_letter", AuthoLet)
                 sqlCmd.Parameters.AddWithValue("@paleco", Paleco)
                 sqlCmd.Parameters.AddWithValue("@business_permit", BusinessP)
                 sqlCmd.Parameters.AddWithValue("@application_formb", Appformb)

                 sqlCmd.ExecuteNonQuery()
             End Using
         End Using

     
         Dim newRow As DataRow = sqlDt.NewRow()

         newRow("Account No") = TextBox2.Text
         newRow("Name") = TextBox3.Text
         newRow("Address") = ComboBox4.Text
         newRow("Contact No") = TextBox5.Text

         newRow("Valid I.D") = If(Not String.IsNullOrEmpty(SelectedValidIdImage),
                                     SelectedValidIdImage, ComboBox1.Text)

         newRow("Tenant / Border") = ComboBox2.Text
         newRow("No of User") = TextBox6.Text

         newRow("Brgy Certificate") = If(Not String.IsNullOrEmpty(selectedBrgyCertImage),
                                         selectedBrgyCertImage, ComboBox5.Text)

         newRow("Brgy Clearance") = If(Not String.IsNullOrEmpty(selectedBrgyClearanceImage),
                                     selectedBrgyClearanceImage, ComboBox6.Text)

         newRow("Application For") = ComboBox3.Text
         newRow("Date") = DateTimePicker1.Value

         newRow("Application Form") = If(Not String.IsNullOrEmpty(selectedAppForm),
                                         selectedAppForm, ComboBox7.Text)

         newRow("Contract") = If(Not String.IsNullOrEmpty(selectedContract),
                              selectedContract, ComboBox8.Text)

         newRow("Land Title") = If(Not String.IsNullOrEmpty(selectedLandTitle),
                                selectedLandTitle, ComboBox9.Text)

         newRow("Waiver") = If(Not String.IsNullOrEmpty(SelectedWaiver),
                             SelectedWaiver, ComboBox10.Text)

         newRow("Authorization Letter") = If(Not String.IsNullOrEmpty(SelectedAuthorizationLetter),
                                          SelectedAuthorizationLetter, ComboBox11.Text)

         newRow("Paleco") = If(Not String.IsNullOrEmpty(SelectedPaleco),
                            SelectedPaleco, ComboBox12.Text)

         newRow("Business Permit") = If(Not String.IsNullOrEmpty(SelectedBusinessPermit),
                                     SelectedBusinessPermit, ComboBox13.Text)

         newRow("Application Form Back") = If(Not String.IsNullOrEmpty(SelectedAppFormback),
                                     SelectedAppFormback, ComboBox14.Text)

         sqlDt.Rows.Add(newRow)


         MessageBox.Show("Record added successfully!",
                  "Success",
                  MessageBoxButtons.OK,
                  MessageBoxIcon.Information)

         ClearFields()

     Catch ex As Exception
         MessageBox.Show("Add error: " & ex.Message,
                  "Error",
                  MessageBoxButtons.OK,
                  MessageBoxIcon.Error)
     End Try
 End Sub

 Private Sub ClearFields()

     TextBox2.Clear()
     TextBox3.Clear()
     TextBox5.Clear()
     TextBox6.Clear()

     ComboBox2.Text = ""
     ComboBox3.Text = ""
     ComboBox4.Text = ""

     ' ComboBoxes to reset (exclude ComboBox2, ComboBox3, ComboBox4)
     Dim comboBoxes As ComboBox() = {ComboBox1, ComboBox5, ComboBox6, ComboBox7, ComboBox8, ComboBox9, ComboBox10, ComboBox11, ComboBox12, ComboBox13, Combobox14}
     Dim labels As Label() = {LabelValidID, Label8, Label10, Label12, Label13, Label14, Label15, Label16, Label17, Label18, Label19}

     For i As Integer = 0 To comboBoxes.Length - 1
         comboBoxes(i).Text = "NO RECORD"

        
         labels(i).Font = New Font("Segoe UI", 7, FontStyle.Regular)
         labels(i).ForeColor = Color.FromArgb(60, 60, 60)
         labels(i).Top = comboBoxes(i).Top - 10
     Next

     

    
     DateTimePicker1.Value = Date.Now
     Label6.Font = New Font("Segoe UI", 7)
     Label6.ForeColor = Color.FromArgb(60, 60, 60)
     Label6.Top = DateTimePicker1.Top - 10

    
     If PictureBox2.Image IsNot Nothing Then
         PictureBox2.Image.Dispose()
         PictureBox2.Image = Nothing
     End If

     
     SelectedValidIdImage = ""
     selectedBrgyCertImage = ""
     selectedBrgyClearanceImage = ""
     selectedAppForm = ""
     selectedContract = ""
     selectedLandTitle = ""
     SelectedWaiver = ""
     SelectedAuthorizationLetter = ""
     SelectedPaleco = ""
     SelectedBusinessPermit = ""
     SelectedAppFormback = ""


     TextBox2.Focus()
 End Sub
```


##⚙️ Engineering Principles Demonstrated
Data Security & Integrity: Implemented parameterized query definitions via MySqlCommand.Parameters.AddWithValue to thoroughly mitigate SQL Injection vulnerability exposure.

Memory Management: Utilized proper ADO.NET Using block scoping on resource-heavy instances (MySqlConnection and MySqlCommand) ensuring automatic disposal and eliminating persistent memory/connection pool leak threats.

Defensive Design Programming: Implemented synchronous operational validation routines to actively intercept transaction payloads prior to database execution steps, decreasing system structural latency caused by unneeded processing round-trips.
