Attribute VB_Name = "modCommon_Internationalisation_Commercials"
Option Explicit


Public sysCaptions_commercials_tooltiptext(30) As String

Public sysCaptions_commercials_details(60) As String
Public sysCaptions_commercials_billing(80) As String
Public sysCaptions_commercials_framework(60) As String
Public sysCaptions_commercials_sheet(60) As String

Public sysCaptions_commercials_warning(80) As String
Public sysCaptions_commercials_question(60) As String
Public sysCaptions_commercials_button(60) As String
Public sysCaptions_commecials_expression(210) As String



Public Sub setLanguage(Index As Integer)
On Error GoTo ErrorHandler
    
    Select Case Index
        Case 0
            setLanguageCommon_Hungarian
            setLanguageCommercials_Hungarian
            setLanguageMetadata_Hungarian
            setLanguageMusicScheduler_English
        Case Else
            setLanguageCommon_English
            setLanguageCommercials_English
            setLanguageMetadata_English
            setLanguageMusicScheduler_English
    End Select
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguage: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setLanguageCommercials_English()
On Error GoTo ErrorHandler
    
    '*******************************************************************************
    '*** main buttons tooltip text English
    '*******************************************************************************
    sysCaptions_commercials_tooltiptext(0) = "List all orders"
    sysCaptions_commercials_tooltiptext(1) = "Search order [CTRL]+[F]"
    sysCaptions_commercials_tooltiptext(2) = "Find order"
    sysCaptions_commercials_tooltiptext(3) = "New order"
   
    sysCaptions_commercials_tooltiptext(5) = "Edit order"
    sysCaptions_commercials_tooltiptext(6) = "Save order"
    sysCaptions_commercials_tooltiptext(7) = "Save as new order"
    sysCaptions_commercials_tooltiptext(8) = "Delete order"
    
    
    sysCaptions_commercials_tooltiptext(10) = "Open dispo"
    sysCaptions_commercials_tooltiptext(11) = "Save dispo"
    sysCaptions_commercials_tooltiptext(12) = "Save as new dispo"
    sysCaptions_commercials_tooltiptext(13) = "Add new block"
    sysCaptions_commercials_tooltiptext(14) = "New dispo"
    sysCaptions_commercials_tooltiptext(15) = "Delete"
    sysCaptions_commercials_tooltiptext(16) = "Print dispo"
    sysCaptions_commercials_tooltiptext(17) = "Close dispo"
    sysCaptions_commercials_tooltiptext(18) = "Backup dispo"
    sysCaptions_commercials_tooltiptext(19) = ""
    
    sysCaptions_commercials_tooltiptext(20) = "Add sound"
    
    sysCaptions_commercials_tooltiptext(22) = "Edit sound"
    sysCaptions_commercials_tooltiptext(23) = "Save sound to database"
    sysCaptions_commercials_tooltiptext(24) = "Delete sound from database"
    sysCaptions_commercials_tooltiptext(25) = "Search sound"
    
    '*******************************************************************************
    '*** main buttons English
    '*******************************************************************************
    sysCaptions_commercials_button(0) = "ADS"
    sysCaptions_commercials_button(1) = "BLOCKS"
    
    sysCaptions_commercials_button(2) = "ORDERS"
    sysCaptions_commercials_button(3) = "SOUNDS"
    
    sysCaptions_commercials_button(4) = "refresh"
    sysCaptions_commercials_button(5) = "NOTES"
    
    sysCaptions_commercials_button(6) = "templates"
    sysCaptions_commercials_button(7) = "check"
    
    sysCaptions_commercials_button(8) = "ATTACH"
    sysCaptions_commercials_button(9) = "ATTACH" '"CHANGE"
    
    sysCaptions_commercials_button(10) = "FILTER"
    sysCaptions_commercials_button(11) = "ALL"
    sysCaptions_commercials_button(12) = "Auto dispo"
    sysCaptions_commercials_button(13) = "On Air plan"
    sysCaptions_commercials_button(14) = "reservations"
    sysCaptions_commercials_button(15) = "DISPO" '"DISPOSITION"
    
    sysCaptions_commercials_button(16) = "ONTHEAIR"
    sysCaptions_commercials_button(17) = ""
    
    
    
    sysCaptions_commercials_button(18) = "details"
    sysCaptions_commercials_button(19) = "EXIT"
    
    sysCaptions_commercials_button(20) = "Planned text"
    sysCaptions_commercials_button(21) = "Final text"
    sysCaptions_commercials_button(22) = "Instructions"
    
    ' templates
    sysCaptions_commercials_button(23) = "Load template"
    sysCaptions_commercials_button(24) = "Save dispo to template"
    sysCaptions_commercials_button(25) = "Template settings"
    sysCaptions_commercials_button(26) = "Copy block settings"
    sysCaptions_commercials_button(27) = "Edit dispo zones"
    
    sysCaptions_commercials_button(28) = "CHECK"
    
    sysCaptions_commercials_button(29) = "DELETED"
    sysCaptions_commercials_button(30) = "REGENERATE"
    
    sysCaptions_commercials_button(31) = "recall Message"
    
    sysCaptions_commercials_button(32) = "SELECT ALL"
    sysCaptions_commercials_button(33) = "PRINT"
    
    sysCaptions_commercials_button(34) = "FILTERS"
    sysCaptions_commercials_button(35) = "RESULT"
    sysCaptions_commercials_button(36) = "save Message"
    sysCaptions_commercials_button(37) = "send Message"
    sysCaptions_commercials_button(38) = "update Today"
    
    sysCaptions_commercials_button(39) = "Producer"
    sysCaptions_commercials_button(40) = "Invoicing"
    
    sysCaptions_commercials_button(41) = "Megnyitás"
    sysCaptions_commercials_button(42) = "Szerkesztés"
    sysCaptions_commercials_button(43) = "Nyomtatás"
    sysCaptions_commercials_button(44) = "Nyomt. nézet"
    
    sysCaptions_commercials_button(45) = "Exportálás"
    sysCaptions_commercials_button(46) = "Telj. igazolás"
    sysCaptions_commercials_button(47) = "Új eladó"
    sysCaptions_commercials_button(48) = "Regenerate dispo"
    

    '*******************************************************************************
    '*** common display database Hungarian
    '*******************************************************************************
    
    
    
    '*******************************************************************************
    '*** common display English
    '*******************************************************************************
    sysCaptions_commecials_expression(0) = "Orders"
    sysCaptions_commecials_expression(1) = "Dispositions"
    
    sysCaptions_commecials_expression(2) = "actual"
    sysCaptions_commecials_expression(3) = "Number"
    sysCaptions_commecials_expression(4) = "Campaign"
    sysCaptions_commecials_expression(5) = "Client"
    sysCaptions_commecials_expression(6) = "Classification"
    sysCaptions_commecials_expression(7) = "Agent"
    sysCaptions_commecials_expression(8) = "Category"
    sysCaptions_commecials_expression(9) = "Block type"
    
    sysCaptions_commecials_expression(10) = "Planned text"
    sysCaptions_commecials_expression(11) = "To produce"
    sysCaptions_commecials_expression(12) = "Actor"
    
    sysCaptions_commecials_expression(13) = "Interval"
    sysCaptions_commecials_expression(14) = ""
    sysCaptions_commecials_expression(15) = ""
    sysCaptions_commecials_expression(16) = "strict"
    sysCaptions_commecials_expression(17) = "first"
    
    sysCaptions_commecials_expression(20) = ""
    sysCaptions_commecials_expression(21) = ""
    sysCaptions_commecials_expression(22) = ""
    sysCaptions_commecials_expression(23) = "no joined sound"
    sysCaptions_commecials_expression(24) = ""
    sysCaptions_commecials_expression(25) = "order"
    'sysCaptions_common_metadata(84) = "sound"
    sysCaptions_commecials_expression(27) = "add actor "
    
    sysCaptions_commecials_expression(28) = "Customer" ' showdispotext
   
    sysCaptions_commecials_expression(31) = ""
    sysCaptions_commecials_expression(32) = "Campaign interval"
    sysCaptions_commecials_expression(33) = "on air"
    sysCaptions_commecials_expression(34) = "total"
    sysCaptions_commecials_expression(35) = "play"
    sysCaptions_commecials_expression(36) = "commercials"
    sysCaptions_commecials_expression(37) = "blocks"
    sysCaptions_commecials_expression(38) = "Summary" 'Summary
    sysCaptions_commecials_expression(39) = ""
    sysCaptions_commecials_expression(40) = ""
    sysCaptions_commecials_expression(41) = ""
    
    ' templates
    sysCaptions_commecials_expression(42) = "Save template"
    sysCaptions_commecials_expression(43) = "Enter template name"
    sysCaptions_commecials_expression(44) = "Load template"
    sysCaptions_commecials_expression(45) = "Please, select template"
    
    sysCaptions_commecials_expression(46) = "On air"
    sysCaptions_commecials_expression(47) = "Textual"
    
    
    
    sysCaptions_commecials_expression(48) = "Interval"
    
    ' profiles, zones
    sysCaptions_commecials_expression(49) = "dispo zones"
    sysCaptions_commecials_expression(50) = "zone"
    sysCaptions_commecials_expression(51) = "Edit disposition zones"
    
    sysCaptions_commecials_expression(52) = "Templates"
    
    sysCaptions_commecials_expression(53) = "Time"
    sysCaptions_commecials_expression(54) = "Title"
    sysCaptions_commecials_expression(55) = "Compilation"
    sysCaptions_commecials_expression(56) = "Block type"
    sysCaptions_commecials_expression(57) = "Max. length"
    sysCaptions_commecials_expression(58) = "Set title"
    sysCaptions_commecials_expression(59) = "Block settings"
    
    sysCaptions_commecials_expression(60) = "Calendar"
    
    ' change sound
    sysCaptions_commecials_expression(61) = "MOD"
    sysCaptions_commecials_expression(62) = "Interval"
    sysCaptions_commecials_expression(63) = "Sound"
    sysCaptions_commecials_expression(64) = "During whole campaign"
    sysCaptions_commecials_expression(65) = "In interval"
    sysCaptions_commecials_expression(72) = "Sound intervals for: "
    sysCaptions_commecials_expression(73) = "add new interval"
    sysCaptions_commecials_expression(74) = "DEL"
    
    ' dialog
    sysCaptions_commecials_expression(66) = "Play"
    sysCaptions_commecials_expression(67) = "Remember path"
    
    sysCaptions_commecials_expression(68) = " on the air" ' on the air
    sysCaptions_commecials_expression(69) = "Disposition text"
    sysCaptions_commecials_expression(71) = "Save to file"
    
    ' select sounds for ontheair
    sysCaptions_commecials_expression(75) = "Please select sounds for summary!"
    
    ' delete order
    sysCaptions_commecials_expression(76) = "Delete order from dispo"
    
    ' send to Player
    sysCaptions_commecials_expression(77) = "TEXT"
    
    ' 42database
    sysCaptions_commecials_expression(78) = "CLOSE"
    
    sysCaptions_commecials_expression(79) = "Category"
    sysCaptions_commecials_expression(80) = "Classification"
    sysCaptions_commecials_expression(81) = "Clients"
    sysCaptions_commecials_expression(82) = "Agents"
    sysCaptions_commecials_expression(83) = "Actors"
    
    ' update dispo by time
    sysCaptions_commecials_expression(84) = "Modify dispo by templates"
    sysCaptions_commecials_expression(85) = "First day"
    sysCaptions_commecials_expression(86) = ""
    
    ' frmAutoDispo
    sysCaptions_commecials_expression(87) = "Total: %(var1) days"
    sysCaptions_commecials_expression(88) = "Total: %(var1) hours %(var2) minutes %(var3) seconds"
    sysCaptions_commecials_expression(89) = "" '
    
    sysCaptions_commecials_expression(90) = "Vary date"
    sysCaptions_commecials_expression(91) = "Fix date"
    sysCaptions_commecials_expression(92) = "Pattern"
    
    sysCaptions_commecials_expression(93) = "total"
    sysCaptions_commecials_expression(94) = ""
    
    sysCaptions_commecials_expression(95) = "Missing %(var1) termines"
    sysCaptions_commecials_expression(96) = "%(var1) termines more than must!"
    
    sysCaptions_commecials_expression(97) = "A diszponált idõpontok száma nem egyezik meg \na megrendelésben megadott elhangzások számával!\n\n Idõpontok: %(var1) \nMegrendelés: %(var2)\n %(var3)"
    
    sysCaptions_commecials_expression(98) = "Összesen: %(var1) nap %(var2) sugárzás"
    sysCaptions_commecials_expression(99) = "Összesen: %(var1) sugárzás"
    
    sysCaptions_commecials_expression(100) = "Template"
    
    ' frmSetPieces
    sysCaptions_commecials_expression(101) = "Total on air"
    sysCaptions_commecials_expression(102) = "Total %(var1) termines from %(var2)( %(var3) termines)"
    
    ' frmStatistics
    sysCaptions_commecials_expression(103) = "Statistics"
    
    ' frmCalendar
    sysCaptions_commecials_expression(104) = "Open day dispo"
    sysCaptions_commecials_expression(105) = "Save day dispo"
    
    ' frmAutoDispo
    sysCaptions_commecials_expression(106) = "Lot now"
    sysCaptions_commecials_expression(107) = "Clear"
    sysCaptions_commecials_expression(108) = "Create dispo"
    sysCaptions_commecials_expression(109) = "Hook max. length of blocks"
    
    sysCaptions_commecials_expression(110) = "First day of pattern"
    sysCaptions_commecials_expression(111) = "Last day of pattern"
    sysCaptions_commecials_expression(112) = "Repeat from"
    sysCaptions_commecials_expression(113) = "Repeat to"
    sysCaptions_commecials_expression(114) = "calculates"
    
    sysCaptions_commecials_expression(115) = "pattern"
    sysCaptions_commecials_expression(116) = "repeat"
    
    sysCaptions_commecials_expression(118) = "Day templates"
    sysCaptions_commecials_expression(119) = "Fixed playlist item"
    
    sysCaptions_commecials_expression(120) = "Actors"
    
    'sysCaptions_commecials_expression(121) = "added"
    'sysCaptions_commecials_expression(122) = "editor"
    
    sysCaptions_commecials_expression(123) = "Copy of"
    
    sysCaptions_commecials_expression(124) = "Edit"
    
    sysCaptions_commecials_expression(125) = "all"
    sysCaptions_commecials_expression(126) = "expiring"
    sysCaptions_commecials_expression(127) = "starting"
    
    sysCaptions_commecials_expression(128) = "Saved dispo"
     
    sysCaptions_commecials_expression(130) = ""
    
    sysCaptions_commecials_expression(131) = "Priority"
    
    sysCaptions_commecials_expression(132) = "Use priority" 'when filling day dispo"
    
    ' save as
    sysCaptions_commecials_expression(135) = "Interval"  'lblOrderSaveAs(2)
    sysCaptions_commecials_expression(136) = "disposition"  'fraDisposition.caption
    sysCaptions_commecials_expression(137) = "From previous campaign" 'optUseOldTermines(0)
    sysCaptions_commecials_expression(138) = "Custom dispo"  'optUseOldTermines(1)
    
    sysCaptions_commecials_expression(139) = "sound"  'fraSound.caption
    sysCaptions_commecials_expression(140) = "previous sound" 'optUseOldSound(0)
    sysCaptions_commecials_expression(141) = "from database"  'optUseOldSound(1)
    sysCaptions_commecials_expression(142) = "new sound"  'optUseOldSound(2)
    sysCaptions_commecials_expression(143) = "no sound"   'optUseOldSound(3)
    sysCaptions_commecials_expression(144) = "Actors"  'lblOrderSaveAs(4)
    sysCaptions_commecials_expression(145) = "Save order as"
    
    sysCaptions_commecials_expression(146) = "All files"
    sysCaptions_commecials_expression(147) = "Microsoft Excel files"

    sysCaptions_commecials_expression(148) = "Agency"
    sysCaptions_commecials_expression(149) = "no sound"
    sysCaptions_commecials_expression(150) = "PRINT" 'btnPrintCommercialsList
    sysCaptions_commecials_expression(151) = "Soundbyte"
    
    sysCaptions_commecials_expression(152) = "Deleted play times"
    
    sysCaptions_commecials_expression(153) = "Preview times"
    sysCaptions_commecials_expression(154) = "PREVIEW"
    
    sysCaptions_commecials_expression(155) = "cash"
    sysCaptions_commecials_expression(156) = "compensation"
    
    sysCaptions_commecials_expression(157) = "credit card"
    sysCaptions_commecials_expression(158) = "bank transfer"
    sysCaptions_commecials_expression(159) = "check"
    sysCaptions_commecials_expression(160) = "bank inpayment"
    
    sysCaptions_commecials_expression(161) = "darab"
    sysCaptions_commecials_expression(162) = ""
    sysCaptions_commecials_expression(163) = ""
    
    'sysCaptions_commecials_expression(165) = "order"
    sysCaptions_commecials_expression(166) = "order + sound"
    
    sysCaptions_commecials_expression(167) = "Production"
    
    sysCaptions_commecials_expression(168) = "CRM No"
    sysCaptions_commecials_expression(169) = "Agency No"
    
    sysCaptions_commecials_expression(170) = "Starts"
    sysCaptions_commecials_expression(171) = "Ends"
    sysCaptions_commecials_expression(172) = ""
    sysCaptions_commecials_expression(173) = ""
    sysCaptions_commecials_expression(174) = ""
    sysCaptions_commecials_expression(175) = "Attached"
    sysCaptions_commecials_expression(176) = "Actor"
    
    sysCaptions_commecials_expression(180) = "Please, select radio station!"
    sysCaptions_commecials_expression(181) = "Can't delete sound, it is attached to following orders:"
    sysCaptions_commecials_expression(182) = "Please select date"
    sysCaptions_commecials_expression(183) = "Please select block type!"
    sysCaptions_commecials_expression(184) = "Please select campaign you wish to delete"
    sysCaptions_commecials_expression(185) = "Blocks beyound maximum limit"
    
    sysCaptions_commecials_expression(186) = "CRM ID"
    sysCaptions_commecials_expression(187) = "Agency ID"
         
    
    '*******************************************************************************
    '*** details
    '*******************************************************************************
    sysCaptions_commercials_details(0) = "Name"
    sysCaptions_commercials_details(1) = "Contact"
    sysCaptions_commercials_details(2) = "Phone"
    sysCaptions_commercials_details(3) = "Phone 2"
    sysCaptions_commercials_details(4) = "Fax"
    sysCaptions_commercials_details(5) = "Email"
    sysCaptions_commercials_details(6) = "Web"
    
    sysCaptions_commercials_details(7) = "Agent"
    sysCaptions_commercials_details(8) = "Agency"    'ugynokseg
    sysCaptions_commercials_details(9) = "Classificatio."  '
    sysCaptions_commercials_details(10) = "Address"
    sysCaptions_commercials_details(11) = "Postcode"
    sysCaptions_commercials_details(12) = "City"
    sysCaptions_commercials_details(13) = "Country"
    sysCaptions_commercials_details(14) = "Region"

    sysCaptions_commercials_details(15) = "Account No"
    sysCaptions_commercials_details(16) = "IBAN code"
    sysCaptions_commercials_details(17) = "SWIFT code"
    sysCaptions_commercials_details(18) = "Tax ID"
    sysCaptions_commercials_details(19) = "Corp. reg No"
    
    sysCaptions_commercials_details(20) = "new"
    sysCaptions_commercials_details(21) = "save"
    sysCaptions_commercials_details(22) = "edit"
    sysCaptions_commercials_details(23) = "cancel"
    
    sysCaptions_commercials_details(24) = "List campaigns" '"MEGRENDELÉSEK"
    sysCaptions_commercials_details(25) = "Clients" '"ÜGYFELEK"
    sysCaptions_commercials_details(26) = "Agencies" '"ÜGYNÖKSÉGEK"
    sysCaptions_commercials_details(27) = "Agents" '"MARKETINGESEK"
    sysCaptions_commercials_details(28) = "search"
    sysCaptions_commercials_details(29) = "" '""
    
    sysCaptions_commercials_details(30) = "Payment m."
    
    sysCaptions_commercials_details(31) = "Mailing addr."
    
    sysCaptions_commercials_details(32) = "Production"
    
    sysCaptions_commercials_details(33) = "EU VAT No"
    
    sysCaptions_commercials_details(34) = "exit"
    
    '*******************************************************************************
    '*** bill
    '*******************************************************************************
    sysCaptions_commercials_billing(0) = "Invoicing"
    
    sysCaptions_commercials_billing(1) = "Invoice"
    sysCaptions_commercials_billing(2) = "Settings"
    sysCaptions_commercials_billing(3) = "New ivoice"
    sysCaptions_commercials_billing(4) = "List of invoices"
    sysCaptions_commercials_billing(5) = "Invoice settings"
    
    sysCaptions_commercials_billing(6) = "New item"
    sysCaptions_commercials_billing(7) = "Delete item"
    
    sysCaptions_commercials_billing(8) = "Edit invoice"
    sysCaptions_commercials_billing(9) = "Invoice OK"
    
    sysCaptions_commercials_billing(10) = "Print invoice"
    
    sysCaptions_commercials_billing(11) = "Date of inv."
    sysCaptions_commercials_billing(12) = "Fullfillment "
    sysCaptions_commercials_billing(13) = "Payment due"
    sysCaptions_commercials_billing(14) = "Paym. mode"
    
    sysCaptions_commercials_billing(15) = "Comment"
    
    sysCaptions_commercials_billing(16) = "Item title"
    sysCaptions_commercials_billing(17) = "Campaign"
    sysCaptions_commercials_billing(18) = "Vtsz/Szj"
    sysCaptions_commercials_billing(19) = "VAT"
    sysCaptions_commercials_billing(20) = "Unit"
    sysCaptions_commercials_billing(21) = "Quantity"
    sysCaptions_commercials_billing(22) = "Unit price"
    sysCaptions_commercials_billing(23) = "Net price"
    sysCaptions_commercials_billing(24) = "VAT price"
    sysCaptions_commercials_billing(25) = "Gross pr."
    
    sysCaptions_commercials_billing(26) = "List of items"
    sysCaptions_commercials_billing(27) = "Open invoice"
    
    sysCaptions_commercials_billing(28) = "Set aside" 'btnBMainInvoiceSaveToTemp
    sysCaptions_commercials_billing(29) = "Save invoice" 'btnBMainInvoiceStore
    sysCaptions_commercials_billing(30) = "Save and print" 'btnBMainInvoiceStoreAndPrint
    sysCaptions_commercials_billing(31) = "Cancel" 'btnBMainInvoiceCancel
    
    sysCaptions_commercials_billing(32) = "Print issue"
    sysCaptions_commercials_billing(33) = "Print preview"
    
    sysCaptions_commercials_billing(34) = "Paid"
    sysCaptions_commercials_billing(35) = "Remainder"
    
    sysCaptions_commercials_billing(36) = "Date"
    sysCaptions_commercials_billing(37) = "Total sum"
    
    sysCaptions_commercials_billing(38) = "total sum"
    sysCaptions_commercials_billing(39) = "subtotal"
    
    sysCaptions_commercials_billing(40) = "Payment"
    
    sysCaptions_commercials_billing(41) = "Status"
    
    sysCaptions_commercials_billing(42) = "Discount"
    
    sysCaptions_commercials_billing(43) = "Kiállított számla"
    sysCaptions_commercials_billing(44) = "Félretett számla"
    sysCaptions_commercials_billing(45) = "Sztornózott számla"
    sysCaptions_commercials_billing(46) = "Mínuszos számla"
    
    sysCaptions_commercials_billing(47) = "Fizetési határidõ"
    
    sysCaptions_commercials_billing(48) = "Nem kifizetett"
    sysCaptions_commercials_billing(49) = "Rész teljesített"
    sysCaptions_commercials_billing(50) = "Kifizetett"
    
    sysCaptions_commercials_billing(51) = "Eredeti számla"
    sysCaptions_commercials_billing(52) = "Rendelés szám"
    sysCaptions_commercials_billing(53) = "Hirdetés címe"
    sysCaptions_commercials_billing(54) = "Vevõ"
    
    sysCaptions_commercials_billing(55) = "Kedv.%"
    
    sysCaptions_commercials_billing(56) = "SZÁMLA KIÁLLÍTÁSA"
    sysCaptions_commercials_billing(57) = "SZÁMLA MEGTEKINTÉSE"
    
    sysCaptions_commercials_billing(58) = "Interval"
    sysCaptions_commercials_billing(59) = "Fizetés módja"
    
    sysCaptions_commercials_billing(60) = "Számla állapota"
    sysCaptions_commercials_billing(61) = "Számlázási tételek"
    sysCaptions_commercials_billing(62) = "Új telj. igazolás"
    sysCaptions_commercials_billing(63) = "Sztornózás"
    
    sysCaptions_commercials_warning(64) = "Missing invoice data"
    
    
    
    '*******************************************************************************
    '*** framework
    '*******************************************************************************
    sysCaptions_commercials_framework(0) = "Framework contracts"
    sysCaptions_commercials_framework(1) = "Contract NR"
    sysCaptions_commercials_framework(2) = "User NR"
    sysCaptions_commercials_framework(4) = "Play count"
    sysCaptions_commercials_framework(5) = "Total value"
    sysCaptions_commercials_framework(6) = "Paym. period"
    sysCaptions_commercials_framework(7) = "Period sum"
    sysCaptions_commercials_framework(8) = "Comment"
    sysCaptions_commercials_framework(9) = "Orders"
    sysCaptions_commercials_framework(10) = "Contract int." ' Teljesítés ideje
    sysCaptions_commercials_framework(11) = "Total quantity"
    
    
    '*******************************************************************************
    '*** production sheet
    '*******************************************************************************
    sysCaptions_commercials_sheet(0) = "Production sheet"
    sysCaptions_commercials_sheet(1) = "Sheet ID" '"Gyárt. lap"
    sysCaptions_commercials_sheet(2) = "Order ID" '"Megrendelés ID"
    sysCaptions_commercials_sheet(3) = "On the air" '"Adásban"
    sysCaptions_commercials_sheet(4) = "Feedback req." ' "Visszaigazolás"
    sysCaptions_commercials_sheet(5) = "Send email" ' "Email küldés"
    sysCaptions_commercials_sheet(6) = "Required length" '"Megrendelt hossz"
    sysCaptions_commercials_sheet(7) = "Real length" '"Kész hossz"
    sysCaptions_commercials_sheet(8) = "Actor" '"Kért reklámhang"
    sysCaptions_commercials_sheet(9) = "Music" '"Zene"
    sysCaptions_commercials_sheet(10) = "Mood" '"Hangulat"
    sysCaptions_commercials_sheet(11) = "Extras" '"Extrák"
    sysCaptions_commercials_sheet(12) = "Creative" '"Kreatív"
    sysCaptions_commercials_sheet(13) = "Approval" '"Jóváhagyó"
    sysCaptions_commercials_sheet(14) = ""
    
    '*******************************************************************************
    '*** INTERACTION warning English
    '*******************************************************************************
    sysCaptions_commercials_warning(0) = ""
    sysCaptions_commercials_warning(1) = "Can't find sound!" 'A hanganyag nem található"
    sysCaptions_commercials_warning(2) = "Can't find order!" '"A megrendelés nem található!"
    sysCaptions_commercials_warning(3) = "Can't find commercials folder!\nPlease contact system administrator"
    sysCaptions_commercials_warning(4) = "Commercials on air: can't find database"
    sysCaptions_commercials_warning(5) = "Can't find commercials template folder!\nPlease, contact system administrator"
    sysCaptions_commercials_warning(6) = "Can't find commercials sound folder!\nPlease, contact system administrator"
    sysCaptions_commercials_warning(7) = "Can't find order! It is probably removed."
    sysCaptions_commercials_warning(8) = "Can't find temporary folder!"
    sysCaptions_commercials_warning(9) = ""
    sysCaptions_commercials_warning(10) = "No such template found!"
    sysCaptions_commercials_warning(11) = "First repeated day is allways after last day of pattern!"
    sysCaptions_commercials_warning(12) = "Commercials is already running!"
    sysCaptions_commercials_warning(13) = ""
    
    'CheckExpiring
    sysCaptions_commercials_warning(14) = "Invalid CLX settings"
    sysCaptions_commercials_warning(15) = "Aktuálitásukat vesztett megrendelések"
    sysCaptions_commercials_warning(16) = "Missing sounds"
    sysCaptions_commercials_warning(17) = "Nem egyezik meg a diszpóban és a megrendelésekben beállított hanganyag (a hanganyag valószínüleg ki lett cserélve, de nem lett aktualizálva a diszpó listában)"

    'checkAndRepairSounds
    sysCaptions_commercials_warning(18) = "Please check CLX settings"
    sysCaptions_commercials_warning(19) = "Missing or deleted campaigns"
    sysCaptions_commercials_warning(20) = "Orders out of campaign interval"
    sysCaptions_commercials_warning(21) = "No attached sound"
    sysCaptions_commercials_warning(22) = "Missing or deleted sound"
    sysCaptions_commercials_warning(23) = "Ellenõrzéskor megváltoztatott és beállított hanganyagok"
    
    'checkOnlyBlocks
    sysCaptions_commercials_warning(24) = "Please check block type"
    
    sysCaptions_commercials_warning(25) = "You can not edit expired campaign!"
    sysCaptions_commercials_warning(26) = "You can not edit expired day!"
    
    sysCaptions_commercials_warning(27) = "Can't connect to Player"
    
    sysCaptions_commercials_warning(28) = "You must close day dispo first.\nContinue?"
    sysCaptions_commercials_warning(29) = "You must close day dispo first.\nContinue?"
    sysCaptions_commercials_warning(30) = "You must close day dispo first.\nContinue?"
    sysCaptions_commercials_warning(31) = "You must close day dispo first.\nContinue?"
    sysCaptions_commercials_warning(32) = "You must close day dispo first.\nContinue?"
    sysCaptions_commercials_warning(33) = ""
    sysCaptions_commercials_warning(34) = "The playlist already exists. Do you want to overwrite it?"
    sysCaptions_commercials_warning(35) = "Missing sound in following interval(s): "
    sysCaptions_commercials_warning(36) = "This name already exists. Please enter a new name!"
    
    sysCaptions_commercials_warning(37) = "Missing day template"
    
    sysCaptions_commercials_warning(38) = "You can't modify expired order\nPlease, use Save As option!"
    
    sysCaptions_commercials_warning(39) = ""
    
    sysCaptions_commercials_warning(40) = "Please check dispo day structures!"
    
    sysCaptions_commercials_warning(41) = "Expired order!\nYou can only modify invoice options."
                                          
    sysCaptions_commercials_warning(42) = "You can't delete expired order!"
    sysCaptions_commercials_warning(43) = "You can't delete actual order!\nPlease reduce interval of campaign!"
    sysCaptions_commercials_warning(44) = "Olvasson be egy diszpót!"
    
    sysCaptions_commercials_warning(45) = "A dokumentum használatban van. Zárja be a dokumentumot!"
    sysCaptions_commercials_warning(46) = "Ellenõrizze a napok intervallumát!"
    sysCaptions_commercials_warning(47) = "Nincs beállított reklámsáv profil!"
    
    sysCaptions_commercials_warning(48) = "Please delete all orders from block, before you delete block %(var1)!"
    
    sysCaptions_commercials_warning(49) = "Hanganyag hozzáadása folyamatban"
    sysCaptions_commercials_warning(50) = "A kampány kezdõ dátum nem lehet a mainál korábbi idõpont!"
    sysCaptions_commercials_warning(51) = "Futó kampány kezdõ dátum nem módosítható!"
    sysCaptions_commercials_warning(52) = "A kampány kezdõ dátum nem lehet a mainál korábbi idõpont!"
    sysCaptions_commercials_warning(53) = "A kampány vége dátum nem lehet a mainál korábbi idõpont!"
    sysCaptions_commercials_warning(54) = "A kampány vége %(var1) nem elõzheti meg a kampány kezdetét! %(var2)"
    sysCaptions_commercials_warning(55) = "Megváltozott a kampány intervalluma, a program módosította a hanganyag intervallumokat.\nMentse el ismét a megrendelést!"
    sysCaptions_commercials_warning(56) = "A kampány %(var1) és %(var2) között érvényes,\nezért nem diszponálható a %(var3) napon!"
    
    '*******************************************************************************
    '*** INTERACTION question English
    '*******************************************************************************
    sysCaptions_commercials_question(0) = ""
    sysCaptions_commercials_question(1) = "Would You like to delete order?"
    sysCaptions_commercials_question(2) = "Would You like to delete sound?"
    sysCaptions_commercials_question(3) = "Would You like to delete block?"
    sysCaptions_commercials_question(4) = "Would You like to delete commercial?"
    sysCaptions_commercials_question(5) = ""
    sysCaptions_commercials_question(6) = "Would You like to delete actor?"
    sysCaptions_commercials_question(7) = "Would You like to detach sound from order?"
    sysCaptions_commercials_question(8) = "Would You like to clear dates?"
    sysCaptions_commercials_question(9) = "Would You like to delete dispo zones?"
    sysCaptions_commercials_question(10) = "Would You like to save dispo zones?"
    sysCaptions_commercials_question(11) = "Would You like to delete?"
    sysCaptions_commercials_question(12) = "Would You like to save?"
    sysCaptions_commercials_question(13) = "Would You like to close Auto dispo?"
    sysCaptions_commercials_question(14) = "Would You like to close invoices?"
    sysCaptions_commercials_question(15) = "Would You like to save changes in dispo?"
    sysCaptions_commercials_question(16) = "Would You like to close template?"
    sysCaptions_commercials_question(17) = "Would You like to close dispo?"
    sysCaptions_commercials_question(18) = "This template already exists, overwrite it?"
    
    sysCaptions_commercials_question(19) = "Would You like to delete non existing campaigns?"
    sysCaptions_commercials_question(20) = "Please open dispo that You wish to recreate!"
    sysCaptions_commercials_question(21) = "Would You like to recreate selected day dispo?"
    sysCaptions_commercials_question(22) = "Are you sure?"
    sysCaptions_commercials_question(23) = "Would You like to recreate all days dispo from today?"
    sysCaptions_commercials_question(24) = "Would You like to open invoice?"
    sysCaptions_commercials_question(25) = "Would You like to close without save?"
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageCommercials_English: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub


Public Sub setLanguageCommercials_Hungarian()
On Error GoTo ErrorHandler

    '*******************************************************************************
    '*** main buttons tooltip text Hungarian
    '*******************************************************************************
    sysCaptions_commercials_tooltiptext(0) = "Összes megrendelés listája"
    sysCaptions_commercials_tooltiptext(1) = "Megrendelés keresése [CTRL]+[F]"
    sysCaptions_commercials_tooltiptext(2) = "Keresés indítása"
    sysCaptions_commercials_tooltiptext(3) = "Új megrendelés"
    
    sysCaptions_commercials_tooltiptext(5) = "Megrendelés szerkesztése"
    sysCaptions_commercials_tooltiptext(6) = "Megrendelés mentése"
    sysCaptions_commercials_tooltiptext(7) = "Mentés új kampányként"
    sysCaptions_commercials_tooltiptext(8) = "Megrendelés törlése"
    
    
    sysCaptions_commercials_tooltiptext(10) = "Reklám diszpó megnyitása"
    sysCaptions_commercials_tooltiptext(11) = "Reklám diszpó mentése"
    sysCaptions_commercials_tooltiptext(12) = "Reklám diszpó mentése másként"
    sysCaptions_commercials_tooltiptext(13) = "Reklámblokk hozzáadása"
    sysCaptions_commercials_tooltiptext(14) = "Új reklám diszpó"
    sysCaptions_commercials_tooltiptext(15) = "Törlés"
    sysCaptions_commercials_tooltiptext(16) = "Diszpó nyomtatása"
    sysCaptions_commercials_tooltiptext(17) = "Diszpó bezárása"
    sysCaptions_commercials_tooltiptext(18) = "Visszaállítási pontok"
    sysCaptions_commercials_tooltiptext(19) = ""
    
    sysCaptions_commercials_tooltiptext(20) = "Hanganyag hozzáadása"
    sysCaptions_commercials_tooltiptext(22) = "Hanganyag szerkesztése"
    sysCaptions_commercials_tooltiptext(23) = "Hanganyag mentése"
    sysCaptions_commercials_tooltiptext(24) = "Hanganyag törlése"
    sysCaptions_commercials_tooltiptext(25) = "Keresés"
    
    '*******************************************************************************
    '*** main buttons Hungarian
    '*******************************************************************************
    sysCaptions_commercials_button(0) = "REKLÁMOK"
    sysCaptions_commercials_button(1) = "BLOKKOK"
    
    sysCaptions_commercials_button(2) = "MEGRENDELÉSEK"
    sysCaptions_commercials_button(3) = "HANGANYAGOK"
    
    sysCaptions_commercials_button(4) = "frissít"
    sysCaptions_commercials_button(5) = "JEGYZET"
    
    sysCaptions_commercials_button(6) = "sablonok"
    sysCaptions_commercials_button(7) = "ellenõrzés"
    
    sysCaptions_commercials_button(8) = "CSATOL"
    sysCaptions_commercials_button(9) = "CSATOL" '"CSERE"
    
    sysCaptions_commercials_button(10) = "SZÛRÉS"
    sysCaptions_commercials_button(11) = "MIND"
    sysCaptions_commercials_button(12) = "Auto diszpó"
    sysCaptions_commercials_button(13) = "Sugárzási terv"
    sysCaptions_commercials_button(14) = "FOGLALÁSOK"
    sysCaptions_commercials_button(15) = "BEOSZTÁS"
    
    sysCaptions_commercials_button(16) = "ADÁSBAN"
    sysCaptions_commercials_button(17) = ""
    
    sysCaptions_commercials_button(18) = "részletek"
    sysCaptions_commercials_button(19) = "KILÉPÉS"
    
    sysCaptions_commercials_button(20) = "Szövegtervezet"
    sysCaptions_commercials_button(21) = "Kész szöveg"
    sysCaptions_commercials_button(22) = "Instrukciók"
    
    ' templates
    sysCaptions_commercials_button(23) = "Sablon beolvasása"
    sysCaptions_commercials_button(24) = "Diszpó mentése sablonba"
    sysCaptions_commercials_button(25) = "Sablon beállítások"
    sysCaptions_commercials_button(26) = "Blokk beállítások másolása"
    sysCaptions_commercials_button(27) = "Reklámsávok szerkesztése"
    
    sysCaptions_commercials_button(28) = "ELLENÕRIZ"
    
    sysCaptions_commercials_button(29) = "Törölt k."
    sysCaptions_commercials_button(30) = "ÚJRAKÉSZÍTÉS"
    
    sysCaptions_commercials_button(31) = "mentett üzenet"
    
    sysCaptions_commercials_button(32) = "KIJELÖL MIND"
    
    sysCaptions_commercials_button(33) = "NYOMTATÁS"
    
    sysCaptions_commercials_button(34) = "SZÛRÕK"
    sysCaptions_commercials_button(35) = "EREDMÉNY"
    sysCaptions_commercials_button(36) = "üzenet mentése"
    sysCaptions_commercials_button(37) = "üzenet küldése"
    sysCaptions_commercials_button(38) = "diszpó frissítése"
    
    sysCaptions_commercials_button(39) = "Gyártás"
    sysCaptions_commercials_button(40) = "Számlázás"
    
    sysCaptions_commercials_button(41) = "Megnyitás"
    sysCaptions_commercials_button(42) = "Szerkesztés"
    sysCaptions_commercials_button(43) = "Nyomtatás"
    sysCaptions_commercials_button(44) = "Nyomt. nézet"
    
    sysCaptions_commercials_button(45) = "Exportálás"
    sysCaptions_commercials_button(46) = "Telj. igazolás"
    sysCaptions_commercials_button(47) = "Új eladó"
    sysCaptions_commercials_button(48) = "Diszpók újrakészítése"
    
    '*******************************************************************************
    '*** common display database Hungarian
    '*******************************************************************************
    
    
    
    '*******************************************************************************
    '*** common display Hungarian
    '*******************************************************************************
    sysCaptions_commecials_expression(0) = "Megrendelések"
    sysCaptions_commecials_expression(1) = "Diszpó"
    
    sysCaptions_commecials_expression(2) = "érvényes"
    
    sysCaptions_commecials_expression(3) = "Sorszám"
    sysCaptions_commecials_expression(4) = "Kampány"
    sysCaptions_commecials_expression(5) = "Ügyfél"
    sysCaptions_commecials_expression(6) = "Besorolás"
    sysCaptions_commecials_expression(7) = "Marketinges"
    sysCaptions_commecials_expression(8) = "Kategória"
    sysCaptions_commecials_expression(9) = "Blokk típus"
    
    sysCaptions_commecials_expression(10) = "Szövegtervezet"
    sysCaptions_commecials_expression(11) = "Gyártani kell"
    sysCaptions_commecials_expression(12) = "Reklámhang"
    
    sysCaptions_commecials_expression(13) = "Adásban"
    sysCaptions_commecials_expression(14) = ""
    sysCaptions_commecials_expression(15) = ""
    sysCaptions_commecials_expression(16) = "pontos"
    sysCaptions_commecials_expression(17) = "kiemelt"
    
    sysCaptions_commecials_expression(18) = ""
    sysCaptions_commecials_expression(19) = ""
    
    sysCaptions_commecials_expression(20) = ""
    sysCaptions_commecials_expression(21) = ""
    sysCaptions_commecials_expression(22) = ""
    sysCaptions_commecials_expression(23) = "nincs beállított hanganyag"
    sysCaptions_commecials_expression(24) = ""
    sysCaptions_commecials_expression(25) = "megrendelés"
    sysCaptions_commecials_expression(27) = "reklámhang hozzáadása "
    
    sysCaptions_commecials_expression(28) = "Megrendelõ" ' showdispotext
    sysCaptions_commecials_expression(31) = ""
    sysCaptions_commecials_expression(32) = "Kampány idõtartama"
    sysCaptions_commecials_expression(33) = "sugárzások"
    sysCaptions_commecials_expression(34) = "összesen"
    sysCaptions_commecials_expression(35) = "sugárzás"
    sysCaptions_commecials_expression(36) = "reklámok"
    sysCaptions_commecials_expression(37) = "blokkok"
    sysCaptions_commecials_expression(38) = "Összesítés" 'Summary
    sysCaptions_commecials_expression(39) = ""
    sysCaptions_commecials_expression(40) = ""
    sysCaptions_commecials_expression(41) = ""
    
    sysCaptions_commecials_expression(46) = "Elhangzások"
    sysCaptions_commecials_expression(47) = "Beosztás"
    
    ' templates
    sysCaptions_commecials_expression(42) = "Sablon mentése"
    sysCaptions_commecials_expression(43) = "A reklámsablon megnevezése"
    sysCaptions_commecials_expression(44) = "Sablon beolvasása"
    sysCaptions_commecials_expression(45) = "Válasszon sablont"
    
    sysCaptions_commecials_expression(48) = "Adásban"
    
    sysCaptions_commecials_expression(49) = "idõsávok"
    sysCaptions_commecials_expression(50) = "sáv"
    sysCaptions_commecials_expression(51) = "Reklámsávok szerkesztése"
    
    sysCaptions_commecials_expression(52) = "Reklám sablonok"
    
    sysCaptions_commecials_expression(53) = "Idõpont"
    sysCaptions_commecials_expression(54) = "Cím"
    sysCaptions_commecials_expression(55) = "Összeállítás"
    sysCaptions_commecials_expression(56) = "Blokk típus"
    sysCaptions_commecials_expression(57) = "Max. hossz"
    sysCaptions_commecials_expression(58) = "Cím állítás"
    sysCaptions_commecials_expression(59) = "Reklámblokk"
    
    sysCaptions_commecials_expression(60) = "Kalendárium"
    
    ' change sound
    sysCaptions_commecials_expression(61) = "MÓD"
    sysCaptions_commecials_expression(62) = "Intervallum"
    sysCaptions_commecials_expression(63) = "Hanganyag"
    sysCaptions_commecials_expression(64) = "A kampány teljes ideje alatt"
    sysCaptions_commecials_expression(65) = "Idõintervallumban"
    
    sysCaptions_commecials_expression(72) = "Hanganyag intervallumok: "
    sysCaptions_commecials_expression(73) = "intervallum hozzáadása"
    sysCaptions_commecials_expression(74) = "TÖR"
    
    ' dialog
    sysCaptions_commecials_expression(66) = "Lejátszás"
    sysCaptions_commecials_expression(67) = "Hely megjegyzése"
    
    ' frmPlaylistStatistic
    sysCaptions_commecials_expression(68) = " sugárzása" ' on the air
    sysCaptions_commecials_expression(69) = "Diszpó szöveg"
    sysCaptions_commecials_expression(70) = "Válasszon rádiót!"
    sysCaptions_commecials_expression(71) = "Mentés fájlba"
    
    ' select sounds for ontheair
    sysCaptions_commecials_expression(75) = "Válassza ki a kimutatásban szereplõ hanganyagokat!"
    
    
    ' delete order
    sysCaptions_commecials_expression(76) = "Megrendelés törlése a diszpókból"
    
    ' send to Player
    sysCaptions_commecials_expression(77) = "SZÖVEG"
    
    ' 42database
    sysCaptions_commecials_expression(78) = "BEZÁR"
    
    sysCaptions_commecials_expression(79) = "Kategória"
    sysCaptions_commecials_expression(80) = "Besorolás"
    sysCaptions_commecials_expression(81) = "Ügyfelek"
    sysCaptions_commecials_expression(82) = "Marketingesek"
    sysCaptions_commecials_expression(83) = "Reklámhangok"
    
    ' update dispo by time
    sysCaptions_commecials_expression(84) = "Diszpók módosítása a sablon alapján"
    sysCaptions_commecials_expression(85) = "Elsõ nap"
    sysCaptions_commecials_expression(86) = ""
    
    ' frmAutoDispo
    sysCaptions_commecials_expression(87) = "Összesen: %(var1) nap"
    sysCaptions_commecials_expression(88) = "Összesen: %(var1) óra %(var2) perc %(var3) másodperc"
    sysCaptions_commecials_expression(89) = ""
    
    sysCaptions_commecials_expression(90) = "Változó idõpontok"
    sysCaptions_commecials_expression(91) = "Fix idõpontok"
    sysCaptions_commecials_expression(92) = "Minta"
    
    sysCaptions_commecials_expression(93) = "összesen"
    sysCaptions_commecials_expression(94) = "sugárzás"
    
    sysCaptions_commecials_expression(95) = "Hiányzik %(var1) sugárzás"
    sysCaptions_commecials_expression(96) = "%(var1) db. sugárzással több van diszponálva!"
    
    sysCaptions_commecials_expression(97) = "A diszponált idõpontok száma nem egyezik meg \na megrendelésben megadott elhangzások számával!\n\n Idõpontok: %(var1) \nMegrendelés: %(var2)\n %(var3)"
    
    sysCaptions_commecials_expression(98) = "Összesen: %(var1) nap %(var2) sugárzás"
    sysCaptions_commecials_expression(99) = "Összesen: %(var1) sugárzás"
    
    
    'sysCaptions_commecials_expression (34) & ": " & itemCountDays(R) & " " & sysCaptions_common_expression(9) & " " & itemCount(R) & " " & sysCaptions_commecials_expression(35)
    
    
    sysCaptions_commecials_expression(100) = "Sablon"
    
    
    ' frmSetPieces
    sysCaptions_commecials_expression(101) = "Elhangzások száma összesen"
    
    sysCaptions_commecials_expression(102) = "Összesen %(var1) sugárzás a %(var2) sugárzásból ( %(var3) db)"
    
    ' frmStatistics
    sysCaptions_commecials_expression(103) = "Kimutatások"
    
    ' frmCalendar
    sysCaptions_commecials_expression(104) = "Napi diszpó megnyitása"
    sysCaptions_commecials_expression(105) = "Napi diszpó mentése"
    
    ' frmAutoDispo
    sysCaptions_commecials_expression(106) = "Sorsolás"
    sysCaptions_commecials_expression(107) = "Törlés"
    sysCaptions_commecials_expression(108) = "Diszpó készítése"
    sysCaptions_commecials_expression(109) = "Blokk maximális idõtartamának figyelése"
    
    sysCaptions_commecials_expression(110) = "A minta elsõ napja"
    sysCaptions_commecials_expression(111) = "A minta utolsó napja"
    sysCaptions_commecials_expression(112) = "Ismétlés elsõ napja"
    sysCaptions_commecials_expression(113) = "Ismétlés utolsó napja"
    sysCaptions_commecials_expression(114) = "kalkulál"
    
    sysCaptions_commecials_expression(115) = "minta"
    sysCaptions_commecials_expression(116) = "ismétl"
    
    sysCaptions_commecials_expression(118) = "Napi sablonok"
    sysCaptions_commecials_expression(119) = "Fix mûsorelem"
    
    sysCaptions_commecials_expression(120) = "hangok"
    
    'sysCaptions_commecials_expression(121) = "felvéve"
    'sysCaptions_commecials_expression(122) = "felvette"
    
    sysCaptions_commecials_expression(123) = "Másolat"
    
    sysCaptions_commecials_expression(124) = "Szerkesztés"
    
    
    sysCaptions_commecials_expression(125) = "mind"
    sysCaptions_commecials_expression(126) = "lejáró"
    sysCaptions_commecials_expression(127) = "induló"
    
    sysCaptions_commecials_expression(128) = "Elhangz."
     
    sysCaptions_commecials_expression(130) = "Kérlek, olvasd be a reklámokat"
    
    sysCaptions_commecials_expression(131) = "Sorrend"
    
    sysCaptions_commecials_expression(132) = "Automatikus sorrend" 'diszpóba helyezéskor
        
    ' save as
    sysCaptions_commecials_expression(135) = "Intervallum"  'lblOrderSaveAs(2)
    sysCaptions_commecials_expression(136) = "sugárzások"  'fraDisposition.caption
    sysCaptions_commecials_expression(137) = "Korábbi diszpó alapján" 'optUseOldTermines(0)
    sysCaptions_commecials_expression(138) = "Magam állítom be késõbb"  'optUseOldTermines(1)
    
    sysCaptions_commecials_expression(139) = "hanganyag"  'fraSound.caption
    sysCaptions_commecials_expression(140) = "Korábbi hanganyag" 'optUseOldSound(0)
    sysCaptions_commecials_expression(141) = "Adatbázisból"  'optUseOldSound(1)
    sysCaptions_commecials_expression(142) = "Új hanganyag"  'optUseOldSound(2)
    sysCaptions_commecials_expression(143) = "Nincs még hanganyag"   'optUseOldSound(3)
    sysCaptions_commecials_expression(144) = "Reklámhangok"  'lblOrderSaveAs(4)
    sysCaptions_commecials_expression(145) = "Megrendelés mentése másként"
    
    sysCaptions_commecials_expression(146) = "Minden fájl"
    sysCaptions_commecials_expression(147) = "Microsoft Excel fájlok"
    
    sysCaptions_commecials_expression(148) = "Ügynökség"
    sysCaptions_commecials_expression(149) = "nincs hanganyag"
    
    sysCaptions_commecials_expression(150) = "NYOMTATÁS" '"PRINT" 'btnPrintCommercialsList
    sysCaptions_commecials_expression(151) = "Hanganyag"
    
    sysCaptions_commecials_expression(152) = "Törölt sugárzások"
    
    sysCaptions_commecials_expression(153) = "Sugárzás tervezet"
    sysCaptions_commecials_expression(154) = "SUG. TERV"
    
    sysCaptions_commecials_expression(155) = "készpénz"
    sysCaptions_commecials_expression(156) = "kompenzáció"
    
    sysCaptions_commecials_expression(157) = "bankkártya"
    sysCaptions_commecials_expression(158) = "átutalás"
    sysCaptions_commecials_expression(159) = "csekk"
    sysCaptions_commecials_expression(160) = "banki befizetés"
    
    sysCaptions_commecials_expression(161) = "termines"
    sysCaptions_commecials_expression(162) = ""
    sysCaptions_commecials_expression(163) = ""
 
    
    'sysCaptions_commecials_expression(165) = "megrendelés"
    sysCaptions_commecials_expression(166) = "megr. + hang."
    
    sysCaptions_commecials_expression(167) = "Produkció"
    
    sysCaptions_commecials_expression(168) = "CRM ID"
    sysCaptions_commecials_expression(169) = "Ügynökségi ID"
    
    sysCaptions_commecials_expression(170) = "Indul"
    sysCaptions_commecials_expression(171) = "Vége"
    sysCaptions_commecials_expression(172) = ""
    sysCaptions_commecials_expression(173) = ""
    sysCaptions_commecials_expression(174) = ""
    sysCaptions_commecials_expression(175) = "Csatolva"
    sysCaptions_commecials_expression(176) = "Hang"
    
    sysCaptions_commecials_expression(180) = "Válassza ki a rádiót!"
    sysCaptions_commecials_expression(181) = "A hanganyag nem törölhetõ, mert csatolva van a következõ megrendelésekhez: "
    sysCaptions_commecials_expression(182) = "Válasszon napot"
    sysCaptions_commecials_expression(183) = "Válassza ki blokk típusát!"
    sysCaptions_commecials_expression(184) = "Válassza ki a törlendõ megrendelést"
    sysCaptions_commecials_expression(185) = "Az engedélyezettnél hosszabb blokkok:"
 
    sysCaptions_commecials_expression(186) = "CRM ID"
    sysCaptions_commecials_expression(187) = "Ügynökségi ID"
    
    '*******************************************************************************
    '*** details
    '*******************************************************************************
    sysCaptions_commercials_details(0) = "Név"
    sysCaptions_commercials_details(1) = "Kontakt sz."
    sysCaptions_commercials_details(2) = "Telefon"
    sysCaptions_commercials_details(3) = "Telefon 2"
    sysCaptions_commercials_details(4) = "Fax"
    sysCaptions_commercials_details(5) = "Email"
    sysCaptions_commercials_details(6) = "Web"
    
    sysCaptions_commercials_details(7) = "Marketinges"
    sysCaptions_commercials_details(8) = "Ügynökség"    'ugynokseg
    sysCaptions_commercials_details(9) = "Besorolás"  '
    sysCaptions_commercials_details(10) = "Cím"
    sysCaptions_commercials_details(11) = "Irányítószám"
    sysCaptions_commercials_details(12) = "Helység"
    sysCaptions_commercials_details(13) = "Ország"
    sysCaptions_commercials_details(14) = "Régió"

    sysCaptions_commercials_details(15) = "Bankszlasz."
    sysCaptions_commercials_details(16) = "IBAN kód"
    sysCaptions_commercials_details(17) = "SWIFT kód"
    sysCaptions_commercials_details(18) = "Adószám"
    sysCaptions_commercials_details(19) = "Cégj. szám"
    
    sysCaptions_commercials_details(20) = "új"
    sysCaptions_commercials_details(21) = "ment"
    sysCaptions_commercials_details(22) = "szerkeszt"
    sysCaptions_commercials_details(23) = "mégse"
    
    sysCaptions_commercials_details(24) = "Kampányok listázása"
    sysCaptions_commercials_details(25) = "Ügyfelek"
    sysCaptions_commercials_details(26) = "Ügynökségek "
    sysCaptions_commercials_details(27) = "Marketingesek  "
    sysCaptions_commercials_details(28) = "keres"
    sysCaptions_commercials_details(29) = "" '""
    sysCaptions_commercials_details(30) = "Fizet. mód"
    
    sysCaptions_commercials_details(31) = "Lev. cím"
    
    sysCaptions_commercials_details(32) = "Produkció"
    
    sysCaptions_commercials_details(33) = "Köz. adósz."
    
    sysCaptions_commercials_details(34) = "kilép"
    
    '*******************************************************************************
    '*** bill
    '*******************************************************************************
    sysCaptions_commercials_billing(0) = "Számlázás"
    
    sysCaptions_commercials_billing(1) = "Számla"
    sysCaptions_commercials_billing(2) = "Beállítások"
    sysCaptions_commercials_billing(3) = "Új számla"
    sysCaptions_commercials_billing(4) = "Számlák listája"
    sysCaptions_commercials_billing(5) = "Számla beállítások"
    
    sysCaptions_commercials_billing(6) = "Új tétel"
    sysCaptions_commercials_billing(7) = "tétel törlése"
    
    sysCaptions_commercials_billing(8) = "Szla szerkesztése"
    sysCaptions_commercials_billing(9) = "Számla OK"
    
    sysCaptions_commercials_billing(10) = "Szla nyomtatása"
    
    sysCaptions_commercials_billing(11) = "Számla kelte"
    sysCaptions_commercials_billing(12) = "Teljesítés"
    sysCaptions_commercials_billing(13) = "Határidõ"
    sysCaptions_commercials_billing(14) = "Fiz. módja"
    
    sysCaptions_commercials_billing(15) = "Megjegyzés"
    
    sysCaptions_commercials_billing(16) = "Tétel neve"
    sysCaptions_commercials_billing(17) = "Kampány"
    sysCaptions_commercials_billing(18) = "Vtsz/Szj"
    sysCaptions_commercials_billing(19) = "Áfa"
    sysCaptions_commercials_billing(20) = "Egység"
    sysCaptions_commercials_billing(21) = "Mennyiség"
    sysCaptions_commercials_billing(22) = "Egységár"
    sysCaptions_commercials_billing(23) = "Nettó érték"
    sysCaptions_commercials_billing(24) = "Áfa érték"
    sysCaptions_commercials_billing(25) = "Bruttó érték"
    
    sysCaptions_commercials_billing(26) = "Tételek listája"
    sysCaptions_commercials_billing(27) = "Számla megnyitása"
    
    sysCaptions_commercials_billing(28) = "Számla félretesz" 'btnBMainInvoiceSaveToTemp
    sysCaptions_commercials_billing(29) = "Számla mentése" 'btnBMainInvoiceStore
    sysCaptions_commercials_billing(30) = "Mentés és nyomtatás" 'btnBMainInvoiceStoreAndPrint
    sysCaptions_commercials_billing(31) = "Mégsem" 'btnBMainInvoiceCancel
    
    sysCaptions_commercials_billing(32) = "Példány nyomt."
    sysCaptions_commercials_billing(33) = "Nyomtatási nézet"
    
    sysCaptions_commercials_billing(34) = "Fizetendõ"
    sysCaptions_commercials_billing(35) = "Hátralék"
    
    sysCaptions_commercials_billing(36) = "Dátum"
    sysCaptions_commercials_billing(37) = "Összeg"
    
    sysCaptions_commercials_billing(38) = "teljes összeg"
    sysCaptions_commercials_billing(39) = "részösszeg"
    
    sysCaptions_commercials_billing(40) = "Befizetés"
    
    sysCaptions_commercials_billing(41) = "Állapot"
    
    sysCaptions_commercials_billing(42) = "Kedvezmény"
    
    sysCaptions_commercials_billing(43) = "Kiállított számlák"
    sysCaptions_commercials_billing(44) = "Félretett számlák"
    sysCaptions_commercials_billing(45) = "Sztornózott számlák"
    sysCaptions_commercials_billing(46) = "Mínuszos számlák"
    
    sysCaptions_commercials_billing(47) = "Fizetési határidõ"
    
    sysCaptions_commercials_billing(48) = "Nem kifizetett"
    sysCaptions_commercials_billing(49) = "Rész teljesített"
    sysCaptions_commercials_billing(50) = "Kifizetett"
    
    sysCaptions_commercials_billing(51) = "Eredeti számla"
    sysCaptions_commercials_billing(52) = "Rendelés szám"
    sysCaptions_commercials_billing(53) = "Hirdetés címe"
    sysCaptions_commercials_billing(54) = "Vevõ"
    
    sysCaptions_commercials_billing(56) = "SZÁMLA KIÁLLÍTÁSA"
    sysCaptions_commercials_billing(57) = "SZÁMLA MEGTEKINTÉSE"
    
    sysCaptions_commercials_billing(58) = "Intervallum"
    sysCaptions_commercials_billing(59) = "Fizetés módja"
    
    sysCaptions_commercials_billing(60) = "Számla állapota"
    sysCaptions_commercials_billing(61) = "Számlázási tételek"
    sysCaptions_commercials_billing(62) = "Új telj. igazolás"
    sysCaptions_commercials_billing(63) = "Sztornózás"
    
    sysCaptions_commercials_billing(64) = "Hiányzó számla adatok"
    'sysCaptions_commercials_warning(39) = ""
    
    '*******************************************************************************
    '*** framework
    '*******************************************************************************
    sysCaptions_commercials_framework(0) = "Keretszerzõdések"
    sysCaptions_commercials_framework(1) = "Szerzõdés ID"
    sysCaptions_commercials_framework(2) = "Saját ID"
    sysCaptions_commercials_framework(4) = "Sugárzások"
    sysCaptions_commercials_framework(5) = "Teljes érték"
    sysCaptions_commercials_framework(6) = "Fiz. periódus"
    sysCaptions_commercials_framework(7) = "Per. érték"
    sysCaptions_commercials_framework(8) = "Megjegyzés"
    sysCaptions_commercials_framework(9) = "Megrendelések"
    sysCaptions_commercials_framework(10) = "Teljes. ideje"
    sysCaptions_commercials_framework(11) = "Menny. össz."
    
    '*******************************************************************************
    '*** production sheet
    '*******************************************************************************
    sysCaptions_commercials_sheet(0) = "Gyártási lap"
    sysCaptions_commercials_sheet(1) = "Gyárt. lap"
    sysCaptions_commercials_sheet(2) = "Megrendelés ID"
    sysCaptions_commercials_sheet(3) = "Adásban"
    sysCaptions_commercials_sheet(4) = "Visszaigazolás"
    sysCaptions_commercials_sheet(5) = "Email küldés"
    sysCaptions_commercials_sheet(6) = "Megrendelt hossz"
    sysCaptions_commercials_sheet(7) = "Kész hossz"
    sysCaptions_commercials_sheet(8) = "Kért reklámhang"
    sysCaptions_commercials_sheet(9) = "Zene"
    sysCaptions_commercials_sheet(10) = "Hangulat"
    sysCaptions_commercials_sheet(11) = "Extrák"
    sysCaptions_commercials_sheet(12) = "Kreatív"
    sysCaptions_commercials_sheet(13) = "Jóváhagyó"
    sysCaptions_commercials_sheet(14) = ""
    
    '*******************************************************************************
    '*** INTERACTION warning Hungarian
    '*******************************************************************************
    sysCaptions_commercials_warning(0) = ""
    sysCaptions_commercials_warning(1) = "A hanganyag nem található"
    sysCaptions_commercials_warning(2) = "A megrendelés nem található!"
    sysCaptions_commercials_warning(3) = "A reklámok mappa nem található"
    sysCaptions_commercials_warning(4) = "Reklám elhangzások: az adatbázis nem található"
    sysCaptions_commercials_warning(5) = "Nem található a reklám sablonok mappa!"
    sysCaptions_commercials_warning(6) = "Nem található reklámok elérési útja"
    sysCaptions_commercials_warning(7) = "A megrendelés nem található, valószínüleg törölték!"
    sysCaptions_commercials_warning(8) = "Az átmeneti mappa nem található!"
    sysCaptions_commercials_warning(9) = ""
    sysCaptions_commercials_warning(10) = "Nincs ezen a néven elmentett sablon!"
    sysCaptions_commercials_warning(11) = "Az ismétlés kezdõ dátuma csak a minta utolsó napja után következhet!"
    sysCaptions_commercials_warning(12) = "Már fut a program!"
    sysCaptions_commercials_warning(13) = ""
    
    'CheckExpiring
    sysCaptions_commercials_warning(14) = "Hiányzó clx beállítások"
    sysCaptions_commercials_warning(15) = "Aktuálitásukat vesztett megrendelések"
    sysCaptions_commercials_warning(16) = "Hiányzó hanganyagok"
    sysCaptions_commercials_warning(17) = "Nem egyezik meg a diszpóban és a megrendelésekben beállított hanganyag (a hanganyag valószínüleg ki lett cserélve, de nem lett aktualizálva a diszpó listában)"

    'checkAndRepairSounds
    sysCaptions_commercials_warning(18) = "Ellenõrizze az alábbi blokkok mûsorelem beállításait"
    sysCaptions_commercials_warning(19) = "Nem létezõ vagy törölt megrendelések"
    sysCaptions_commercials_warning(20) = "A kampány idõintervallumon kívül esõ megrendelések"
    sysCaptions_commercials_warning(21) = "Nincs beállított hanganyag"
    sysCaptions_commercials_warning(22) = "A beállított hanganyag hiányzik"
    sysCaptions_commercials_warning(23) = "Ellenõrzéskor megváltoztatott és beállított hanganyagok"
    
    'checkOnlyBlocks
    sysCaptions_commercials_warning(24) = "Ellenõrizze az alábbi blokkok típusát"
    
    sysCaptions_commercials_warning(25) = "A kampány lejárt, ezért nem szerkeszthethetõ az Auto Diszpóval!"
    sysCaptions_commercials_warning(26) = "Elmúlt nap sugárzásai nem módosíthatók!"
    
    sysCaptions_commercials_warning(27) = "Nem sikerül kapcsolódni a lejátszó programhoz."
    
    sysCaptions_commercials_warning(28) = "Hanganyag hozzáadásához be kell zárni a diszpót.\nFolytatja?"
    sysCaptions_commercials_warning(29) = "Új megrendelés felviteléhez be kell zárni a diszpót.\nFolytatja?"
    sysCaptions_commercials_warning(30) = "Megrendelés módosításához be kell zárni a diszpót.\nFolytatja?"
    sysCaptions_commercials_warning(31) = "Megrendelés mentéséhez be kell zárni a diszpót.\nFolytatja?"
    sysCaptions_commercials_warning(32) = "Megrendelés törléséhez be kell zárni a diszpót.\nFolytatja?"
    sysCaptions_commercials_warning(33) = ""
    sysCaptions_commercials_warning(34) = "A kiválasztott napon már létezik diszpó. Felülírja?"
    sysCaptions_commercials_warning(35) = "Hiányzik a hanganyag az intervallum(ok)ban: "
    sysCaptions_commercials_warning(36) = "A név már szerepel az adatbázisban!"
    
    sysCaptions_commercials_warning(37) = "Hiányzik a napi reklámsablon"
    
    sysCaptions_commercials_warning(38) = "A kampány lejárt, ezért a módosítás nem lehetséges!\nHasználja a 'Megrendelés mentése másként' opciót!"
                                          
    sysCaptions_commercials_warning(39) = ""
    
    sysCaptions_commercials_warning(40) = "Ellenõrizze a napi sablon beállításokat!"
    
    sysCaptions_commercials_warning(41) = "A kampány lejárt, csak a számlázási beállítások módosíthatók!"
    sysCaptions_commercials_warning(42) = "Lejárt kampány nem törölhetõ!"
    sysCaptions_commercials_warning(43) = "Futó kampány nem törölhetõ!\nMódosítsa a kampány érvényességét!"
    
    sysCaptions_commercials_warning(44) = "Olvasson be egy diszpót!"
    sysCaptions_commercials_warning(45) = "A dokumentum használatban van. Zárja be a dokumentumot!"
    sysCaptions_commercials_warning(46) = "Ellenõrizze a napok intervallumát!"
    sysCaptions_commercials_warning(47) = "Nincs beállított reklámsáv profil!"
    
    sysCaptions_commercials_warning(48) = "A %(var1) törlése elõtt törölje a reklámokat a blokkból!"
    
    '"Biztos beolvassa a " & selDisplayDay & " diszpót a " & selExtractedSavedTime & " állapota alapján?"
    
    
    sysCaptions_commercials_warning(49) = "Hanganyag hozzáadása folyamatban"
    sysCaptions_commercials_warning(50) = "A kampány kezdõ dátum nem lehet a mainál korábbi idõpont!"
    sysCaptions_commercials_warning(51) = "Futó kampány kezdõ dátum nem módosítható!"
    sysCaptions_commercials_warning(52) = "A kampány kezdõ dátum nem lehet a mainál korábbi idõpont!"
    sysCaptions_commercials_warning(53) = "A kampány vége dátum nem lehet a mainál korábbi idõpont!"
    sysCaptions_commercials_warning(54) = "A kampány vége %(var1) nem elõzheti meg a kampány kezdetét! %(var2)"
    sysCaptions_commercials_warning(55) = "Megváltozott a kampány intervalluma, a program módosította a hanganyag intervallumokat.\nMentse el ismét a megrendelést!"
    sysCaptions_commercials_warning(56) = "A kampány %(var1) és %(var2) között érvényes,\nezért nem diszponálható a %(var3) napon!"
    
    '*******************************************************************************
    '*** INTERACTION question Hungarian
    '*******************************************************************************
    sysCaptions_commercials_question(0) = ""
    sysCaptions_commercials_question(1) = "Biztos törli a megrendelést?"
    sysCaptions_commercials_question(2) = "Biztos törli a hanganyagot?"
    
    sysCaptions_commercials_question(3) = "Biztos törli a reklámblokkot?"
    sysCaptions_commercials_question(4) = "Biztos törli a reklámot?"
    sysCaptions_commercials_question(5) = ""
    sysCaptions_commercials_question(6) = "Biztos törli a reklámhangot?"
    sysCaptions_commercials_question(7) = "Törli a hanganyagot a megrendelésbõl?"
    sysCaptions_commercials_question(8) = "Törli az idõpontokat?"
    sysCaptions_commercials_question(9) = "Törli a reklámsáv beállítást?"
    sysCaptions_commercials_question(10) = "Menti a reklámsáv beállítást?"
    sysCaptions_commercials_question(11) = "Biztos törli?"
    sysCaptions_commercials_question(12) = "Menti a sugárzásokat?"
    sysCaptions_commercials_question(13) = "Biztos bezárja az Auto diszpót?"
    sysCaptions_commercials_question(14) = "Biztos bezárja a számlát?"
    sysCaptions_commercials_question(15) = "Menti a változtatásokat a diszpóban?"
    sysCaptions_commercials_question(16) = "Biztos bezárja a reklamsablont"
    sysCaptions_commercials_question(17) = "Biztos bezárja a diszpót"
    sysCaptions_commercials_question(18) = "Ezen a néven már létezik sablon. Biztos felül akarja írni?"
    
    sysCaptions_commercials_question(19) = "Törli a nem létezõ kampányokat?"
    sysCaptions_commercials_question(20) = "Töltsd be a diszpót, amelyet újra szeretnél generálni!"
    sysCaptions_commercials_question(21) = "Biztos újra generálod a napi diszpót?"
    sysCaptions_commercials_question(22) = "Egészen biztos?"
    sysCaptions_commercials_question(23) = "Biztos újra generálod az össze napi diszpót a mai naptól?"
    sysCaptions_commercials_question(24) = "Megnyitja a számlát?"
    sysCaptions_commercials_question(25) = "Kilép az adatok mentése nélkül?"
    
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setLanguageMusicScheduler_Hungarian: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setToolTipTextsCommercials()
On Error GoTo ErrorHandler

    With frm42Commercials.ToolbarOrders
        .ButtonToolTipText("all") = sysCaptions_commercials_tooltiptext(0)
        .ButtonToolTipText("search") = sysCaptions_commercials_tooltiptext(1)
        .ButtonToolTipText("go") = sysCaptions_commercials_tooltiptext(2)
        .ButtonToolTipText("new") = sysCaptions_commercials_tooltiptext(3)
        .ButtonToolTipText("cancel") = sysCaptions_common_expression(43)
        .ButtonToolTipText("edit") = sysCaptions_commercials_tooltiptext(5)
        .ButtonToolTipText("save") = sysCaptions_commercials_tooltiptext(6)
        .ButtonToolTipText("saveas") = sysCaptions_commercials_tooltiptext(7)
        .ButtonToolTipText("delete") = sysCaptions_commercials_tooltiptext(8)
        .ButtonToolTipText("productionsheet") = sysCaptions_commercials_sheet(0)
     End With
     
     With frm42Commercials.ToolbarDispo
        .ButtonToolTipText("dispoopen") = sysCaptions_commercials_tooltiptext(10)
        .ButtonToolTipText("disposave") = sysCaptions_commercials_tooltiptext(11)
        .ButtonToolTipText("disposaveas") = sysCaptions_commercials_tooltiptext(12)
        .ButtonToolTipText("dispoaddblock") = sysCaptions_commercials_tooltiptext(13)
        .ButtonToolTipText("disponew") = sysCaptions_commercials_tooltiptext(14)
        .ButtonToolTipText("dispodelete") = sysCaptions_commercials_tooltiptext(15)
        .ButtonToolTipText("dispoprint") = sysCaptions_commercials_tooltiptext(16)
        .ButtonToolTipText("dispoclose") = sysCaptions_commercials_tooltiptext(17)
        .ButtonToolTipText("backup") = sysCaptions_commercials_tooltiptext(18)
      End With
      
      With frm42Commercials.ToolbarSounds
        .ButtonToolTipText("new") = sysCaptions_commercials_tooltiptext(20)
        .ButtonToolTipText("cancel") = sysCaptions_common_expression(43) ' "Mégsem"
        .ButtonToolTipText("edit") = sysCaptions_commercials_tooltiptext(22)
        .ButtonToolTipText("save") = sysCaptions_commercials_tooltiptext(23)
        .ButtonToolTipText("delete") = sysCaptions_commercials_tooltiptext(24)
        .ButtonToolTipText("go") = sysCaptions_commercials_tooltiptext(25)
     End With
     
     With frm42Commercials.ToolbarTextSelector
        'Space(20 - Len("stuff")) & "stuff" & Space(20 - Len("stuff"))
        .ButtonCaption("production") = Space(14 - Len(sysCaptions_commercials_button(39))) & sysCaptions_commercials_button(39) & Space(14 - Len(sysCaptions_commercials_button(39))) '"Gyártás"
        .ButtonCaption("billing") = Space(14 - Len(sysCaptions_commercials_button(40))) & sysCaptions_commercials_button(40) & Space(14 - Len(sysCaptions_commercials_button(40)))  '"Számlázás"
        
        .ButtonCaption("planned") = Space(14 - Len(sysCaptions_commercials_button(20))) & sysCaptions_commercials_button(20) & Space(14 - Len(sysCaptions_commercials_button(20)))  '"Szövegtervezet"
        .ButtonCaption("text") = Space(14 - Len(sysCaptions_commercials_button(21))) & sysCaptions_commercials_button(21) & Space(14 - Len(sysCaptions_commercials_button(21)))  '"Kész szöveg"
     End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setToolTipTextsCommercials: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsCommercials()
On Error GoTo ErrorHandler
    
    With frm42Commercials
        .btnSystem(0).Caption = sysCaptions_commercials_button(0)
        .btnSystem(1).Caption = sysCaptions_commercials_button(1)
        .btnSelectedList(0).Caption = sysCaptions_commercials_button(2)
        .btnSelectedList(1).Caption = sysCaptions_commercials_button(3)
        .cmdUpdateList(0).Caption = sysCaptions_commercials_button(4)
        .cmdUpdateList(1).Caption = sysCaptions_commercials_button(4)
        .btnTop(1).Caption = sysCaptions_commercials_button(5)
        .btnTopSelector(0).Caption = sysCaptions_commercials_button(6)   'btnStructures
        .btnTopSelector(1).Caption = sysCaptions_commercials_button(7) 'btnCheckDispo
        .btnSystem(3).Caption = sysCaptions_commercials_button(19)
        
        .btnClearDeletedOrders.Caption = sysCaptions_commercials_button(29) ' = "Törölt k."
        .btnReCreateDispo.Caption = sysCaptions_commercials_button(30) ' = "ÚJRAKÉSZÍTÉS"
        
        
        .btnFilterSelectedAdTypeInWizard.Caption = sysCaptions_commercials_button(10)
        .btnFilterSelectedAdType.Caption = sysCaptions_commercials_button(10)
        
        .btnShowAllAdTypeInWizard.Caption = sysCaptions_commercials_button(11)
        .btnShowAllAdType.Caption = sysCaptions_commercials_button(11)
        
        .btnAutoDispo.Caption = sysCaptions_commercials_button(12)
        .btnPrintDispo.Caption = sysCaptions_commercials_button(13)
        .btnDispoStatistics.Caption = sysCaptions_commercials_button(14)
        .btnAdOrderDispoWizard.Caption = sysCaptions_commercials_button(15)
        '.btnAdOrderAir.Caption = sysCaptions_commercials_button(16)
        
        .optOrders(0).Caption = sysCaptions_commecials_expression(125)
        .optOrders(1).Caption = sysCaptions_commecials_expression(2)
        .optOrders(2).Caption = sysCaptions_commecials_expression(127)
        .optOrders(3).Caption = sysCaptions_commecials_expression(126)
        
        ' orders
        .chkToProduce.Caption = sysCaptions_commecials_expression(11)
        
        .lblAdStarts.Caption = sysCaptions_commecials_expression(13)
        '.lblAdEnds.Caption = sysCaptions_commecials_expression(14)
        '.lblNewsFeeds(5).Caption = sysCaptions_commecials_expression(15)
        .chkAdOrdersDispoStrict.Caption = sysCaptions_commecials_expression(16)
        
        .lblDispoCommand.Caption = sysCaptions_commecials_expression(128)
        
        .lblAdDispoText.Caption = sysCaptions_commecials_expression(47)
        
        .btnNoticeActualise.Caption = sysCaptions_commercials_button(28)
        
        .lblAdPriority.Caption = sysCaptions_commecials_expression(131)
        .chkUsePriority.Caption = sysCaptions_commecials_expression(132)
        
        .btnPrintCommercialsList.Caption = sysCaptions_commecials_expression(150) '= "PRINT" '
        
        .btnCreateInvoice.Caption = "SZÁMLA KIÁLLÍTÁSA"
        .btnShowInvoice.Caption = "SZÁMLA MEGTEKINTÉSE"
        
        
        .btnAdOrderPreview.Caption = sysCaptions_commecials_expression(154)
        
        .btnSystem(4).Caption = UCase(sysCaptions_commercials_framework(0))
        .btnSystem(5).Caption = UCase(sysCaptions_commercials_billing(0))
        
        ' labels
        setCaptionsCommercialsByTag "ordernr"
        setCaptionsCommercialsByTag "ordertitle"
        setCaptionsCommercialsByTag "soundtitle"
        
        setCaptionsCommercialsByTag "framework"
        setCaptionsCommercialsByTag "agencyid"
        
        ' buttons
        setCaptionsCommercialsByTag "thisCustomer"
        setCaptionsCommercialsByTag "thisAgency"
        setCaptionsCommercialsByTag "thisAgent"
        setCaptionsCommercialsByTag "thisProducer"
        
        ' clickable labels (buttons)
        setCaptionsCommercialsByTag "customer"
        setCaptionsCommercialsByTag "category"
        setCaptionsCommercialsByTag "agent"
        setCaptionsCommercialsByTag "agency"
        setCaptionsCommercialsByTag "type"
        setCaptionsCommercialsByTag "blocktype"
        setCaptionsCommercialsByTag "talents1"
        
        setCaptionsCommercialsByTag "producer"
        
        
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsCommercials: " & Err.Number)
    Resume ExitFromSub
End Sub

Private Sub setCaptionsCommercialsByTag(selTag As String)
On Error GoTo ErrorHandler
    
    With frm42Commercials
        Select Case selTag
            Case "ordernr"
                .lblAdNormal(0).Caption = sysCaptions_commecials_expression(3)
            Case "ordertitle"
                .lblAdNormal(1).Caption = sysCaptions_commecials_expression(4)
            Case "soundtitle"
                .lblAdNormal(2).Caption = sysCaptions_commecials_expression(151)
            Case "instructions"
                .lblAdNormal(3).Caption = sysCaptions_commecials_expression(151)
            
            Case "paymentmode"
                '.lblAdNormal(4).Caption = sysCaptions_commercials_details(30)
               
            Case "crmid"
                .lblAdNormal(3).Caption = sysCaptions_commecials_expression(168)  ' "CRM ID"
            
            Case "agencyid"
                .lblAdNormal(5).Caption = sysCaptions_commecials_expression(169)  ' "Ügynökségi ID"
            
            Case "thisCustomer", "thisAgency", "thisAgent", "thisProducer"
                .btnDetails(0).Caption = sysCaptions_commercials_button(18)
                .btnDetails(1).Caption = sysCaptions_commercials_button(18)
                .btnDetails(2).Caption = sysCaptions_commercials_button(18)
                
            Case "framework"
                .lblAdClickable(0).Caption = sysCaptions_commercials_framework(0)
            Case "customer"
                .lblAdClickable(1).Caption = sysCaptions_commecials_expression(5)
            Case "category"
                .lblAdClickable(4).Caption = sysCaptions_commecials_expression(6)
            Case "agent"
                .lblAdClickable(3).Caption = sysCaptions_commecials_expression(7)
            Case "agency"
                .lblAdClickable(2).Caption = sysCaptions_commecials_expression(148)       ' agency added 20110404
            Case "type"
                .lblAdClickable(5).Caption = sysCaptions_commecials_expression(8)
            Case "blocktype"
                .lblAdClickable(6).Caption = sysCaptions_commecials_expression(9)
            Case "talents1"
                .lblAdNormal(4).Caption = sysCaptions_commecials_expression(12)
                '.lblAdClickable(7).Caption = sysCaptions_commecials_expression(12)
        End Select
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsCommercialsByTag: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsTemplates()
On Error GoTo ErrorHandler
    
    With frmTemplatesButtons
        .Caption = sysCaptions_commecials_expression(52)
        .btnOpenStructure.Caption = sysCaptions_commercials_button(23)
        .btnSaveStructure.Caption = sysCaptions_commercials_button(24)
        .btnStructureDays.Caption = sysCaptions_commercials_button(25)
        .btnCopyStructureValues.Caption = sysCaptions_commercials_button(26)
        .btnDispoRanges.Caption = sysCaptions_commercials_button(27)
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsTemplates: " & Err.Number)
    Resume ExitFromSub
End Sub
    
Public Sub setCaptionsBlockSettings()
On Error GoTo ErrorHandler
    
    With frmBlock
        .Caption = sysCaptions_commecials_expression(59)
        
        .lblBlockTime.Caption = sysCaptions_commecials_expression(53)
        .lblBlockTitle.Caption = sysCaptions_commecials_expression(54)
        .lblBlockCLX.Caption = sysCaptions_commecials_expression(55)
        .lblBlockType.Caption = sysCaptions_commecials_expression(56)
        .lblBlockMaxLength.Caption = sysCaptions_commecials_expression(57)
        .btnSetTitle.Caption = sysCaptions_commecials_expression(58)
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsBlockSettingsv: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsAutoDispo()
On Error GoTo ErrorHandler
    
    With frmAutoDispo
        .Caption = sysCaptions_commercials_button(12)
        .lblDispoFrom.Caption = sysCaptions_commecials_expression(135)
        '.lblDispoBetween.Caption = sysCaptions_commecials_expression(88)
        '.lblValidTo.Caption = sysCaptions_commecials_expression(89)
        
        .optTimeMode(0).Caption = sysCaptions_commecials_expression(90)
        .optTimeMode(1).Caption = sysCaptions_commecials_expression(91)
        .optTimeMode(2).Caption = sysCaptions_commecials_expression(92)
        
        .cmdGoAutoDispo.Caption = sysCaptions_commecials_expression(106)
        .cmdClear.Caption = sysCaptions_commecials_expression(107)
        .CancelButton.Caption = sysCaptions_common_expression(43)
        .OKButton.Caption = "OK"
        
        
        .lblPatternFrom.Caption = sysCaptions_commecials_expression(110)
        .lblPatternTo.Caption = sysCaptions_commecials_expression(111)
        .lblRepeatFrom.Caption = sysCaptions_commecials_expression(112)
        .lblRepeatTo.Caption = sysCaptions_commecials_expression(113)
        .btnPatternModeCalculate.Caption = sysCaptions_commecials_expression(114)
        
        .btnShowFilter(0).Caption = sysCaptions_commercials_button(34) '"SZÛRÕK"
       .btnShowFilter(1).Caption = sysCaptions_commercials_button(35)  '"EREDMÉNY"
    
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsAutoDispo: " & Err.Number)
    Resume ExitFromSub
End Sub
    
Public Sub setCaptionsStructureWeek()
On Error GoTo ErrorHandler
    
    With frmStructureWeek
        .Caption = sysCaptions_commecials_expression(118)
        .CancelButton.Caption = sysCaptions_common_expression(43)
        .cmdEdit.Caption = sysCaptions_commecials_expression(124)

        .lblRadio.Caption = sysCaptions_common_metadata(69)
        '.lblBlockCLX.Caption = sysCaptions_common_expression(33) 'sysCaptions_commecials_expression(55)
        .chkIsFixed.Caption = sysCaptions_commecials_expression(119)
    End With

ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsStructureWeek: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsAdSaveAs()
On Error GoTo ErrorHandler
    
    With frmAdSaveAs
        .Caption = sysCaptions_commecials_expression(145)
        .fraOrder.Caption = sysCaptions_commecials_expression(25)
        .lblOrderSaveAs(1).Caption = sysCaptions_commecials_expression(4)
        .lblOrderSaveAs(2).Caption = sysCaptions_commecials_expression(135)
        .fraDisposition.Caption = sysCaptions_commecials_expression(136)
        .optUseOldTermines(0).Caption = sysCaptions_commecials_expression(137)
        .optUseOldTermines(1).Caption = sysCaptions_commecials_expression(138)
        
        .fraSound.Caption = sysCaptions_commecials_expression(139) '"sound"  '
        .optUseOldSound(0).Caption = sysCaptions_commecials_expression(140) '"previous sound" '
        .optUseOldSound(1).Caption = sysCaptions_commecials_expression(141) '"from database"  '
        .optUseOldSound(2).Caption = sysCaptions_commecials_expression(142) '"new sound"  '
        .optUseOldSound(3).Caption = sysCaptions_commecials_expression(143) '"no sound"   '
        .lblOrderSaveAs(4).Caption = sysCaptions_commecials_expression(144) '"Talents"  '
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsAdSaveAs: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsDetails()
On Error GoTo ErrorHandler
    
    With frmDetails
        .lblDetailName.Caption = " " & sysCaptions_commercials_details(0) '= "Name"
        .lblDetailContact.Caption = " " & sysCaptions_commercials_details(1)  '= "Contact"
        .lblDetailPhone1.Caption = " " & sysCaptions_commercials_details(2)  '= "Phone"
        .lblDetailPhone2.Caption = " " & sysCaptions_commercials_details(3)  '= "Phone 2"
        .lblDetailFax.Caption = " " & sysCaptions_commercials_details(4)  '= "Fax"
        .lblDetailEmail.Caption = " " & sysCaptions_commercials_details(5)  '= "Email"
        .lblDetailWeb.Caption = " " & sysCaptions_commercials_details(6)  '= "Web"
        
        .lblDetailAgent.Caption = " " & sysCaptions_commercials_details(7)  '= "Agent"
        .lblDetailAgency.Caption = " " & sysCaptions_commercials_details(8)  '= "Agency"    'ugynokseg
        .lblDetailCategory.Caption = " " & sysCaptions_commercials_details(9)  '= "Classificati."  '
        .lblDetailAddress.Caption = " " & sysCaptions_commercials_details(10)  '= "Address"
        .lblDetailPostCode.Caption = " " & sysCaptions_commercials_details(11)  '= "Postcode"
        .lblDetailCity.Caption = " " & sysCaptions_commercials_details(12)  '= "City"
        .lblDetailCountry.Caption = " " & sysCaptions_commercials_details(13)  '= "Country"
        .lblDetailRegion.Caption = " " & sysCaptions_commercials_details(14)  '= "Region"
    
        .lblDetailAccount.Caption = " " & sysCaptions_commercials_details(15)  '= "Account No"
        .lblDetailIbanCode.Caption = " " & sysCaptions_commercials_details(16)  '= "IBAN code"
        .lblSwiftCode.Caption = " " & sysCaptions_commercials_details(17)  '= "SWIFT code"
        .lblDetailTaxID.Caption = " " & sysCaptions_commercials_details(18)  '= "Tax ID"
        .lblDetailCorpRegNo.Caption = " " & sysCaptions_commercials_details(19)  '= "Corp. reg No"
        .lblDetailEuVatNo.Caption = " " & sysCaptions_commercials_details(33)  '= "EU VAT No"
        
        .lblDetailPaymentMode.Caption = " " & sysCaptions_commercials_details(30)  '= "Payment m."
    
        .btnNew.Caption = sysCaptions_commercials_details(20)
        .btnSave.Caption = sysCaptions_commercials_details(21)
        .btnEdit.Caption = sysCaptions_commercials_details(22)
        .btnCancel.Caption = sysCaptions_commercials_details(23)
        .btnSearchGo.Caption = sysCaptions_commercials_details(28)
        .btnExit.Caption = sysCaptions_commercials_details(34)
    
        .btnShowOrders.Caption = sysCaptions_commercials_details(24) & " >>"  '= "Kampányok listázása"
        .btnShowCustomers.Caption = sysCaptions_commercials_details(25)  '= "Ügyfelek"
        .btnShowAgencies.Caption = sysCaptions_commercials_details(26)  '= "Ügynökségek"
        .btnShowAgents.Caption = sysCaptions_commercials_details(27)  '= "Marketingesek"
        .btnShowProducers.Caption = sysCaptions_commercials_details(32)  ' = "Gyártók"
    
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsDetails: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsBilling()
10    On Error GoTo ErrorHandler
          
20        With frmBilling
30            .Caption = sysCaptions_commercials_billing(0)   ' számlázás
              
40            .lblInvoiceName.Caption = " " & sysCaptions_commercials_details(0) '= "Name"
50            .lblInvoicePhone.Caption = " " & sysCaptions_commercials_details(2)  '= "Phone"
60            .lblInvoiceFax.Caption = " " & sysCaptions_commercials_details(4)  '= "Fax"
70            .lblInvoiceEmail.Caption = " " & sysCaptions_commercials_details(5)  '= "Email"
80            .lblInvoiceWeb.Caption = " " & sysCaptions_commercials_details(6)  '= "Web"
              
90            .lblInvoiceAddress.Caption = " " & sysCaptions_commercials_details(10)  '= "Address"
100           .lblInvoicePostCode.Caption = " " & sysCaptions_commercials_details(11)  '= "Postcode"
110           .lblInvoiceCity.Caption = " " & sysCaptions_commercials_details(12)  '= "City"
120           .lblInvoiceCountry.Caption = " " & sysCaptions_commercials_details(13)  '= "Country"
130           .lblInvoiceRegion.Caption = " " & sysCaptions_commercials_details(14)  '= "Region"
          
140           .lblInvoiceAccount.Caption = " " & sysCaptions_commercials_details(15)  '= "Account No"
150           .lblInvoiceIbanCode.Caption = " " & sysCaptions_commercials_details(16)  '= "IBAN code"
160           .lblInvoiceSwiftCode.Caption = " " & sysCaptions_commercials_details(17)  '= "SWIFT code"
170           .lblInvoiceTaxID.Caption = " " & sysCaptions_commercials_details(18)  '= "Tax ID"
180           .lblInvoiceCorpRegNo.Caption = " " & sysCaptions_commercials_details(19)  '= "Corp. reg No"
190           .lblInvoiceEuVatNo.Caption = " " & sysCaptions_commercials_details(33)  '= "EU VAT No"
              
              
200           .btnShowInvoice.Caption = sysCaptions_commercials_billing(1) ' "Számla"
210           .btnShowSettings.Caption = sysCaptions_commercials_billing(2) ' "Beállítások"
220           .btnInvoiceNew.Caption = sysCaptions_commercials_billing(3) ' "Új számla"
230           .btnInvoiceList.Caption = sysCaptions_commercials_billing(4) ' "Számlák listája"
240           .btnInvoiceSettingOptions.Caption = sysCaptions_commercials_billing(5) ' "Számla beállítások"
250           .btnInvoiceSettingItemList.Caption = sysCaptions_commercials_billing(26) ' "Tételek listája"

260           .btnBMainNewItem.Caption = sysCaptions_commercials_billing(6) ' "Új tétel"
270           .btnBMainDeleteItem.Caption = sysCaptions_commercials_billing(7) ' "tétel törlése"
              
280           .btnItemsSettingNewItem.Caption = sysCaptions_commercials_billing(6) ' "Új tétel"
290           .btnItemsSettingDeleteItem.Caption = sysCaptions_commercials_billing(7) ' "tétel törlése"
              
              '.btnBMainInvoiceOpen.Caption = sysCaptions_commercials_billing(27) ' "Számla megnyitása"
300           .btnBMainInvoiceOK.Caption = sysCaptions_commercials_billing(9) ' "Számla OK"
310           .btnBMainInvoiceEdit.Caption = sysCaptions_commercials_billing(8) '"Szla szerkesztése"
320           .btnBMainInvoiceCancel.Caption = sysCaptions_commercials_billing(31) '"Cancel"
330           .btnBMainInvoicePrintIssue.Caption = sysCaptions_commercials_billing(32) ' példány nyomtatása
340           .btnBMainInvoicePrintPreview.Caption = sysCaptions_commercials_billing(33) ' nyomtatási nézet
              
350           .btnBMainInvoiceSaveToTemp.Caption = sysCaptions_commercials_billing(28) ' "Set aside"
360           .btnBMainInvoiceStore.Caption = sysCaptions_commercials_billing(29) '"Save invoice"
370           .btnBMainInvoiceStoreAndPrint.Caption = sysCaptions_commercials_billing(30) '"Save and print"
380           .btnBMainInvoiceCancelAtAll.Caption = sysCaptions_commercials_billing(31) '"Cancel"
               
390           .lblInvoiceOrderTitle.Caption = " " & sysCaptions_commecials_expression(3)
400           .lblInvoiceDate.Caption = " " & sysCaptions_commercials_billing(11) '" Számla kelte"
410           .lblInvoiceFulfillment.Caption = " " & sysCaptions_commercials_billing(12) '" Teljesítés"
420           .lblInvoicePaymentDue.Caption = " " & sysCaptions_commercials_billing(13) '" Határidõ"
              
       '       .lblInvoiceCampaign.Caption = " " & sysCaptions_commecials_expression(4)   ' kampány
              
430           .lblInvoicePaymentMode.Caption = " " & sysCaptions_commercials_billing(14) '" Fiz. módja"
          
440           .lblInvoiceComment.Caption = " " & sysCaptions_commercials_billing(15) ' " Megjegyzés"
              
              
450           .lblInvoiceItemTitle.Caption = sysCaptions_commercials_billing(16) ' "Tétel neve"
      '        '    sysCaptions_commercials_billing(17) ' "Leírás"
460           .lblInvoiceItemSzj.Caption = sysCaptions_commercials_billing(18) ' "Vtsz/Szj"
470           .lblInvoiceItemVat.Caption = sysCaptions_commercials_billing(19) ' "Áfa"
480           .lblInvoiceItemUnit.Caption = sysCaptions_commercials_billing(20) ' "Egység"
490           .lblInvoiceItemQuantity.Caption = sysCaptions_commercials_billing(21) ' "Mennyiség"
500           .lblInvoiceItemUnitPrice.Caption = sysCaptions_commercials_billing(22) ' "Egységár"
510           .lblInvoiceItemNetPrice.Caption = sysCaptions_commercials_billing(23) ' "Nettó érték"
520           .lblInvoiceItemVatPrice.Caption = sysCaptions_commercials_billing(24) ' "Áfa érték"
530           .lblInvoiceItemGrossPrice.Caption = sysCaptions_commercials_billing(25) ' "Bruttó érték"
              
540           .lblInvoiceSumNetPrice.Caption = " " & sysCaptions_commercials_billing(23) ' "Nettó érték"
550           .lblInvoiceSumVatPrice.Caption = " " & sysCaptions_commercials_billing(24) ' "Áfa érték"
              
560           .lblInvoiceSumDiscount.Caption = " " & sysCaptions_commercials_billing(42) ' "Kedvezmény"
570           .lblInvoiceSumGrossPrice.Caption = " " & sysCaptions_commercials_billing(25) ' "Bruttó érték"
              
              ' inpayment
580           .lblInvoiceInPaymentOrderTitle.Caption = " " & sysCaptions_commecials_expression(3)
590           .lblInvoiceInPaymentDate.Caption = " " & sysCaptions_commercials_billing(36) '"Dátum"
600           .lblInvoiceInPaymentMode.Caption = " " & sysCaptions_commercials_billing(14) '" Fiz. módja"
610           .lblInvoiceInPaymentSum.Caption = sysCaptions_commercials_billing(37) ' "Összeg"
              
620           .btnInvoiceInPaymentSumAll.Caption = sysCaptions_commercials_billing(38) ' "teljes összeg"
630           .btnInvoiceInPaymentSumPart.Caption = sysCaptions_commercials_billing(39) ' "részösszeg"
              
640           .btnBMainInPaymentNow.Caption = sysCaptions_commercials_billing(40) ' "Befizetés"
650           .btnBMainInPaymentCancel.Caption = sysCaptions_common_expression(43)
              
              
660           .chkFilter_DateFromTo.Caption = sysCaptions_commercials_billing(58) 'Intervallum
670           .chkFilter_PaymentMode.Caption = sysCaptions_commercials_billing(59) 'Fizetés módja
680           .chkFilter_InvoiceListType.Caption = sysCaptions_commercials_billing(60)   ' "Számla állapota"
690           .chkFilter_InvoiceItems.Caption = sysCaptions_commercials_billing(61) ' "Számlázási tételek"
700           .chkFilter_Customer.Caption = sysCaptions_commecials_expression(5) ' "Ügyfél"
710           .chkFilter_InPayments.Caption = sysCaptions_commercials_billing(40) 'Befizetés
720           .chkFilter_Agent.Caption = sysCaptions_commecials_expression(7) 'Marketinges
730           .btnAcceptance.Caption = sysCaptions_commercials_billing(62) ' "Új telj. igazolás"
              
              
740           .btnBMainSelectedOpen.Caption = sysCaptions_commercials_button(41) ' "Megnyitás"
750           .btnBMainSelectedEdit.Caption = sysCaptions_commercials_button(42) ' "Szerkesztés"
760           .btnBMainSelectedPrint.Caption = sysCaptions_commercials_button(43) ' "Nyomtatás"
770           .btnBMainSelectedPrintPreview.Caption = sysCaptions_commercials_button(44) ' "Nyomt. nézet"
780           .btnBMainSelectedInPayment.Caption = sysCaptions_commercials_billing(40) ' Befizetés
790           .btnBMainSelectedCancellation.Caption = sysCaptions_commercials_billing(63)  ' Sztornózás
800           .btnBMainExportList.Caption = sysCaptions_commercials_button(45) ' Exportálás
810           .btnBMainAcceptance.Caption = sysCaptions_commercials_button(46) ' Telj. igazolás


820           .btnBSettingsNew.Caption = sysCaptions_commercials_button(47) ' Új eladó
830           .btnBSettingsCancel.Caption = sysCaptions_common_metadata(56)  ' "Mégse"
840           .btnBSettingsSave.Caption = sysCaptions_common_metadata(58) ' Mentés


          
           
          
           
        

850       End With
          
ExitFromSub:
860       Exit Sub
ErrorHandler:
870       Call ErrorLogWrite("ERR", "setCaptionsBilling: " & Err.Description & " " & Erl)
880       Resume ExitFromSub
End Sub

Public Sub setCaptionsFramework()
On Error GoTo ErrorHandler
    
    With frmFrameworkAgreements
        .Caption = sysCaptions_commercials_framework(0)
        .lblFrameworkUserID.Caption = " " & sysCaptions_commercials_framework(1)
        .lblFrameworkUserOwnID.Caption = " " & sysCaptions_commercials_framework(2)
        
        .lblFrameworkCustomerName.Caption = " " & sysCaptions_commecials_expression(28)
        
        .lblFrameworkFromTo.Caption = " " & sysCaptions_commercials_framework(10)
        .lblFrameworkCountMode.Caption = " " & sysCaptions_commercials_billing(20)  ' "Egység"
        
        .lblFrameworkTotalPieces.Caption = " " & sysCaptions_commercials_framework(11)
        .lblFrameworkTotalSum.Caption = " " & sysCaptions_commercials_framework(5)
        
        .lblFrameworkPaymentCycle.Caption = " " & sysCaptions_commercials_framework(6)
        .lblFrameworkCycleSum.Caption = " " & sysCaptions_commercials_framework(7)
        
        .lblFrameworkComment.Caption = " " & sysCaptions_commercials_framework(8)
        
        .lblSmallLeft.Caption = sysCaptions_commercials_framework(0) '"Keretszerzõdések"
        .lblSmallRight.Caption = sysCaptions_commercials_framework(9)
        
        .btnNew.Caption = sysCaptions_commercials_details(20)
        .btnSave.Caption = sysCaptions_commercials_details(21)
        .btnEdit.Caption = sysCaptions_commercials_details(22)
        .btnCancel.Caption = sysCaptions_commercials_details(23)
 
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsBilling: " & Err.Number)
    Resume ExitFromSub
End Sub

Public Sub setCaptionsProductionSheet()
On Error GoTo ErrorHandler
    
    With frmProductionSheet
        .Caption = sysCaptions_commercials_sheet(0) ' gyártási lap
        
        ' top captions
        .lblProductionSheetProductionNR_Label.Caption = " " & sysCaptions_commercials_sheet(1)
        .lblProductionSheetOrderCampaign_Label.Caption = " " & sysCaptions_commecials_expression(4)
        .lblProductionSheetOrderNR_Label.Caption = " " & sysCaptions_commecials_expression(3)
        
        .lblProductionSheetCrmNR_Label.Caption = " " & sysCaptions_commecials_expression(168)
        .lblProductionSheetAgencyNR_Label.Caption = " " & sysCaptions_commecials_expression(169)
        .lblProductionSheetOrderID_Label.Caption = " " & sysCaptions_commercials_sheet(2)
        .lblProductionSheetOrderDateFromTo_Label.Caption = " " & sysCaptions_commercials_sheet(3)
        .lblProductionSheetAdType_Label.Caption = " " & sysCaptions_commecials_expression(8)
        .lblProductionSheetCategory_Label.Caption = " " & sysCaptions_commecials_expression(6)
        
        .lblProductionSheetCustomerName_Label.Caption = " " & sysCaptions_commecials_expression(5)
        .lblProductionSheetContact_Label.Caption = " " & sysCaptions_commercials_details(1)
        .lblProductionSheetCustomerPhone_Label.Caption = " " & sysCaptions_commercials_details(2)
        .lblProductionSheetCustomerEmail_Label.Caption = " " & sysCaptions_commercials_details(5)
        
        .lblProductionSheetNeedFeedback.Caption = " " & sysCaptions_commercials_sheet(4)
        .lblProductionSheetSendEmailToCustomer.Caption = " " & sysCaptions_commercials_sheet(5)
        
        ' production
        .lblProductionSheetProducer.Caption = " " & sysCaptions_commecials_expression(167)
        .lblProductionSheetDesiredLength.Caption = " " & sysCaptions_commercials_sheet(6)
        .lblProductionSheetTrueLength.Caption = " " & sysCaptions_commercials_sheet(7)
        
        .lblProductionSheetDesiredActor.Caption = " " & sysCaptions_commercials_sheet(8)
        .lblProductionSheetDesiredMusic.Caption = " " & sysCaptions_commercials_sheet(9)
        .lblProductionSheetDesiredMood.Caption = " " & sysCaptions_commercials_sheet(10)
        .lblProductionSheetDesiredExtras.Caption = " " & sysCaptions_commercials_sheet(11)
        
        ' texts
        .lblProductionSheetInstructions.Caption = sysCaptions_commercials_button(22)
        .lblProductionSheetCreative.Caption = " " & sysCaptions_commercials_sheet(12)
        .lblProductionSheetPlannedText.Caption = sysCaptions_commercials_button(20)
        .lblProductionSheetFinalText.Caption = sysCaptions_commercials_button(21)
        
        ' bottom
        .lblProductionSheetCorfirmer.Caption = " " & sysCaptions_commercials_sheet(13)
        
        ' buttons
        .btnProductionSheetEdit.Caption = LCase(sysCaptions_commercials_details(22))
        .btnProductionSheetSave.Caption = LCase(sysCaptions_commercials_details(21))
        .btnProductionSheetPrint.Caption = LCase(sysCaptions_commecials_expression(150))
        .btnProductionSheetSendEmail.Caption = LCase(sysCaptions_commercials_sheet(5))
        
    End With
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "setCaptionsProductionSheet: " & Err.Number)
    Resume ExitFromSub
End Sub

'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
'******************************************************************************************
Public Sub fetchLanguageArray_Commercials()
On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim thisKey As String
    Dim thisID As Long
    
    If (Not xmlLanguageArray_ID) = True Then
    
    Else
        For i = LBound(xmlLanguageArray_ID) To UBound(xmlLanguageArray_ID)
            thisKey = Left$(xmlLanguageArray_ID(i), 7)
            thisID = checkNumeric(Mid$(xmlLanguageArray_ID(i), 9, 3))
            
            Select Case thisKey
                Case "ads_ttp"
                    If thisID <= UBound(sysCaptions_commercials_tooltiptext) Then sysCaptions_commercials_tooltiptext(thisID) = xmlLanguageArray_Text(i)
                Case "ads_det"
                    If thisID <= UBound(sysCaptions_commercials_details) Then sysCaptions_commercials_details(thisID) = xmlLanguageArray_Text(i)
                Case "ads_bil"
                    If thisID <= UBound(sysCaptions_commercials_billing) Then sysCaptions_commercials_billing(thisID) = xmlLanguageArray_Text(i)
                Case "ads_frw"
                    If thisID <= UBound(sysCaptions_commercials_framework) Then sysCaptions_commercials_framework(thisID) = xmlLanguageArray_Text(i)
                Case "ads_she"
                    If thisID <= UBound(sysCaptions_commercials_sheet) Then sysCaptions_commercials_sheet(thisID) = xmlLanguageArray_Text(i)
                Case "ads_wrn"
                    If thisID <= UBound(sysCaptions_commercials_warning) Then sysCaptions_commercials_warning(thisID) = xmlLanguageArray_Text(i)
                Case "ads_qst"
                    If thisID <= UBound(sysCaptions_commercials_question) Then sysCaptions_commercials_question(thisID) = xmlLanguageArray_Text(i)
                Case "ads_btn"
                    If thisID <= UBound(sysCaptions_commercials_button) Then sysCaptions_commercials_button(thisID) = xmlLanguageArray_Text(i)
                Case "ads_exp"
                    If thisID <= UBound(sysCaptions_commecials_expression) Then sysCaptions_commecials_expression(thisID) = xmlLanguageArray_Text(i)
            End Select
        Next i
    End If
   
    
ExitFromSub:
    Exit Sub
ErrorHandler:
    Call ErrorLogWrite("ERR", "fetchLanguageArray_Commercials: " & Err.Description & " " & Erl)
    Resume ExitFromSub
End Sub

