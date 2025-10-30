try{
    #ARRAY FOR HOLDING ERRORS
    [System.Collections.ArrayList]$errors = @()

    #IS THIS A TEST?? THIS WILL ENSURE WE AREN'T GOING CRAZY CREATING A BUNCH OF RANDOM LABELS IF WE ARE STILL TESTING! :D
    $isTest = $true
    if($isTest){
        Write-Output "`n*********************THIS IS A TEST**********************`n"
    }

    <#########################GET UPS TOKEN##########################>
    

    [string]$upsBaseUrl = ""

    #ASSIGN VARIABLES DEPENING ON IF IT'S A TEST OR NOT
    if($isTest){
        $upsBaseUrl = "https://wwwcie.ups.com"
    }else{
        $upsBaseUrl = "https://onlinetools.ups.com"
    }

    #GET UPS CLIENT ID AND SECRET
    $upsCreds = Get-AbsCred -credName "UPS-HardwareRecovery"
    $upsCreds = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes(("{0}:{1}" -f $upsCreds.UserName, $upsCreds.GetNetworkCredential().password)))
    
    #CREATE HEADER AND BODY FOR TOKEN REQUEST
    $upsTokenBody = @{
        "grant_type"= "client_credentials"
    }
    $upsTokenHeaders = @{
        "Content-Type" = "application/x-www-form-urlencoded"
        "x-merchant-id" = "string"
        "Authorization" = "Basic $upsCreds"
    }

    #MAKE REQUEST TO OAUTH ENDPOINT
    $upsAuthResponse = Invoke-WebRequest -Uri "$upsBaseUrl/security/v1/oauth/token" -Method Post -Headers $upsTokenHeaders -Body $upsTokenBody -SkipHttpErrorCheck

    if($upsAuthResponse.StatusCode -ne 200){
        throw "Error getting UPS token - $($upsAuthResponse.Content)"
    }

    $upsAuthResponse = $upsAuthResponse.Content | ConvertFrom-Json
    $upsToken = $upsAuthResponse.access_token


    #ADDRESS INFO FOR AGENTS THAT WORK HARDWARE RECOVERY
    $agentToAddressInfo = @{
        "21003037328" = @{ #DALTON
            "Name" = "ABS Kids"
            "AttentionName" = "Dalton Grange"
            "CompanyDisplayableName" = "ABS Kids"
            "EMailAddress" = "dgrange@abskids.com"
            "Phone" = @{
                "Number" = "3853601314"
            }
            "ShipperNumber" = "3124Y8"
            "Address" = @{
                "AddressLine" = @("515 S 700 E", "Ste 2L")
                "City" = "SALT LAKE CITY"
                "StateProvinceCode" = "UT"
                "PostalCode" = "84102"
                "CountryCode" = "US"
            }
        }
        "21003275648" = @{ #WARREN
            "Name" = "ABS Kids"
            "AttentionName" = "Warren Cramer"
            "CompanyDisplayableName" = "ABS Kids"
            "EMailAddress" = "wcramer@abskids.com"
            "Phone" = @{
                "Number" = "7432576006"
            }
            "ShipperNumber" = "3124Y8"
            "Address" = @{
                "AddressLine" = @("257 Gretas Way", "Suite 100")
                "City" = "KERNERSVILLE"
                "StateProvinceCode" = "NC"
                "PostalCode" = "27284"
                "CountryCode" = "US"
            }
        }
    }


    #FRESHSERVICE API INFO
    $freshServiceBaseUrl = "https://abskids.freshservice.com"
    $freshApiKey = (Get-AbsCred -credName "service-fs-inventory@abskids.com").GetNetworkCredential().Password
    $freshApiKey = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes($freshApiKey))


    #HEADER FOR FRESHSERVICE API CALLS
    $freshServiceHeaders = @{
        "Content-Type" = "application/json"
        "Authorization" = "Basic $freshApiKey"
    }

    
    #WE ARE WEBHOOKING THIS ONE... SO NO QUERY FOR TICKET STATUS NEEEDED. THE BODY OF OUR WEBHOOK WILL CONTAIN THE TICKET ID
    $ticketId = 334426

    Write-Output "Ticket Number: $ticketId"

    #GET TICKET INFO
    $ticketInfo = Invoke-WebRequest -Method Get -Uri "$freshServiceBaseUrl/api/v2/tickets/$ticketId" -Headers $freshServiceHeaders -SkipHttpErrorCheck
    if($ticketInfo.StatusCode -ne 200){
        throw "Could not get ticket info`nTicket #$ticketId -`n$($ticketInfo.Content)"
    }
    $ticketInfo = ($ticketInfo.Content | ConvertFrom-Json).ticket

    #GET REQUESTED ITEMS FROM TICKET (FS KEEPS TICKET FIELDS AND FIELDS IN SERVICE REQUEST SEPARATE)
    $requestedItemsInfo = Invoke-WebRequest -Method Get -Uri "$freshServiceBaseUrl/api/v2/tickets/$ticketId/requested_items" -Headers $freshServiceHeaders -SkipHttpErrorCheck
    if($requestedItemsInfo.StatusCode -ne 200){
        throw "Could not get requested items info`nTicket #$ticketId -`n$($requestedItemsInfo.Content)"
    }
    $requestedItemsInfo = ($requestedItemsInfo.Content | ConvertFrom-Json).requested_items

    #GET USER INFO 
    $userInfo = Invoke-WebRequest -Method Get -Uri "$freshServiceBaseUrl/api/v2/requesters/$($requestedItemsInfo.custom_fields.employee_name)&include_agents=true" -Headers $freshServiceHeaders -SkipHttpErrorCheck
    if($userInfo.StatusCode -ne 200){
        throw "Could not get User info`nTicket #$ticketId -`n$($userInfo.Content)"
    }
    $userInfo = ($userInfo.Content | ConvertFrom-Json).requester

    #CREATE ADDRESS ARRAY FOR ADD LINE 1 AND 2
    [System.Collections.ArrayList]$returnUserAddress = @($ticketInfo.custom_fields.addline1hardwarerecovery)
    if($ticketInfo.custom_fields.addline2hardwarerecovery){
        $returnUserAddress.Add($ticketInfo.custom_fields.addline2hardwarerecovery) | Out-Null
    }

    #HEADER FOR UPS
    $shipmentHeader = @{
        "Authorization" = "Bearer $upsToken"
        "Content-Type" = "application/json"
    }

    #VARIABLE FOR MAKING NOTES. THIS IS USED TO ADD NOTE TO TICKET
    $updateNoteForTicket = ""

    

    #CREATE EMPTY BOX EMPTY IF THE OPTION FOR TO/FROM USER IS SELECTED
    if($ticketInfo.custom_fields.labels_neededhardwarerecovery -eq "To/From User"){
        Write-Output "Creating labels for empty boxes...`n"


        #CREATE ARRAY FOR PACKAGES IN BODY
        [System.Collections.ArrayList]$emptyBoxPackages = @()

        foreach($box in $ticketInfo.custom_fields.msf_boxes_neededhardwarerecovery){

            #FORMAT IS "20x20x20-1 qty"... WE NEED TO PARSE THE DIMENSIONS AND QTY
            $dashindex = $box.IndexOf("-")
            $quantity = $box.SubString($dashindex+1).Replace(" qty", "")
            $boxDimensions = $box.SubString(0, $dashindex) -split "x"

            #LOOP THROUGH QUANTITY AND ADD BOXES TO THE PACKAGES ARRAYLIST
            for($i = 0; $i -lt $quantity; $i++){
                $emptyBoxPackages.Add(@{
                    "Packaging" = @{
                        "Code" = "02"                        
                    }
                    "Dimensions" = @{
                        "UnitOfMeasurement" = @{
                            "Code" = "IN"
                        }
                        "Length" = $boxDimensions[0]
                        "Width" = $boxDimensions[1]
                        "Height" = $boxDimensions[2]
                    }
                    "PackageWeight" = @{
                        "UnitOfMeasurement" =  @{
                            "Code" = "LBS"
                        }
                        "Weight" = "1"
                    }
                    "ReferenceNumber" = @(
                        @{
                            Value = "$($userInfo.first_name) $($userInfo.last_name) Return Boxes"
                        },
                        @{
                            Value = "Bill to IT"
                        }
                    )
                }) | Out-Null
            }
        }
        
        #REQUEST BODY FOR EMPTY BOX SHIPMENT
        $emptyBoxBody = @{
            "ShipmentRequest" = @{
                "Request" = @{
                    "RequestOption" = "validate"
                }
                "Shipment" = @{
                    "Shipper" = $agentToAddressInfo[($ticketInfo.responder_id).ToString()]
                    "ShipTo" = @{
                        "Name" = "$($userInfo.first_name) $($userInfo.last_name)"
                        "EMailAddress" = $requestedItemsInfo.custom_fields.personal_email_address
                        "Address" = @{
                            "AddressLine" = $returnUserAddress
                            "City" = $ticketInfo.custom_fields.cityhardwarerecovery
                            "StateProvinceCode" = $ticketInfo.custom_fields.stateabbrhardwarerecovery
                            "PostalCode" = ($ticketInfo.custom_fields.zipcodehardware_recovery).ToString()
                            "CountryCode" = "US"
                        } 
                    }
                    "PaymentInformation" = @{
                        "ShipmentCharge" = @(
                            @{
                                "Type" = "01"
                                "BillShipper" = @{
                                    "AccountNumber" = "3124Y8"
                                }
                            }
                        )
                    }
                    "Service" = @{
                        "Code" = "03"
                    }
                    "Package" = $emptyBoxPackages
                }
                "LabelSpecification"= @{
                "LabelImageFormat" = @{
                    "Code"= "PDF"
                }
            }
            }
        } | ConvertTo-Json -Depth 10

        #CREATE LABELS FOR BOXES
        $createLabels = Invoke-WebRequest -Method Post -Uri "$upsBaseUrl/api/shipments/v2409/ship" -Headers $shipmentHeader -Body $emptyBoxBody -SkipHttpErrorCheck
        
        if($createLabels.StatusCode -ne 200){
            $updateNoteForTicket += "Failed to create empty box labels:<br>$($createLabels.Content)<br><br>"
            $errors.Add("Failed to create empty box labels for $ticketId`n$($emptyBoxBody)`n$($createLabels.Content)") | Out-Null
            break
        }

        $labelInfo = ($createLabels.Content | ConvertFrom-Json).ShipmentResponse.ShipmentResults

        #SAVE TRACKING NUMBERS OF BOXES
        [System.Collections.ArrayList]$emptyBoxTrackingInfo = @()
        foreach($label in $labelInfo.PackageResults){
            $emptyBoxTrackingInfo.Add($label.TrackingNumber) | Out-Null
        }        

        #MAKE NOTES WITH SHIPPING INFO
        Write-Output "Empty box labels created!"
        Write-Output $emptyBoxTrackingInfo
        $updateNoteForTicket += "Empty box labels created:<br>"
        $updateNoteForTicket += $emptyBoxTrackingInfo -join "<br>" 
        $updateNoteForTicket += "<br><br>"

        #GET RETURN LABEL PDF
        $Script:emptyBoxPdf = $labelInfo.PackageResults[0].ShippingLabel.GraphicImage
    }

    Write-Output "`nCreating return labels`n"


    #CREATE ARRAY FOR PACKAGES IN BODY
    [System.Collections.ArrayList]$returnPackages = @()

    foreach($box in $ticketInfo.custom_fields.msf_boxes_neededhardwarerecovery){

        #FORMAT IS "20x20x20-1 qty"... WE NEED TO PARSE THE DIMENSIONS AND QTY
        $dashindex = $box.IndexOf("-")
        $quantity = $box.SubString($dashindex+1).Replace(" qty", "")
        $boxDimensions = $box.SubString(0, $dashindex) -split "x"

        $weight = 8

        if($boxDimensions[0] -gt 20){
            $weight = 14
        }

        #LOOP THROUGH QUANTITY AND ADD BOXES TO THE PACKAGES ARRAYLIST
        for($i = 0; $i -lt $quantity; $i++){
            $returnPackages.Add(@{
                "Packaging" = @{
                    "Code" = "02"                        
                }
                "Dimensions" = @{
                    "UnitOfMeasurement" = @{
                        "Code" = "IN"
                    }
                    "Length" = $boxDimensions[0]
                    "Width" = $boxDimensions[1]
                    "Height" = $boxDimensions[2]
                }
                "PackageWeight" = @{
                    "UnitOfMeasurement" =  @{
                        "Code" = "LBS"
                    }
                    "Weight" = $weight.ToString()
                }
                "ReferenceNumber" = @(
                    @{
                        Value = "$($userInfo.first_name) $($userInfo.last_name) Equip Return"
                    },
                    @{
                        Value = "Bill to IT"
                    }
                )
            }) | Out-Null
        }
    }

    #REQUEST BODY FOR RETURN LABELS
    $returnBoxBody = @{
        "ShipmentRequest" = @{
            "Request" = @{
                "RequestOption" = "validate"
            }
            "Shipment" = @{
                "Shipper" = @{
                    "Name" = "ABS Kids"
                    "AttentionName" = "$($userInfo.first_name) $($userInfo.last_name)"
                    "CompanyDisplayableName" = "ABS Kids"
                    "EMailAddress" = $requestedItemsInfo.custom_fields.personal_email_address
                    "ShipperNumber" = "3124Y8"
                    "Address" = @{
                        "AddressLine" = $returnUserAddress
                        "City" = $ticketInfo.custom_fields.cityhardwarerecovery
                        "StateProvinceCode" = $ticketInfo.custom_fields.stateabbrhardwarerecovery
                        "PostalCode" = ($ticketInfo.custom_fields.zipcodehardware_recovery).ToString()
                        "CountryCode" = "US"
                    } 
                }
                "ShipTo" = $agentToAddressInfo[($ticketInfo.responder_id).ToString()]
                "PaymentInformation" = @{
                    "ShipmentCharge" = @(
                        @{
                            "Type" = "01"
                            "BillShipper" = @{
                                "AccountNumber" = "3124Y8"
                            }
                        }
                    )
                }
                "Service" = @{
                    "Code" = "03"
                }
                "Package" = $returnPackages
            }
            "LabelSpecification"= @{
                "LabelImageFormat" = @{
                    "Code"= "PDF"
                }
            }
        }
    } | ConvertTo-Json -Depth 10

    #CREATE LABELS FOR BOXES
    $createReturnLabels = Invoke-WebRequest -Method Post -Uri "$upsBaseUrl/api/shipments/v2409/ship" -Headers $shipmentHeader -Body $returnBoxBody -SkipHttpErrorCheck

    #SAVE TRACKING NUMBERS OF BOXES
    [System.Collections.ArrayList]$returnLabelTracking = @()

    if($createReturnLabels.StatusCode -ne 200){
        $updateNoteForTicket += "Failed to create empty box labels:<br> $($createReturnLabels.Content)<br><br>"
        $errors.Add("Failed to create empty box labels for $ticketId`n$($returnBoxBody)`n$($createReturnLabels.Content)") | Out-Null
    }else{
        $returnLabelInfo = ($createReturnLabels.Content | ConvertFrom-Json).ShipmentResponse.ShipmentResults
        
        foreach($label in $returnLabelInfo.PackageResults){
            $returnLabelTracking.Add($label.TrackingNumber) | Out-Null
        }
        
        Write-Output "Return labels created!"
        Write-Output $returnLabelTracking
        $updateNoteForTicket += "Return box labels created:<br>"
        $updateNoteForTicket += $returnLabelTracking -join "<br>" 
        $updateNoteForTicket += "<br><br>"
        
        #GET RETURN LABEL PDF
        $Script:returnLabelPdf = $returnLabelInfo.PackageResults[0].ShippingLabel.GraphicImage
    }
    
    Write-Output "`nAdding note to ticket..."

        #BUILD BODY FOR REQUEST (INCLUDING PDF FILES). SINCE WE CAN'T TEMP STORE PDF FILES, WE HAVE TO USE BY ARRAY STREAM
        $boundary = [System.Guid]::NewGuid().ToString()
        $LF = "`r`n"

        $bodyStream = New-Object System.IO.MemoryStream
        $writer = New-Object System.IO.StreamWriter($bodyStream)

        #ADD NOTE INFO ($updateNoteForTicket)
        $writer.Write("--$boundary$LF")
        $writer.Write("Content-Disposition: form-data; name=`"body`"$LF$LF")
        $writer.Write("$updateNoteForTicket$LF")

        #MARK NOTE AS PRIVATE
        $writer.Write("--$boundary$LF")
        $writer.Write("Content-Disposition: form-data; name=`"private`"$LF$LF")
        $writer.Write("true$LF")

        #ATTACH EMPTY BOX PDF IF APPLICABLE
        if($emptyBoxPdf){
            #ATTACH RETURN PDF
            $writer.Write("--$boundary$LF")
            $writer.Write("Content-Disposition: form-data; name=`"attachments[]`"; filename=`"EmptyBoxes-$ticketId.pdf`"$LF")
            $writer.Write("Content-Type: application/pdf$LF$LF")
            $writer.Flush()

            $emptyBoxBytes = [Convert]::FromBase64String($emptyBoxPdf)
            $emptyBoxStream = New-Object System.IO.MemoryStream(,$emptyBoxBytes)

            $emptyBoxStream.CopyTo($bodyStream)
            $writer.Write($LF)
        }

        #ATTACH RETURN PDF
        $writer.Write("--$boundary$LF")
        $writer.Write("Content-Disposition: form-data; name=`"attachments[]`"; filename=`"ReturnLabel-$ticketId.pdf`"$LF")
        $writer.Write("Content-Type: application/pdf$LF$LF")
        $writer.Flush()
        $returnPdfBytes = [Convert]::FromBase64String($returnLabelPdf)
        $returnPdfStream = New-Object System.IO.MemoryStream(,$returnPdfBytes)

        # Write raw PDF bytes
        $returnPdfStream.CopyTo($bodyStream)
        $writer.Write($LF)

        # Close multipart
        $writer.Write("--$boundary--$LF")
        $writer.Flush()
        $bodyStream.Position = 0

    #ADD NOTE TO TICKET...
    try{

        $pdfHeaders = @{
            "Authorization" = "Basic $freshApiKey"
            "Content-Type"  = "multipart/form-data; boundary=$boundary"
        }

        $addNoteResponse = Invoke-WebRequest -Method Post -Uri "$freshServiceBaseUrl/api/v2/tickets/$ticketId/notes" -Headers $pdfHeaders -Body $bodyStream -SkipHttpErrorCheck
        
        if($addNoteResponse.StatusCode -ne 201){
            Write-Output "Error creating private note"
            Write-Output "Request body:`n$ticketNoteBody"
            Write-Output "Response:`n$($addNoteResponse.Content)"
            
            throw "Error creating private note - $($addNoteResponse.Content)"
        }

        Write-Output "Private note added"

        $updateBody = @{
            "status" = 3
            "description" = "-"
        } | ConvertTo-Json

        #SET STATUS TO PENDING
        $setPending = Invoke-WebRequest -Method Patch -Uri "$freshServiceBaseUrl/api/v2/tickets/$ticketId" -Body $updateBody -Headers $freshServiceHeaders -SkipHttpErrorCheck

        if($setPending.StatusCode -ne 200){
            Write-Output "Error updating status to pending:`n$($setPending.Content)"
            Write-Output $setPending.Content
            throw "Error updating status to pending:`n$($setPending.Content)"
        }
        Write-Output "Ticket updated to Pending"

    }catch{
        $errors.Add($_) | Out-Null
    }

    Write-Output "`nAdding tracking numbers to UPS Sharepoint list"
    #ADD TRACKING NUMBERS TO SHAREPOINT
    try{

        #GET CREDENTIALS FOR SHAREPOINT
        $sharepointCreds = Get-AbsCred -credName "service-equip@abskids.net"
        Connect-PnPOnline -url "https://abs79.sharepoint.com/sites/ITLogsandAudits" -Credentials $sharepointCreds -ClientId "e41d925a-fe12-4c7f-9675-87a1e5a04e7d"
        
        $allTracking = $returnLabelTracking + $emptyBoxTrackingInfo

        #ADD EACH SHIPMENT TO UPS TRACKING LIST
        foreach($trackingNum in $allTracking){
            try{
                (Add-PnPListItem -List "UPS Tracking" -Values @{"Title" = $trackingNum}) | Out-Null
                Write-Output "$trackingNum added to UPS Tracking List"
            }catch{
                Write-Output "Failed to add $trackingNum - $_"
                $errors.Add("Failed to add $trackingNum - $_") | Out-Null
            }
        }
    }catch{
        $errors.Add($_) | Out-Null
    }

}catch{
    $errors.Add($_) | Out-Null
}

Write-Output ""

#HANDLE ERRORS
try{
    #SEND EMAIL WITH ANY ERRORS
    if(!$errors){
        "Completed with no errors!!"
        exit
    }

    $smtpCreds = Get-AbsCred -credName "smtp2go"

    $errorEmailBody = ""

    foreach($err in $errors){
        $errorEmailBody += "<p>$err</p><br>"
        
    }

    $emailHeaders = @{
        "Content-Type" = "application/json"
        "X-Smtp2go-Api-Key" = $smtpCreds.GetNetworkCredential().Password
        "Accept" = "application/json"
    }
    
    $emailBody = @{
        "sender" = "mforet@abskids.com"
        "to" = @("mforet@abskids.com")
        "Subject" = "Error(s) in UPS Hardware Recovery - $ticketId"
        "html_body" = $errorEmailBody
    } | ConvertTo-Json

    $sendEmailRes = Invoke-WebRequest -Method "POST" -Uri "https://api.smtp2go.com/v3/email/send" -Headers $emailHeaders -Body $emailBody -SkipHttpErrorCheck
    
    if($sendEmailRes.StatusCode -ne 200){
        throw "Failed to send errror email"
    }

    Write-Output "Email with errors sent!"

}catch{
    $_
    exit
}