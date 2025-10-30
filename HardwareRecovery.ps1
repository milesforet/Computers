try{
    [System.Collections.ArrayList]$errors = @()

    #GET CREDENTIALS
    $sharepointCreds = Get-AbsCred -credName "service-equip@abskids.net"
    $sqlCreds = Get-AbsCred -credName "dvlp4abs-read" 

    #CONNECT TO SHAREPOINT VIA PNP MODULE
    try{
        Connect-PnPOnline -url "https://abs79.sharepoint.com/sites/ITLogsandAudits" -Credentials $sharepointCreds -ClientId "e41d925a-fe12-4c7f-9675-87a1e5a04e7d"
    }catch{
        "Exiting... Failed to connect to Sharepoint - $_"
        exit
    }

    Write-Output "Successfully Connected to Sharepoint!`n"
    
    #QUERY SHAREPOINT FOR NEW OFFBOARDS
    $offboardQuery = @"
        <View>
            <Query>
                <Where>
                    <And>
                        <And>
                            <Geq>
                                <FieldRef Name='EmpEnd'/><Value Type='DateTime'><Today OffsetDays='-1'/></Value>
                            </Geq>
                            <Or>
                                <Eq>
                                    <FieldRef Name='HardwareRecovery'/><Value Type='Boolean'>False</Value>
                                </Eq>
                                <IsNull>
                                    <FieldRef Name='HardwareRecovery'/>
                                </IsNull>
                            </Or>
                        </And>
                        <And>
                            <And>
                                <And>
                                    <Neq>
                                        <FieldRef Name='Category'/><Value Type='Text'>BT/RBT</Value>
                                    </Neq>
                                    <Neq>
                                        <FieldRef Name='Category'/><Value Type='Text'>BT\RBT</Value>
                                    </Neq>
                                </And>
                                <Neq>
                                    <FieldRef Name='Status'/><Value Type='Text'>Void</Value>
                                </Neq>
                            </And>
                            <And>
                                <Neq>
                                    <FieldRef Name='JobTitle'/><Value Type='Text'>New Hire</Value>
                                </Neq>
                                <Neq>
                                    <FieldRef Name='JobTitle'/><Value Type='Text'>withdrew</Value>
                                </Neq>
                            </And>
                        </And>
                    </And>
                </Where>
            </Query>
        </View>
"@

    $newOffboards = Get-PnPListItem -List "OnOffBoardingIT" -Query $offboardQuery

    #REMOVE A BUNCH OF JOB TITLES THAT INCLUDES ROMAN NUMERALS...
    $newOffboards = $newOffboards | Where-Object {$_["JobTitle"] -notmatch "^BT" -and $_["JobTitle"] -notmatch "^RBT" -and $_["JobTitle"] -notmatch "^LRBT" -and $_["JobTitle"] -notmatch "^Center Assistant"}
    
    if($newOffboards.Count -eq 0){
        Write-Output "No new offboards. Exiting..."
        exit
    }

    Write-Output "Number of new offboards: $($newOffboards.Count)`n"
    
    #CREATE SQL CONNECTION
    try{
        $conn = Get-SqlConnection -ErrorAction Stop
        Write-Output "SQL connection found!"
    }catch{
        try{
            Open-SQLConnection -Server "dvlp4abs.net" -Database "ABS_Data_Import" -Credential $sqlCreds
            Write-Output "Connected to SQL!"
        }catch{
            throw "Failed to connect to SQL - $_"
        }
    }

    Write-Output ""

    #FRESHSERVICE API INFO
    $freshServiceBaseUrl = "https://abskids.freshservice.com"
    $freshApiKey = (Get-AbsCred -credName "service-fs-inventory@abskids.com").GetNetworkCredential().Password
    $freshApiKey = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes($freshApiKey))

    #HEADER FOR FRESHSERVICE API CALLS
    $freshServiceHeaders = @{
        "Content-Type" = "application/json"
        "Authorization" = "Basic $freshApiKey"
    }

    [System.Data.DataRow]$sqlAdpInfo
    #GET DATA FROM SQL ADP DATA FEED
    $sqlAdpInfo = Invoke-SqlQuery -Query "SELECT * FROM IT_ADP_M365" -ErrorAction Stop
    
    if(!$sqlAdpInfo){
        throw "ADP DATA EMPTY"
    }

    foreach($offboard in $newOffboards){
        Write-Output "--------------------$($offboard["Title"]) - $($($offboard["Username"]))@abskids.com - $($offboard["ID"])--------------------"

        $personalEmail = ""
        $personalAddress = ""
        $supervisor = ""

        $currentPersonInSqlData = $sqlAdpInfo | Where-Object {$_."Work Contact: Work Email" -eq "$($offboard["Username"])@abskids.com"}

        #IF DATA IS AVAILABLE FROM SQL, BIG WIN... WE'LL USE THAT. IF NOT, WE'LL DO OUR BEST.
        if(!$currentPersonInSqlData){
            Write-Output "NOT FOUND IN ADP DATA FEED.`n"
            $supervisor = $offboard["Temp1"]

            $equipmentPrepQuery = @"
        <View>
            <Query>
                <Where>
                    <Eq>
                        <FieldRef Name='ABSUser'/><Value Type='Text'>$($offboard["Username"])</Value>
                    </Eq>
                </Where>
            </Query>
        </View>
"@

            try{
                $equipPrepInfo = Get-PnPListItem -List "Equipment Prep" -Query $equipmentPrepQuery
                
                if(!$equipPrepInfo){
                    throw "not found on equipment prep list"
                }
                $personalEmail = $equipPrepInfo["PersonalEmail"]

                #PARSE PERSONAL ADDRESS FROM EQUIPMENT PREP LIST
                $start = $equipPrepInfo["Notes"].IndexOf("Home Address:")

                if(!$start){
                    throw "No home address to parse"
                }

                $start += 14

                $end = $equipPrepInfo["Notes"].IndexOf("Office:")
  
                $personalAddress += "From Equipment Prep List:`n"
                $personalAddress += ($equipPrepInfo["Notes"].SubString($start, $end-$start)).Trim()
                
                if(!$personalAddress){
                    throw "No address available"
                }

            }catch{
                Write-Output "NOT FOUND IN EQUIPMENT PREP LIST"
                $personalAddress = "No address available"
                $personalEmail = "No personal email available"
            }

        }else{
            Write-Output "FOUND IN ADP DATA"

            #FORMAT PERSON ADDRESS
            if($currentPersonInSqlData."Primary Address: Address Line 1"){
                $personalAddress = "From ADP:`n"
                $personalAddress += $currentPersonInSqlData."Primary Address: Address Line 1"

                #IF THERE'S AN APT NUMBER WE WANT TO ADD IT.
                if($currentPersonInSqlData."Primary Address: Address Line 2"){
                    $personalAddress += "`n$($currentPersonInSqlData."Primary Address: Address Line 2")"
                }

                $personalAddress += "`n$($currentPersonInSqlData."Primary Address: City"), $($currentPersonInSqlData."Primary Address: State / Territory Code") $($currentPersonInSqlData."Primary Address: Zip / Postal Code")"

            }else{
                $personalAddress = "No address available in ADP"
            }

            $personalEmail = $currentPersonInSqlData."Personal Contact: Personal Email"
            $supervisor = "$($currentPersonInSqlData."Reports To Name") - $($currentPersonInSqlData."Supervisor_Email")"
            
        }

        #GET FRESHSERVICE USER ID
        $getFreshUserInfo = Invoke-WebRequest -Method GET -Uri "$freshServiceBaseUrl/api/v2/requesters?query=`"primary_email:%27$($offboard["Username"])%40abskids.com%27`"&include_agents=true" -Headers $freshServiceHeaders -SkipHttpErrorCheck
        
        if($getFreshUserInfo.StatusCode -ne 200){
            $errors.Add("ERROR getting FS user - $($offboard["Title"]) - ($($offboard["Username"])@abskids.com)") | Out-Null
            continue
        }

        $freshUserId = ($getFreshUserInfo.Content | ConvertFrom-Json).requesters.id
        
        
        #GET THE TICKET LINK FROM SHAREPOINT DATA
        $ticketLink = ""
        try{
            $linkStart = $offboard["RawNotice"].IndexOf("https")
            $ticketLink = $offboard["RawNotice"].Substring($linkStart)
        }catch{
            $ticketLink = "Failed to get ticket link"
        }

        #THERE IS A MISMATCH BETWEEN OFFBOARD QUEUE AND FS. THIS IF STATEMENT HANDLES THAT
        $employeeCategory = $offboard["Category"]

        if($employeeCategory -eq "Remote CORP"){
            $employeeCategory = "REMOTE - CORP"
        }

        #BODY FOR REQUEST
        $createRequestBody = @{
            "email" = "service-fs-inventory@abskids.com"
            "quantity" = 1
            "custom_fields" = @{
                "employee_name" = $freshUserId
                "employee_s_department" = $employeeCategory
                "termed_employee_s_mailing_address_for_equipment_return" = $personalAddress ?? "No address on file"
                "job_title" = $offboard["JobTitle"] 
                "personal_email_address" = $personalEmail ?? "No personal email on file"
                "offboard_date" = $offboard["EmpEnd"].ToString("yyyy-MM-dd")
                "offboardticket" = $ticketLink
                "supervisor" = $supervisor ?? "Not found"
                "office" = $offboard["Office"]
            }
        } | ConvertTo-Json
        

        #CREATE HARDWARE RECOVERY TICKET
        $createHardwareTicket = Invoke-WebRequest -Method POST -Uri "$freshServiceBaseUrl/api/v2/service_catalog/items/541/place_request" -Headers $freshServiceHeaders -Body $createRequestBody -SkipHttpErrorCheck
        
        if($createHardwareTicket.StatusCode -ne 200){
            $errors.Add("ERROR CREATING HARDWARE TICKET FOR $($offboard["Title"]) -`n $($createHardwareTicket.Content)`n$createRequestBody") | Out-Null
            continue
        }

        #ADD ADDRESS INFO TO CUSTOM TICKET FIELDS
        $createHardwareTicket = $createHardwareTicket.Content | ConvertFrom-Json

        Write-Output "Ticket created: #$($createHardwareTicket.service_request.id)"
        $newTicketId = $createHardwareTicket.service_request.id

        #IF WE HAVE THEM IN ADP, WE'LL ADD ADDRESS TO CUSTOM FIELDS IN TICKET FOR HELP WITH CREATING LABELS
        if($currentPersonInSqlData){

            $addressUpdateBody = @{
                "description" = "-"
                "custom_fields" = @{
                    "addline1hardwarerecovery" = $currentPersonInSqlData."Primary Address: Address Line 1"
                    "addline2hardwarerecovery" = $currentPersonInSqlData."Primary Address: Address Line 2" ?? ""
                    "cityhardwarerecovery" = $currentPersonInSqlData."Primary Address: City"
                    "stateabbrhardwarerecovery" = $currentPersonInSqlData."Primary Address: State / Territory Code"
                    "zipcodehardware_recovery" = [Int32]($currentPersonInSqlData."Primary Address: Zip / Postal Code")
                }
            } | ConvertTo-Json


            $addressFieldUpdate = Invoke-WebRequest -Method PUT -Uri "$freshServiceBaseUrl/api/v2/tickets/$newTicketId" -Headers $freshServiceHeaders -Body $addressUpdateBody -SkipHttpErrorCheck

            if($addressFieldUpdate.StatusCode -ne 200){
                Write-Output "Failed to update custom fields"
                $errors.Add("$($offboard["Title"]) - failed to update custom fields - `n $($addressFieldUpdate.Content)") | Out-Null
            }else{
                Write-Output "Updated Custom Fields with ADP info."
            }
        }

        #UPDATE SHAREPOINT LIST TO CHECK HARDWARERECOVERY FIELD AS DONE
        try{
            $i = Set-PnPListItem -List "OnOffBoardingIT" -Identity $offboard["ID"] -Values @{"HardwareRecovery" = $True}
        }catch{
            $errors.Add("Failed to mark HardwareRecovery as completed for $($offboard["Title"]).") | Out-Null
            continue
        }
        
        Write-Output "HardwareRecovery marked completed"
    }


}catch{
    $errors.Add($_) | Out-Null
}

Write-Output ""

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
        "Subject" = "Error(s) in Hardware Recovery"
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